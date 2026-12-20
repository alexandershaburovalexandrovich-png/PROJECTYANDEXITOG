# -*- coding: utf-8 -*-
"""Банк вопросов после проверки работы (п. 3 инструкции).

Структура data/questions_bank.json:
  bank        — 12 вопросов из «Вопросы.docx» (дословно)
  generated   — 8 сгенерированных вопросов (открытые источники, численные методы)
  sessions    — 8 готовых сессий-примеров (2 коротких + 2 больших вводных)
  session_pick— правило выбора 4 вопросов на сессию

Правила (из сессии):
  - 4 вопроса: 2 коротких (5-10 с) + 2 больших вводных (20-30 с);
  - без повторов внутри сессии; между сессиями повторы допустимы (больших вводных всего 5);
  - порядок: числовые вопросы не подряд (текст/число/текст/число или число/текст/число/текст);
  - числовых в сессии не больше 2 (иначе их нельзя не поставить подряд в 4 слотах);
  - приоритет вопросов из банка (12), добивка сгенерированными (8);
  - время по длине ВВОДНОЙ части вопроса: <= 60 симв. И <= 3 предложений -> короткий, иначе большой;
  - лимит ответа: 60 символов / 3 предложения (гейт до отправки);
  - текстовый ответ: регистр не важен, до 2-3 грамматических ошибок в словах (Левенштейн <= 1 на слово);
  - числовой ответ: точное значение ИЛИ попадание в numeric_range сессии (диапазон НЕ отсылается клиенту);
    без диапазона -> correct None ('проверить вручную'), таймаут/пусто -> неправильный (-5);
  - таймер стартует после кнопки «Готов»; истечение -> неправильный ответ (-5).

Состояние раунд-робина — data/sessions_state.json (счётчики, без ФИО). Запись атомарная (tmp+rename)
под threading.Lock. ФИО не хранится: ключ сессии — group:зачётка (как в журнале), только для ответов.
"""
import json
import os
import re
import threading
import time

from . import standards
from .norm import norm

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def _resolve(path):
    if os.path.isabs(path):
        return path
    return os.path.join(ROOT, path)


def _sent_count(s):
    return sum(1 for p in re.split(r'[.!?]+', s or '') if p.strip())


def _is_short(question_text):
    c = len(question_text)
    return c <= 60 and _sent_count(question_text) <= 3


def _lev(a, b):
    la, lb = len(a), len(b)
    if a == b:
        return 0
    if la == 0 or lb == 0:
        return max(la, lb)
    prev = list(range(lb + 1))
    for i in range(1, la + 1):
        cur = [i] + [0] * lb
        for j in range(1, lb + 1):
            cost = 0 if a[i - 1] == b[j - 1] else 1
            cur[j] = min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + cost)
        prev = cur
    return prev[lb]


def _norm_text(s):
    return re.sub(r'[^a-zа-яё0-9]+', '', norm(s or ''))


def _words(s):
    return re.findall(r'[a-zа-яё0-9]+', norm(s or ''))


def _word_ok(aw, ew):
    if aw == ew:
        return True
    if abs(len(aw) - len(ew)) > 2:
        return False
    return _lev(aw, ew) <= max(1, len(ew) // 5)


def _text_match(ans, variants):
    n = _norm_text(ans)
    for v in variants:
        e = _norm_text(v)
        if not e:
            continue
        if n == e or e in n or _lev(n, e) <= 2:
            return True
        aw, ew = _words(ans), _words(v)
        if aw and ew and all(any(_word_ok(w, k) for w in aw) for k in ew):
            return True
    return False


def _parse_int(s):
    m = re.search(r'-?\d+', (s or '').replace('−', '-').replace('–', '-'))
    return int(m.group()) if m else None


class QuestionBank:
    def __init__(self, path=None, state_path=None):
        self.path = _resolve(path or standards.QUESTIONS_FILE)
        self.state_path = _resolve(state_path or standards.QUESTIONS_STATE)
        self.bank = []
        self.generated = []
        self.sessions_pool = []
        self.rules = {}
        self.state = {}
        self._lock = threading.Lock()
        try:
            self.load()
            self._load_state()
        except Exception:
            self.bank = []
            self.generated = []
            self.sessions_pool = []
            self.rules = {}
            self.state = {}

    def load(self):
        with open(self.path, encoding='utf-8') as f:
            data = json.load(f)
        self.bank = data.get('bank', [])
        self.generated = data.get('generated', [])
        self.sessions_pool = data.get('sessions', [])
        self.rules = data.get('session_pick', {})

    def _load_state(self):
        if os.path.exists(self.state_path):
            try:
                with open(self.state_path, encoding='utf-8') as f:
                    self.state = json.load(f)
                return
            except Exception:
                pass
        self.state = {'pool_ptr': 0, 'pool_served': [], 'seq': len(self.sessions_pool),
                      'short_ptr': 0, 'big_ptr': 0, 'keys': {}, 'work_numeric': {}}
        self._save_state()

    def _save_state(self):
        try:
            os.makedirs(os.path.dirname(self.state_path), exist_ok=True)
            tmp = self.state_path + '.tmp'
            with open(tmp, 'w', encoding='utf-8') as f:
                json.dump(self.state, f, ensure_ascii=False, indent=2)
            os.replace(tmp, self.state_path)
        except Exception:
            pass

    def _locked(self):
        return self._lock

    def all_questions(self):
        return self.bank + self.generated

    def _by_id(self):
        return {q['id']: q for q in self.bank + self.generated}

    def _meta_for(self, qid):
        return self._by_id().get(qid, {})

    def _shorts(self):
        return [q for q in self.all_questions() if _is_short(q['question'])]

    def _bigs(self):
        return [q for q in self.all_questions() if not _is_short(q['question'])]

    def _prefer_bank(self, qs):
        return [q for q in qs if q.get('source') == 'банк'] + [q for q in qs if q.get('source') != 'банк']

    def _pick(self, pool, ptr_attr, want_num=None, max_tries=None):
        if not pool:
            return None
        limit = max(len(pool), 8)
        for _ in range(max_tries or limit):
            ptr = self.state.get(ptr_attr, 0) % len(pool)
            self.state[ptr_attr] = (ptr + 1) % len(pool)
            cand = pool[ptr]
            is_num = cand.get('answer_type') == 'num'
            if want_num is None or is_num == want_num:
                return cand
        return None

    def _slot(self, q, numeric_range=None):
        intro = q['question'] if isinstance(q, dict) else ''
        short = _is_short(intro)
        if numeric_range is None and isinstance(q, dict):
            numeric_range = q.get('numeric_range') or (q.get('example_numeric_range') if q.get('answer_type') == 'num' else None)
        meta = self._meta_for(q.get('id')) if isinstance(q, dict) and 'id' in q else {}
        return {
            'id': q.get('id'),
            'source': q.get('source', 'банк'),
            'question': q.get('question', '') if isinstance(q, dict) else '',
            'answer_type': q.get('answer_type', 'text'),
            'class': 'короткий' if short else 'большая вводная',
            'limit_seconds': standards.SHORT_LIMIT[1] if short else standards.BIG_LIMIT[1],
            'timer': list(standards.SHORT_LIMIT if short else standards.BIG_LIMIT),
            'intro_chars': len(intro),
            'intro_sentences': _sent_count(intro),
            'numeric_range': numeric_range,
            'expected': q.get('expected'),
            'expected_variants': q.get('expected_variants') or meta.get('expected_variants'),
            'check_rule': q.get('check_rule'),
        }

    def _normalize_session(self, sess):
        out = dict(sess)
        out['questions'] = [self._slot(s) for s in sess.get('questions', [])]
        return out

    def get_session(self, session_id):
        for s in self.sessions_pool:
            if s.get('id') == session_id:
                return self._normalize_session(s)
        return None

    def get_slot(self, session_id, question_id):
        s = self.get_session(session_id)
        if not s:
            return None
        for slot in s.get('questions', []):
            if slot.get('id') == question_id:
                return slot
        return None

    @staticmethod
    def _arrange_slots(slots):
        nums = [s for s in slots if s['answer_type'] == 'num']
        texts = [s for s in slots if s['answer_type'] != 'num']
        if len(nums) <= 1:
            return slots
        out = [None] * len(slots)
        pos = 1
        for n in nums:
            if pos < len(out):
                out[pos] = n
            else:
                out.append(n)
            pos += 2
        i = 0
        for t in texts:
            while i < len(out) and out[i] is not None:
                i += 1
            if i < len(out):
                out[i] = t
            else:
                out.append(t)
        return [s for s in out if s is not None]

    def next_session(self, key=None, numeric_overrides=None):
        """Следующая сессия из 4 вопросов по session_pick (не более 2 числовых в сессии).
        key (group:зачётка) — для записи ответов в состояния, без ФИО."""
        with self._lock:
            return self._next_session_locked(key, numeric_overrides)

    def _next_session_locked(self, key=None, numeric_overrides=None):
        numeric_overrides = numeric_overrides or {}
        pool = self.sessions_pool
        ptr = self.state.get('pool_ptr', 0)
        served = self.state.get('pool_served', [])
        if ptr < len(pool) and len(pool) > 0:
            self.state['pool_ptr'] = (ptr + 1) % len(pool)
            self.state['pool_served'] = served + [pool[ptr].get('id')]
            self._save_state()
            return {'session': self._normalize_session(pool[ptr]), 'from_pool': True}

        shorts_pool = self._prefer_bank(self._shorts())
        bigs_pool = self._prefer_bank(self._bigs())
        picks, num_budget = [], 2
        for i in range(4):
            factory = shorts_pool if i < 2 else bigs_pool
            ptr_attr = 'short_ptr' if i < 2 else 'big_ptr'
            if num_budget <= 0:
                cand = self._pick(factory, ptr_attr, want_num=False)
            else:
                cand = self._pick(factory, ptr_attr)
            if cand is None:
                cand = self._pick(factory, ptr_attr, want_num=True if num_budget > 0 else False)
            if cand is not None and cand.get('answer_type') == 'num':
                num_budget -= 1
            picks.append(cand)
        picks = [p for p in picks if p]
        slots = [self._slot(p, numeric_overrides.get(p.get('id'))) for p in picks]
        slots = self._arrange_slots(slots)
        self.state['seq'] = self.state.get('seq', 0) + 1
        sess = {'id': 'Сессия %d' % self.state['seq'],
                'composition': '2 коротких + 2 больших вводных',
                'questions': slots}
        self.sessions_pool.append(sess)
        self.state['pool_ptr'] = len(self.sessions_pool)
        self.state['pool_served'] = served + [sess['id']]
        self._save_state()
        return {'session': sess, 'from_pool': False}

    def grade(self, slot, answer, timed=False):
        """Возвращает {correct, delta, answer_type, note}. correct None -> 'проверить вручную'.
        Диапазон (numeric_range) клиенту не показывается — note без границ."""
        ans = (answer or '').strip()
        ans_type = slot.get('answer_type', 'text')
        max_chars = standards.ANSWER_MAX_CHARS
        max_sent = standards.ANSWER_MAX_SENTENCES
        if len(ans) > max_chars:
            return {'correct': False, 'delta': 0, 'answer_type': ans_type,
                    'note': 'ответ не принят: длиннее %d символов — сократите и отправьте снова' % max_chars}
        if _sent_count(ans) > max_sent:
            return {'correct': False, 'delta': 0, 'answer_type': ans_type,
                    'note': 'ответ не принят: больше %d предложений — сократите и отправьте снова' % max_sent}
        if ans_type == 'num':
            val = _parse_int(ans)
            rng = slot.get('numeric_range')
            if val is None:
                note = ('время вышло — ответ неправильный (-5)' if timed
                        else 'ожидалось число — неправильный ответ (-5)' if ans == ''
                        else 'ожидалось число — неправильный ответ (-5)')
                return {'correct': False, 'delta': standards.QUESTION_SCORE['wrong'], 'answer_type': 'num', 'note': note}
            if rng and len(rng) == 2 and val >= rng[0] and val <= rng[1]:
                return {'correct': True, 'delta': standards.QUESTION_SCORE['correct'], 'answer_type': 'num',
                        'note': 'число %d в допустимом диапазоне' % val}
            expected_num = _parse_int(slot.get('expected') or '')
            if expected_num is not None and val == expected_num:
                return {'correct': True, 'delta': standards.QUESTION_SCORE['correct'], 'answer_type': 'num',
                        'note': 'точное значение %d' % val}
            if rng is None:
                return {'correct': False, 'delta': standards.QUESTION_SCORE['wrong'], 'answer_type': 'num',
                        'note': 'вопрос по варианту без заданного диапазона — по п.3 неправильный ответ (-5); диапазон берётся из сводной таблицы работы (numeric_overrides при генерации сессии)'}
            return {'correct': False, 'delta': standards.QUESTION_SCORE['wrong'], 'answer_type': 'num',
                    'note': 'неверно: число вне допустимого диапазона (границы не показываются)'}
        variants = [slot.get('expected')] + (slot.get('expected_variants') or [])
        variants = [v for v in variants if v]
        if _text_match(ans, variants):
            return {'correct': True, 'delta': standards.QUESTION_SCORE['correct'], 'answer_type': 'text',
                    'note': 'принято (регистр и до 2-3 ошибок в словах не важны)'}
        return {'correct': False, 'delta': standards.QUESTION_SCORE['wrong'], 'answer_type': 'text',
                'note': 'ответ не совпал с ожидаемым (регистр и 2-3 ошибки в словах допускались)'}

    def record_answer(self, key, session_id, question_id, answer, result):
        """Записать ответ в состояние сессии (без ФИО; ключ group:зачётка). Под локом."""
        try:
            with self._lock:
                keys = self.state.setdefault('keys', {})
                entry = keys.setdefault(key, {'served': [], 'answers': []})
                entry.setdefault('answers', []).append(
                    {'session_id': session_id, 'question_id': question_id, 'answer': answer,
                     'correct': result.get('correct'), 'delta': result.get('delta'),
                     'ts': int(time.time() * 1000)})
                self._save_state()
        except Exception:
            pass

    def diagnostics(self):
        return {'bank': len(self.bank), 'generated': len(self.generated), 'pool': len(self.sessions_pool),
                'pool_ptr': self.state.get('pool_ptr', 0), 'state_file': self.state_path,
                'rules': self.rules, 'work_numeric_keys': len(self.state.get('work_numeric', {}))}

    def set_work_numeric(self, key, ranges):
        """Сохранить реальные числовые диапазоны из сводной таблицы работы студента
        (key = group:зачётка). Атомарно и под локом, в sessions_state.json («work_numeric»)."""
        try:
            with self._lock:
                self.state.setdefault('work_numeric', {})[key] = {'ranges': ranges, 'ts': int(time.time() * 1000)}
                self._save_state()
            return True
        except Exception:
            return False

    def work_numeric_for(self, key):
        """Диапазоны из сводной таблицы работы (если есть); банк-пример не трогаем — его подставит _slot."""
        try:
            return (self.state.get('work_numeric', {}).get(key) or {}).get('ranges', {}) or {}
        except Exception:
            return {}