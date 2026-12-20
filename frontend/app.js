let file = null;
const $ = id => document.getElementById(id);
const esc = s => String(s ?? '').replace(/[&<>"]/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const pwVal = () => $('pw') ? $('pw').value.trim() : '';

function onpick(){
  const f = $('file').files[0];
  if(!f) return;
  file = f;
  $('droptext').textContent = 'Выбран файл: ' + f.name + ' (' + (f.size/1024|0) + ' КБ)';
  $('fname').textContent = '';
  $('go').disabled = !(f && $('fio').value.trim() && pwVal());
}
$('fio').addEventListener('input', () => $('go').disabled = !(file && $('fio').value.trim() && pwVal()));
$('pw').addEventListener('input', () => $('go').disabled = !(file && $('fio').value.trim() && pwVal()));

async function send(){
  if(!file) return;
  $('go').disabled = true;
  const v = $('fio').value.trim();
  if(!/^[Рр][Ии]-\d{6}$/.test(v)){
    modal('Формат зачётки', 'Нужен формат РИ-ХХХХХХ (6 цифр), например РИ-100001.');
    $('go').disabled = false; return;
  }
  $('go').disabled = true;
  const fd = new FormData();
  fd.append('file', file);
  fd.append('fio', $('fio').value.trim());
  fd.append('fio_short', $('fio_short').value.trim());
  fd.append('group', $('group').value.trim());
  fd.append('password', pwVal());
  let r;
  try { r = await fetch('/api/check', {method:'POST', body: fd}); }
  catch(e){ modal('Сеть', 'Нет связи с сервером. Попробуйте ещё раз.'); $('go').disabled = false; return; }
  let j;
  try { j = await r.json(); } catch(e){ modal('Ошибка', 'Сервер вернул не JSON.'); $('go').disabled = false; return; }
  render(j, r.status);
  if(j.accepted) startQuestionsFlow();
  $('go').disabled = false;
}

function flag(s){ return s==='ok' ? '<span class="flag g">✓ верно</span>' : s==='error' ? '<span class="flag r">✗ неверно</span>' : '<span class="flag y">⚠</span>'; }

function render(j, status){
  $('qpre').style.display='none'; $('qflow').style.display='none'; $('qsummary').style.display='none';
  $('result').style.display = 'block';
  $('status').style.display = 'none';
  const rows = (j.checklist||[]).map(r => `<div class="row">${flag(r.status)}<div><b>${esc(r.label)}</b> — ожидалось: ${esc(r.expected)}<br>${r.found ? 'найдено: <i>'+esc(String(r.found))+'</i>' : ''}<br><span class="muted">${esc(r.hint||'')}</span></div></div>`).join('');
  if(j.accepted){
    $('ok').classList.add('show');
    $('bad').classList.remove('show');
  } else {
    $('ok').classList.remove('show');
    $('bad').classList.add('show');
  }
  const p = typeof j.penalty === 'number' ? j.penalty : null;
  const det = `<div>Попытка <b>${j.attempt}</b> из ${3}. ${j.attempts_left!==undefined ? 'Осталось: '+j.attempts_left : ''}</div>` +
    (p!==null ? `<div><b>Штраф за эту сдачу: −${p} балла</b> (за невнимательность замечаний по титульному листу)</div>` : '') +
    (j.penalty_if_accepted_now ? `<div class="muted">При успешной сдаче этой попыткой будет −${j.penalty_if_accepted_now} балла.</div>` : '') +
    (j.window_expires ? `<div class="muted">Окно приёма до ${new Date(j.window_expires).toLocaleString('ru-RU',{hour:'2-digit',minute:'2-digit'})}.</div>` : '');
  $('result').innerHTML = `<h2>${j.accepted ? 'Работа принята' : 'Работа не принята'}</h2>` +
    `<div>${esc(j.key_display||'')}</div>` + det + `<div style="margin-top:8px">${rows}</div>` +
    (j.preview ? `<details style="margin-top:10px"><summary>Что увидела система (первая страница)</summary><pre>${esc(j.preview)}</pre></details>` : '') +
    (j.hint ? `<div class="muted" style="margin-top:8px">${esc(j.hint)}</div>` : '');
  if(!j.accepted) $('result').insertAdjacentHTML('afterbegin', `<div class="r flag" style="display:inline-block">✗ файл не сохранён — исправьте и загрузите снова</div>`);
  if(j.accepted) setTimeout(()=>refreshJournal($('fio').value.trim(), $('group').value.trim()), 0);
  if(j.accepted) setTimeout(loadResult, 600);
  if(status===429) modal('Попытки исчерпаны', j.hint||'Приём откроется позже.');
}

function modal(t, b){
  $('mdinner').innerHTML = `<h2>${esc(t)}</h2><p>${esc(b)}</p><button class="btn" onclick="$('modal').classList.remove('show')">Ок</button>`;
  $('modal').classList.add('show');
}

/* ---------- Вопросы после принятой работы (п. 3) ---------- */
let qf = null; // {fio, group, keyDisplay, sessionId, questions[], rules, cur, idx, timerId, left, deltas[], log[], busy}

function sentCount(v){
  return (v||'').split(/[.!?]+/).filter(s=>s.trim()).length;
}

function flowStart(fio, group, keyDisplay){
  if(qf && qf.busy) return;
  $('qpre').style.display='none'; $('qflow').style.display='none'; $('qsummary').style.display='none';
  if(!fio || !/^[Рр][Ии]-\d{6}$/.test(fio)){ modal('Формат зачётки','Нужен формат РИ-ХХХХХХ (6 цифр), например РИ-100001.'); return; }
  qf = {fio:fio, group:group||'без-группы', keyDisplay:keyDisplay||'', sessionId:'', questions:[], rules:'',
        cur:null, idx:-1, timerId:0, left:0, deltas:[], serverDelta:null, log:[], busy:true};
  flowLoad();
}

async function flowLoad(){
  let r;
  try { r = await fetch('/api/questions/session?fio='+encodeURIComponent(qf.fio)+'&group='+encodeURIComponent(qf.group)); }
  catch(e){ modal('Сеть','Нет связи с сервером (вопросы).'); qf=null; return; }
  let j;
  try { j = await r.json(); } catch(e){ modal('Ошибка','Сервер вернул не JSON (вопросы).'); qf=null; return; }
  if(!j.ok || !j.session_id){ modal('Вопросы', (j.title||'Сессия недоступна.')+' '+(j.hint||'')); qf=null; return; }
  qf.sessionId = j.session_id;
  qf.questions = j.questions || [];
  qf.rules = j.rules || '';
  qf.busy = false;
  $('qtotal').textContent = String(qf.questions.length || 4);
  $('qrules').textContent = qf.rules;
  $('qpre').style.display = 'block';
}

function flowBegin(){
  $('qpre').style.display='none'; $('qsummary').style.display='none';
  if(!qf) return;
  qf.idx=-1; qf.deltas=[]; qf.log=[];
  flowAdvance();
}

function flowAdvance(){
  if(qf.timerId){ clearInterval(qf.timerId); qf.timerId=0; }
  qf.idx++;
  if(qf.idx >= qf.questions.length){ flowSummary(); return; }
  const s = qf.questions[qf.idx];
  qf.cur = s;
  const tot = s.limit_seconds || (s.class === 'короткий' ? 10 : 30);
  $('qflow').style.display='block';
  $('qnum').textContent = String(qf.idx+1);
  $('qclass').textContent = s.class === 'короткий' ? 'короткий' : 'большая вводная';
  $('qlimit').textContent = String(tot);
  $('qtext').textContent = s.question || '';
  $('qans').value=''; $('qans').maxLength = s.answer_max_chars || 60;
  const numHint = s.answer_type === 'num' ? 'Ответ — число (например 12). ' : 'Текстовый ответ: регистр и 2-3 ошибки в словах не важны. ';
  $('qansmeta').textContent = numHint + 'До 60 символов, до 3 предложений.';
  $('qsubmit').disabled = true;
  $('qverdict').innerHTML='';
  if(qf.timerId){ clearInterval(qf.timerId); qf.timerId=0; }
  startTimerFromElapsed(Math.max(1, tot));
}

function paintTimer(tot){
  tot = tot || (qf.cur && qf.cur.limit_seconds) || 30;
  $('qtimer').textContent = String(Math.max(0,qf.left));
  $('qtimer').classList.toggle('low', qf.left<=10);
  $('qbar').classList.toggle('low', qf.left<=10);
  $('qbarfill').style.width = Math.max(0, Math.round(qf.left/tot*100))+'%';
}

function flowTimeout(){
  submitAnswer('', true);
}

function verdictChip(text, cls, note){
  $('qverdict').innerHTML = `<div class="qchip ${cls||'y'}">${esc(text)}</div>` + (note?`<div class="muted" style="font-size:12px">${esc(note)}</div>`:'');
}

async function submitAnswer(ans, timed){
  if(!qf || qf.busy) return;
  const s = qf.cur; if(!s) return;
  if(!timed){
    const v = (ans||'').trim();
    if(v.length>60){ verdictChip('Сократите ответ: больше 60 символов.','y',''); return; }
    if(sentCount(v)>3){ verdictChip('Сократите ответ: больше 3 предложений.','y',''); return; }
  }
  qf.busy=true;
  if(qf.timerId){ clearInterval(qf.timerId); qf.timerId=0; }
  $('qsubmit').disabled=true;
  let r;
  try { r = await fetch('/api/questions/answer',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({fio:qf.fio,group:qf.group,session_id:qf.sessionId,question_id:s.id,answer:ans||''})}); }
  catch(e){ verdictChip('Сеть — ответ не записан','r','Попробуйте ещё раз.'); qf.busy=false; return; }
  let j;
  try { j = await r.json(); } catch(e){ verdictChip('Ошибка ответа сервера','r',''); qf.busy=false; return; }
  const ok = j.correct===true;
  const delta = typeof j.delta==='number' ? j.delta : 0;
  qf.deltas.push(delta);
  if(typeof j.session_delta==='number') qf.serverDelta = j.session_delta;
  qf.log.push({id:s.id, question:(s.question||'').slice(0,70), ok:ok, delta:delta, timed:!!timed, note:j.note||''});
  const chipClass = ok ? 'g' : (j.correct===false ? 'r' : 'y');
  const chipText = ok ? '✓ верно' : (j.correct===false ? '✗ неверно' : '⚠ проверить вручную');
  const timedTag = timed ? ' · время вышло' : '';
  verdictChip(chipText + (delta!==0?' '+(delta>0?'+':'')+delta+' балл':'') + timedTag, chipClass, (j.note||'')+(j.score_rule?(' '+j.score_rule):''));
  setTimeout(()=>{ qf.busy=false; flowAdvance(); }, 1200);
}

function refreshJournal(fio, group){
  if(!fio || !/^[Рр][Ии]-\d{6}$/.test(fio)) return;
  const g = group || $('group').value.trim() || 'без-группы';
  fetch('/api/status?fio='+encodeURIComponent(fio)+'&group='+encodeURIComponent(g)).then(r=>r.json()).then(j=>{
    if(!j || !j.ok) return;
    const dq = j.question_delta_total, sh = j.last_penalty, jt = j.journal_total;
    const qs = typeof j.question_delta_session==='number' ? j.question_delta_session : null;
    $('qjournal').innerHTML =
      'Вопросы (все сессии): <b>'+(dq>=0?'+':'')+dq+' балл</b>' +
      (qs!==null ? ' · эта сессия: <b>'+(qs>=0?'+':'')+qs+'</b>' : '') +
      ' · штраф последней попытки: <b>−'+sh+'</b>' +
      '<div>Зафиксированный итог журнала (вопросы − штраф): <b>'+(jt>=0?'+':'')+jt+' балл</b>. ' +
      'Базовый балл самой работы (0–100) выставляет проверка титульного листа и критериев; здесь — дельты вопросов (±5 за вопрос) и штрафы попыток (0/5/10).</div>';
    $('qjournalcard').style.display='block';
  }).catch(()=>{});
}

function flowSummary(){
  if(qf.timerId){ clearInterval(qf.timerId); qf.timerId=0; }
  $('qflow').style.display='none';
  const clientSum = qf.deltas.reduce((a,b)=>a+b,0);
  const sum = (typeof qf.serverDelta==='number') ? qf.serverDelta : clientSum;
  const lines = qf.log.map(l => {
    const tag = l.timed ? ' · время вышло' : '';
    return `<div class="qitem">${flag(l.ok?'ok':'error')} <b>${esc(l.question)}</b> — ${l.ok?'✓':'✗'} ${l.delta>0?'+':''}${l.delta} балл${tag}</div>`;
  }).join('');
  const sign = sum>=0?'+':'';
  $('qsumlines').innerHTML = lines;
  $('qsumtotal').innerHTML = `Итого за вопросы: <b>${sign}${sum} балл</b> (по 4 вопросам: правильный +5, неправильный или пропуск по таймеру −5)`;
  $('qsummary').style.display='block';
  refreshJournal($('fio').value.trim(), $('group').value.trim());
  setTimeout(loadResult, 1000);
  qf=null;
}

function startQuestionsFlow(){
  const fio = $('fio').value.trim(), group = $('group').value.trim();
  flowStart(fio, group, '');
}

/* ---------- Результаты проверки (таблица критериев, баллы/макс, PDF, почта) ---------- */
function resultIdent(){ return $('fio').value.trim() || ''; }
function resultGroup(){ return $('group').value.trim() || 'без-группы'; }

function statusFlag(s){
  s = (s || '').toLowerCase();
  if(s.indexOf('ok')===0 || s.indexOf('верн')===0 || s.indexOf('прим')===0) return '<span class="flag g">✓</span>';
  if(s.indexOf('err')===0 || s.indexOf('невер')===0) return '<span class="flag r">✗</span>';
  return '<span class="flag y">⚠</span>';
}

async function loadResult(){
  const fio = resultIdent(), group = resultGroup();
  if(!fio || !/^[Рр][Ии]-\d{6}$/.test(fio)){ modal('Формат зачётки','Нужен формат РИ-ХХХХХХ (6 цифр), например РИ-100001.'); return; }
  const url = '/api/result?fio='+encodeURIComponent(fio)+'&group='+encodeURIComponent(group)+'&password='+encodeURIComponent(pwVal());
  let j;
  try { j = await (await fetch(url)).json(); } catch(e){ modal('Сеть','Нет связи с сервером (результаты).'); return; }
  if(!j || !j.ok){ modal('Результаты', (j && j.title) || 'Результаты недоступны', (j && j.hint) || (j && j.code === 'bad_password' ? 'Введите уникальный пароль студента из students_passwords.xlsx.' : 'Сначала загрузите и сдайте работу, затем введите свой пароль.')); return; }
  const critRows = (j.criteria || []).map(r =>
    `<tr><td>${esc(r.n)}</td><td>${esc(r.label)}</td><td>${statusFlag(r.status)} ${esc(r.status)}</td><td class="num">${r.earned} (${r.max})</td></tr>`).join('');
  const qRows = (j.questions || []).map(q =>
    `<tr><td>${esc(q.n)}</td><td>${esc(q.question || 'блиц-вопрос')}</td><td>${esc(q.answer || '—')}</td><td>${q.correct===true ? '<span class="flag g">✓</span>' : (q.correct===false ? '<span class="flag r">✗</span>' : '<span class="flag y">—</span>')}</td><td class="num">${q.delta>0?'+':''}${q.delta}</td></tr>`).join('');
  const cTotal = (j.criteria || []).reduce((a,r)=>a+(r.max||0),0);
  const cEarned = (j.criteria || []).reduce((a,r)=>a+(r.earned||0),0);
  $('resulthead').innerHTML = 'Зачётка: ' + esc(j.key_display || fio) +
    (j.submission_found ? ' · последняя сдача зарегистрирована' : ' · сдач пока нет — показаны нули') +
    ` · попыток: <b>${j.attempts_used||0}</b> из ${j.attempts_max||3}`;
  $('resulttable').innerHTML =
    `<table><caption>Критерии оценивания (баллы за работу; в скобках — максимум по параметру)</caption>` +
    `<thead><tr><th>№</th><th>Критерий</th><th>Статус</th><th class="num">Баллы (макс)</th></tr></thead>` +
    `<tbody>${critRows}</tbody></table>` +
    (qRows ? `<table style="margin-top:10px"><caption>Блиц-вопросы (+2 за верный ответ, максимум ${j.question_max || 10})</caption>` +
    `<thead><tr><th>№</th><th>Вопрос</th><th>Ответ студента</th><th>Верно</th><th class="num">Дельта</th></tr></thead>` +
    `<tbody>${qRows}</tbody></table>` : '') +
    `<div class="rsum">Критерии: ${cEarned} (${cTotal}) · Вопросы: ${j.question_earned||0} (${j.question_max||10}) · Штраф за попытки: −${j.penalty||0}` +
    `<br>Итог (критерии + вопросы − штраф): <b>${j.total_earned||0} (${j.max_total||0})</b> · после штрафа: <b>${j.final||0}</b>` +
    `<br>Попыток использовано: <b>${j.attempts_used||0}</b> из ${j.attempts_max||3}` +
    `<br>Средний балл по всем попыткам (округл. вверх): <b>${j.avg_score_ceil||0}</b></div>`;
  $('resultcard').style.display='block';
  $('resultmsg').textContent = '';
}

async function downloadResultPdf(){
  const fio = resultIdent(), group = resultGroup();
  if(!fio || !/^[Рр][Ии]-\d{6}$/.test(fio)){ modal('Формат зачётки','Нужен формат РИ-ХХХХХХ (6 цифр).'); return; }
  $('resultpdf').disabled = true;
  let blob, fname = 'РезультатыПроверкиЛабораторнойРаботыСтудента№' + fio + '.pdf';
  try {
    const r = await fetch('/api/result/pdf?fio='+encodeURIComponent(fio)+'&group='+encodeURIComponent(group)+'&password='+encodeURIComponent(pwVal()));
    if(!r.ok){ const j = await r.json().catch(()=>({})); throw new Error((j && j.title) || ('HTTP '+r.status)); }
    blob = await r.blob();
    const cd = r.headers.get('Content-Disposition') || '';
    const m = /filename\*?=(?:UTF-8'')?([^;]+)/i.exec(cd); if(m && m[1]) fname = decodeURIComponent(m[1].replace(/%20/g,' '));
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = fname; document.body.appendChild(a); a.click(); a.remove();
    $('resultmsg').textContent = 'PDF сформирован: ' + fname;
  } catch(e){ modal('PDF', 'Не удалось скачать PDF: ' + ((e && e.message) || e)); }
  $('resultpdf').disabled = false;
}

async function sendResultEmail(){
  const email = $('email').value.trim();
  if(!/^[^@\s]+@[^@\s]+\.[^@\s]{2,}$/.test(email)){ modal('Почта','Введите корректный адрес электронной почты (например student@urfu.ru).'); return; }
  const fio = resultIdent(), group = resultGroup();
  if(!fio || !/^[Рр][Ии]-\d{6}$/.test(fio)){ modal('Формат зачётки','Нужен формат РИ-ХХХХХХ (6 цифр).'); return; }
  $('resultsend').disabled = true; $('resultpdf').disabled = true;
  $('resultmsg').textContent = 'Отправка письма…';
  let j;
  try { j = await (await fetch('/api/result/send',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({fio,group,email,password:pwVal()})})).json(); }
  catch(e){ j = {ok:false,title:'Сеть',hint:'Нет связи с сервером.'}; }
  $('resultmsg').textContent = (j && j.message) || (j && j.title) || 'Неизвестный ответ сервера.';
  if(!j || !j.ok) modal('Отправка', (j && j.title) || 'Письмо не отправлено', (j && j.hint) || '');
  $('resultsend').disabled = false; $('resultpdf').disabled = false;
}

function startQuestionsFlowAfterAccept(){
  // после успешной сдачи и блиц-вопросов показываем результаты автоматически
  setTimeout(loadResult, 2500);
}

$('qready').addEventListener('click', flowBegin);
$('qsubmit').addEventListener('click', ()=>submitAnswer($('qans').value.trim(), false));
$('qans').addEventListener('input', ()=>{
  const v=$('qans').value;
  const over=v.length>60, ns=sentCount(v);
  let base = v.length+'/60 · '+ns+'/3 предл.';
  if(qf && qf.cur && qf.cur.answer_type==='num') base = 'Ответ — число. '+base;
  $('qansmeta').textContent = base + (over?' — больше 60 символов':'') + (ns>3?' — больше 3 предложений':'');
  $('qsubmit').disabled = !v.trim() || over || ns>3;
});

function startTimerFromElapsed(total){
  if(qf.timerId){ clearInterval(qf.timerId); qf.timerId=0; }
  qf.startTs = Date.now();
  qf.left = total;
  paintTimer(total);
  qf.timerId = setInterval(()=>{
    const el = Date.now() - qf.startTs;
    qf.left = Math.max(0, total - Math.floor(el/1000));
    paintTimer(total);
    if(qf.left<=0){
      clearInterval(qf.timerId); qf.timerId=0;
      $('qsubmit').disabled = true;
      submitAnswer('', true);
    }
  }, 400);
}