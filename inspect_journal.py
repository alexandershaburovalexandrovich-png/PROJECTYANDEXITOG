# -*- coding: utf-8 -*-
import sqlite3, os
con = sqlite3.connect(os.path.join('data', 'journal.sqlite'))
cur = con.cursor()
tabs = [r[0] for r in cur.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()]
for t in tabs:
    cols = [c[1] for c in cur.execute('PRAGMA table_info(' + t + ')').fetchall()]
    print(t, 'cols=', cols)
    n = cur.execute('SELECT COUNT(*) FROM ' + t).fetchone()[0]
    print('  count=', n)
    rows = cur.execute('SELECT * FROM ' + t).fetchall()
    for r in rows[:30]:
        print('  ', r)
con.close()