"""Per-document local suppression history. Never store paths, messages or text."""
import base64
import hashlib
import json
import os
from pathlib import Path
import re
import sqlite3
import sys
from contextlib import closing
from collections import Counter

def digest(*parts):
    return hashlib.sha256(json.dumps(parts,ensure_ascii=False).encode('utf-8')).hexdigest()

def document(path):
    return digest(os.path.normcase(os.path.abspath(path)))

def keys(rows,doc,abstract=None):
    # Number-independent for unique paragraphs. Disambiguate repeated text
    # conservatively rather than suppressing another copy after a move.
    counts=Counter(t for t,_ in doc.values())
    seen=Counter()
    result=[]
    for category,place,message,preview in rows:
        kind,_,number=place.partition(' ')
        anchor=place
        text=preview
        if kind=='Абзац' and number.isdigit() and int(number) in doc:
            text=doc[int(number)][0]
            if counts[text]==1:anchor=kind
        other=document(abstract) if abstract and (kind=='Автореферат' or category=='Автореферат') else ''
        token=digest(category,anchor,message,text,other)
        seen[token]+=1
        result.append(digest(token,seen[token]))
    return result

def database():
    base=Path(os.environ['LOCALAPPDATA']) if os.environ.get('LOCALAPPDATA') else Path.home()/'.local'/'share'
    return base/'DissertationAuditor'/'hidden.sqlite3'

def store(path,action='load',tokens=()):
    db=database()
    if action=='load' and not db.exists():return {}
    doc=document(path)
    db.parent.mkdir(exist_ok=True,parents=True)
    with closing(sqlite3.connect(str(db),timeout=2)) as conn, conn:
        conn.execute('CREATE TABLE IF NOT EXISTS hidden (doc TEXT, token TEXT, batch INTEGER, PRIMARY KEY(doc,token))')
        if action=='load':
            return dict(conn.execute('SELECT token,batch FROM hidden WHERE doc=?',(doc,)))
        if action=='clear':
            conn.execute('DELETE FROM hidden WHERE doc=?',(doc,))
            return
        if action not in ('hide','restore') or any(not re.fullmatch('[a-f0-9]{64}',k) for k in tokens):
            raise ValueError('Некорректная команда скрытия.')
        conn.execute('BEGIN IMMEDIATE')
        if action=='hide':
            batch=conn.execute('SELECT COALESCE(MAX(batch),0)+1 FROM hidden WHERE doc=?',(doc,)).fetchone()[0]
            conn.executemany('INSERT OR REPLACE INTO hidden VALUES(?,?,?)',((doc,k,batch) for k in tokens))
        else:
            conn.executemany('DELETE FROM hidden WHERE doc=? AND token=?',((doc,k) for k in tokens))

if __name__=='__main__':
    path=base64.b64decode(sys.stdin.readline().strip(),validate=True).decode('utf-8')
    store(path,sys.argv[1],[line.strip() for line in sys.stdin])
    print('OK')
