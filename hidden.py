"""Per-document local suppression history. Never store paths, messages or text."""
import base64
import hashlib
import json
import os
from pathlib import Path
import re
import sqlite3
import sys
import tempfile
from contextlib import closing
from collections import Counter

def digest(*parts):
    return hashlib.sha256(json.dumps(parts,ensure_ascii=False).encode('utf-8')).hexdigest()

def document(path):
    return digest(os.path.normcase(os.path.abspath(path)))

def keys(rows,doc,abstract=None,legacy=False):
    def canonical(s):
        return s if legacy else ' '.join(s.replace('\u00ad','').split())
    # Number-independent for unique paragraphs. Disambiguate repeated text
    # conservatively rather than suppressing another copy after a move.
    counts=Counter(canonical(t) for t,_ in doc.values())
    seen=Counter()
    result=[]
    for category,place,message,preview in rows:
        kind,_,number=place.partition(' ')
        anchor=place
        text=canonical(preview)
        if kind=='Абзац' and number.isdigit() and int(number) in doc:
            text=canonical(doc[int(number)][0])
            if counts[text]==1:anchor=kind
        other=document(abstract) if abstract and (kind=='Автореферат' or category=='Автореферат') else ''
        token=digest(category,anchor,message,text,other)
        seen[token]+=1
        result.append(digest(token,seen[token]))
    return result

def database():
    base=Path(os.environ['LOCALAPPDATA']) if os.environ.get('LOCALAPPDATA') else Path.home()/'.local'/'share'
    return base/'DissertationAuditor'/'hidden.sqlite3'

def backup(path):
    return database().parent/'hidden-backups'/(document(path)+'.json')

def read_backup(file):
    data=json.loads(file.read_text(encoding='ascii'))
    if not isinstance(data,dict) or not all(re.fullmatch('[a-f0-9]{64}',k) and type(v)==int and 0<v<2**63 for k,v in data.items()):
        raise ValueError('Повреждена резервная копия скрытий.')
    return data

def snapshot(file,data):
    file.parent.mkdir(exist_ok=True,parents=True)
    with tempfile.NamedTemporaryFile('w',encoding='ascii',dir=file.parent,delete=False) as out:
        tmp=Path(out.name)
        try:
            json.dump(data,out)
            out.flush()
            os.fsync(out.fileno())
        except Exception:
            out.close()
            tmp.unlink(missing_ok=True)
            raise
    try:os.replace(tmp,file)
    finally:tmp.unlink(missing_ok=True)

def store(path,action='load',tokens=()):
    db=database()
    file=backup(path)
    if action=='load' and not db.exists() and not file.exists():return {}
    doc=document(path)
    db.parent.mkdir(exist_ok=True,parents=True)
    with closing(sqlite3.connect(str(db),timeout=3)) as conn, conn:
        conn.execute('PRAGMA synchronous=FULL')
        conn.execute('CREATE TABLE IF NOT EXISTS hidden (doc TEXT, token TEXT, batch INTEGER, PRIMARY KEY(doc,token))')
        conn.execute('BEGIN IMMEDIATE')
        saved=dict(conn.execute('SELECT token,batch FROM hidden WHERE doc=?',(doc,)))
        if not saved and file.exists() and action!='clear':
            saved=read_backup(file)
            conn.executemany('INSERT INTO hidden VALUES(?,?,?)',((doc,k,b) for k,b in saved.items()))
        if action=='load':
            if saved and not file.exists():
                try:snapshot(file,saved)
                except OSError:pass
            return saved
        if action=='clear':
            saved.clear()
        elif action in ('hide','restore','migrate'):
            if any(not re.fullmatch('[a-f0-9]{64}',k) for k in tokens):
                raise ValueError('Некорректный ключ скрытия.')
            if action=='hide':
                batch=max(saved.values(),default=0)+1
                saved.update(dict.fromkeys(tokens,batch))
            elif action=='migrate':
                for old,new in tokens.items():
                    if old in saved:saved.setdefault(new,saved.pop(old))
            else:
                for k in tokens:saved.pop(k,None)
        else:raise ValueError('Некорректная команда скрытия.')
        conn.execute('DELETE FROM hidden WHERE doc=?',(doc,))
        conn.executemany('INSERT INTO hidden VALUES(?,?,?)',((doc,k,b) for k,b in saved.items()))
        snapshot(file,saved)
    # Acknowledge only after reopening the committed database.
    with closing(sqlite3.connect(str(db),timeout=3)) as reader:
        confirmed=dict(reader.execute('SELECT token,batch FROM hidden WHERE doc=?',(doc,)))
    if confirmed!=saved or read_backup(file)!=saved:
        raise IOError('Не удалось подтвердить запись скрытий на диск.')
    return saved

def load_matches(path,rows,doc,abstract,tokens):
    saved=store(path)
    if saved:
        old=keys(rows,doc,abstract,legacy=True)
        current=set(tokens)
        remap={a:b for a,b in zip(old,tokens) if a!=b and a in saved and a not in current}
        if remap:saved=store(path,'migrate',remap)
    return saved

if __name__=='__main__':
    path=base64.b64decode(sys.stdin.readline().strip(),validate=True).decode('utf-8')
    action=sys.argv[1]
    if action=='import':
        previous=base64.b64decode(sys.stdin.readline().strip(),validate=True).decode('utf-8')
        matches=store(previous)
        for line in sys.stdin:
            if line.strip() in matches:print(line.strip())
    else:
        store(path,action,[line.strip() for line in sys.stdin])
    print('OK')
