"""Private local protocol. UTF-8 paths encoded as Base64 on stdin."""
from core import analyze, SETTINGS, RULES, EXTRA, json, Path
from base64 import b64encode, b64decode
import sys, profiles

def encode(s):
    return b64encode(s.encode('utf-8')).decode('ascii')

def audit_rows(path, abstract=None):
    if path.suffix.lower() != '.docx':
        raise ValueError('Нужен файл DOCX.')
    disabled=['Цвет текста']
    if SETTINGS.exists():
        disabled=json.loads(SETTINGS.read_text(encoding='utf-8'))['disabled']
        if not isinstance(disabled,list):
            raise ValueError('Проверьте settings.json')
    cfg=profiles.config(profiles.active(),disabled)
    if '--named' in sys.argv:print('@'+encode(cfg['name']))
    counts,rows,doc=analyze(path,cfg,abstract)
    if '--hidden' in sys.argv:
        import hidden
        tokens=hidden.keys(rows,doc,abstract)
        try:saved=hidden.load_matches(path,rows,doc,abstract,tokens)
        except Exception:
            saved={}
            print('~'+encode('Не удалось прочитать локальные скрытия. Показаны все замечания.'))
        if '--anchors' in sys.argv:
            print('#'+str(len(saved)))
            positions=list(doc)
            neighbors={n:(positions[i-1] if i else None,positions[i+1] if i+1<len(positions) else None)
                       for i,n in enumerate(positions)}
            def anchor(row):
                kind,_,number=row[1].partition(' ')
                if kind=='Абзац' and number.isdigit():
                    n=int(number)
                    text=doc.get(n,(row[3],))[0][:512]
                    if n in neighbors and '--neighbors' in sys.argv:
                        return '\0'.join([text]+[doc.get(j,('',))[0][:80] for j in neighbors[n]])
                    return text
                return row[3]
            rows=[(*row,key,str(saved.get(key,0)),anchor(row)) for row,key in zip(rows,tokens)]
        else:
            rows=[(*row,key,str(saved.get(key,0))) for row,key in zip(rows,tokens)]
    for row in rows:
        print('\t'.join(map(encode,row)))

if __name__=='__main__':
    try:
        paths=[Path(b64decode(x.strip(),validate=True).decode('utf-8')) for x in sys.stdin if x.strip()]
        audit_rows(*paths)
    except Exception as exc:
        print('!'+encode(str(exc)))
        sys.exit(1)
