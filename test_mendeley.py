import base64
import json
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile
from xml.sax.saxutils import escape
from mendeley import read_docx,compare_ris
from core import analyze
from test_local import cfg

ITEM={'id':'item1','itemData':{'title':'Проверка стенда Альфа','author':[{'family':'Примеров'}],'issued':{'date-parts':[[2025]]},'DOI':'10.0000/example'}}
def payload(items):
    return json.dumps({'citationItems':items},ensure_ascii=False)
def tag(raw):
    return '<w:sdt><w:sdtPr><w:tag w:val="MENDELEY_CITATION_v3_'+raw+'"/></w:sdtPr><w:sdtContent><w:r><w:t>[1]</w:t></w:r></w:sdtContent></w:sdt>'
def cite(items):
    return tag(base64.b64encode(payload(items).encode()).decode())
def legacy():
    code=' ADDIN CSL_CITATION '+payload([ITEM])
    return '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'+''.join('<w:r><w:instrText>'+escape(part)+'</w:instrText></w:r>' for part in (code[:10],code[10:]))+'<w:r><w:fldChar w:fldCharType="separate"/><w:t>[1]</w:t><w:fldChar w:fldCharType="end"/></w:r>'
BIB='<w:sdt><w:sdtPr><w:tag w:val="MENDELEY_BIBLIOGRAPHY"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Примеров. Проверка стенда Альфа. 2025.</w:t></w:r></w:p></w:sdtContent></w:sdt>'
def demo(path,content):
    with ZipFile('Demo.docx') as z, ZipFile(path,'w') as dest:
        for item in z.infolist():
            raw=z.read(item)
            if item.filename=='word/document.xml':
                t=raw.decode()
                raw=(t.split('<w:body>')[0]+'<w:body>'+content+'<w:sectPr/>'+ '</w:body></w:document>').encode()
            dest.writestr(item,raw)
class MendeleyTests(unittest.TestCase):
    def setUp(self):
        temp=tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.file=Path(temp.name)/'проверка.docx'
    def test_group_and_legacy(self):
        other={'id':'2','itemData':{'title':'Вторая контрольная работа'}}
        demo(self.file,'<w:p>'+cite([ITEM,other])+'</w:p><w:p>'+legacy()+'</w:p>'+BIB)
        before=self.file.read_bytes()
        c=read_docx(self.file)
        self.assertEqual(len(c.sources),2)
        self.assertEqual(c.sources[0].places,[1,2])
        self.assertEqual(c.sources[0].author,'Примеров')
        self.assertEqual(c.sources[0].year,'2025')
        self.assertEqual(c.sources[0].status,'Найдено название')
        self.assertEqual(c.sources[1].status,'Проверить список')
        counts,rows,_=analyze(self.file,cfg)
        self.assertEqual(counts['Источники CSL'],2)
        self.assertTrue(any(r[0]=='Mendeley' and r[1]=='Абзац 1' for r in rows))
        self.assertFalse(any(r[0]=='Библиография' for r in rows))
        self.assertEqual(before,self.file.read_bytes())
    def test_invalid(self):
        demo(self.file,'<w:p>'+tag('bad!')+'</w:p>')
        self.assertTrue(read_docx(self.file).issues)
        self.assertFalse(any(r[0]=='Mendeley' for r in analyze(self.file,dict(cfg,disabled=['Mendeley']))[1]))
    def test_ris(self):
        demo(self.file,BIB)
        f=self.file.with_suffix('.ris')
        f.write_text('TY  - JOUR\nTI  - Проверка стенда Альфа\nER  -\nTY  - BOOK\nTI  - Другая работа по теме\nER  -',encoding='utf-8')
        self.assertEqual([s.status for s in compare_ris(read_docx(self.file),f)],['Найдено название','Проверить список'])
    def test_doi(self):
        demo(self.file,'<w:p>'+cite([ITEM])+'</w:p>'+BIB.replace('Проверка стенда Альфа','https://doi.org/10.0000/EXAMPLE'))
        self.assertEqual(read_docx(self.file).sources[0].status,'Найден DOI')
if __name__=='__main__':unittest.main()
