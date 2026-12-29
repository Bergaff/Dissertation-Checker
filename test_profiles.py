import unittest, tempfile, zipfile, shutil, subprocess, sys
from pathlib import Path
from base64 import b64encode,b64decode
from profiles import RU,BY,config,parse_text,validate,read_profile
from core import analyze

class TestProfiles(unittest.TestCase):
    def setUp(self):
        tmp=tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.d=Path(tmp.name)
    def test_compare(self):
        def cats(p):
            return {r[0] for r in analyze('Demo.docx',config(p,['Цвет текста']))[1]}
        self.assertTrue({'Размер шрифта','Интервал'}<=cats(BY))
        self.assertFalse({'Размер шрифта','Интервал','Публикации автора','Главы и выводы','Объём (ручная проверка)'} & cats(RU))
        self.assertIn('Размер шрифта',cats(dict(RU,size_min=14)))
    def test_bad(self):
        for p in (dict(RU,size_min=15),dict(RU,left=-1),dict(RU,line=float('nan')),dict(RU,country='xx'),dict(RU,extra=True)):
            with self.assertRaises(ValueError):validate(p)
        self.assertEqual(read_profile(Path('RU_GOST.json')),RU)
    def test_txt(self):
        f=self.d/'правила.txt'
        f.write_text('Левое поле — 30 мм, правое — 1,5 см. Шрифт Times New Roman, 14 пт.\nИнтервал 1,5. Верхнее — 20 мм. Верхнее — 15 мм.',encoding='utf-8')
        changes,conflicts=parse_text(f)
        self.assertEqual(conflicts,{'top'})
        self.assertEqual(changes,dict(left=3,right=1.5,font='Times New Roman',size_min=14,size=14,line=1.5))
    def test_docx(self):
        f=self.d/'правила.docx'
        with zipfile.ZipFile(f,'w') as z:
            z.writestr('word/document.xml','<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Размер шрифта 12–14 пунктов. Абзацный отступ 1,25 см.</w:t></w:r></w:p></w:body></w:document>')
        self.assertEqual(parse_text(f)[0],dict(size_min=12,size=14,indent=1.25))
    def test_named(self):
        for f in ('structure.py','mendeley.py','core.py','word_bridge.py','profiles.py'):shutil.copy(f,self.d)
        shutil.copy('RU_GOST.json',self.d/'active_profile.json')
        result=subprocess.check_output([sys.executable,'word_bridge.py','--named'],cwd=self.d,input=b64encode(str(Path('Demo.docx').resolve()).encode())+b'\n')
        self.assertEqual(b64decode(result.splitlines()[0][1:]).decode(),RU['name'])
        self.assertNotIn('Интервал',[b64decode(line.split(b'\t')[0]).decode() for line in result.splitlines()[1:]])

class ImportEditorTests(unittest.TestCase):
    def test_selective_merge_keeps_base(self):
        from profiles import merge,extract,mode
        data=extract('Слева 25 мм, справа 10 мм. Межстрочный интервал 1,5.')
        new=merge(BY,{k:next(iter(data[k])) for k in ('left','line')})
        self.assertEqual((new['left'],new['right'],new['country'],mode(new)),(2.5,1.5,'BY','multiple'))
        self.assertEqual(BY['left'],3)
        self.assertEqual(BY['line'],18)
        self.assertNotIn('Интервал',{r[0] for r in analyze('Demo.docx',config(new,[]))[1]})
    def test_conflict(self):
        from profiles import extract
        choices=extract(Path('requirements_example.txt').read_text(encoding='utf-8'))
        self.assertEqual(set(choices['size']),{12,14})
        self.assertIn('примечаний',choices['size'][12])
        self.assertEqual(set(choices['left']),{3})
        self.assertEqual(set(choices['justify']),{True})
    def test_word_table(self):
        from profiles import document_text,extract
        with tempfile.TemporaryDirectory() as d:
            f=Path(d)/'norm.docx'
            with zipfile.ZipFile(f,'w') as z:
                z.writestr('word/document.xml','<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:tbl><w:tr><w:tc><w:p><w:r><w:t>Левое поле</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>27 мм</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>')
            self.assertIn(2.7,extract(document_text(f))['left'])
    def test_fixed_spacing(self):
        from profiles import extract,merge,CUSTOM
        values=extract('Интервал — точно 18 пт')
        self.assertEqual(list(values['line']),[('exact',18)])
        p=merge(CUSTOM,{'line':('exact',18)})
        cats={r[0] for r in analyze('Demo.docx',config(p,[]))[1]}
        self.assertIn('Интервал',cats)
        self.assertNotIn('Объём (ручная проверка)',cats)
    def test_storage(self):
        from unittest.mock import patch
        import profiles
        with tempfile.TemporaryDirectory() as root, patch.object(profiles,'BASE',Path(root)), patch.object(profiles,'ACTIVE',Path(root)/'active.json'):
            p=dict(RU,name='Кафедра / Тест')
            file=profiles.store_profile(p)
            self.assertEqual(profiles.active(),BY)
            self.assertEqual(file.parent,Path(root)/'my_profiles')
            self.assertEqual(read_profile(file),p)
            with self.assertRaises(FileExistsError):profiles.store_profile(p)
            with self.assertRaises(ValueError):profiles.store_profile(RU)
            profiles.store_profile(dict(p,line=2),True)
            profiles.save(read_profile(file))
            self.assertEqual(profiles.active()['line'],2)
    def test_invalid_line_mode(self):
        with self.assertRaises(ValueError):validate(dict(BY,line_mode='multiple'))
        with self.assertRaises(ValueError):validate(dict(RU,line_mode='unsupported'))
if __name__=='__main__':unittest.main()
