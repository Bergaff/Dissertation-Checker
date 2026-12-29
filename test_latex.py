import base64
import unittest
import tempfile
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET

import profiles
import latex_import as tex
from core import paragraphs,analyze


class ImportTests(unittest.TestCase):
    def setUp(self):
        temp=tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root=Path(temp.name)
        self.main=self.root/'Научная работа.tex'
        self.out=self.root/'Новый документ.docx'

    def test_include_cycle(self):
        self.main.write_text(r'\input{Научная работа}',encoding='utf-8')
        with self.assertRaises(ValueError):tex.read_project(self.main)

    def test_no_outside_resources(self):
        for name in ('../test.png','https://example.org/a.png','//server/a.png','C:/test.png','%2e%2e/test.png'):
            with self.assertRaises(ValueError):tex.resource(self.root,name,tex.IMAGE_TYPES)

    def test_existing(self):
        self.out.write_bytes(b'original')
        with self.assertRaises(FileExistsError):tex.convert(self.main,self.out)
        self.assertEqual(self.out.read_bytes(),b'original')

    def test_comments(self):
        self.main.write_text('% '+r'\include{missing}'+'\n'+r'\begin{verbatim}'+'\n'+r'\input{missing}'+'\n'+r'\end{verbatim}',encoding='utf-8')
        self.assertIn('verbatim',tex.read_project(self.main))

    @unittest.skipUnless(tex.find_pandoc(),'Pandoc not installed')
    def test_demo(self):
        stats=tex.convert('example_tex/main.tex',self.out,profile=profiles.BY)
        self.assertEqual((stats['formulas'],stats['tables']),(1,1))
        text=' '.join(t for t,_ in paragraphs(self.out).values())
        for term in ('Измерения','Методика','Учебная методика измерений','Примеров','12 мВ'):
            self.assertIn(term,text)
        cfg=profiles.config(profiles.BY,[])
        rows=analyze(self.out,cfg)[1]
        self.assertFalse(any(r[0] in ('Поля','Интервал','Размер шрифта','Абзацный отступ','Выравнивание') for r in rows))

    @unittest.skipUnless(tex.find_pandoc(),'Pandoc not installed')
    def test_image_and_warning(self):
        png=base64.b64decode('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=')
        (self.root/'fig').mkdir()
        (self.root/'fig'/'пример.png').write_bytes(png)
        self.main.write_text(r'\graphicspath{{fig/}}\section{Тест} \includegraphics{пример.png} \unknown{x}',encoding='utf-8')
        stats=tex.convert(self.main,self.out)
        self.assertEqual(stats['images'],1)
        self.assertTrue(any('unknown' in s for s in stats['warnings']))
        with ZipFile(self.out) as z:
            self.assertTrue(any(z.read(x)==png for x in z.namelist() if x.startswith('word/media/')))

    @unittest.skipUnless(tex.find_pandoc(),'Pandoc not installed')
    def test_missing_bib(self):
        self.main.write_text(r'См. \cite{key}',encoding='utf-8')
        with self.assertRaises(ValueError):tex.convert(self.main,self.out)
        self.assertFalse(self.out.exists())

    @unittest.skipUnless(tex.find_pandoc(),'Pandoc not installed')
    def test_remote_image(self):
        self.main.write_text(r'\includegraphics{https://example.org/a.png}',encoding='utf-8')
        with self.assertRaises(ValueError):tex.convert(self.main,self.out)
        self.assertFalse(self.out.exists())
