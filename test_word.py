import re, unittest, xml.etree.ElementTree as ET
from setup_word import ROOT,bridge_test,CLSID,PROG
from test_local import cfg
from core import analyze

class WordTests(unittest.TestCase):
    def test_protocol(self):
        rows=bridge_test(ROOT)
        native=analyze(ROOT/'Demo.docx',cfg,ROOT/'Demo_abstract.docx')[1]
        self.assertEqual(rows,[list(r) for r in native])
    def test_latex_entry_points(self):
        source=(ROOT/'Addin.cs').read_text(encoding='utf-8')
        ribbon=ET.fromstring(re.search('(<customUI .*?</customUI>)',source,re.S)[1])
        button=ribbon.find(".//{*}group[@id='daImport']/{*}button[@id='daTex']")
        self.assertIsNotNone(button)
        self.assertEqual(button.get('size'),'large')
        self.assertEqual(button.get('onAction'),'ImportTex')
        self.assertIn('ActionButton(bar,"LaTeX → Word",Connect.OpenTexImporter)',source)
        self.assertIn('void ImportTex(object button){OpenTexImporter();}',source)
        self.assertIn("'latex_import.py'",(ROOT/'setup_word.py').read_text(encoding='utf-8'))

    def test_navigation_after_edits(self):
        source=(ROOT/'Addin.cs').read_text(encoding='utf-8')
        navigation=source.split('void Navigate(bool automatic)')[1]
        self.assertNotIn('if(!doc.Saved)throw',navigation)
        self.assertNotIn('+detail.Text',navigation)
        self.assertNotIn('list.Focus()',navigation)
        self.assertIn('FindParagraph((object)doc,n,anchor,changed,index)',navigation)
        self.assertIn('index.Snapshot!=snapshot',source)
        self.assertNotIn('doc.Paragraphs',source)
        self.assertIn('doc.Range(pos,pos)',source)
        self.assertIn('jumpTimer.Stop()',source)
        self.assertIn('finally{navigating=false;}',navigation)
        self.assertIn('if(!doc.Saved)throw',source.split('void BeginScan')[1].split('static string Normalize')[0])

    def test_ribbon(self):
        source=(ROOT/'Addin.cs').read_text(encoding='utf-8')
        ribbon=ET.fromstring(re.search('(<customUI .*?</customUI>)',source,re.S)[1])
        buttons=ribbon.findall('.//{*}button')
        self.assertEqual(len(buttons),6)
        for button in buttons:
            self.assertIn('public void '+button.get('onAction')+'(',source)
        self.assertIn(CLSID.strip('{}'),source)
        self.assertIn(PROG,source)
if __name__=='__main__':unittest.main()
