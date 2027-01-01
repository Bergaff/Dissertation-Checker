import os
import sys
import base64
import tempfile
import subprocess
import unittest
from pathlib import Path
from unittest.mock import patch
import hidden
from auditor import load_hidden,hide_batch,restore_batch

class HiddenTests(unittest.TestCase):
    def setUp(self):
        tmp=tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        env=patch.dict(os.environ,LOCALAPPDATA=tmp.name)
        env.start()
        self.addCleanup(env.stop)
        self.path=Path(tmp.name)/'личный документ.docx'

    def scan(self,n=1,text='закрытый текст',path=None):
        state=dict(doc={n:(text,False)},rows=[(x,f'Абзац {n}','Проверить',text) for x in ('Отступ','Цвет','Шрифт')],hidden=[],history=[])
        load_hidden(state,path or self.path)
        return state

    def test_move_restart_undo(self):
        state=self.scan()
        hide_batch(state,[0,2])
        hide_batch(state,[0])
        again=self.scan(84)
        self.assertEqual(again['rows'],[])
        self.assertEqual(restore_batch(again),[0])
        self.assertEqual([r[0] for r in self.scan(84)['rows']],['Цвет'])
        self.assertEqual(restore_batch(again),[0,2])
        self.assertEqual(self.scan()['hidden'],[])

    def test_scope_and_private_storage(self):
        other=self.path.parent/'other'/self.path.name
        hide_batch(self.scan(),[0])
        self.assertEqual(self.scan(path=other)['hidden'],[])
        self.assertEqual(self.scan(text='изменено')['hidden'],[])
        hide_batch(self.scan(path=other),[2])
        hidden.store(self.path,'clear')
        self.assertEqual(self.scan()['hidden'],[])
        self.assertEqual(len(self.scan(path=other)['hidden']),1)
        for word in ('закрытый текст',self.path.name,'Проверить','Шрифт'):
            self.assertNotIn(word.encode(),hidden.database().read_bytes())

    def test_repeated_text_and_changed_message(self):
        row=('Разделы','Абзац 1','Уберите точку','Пример')
        doc={1:('Пример',False),2:('Пример',False)}
        rows=[row,(row[0],'Абзац 2',*row[2:]),(*row[:2],'Новая причина',row[-1])]
        self.assertEqual(len(set(hidden.keys(rows,doc))),3)

    def test_failure_leaves_list_unchanged(self):
        state=self.scan()
        with patch.object(hidden,'store',side_effect=OSError):
            with self.assertRaises(OSError):hide_batch(state,[0])
        self.assertEqual(len(state['rows']),3)
        self.assertEqual(state['history'],[])

    def test_word_subprocess_protocol(self):
        path=Path('Demo.docx').resolve()
        data=base64.b64encode(str(path).encode())+b'\n'
        before=path.read_bytes()
        def scan():
            raw=subprocess.check_output([sys.executable,'-E','-s','-B','word_bridge.py','--named','--hidden'],input=data)
            return [[base64.b64decode(v).decode() for v in line.split(b'\t')] for line in raw.splitlines()[1:]]
        rows=scan()
        self.assertTrue(all(len(r)==6 and r[5]=='0' for r in rows))
        for action,want in [('hide','1'),('restore','0')]:
            result=subprocess.check_output([sys.executable,'-E','-s','-B','hidden.py',action],
                input=data+rows[0][4].encode()+b'\n')
            self.assertEqual(result.strip(),b'OK')
            current=scan()
            self.assertEqual(current[0][5],want)
            self.assertEqual(current[1:],rows[1:])
        self.assertEqual(path.read_bytes(),before)

    def test_backup_recovery_clear_and_whitespace(self):
        hide_batch(self.scan(text='закрытый  текст'),[0,2])
        self.assertNotIn('закрытый'.encode(),hidden.backup(self.path).read_bytes())
        hidden.database().unlink()
        self.assertEqual(len(self.scan(42,'закрытый\u00a0текст')['hidden']),2)
        hidden.store(self.path,'clear')
        hidden.database().unlink()
        self.assertFalse(self.scan()['hidden'])

    def test_old_database_migration_and_undo(self):
        state=self.scan(text='закрытый  текст')
        old=hidden.keys(state['rows'],state['doc'],legacy=True)
        hidden.store(self.path,'hide',old)
        hidden.backup(self.path).unlink()
        self.assertEqual(len(self.scan(text='закрытый  текст')['hidden']),3)
        restored=self.scan()
        self.assertEqual(restore_batch(restored),[0,1,2])
        self.assertFalse(self.scan()['hidden'])

    def test_anchors_and_transfer_between_processes(self):
        import shutil
        first=self.path
        second=self.path.with_name('копия.docx')
        for path in (first,second):shutil.copyfile('Demo.docx',path)
        def name(path):return base64.b64encode(str(path).encode())+b'\n'
        def run(script,*args,data):
            return subprocess.check_output([sys.executable,'-E','-s','-B',script,*args],input=data).splitlines()
        def scan(path):
            data=run('word_bridge.py','--named','--hidden','--anchors',data=name(path))
            return data[1],[[base64.b64decode(v) for v in line.split(b'\t')] for line in data[2:]]
        count,rows=scan(first)
        self.assertEqual(count,b'#0')
        self.assertTrue(all(len(r)==7 for r in rows))
        keys=b''.join(r[4]+b'\n' for r in rows[:3])
        self.assertEqual(run('hidden.py','hide',data=name(first)+keys),[b'OK'])
        hidden.database().unlink()
        self.assertEqual(scan(first)[0],b'#3')
        self.assertEqual(scan(second)[0],b'#0')
        matches=run('hidden.py','import',data=name(second)+name(first)+keys)
        self.assertEqual(matches,keys.splitlines()+[b'OK'])
        self.assertEqual(scan(second)[0],b'#0')

    def test_snapshot_failure_rolls_back(self):
        state=self.scan()
        hide_batch(state,[1])
        with patch.object(hidden,'snapshot',side_effect=OSError):
            with self.assertRaises(OSError):hide_batch(state,[0])
        self.assertEqual(len(self.scan()['hidden']),1)
