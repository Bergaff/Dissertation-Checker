import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
import setup_word as setup
from profiles import data_dir

class InstallTests(unittest.TestCase):
    @patch.dict('os.environ',{'SystemRoot':'C:/Windows'})
    @patch('setup_word.subprocess.check_output')
    def test_background_process_report(self,command):
        command.return_value=b'"WINWORD.EXE","117","Console"\r\n"winword.exe","290","Other"'
        self.assertEqual(setup.word_pids(),['117','290'])
        command.return_value=b'INFO: no matching WINWORD.EXE'
        self.assertEqual(setup.word_pids(),[])
        command.side_effect=OSError()
        self.assertEqual(setup.word_pids(),[])

    def test_reinstall_keeps_live_files_and_settings(self):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp)
            target=root/'Word13'
            stage=root/'stage'
            target.mkdir()
            stage.mkdir()
            name='DissertationAuditor.dll'
            (target/name).write_bytes(b'old')
            (target/'settings.json').write_bytes(b'custom')
            (stage/name).write_bytes(b'first')
            first=setup.install_build(stage,target)
            (stage/name).write_bytes(b'second')
            second=setup.install_build(stage,target)
            self.assertEqual(first.read_bytes(),b'first')
            self.assertEqual(second.read_bytes(),b'second')
            self.assertEqual((target/name).read_bytes(),b'old')
            self.assertEqual(data_dir(second.parent),target)
            self.assertEqual((data_dir(first.parent)/'settings.json').read_bytes(),b'custom')
            self.assertEqual(data_dir(stage),stage)

    def test_registration_cleanup_and_verification(self):
        from contextlib import nullcontext
        from unittest.mock import Mock
        w=Mock(KEY_READ=1)
        data=dict(Class='DissertationAuditor.Connect',Assembly=setup.ASSEMBLY,CodeBase='new.dll')
        version=setup.ASSEMBLY.split('Version=')[1].split(',')[0]
        names=['1.8.0.0',version,'Other','0.0.0.1']
        records={'server':data,'server/'+version:dict(data),
                 'server/1.8.0.0':dict(data,CodeBase='old.dll'),
                 'server/0.0.0.1':dict(data,Class='Other')}
        w.OpenKey.side_effect=lambda root,path,*args:nullcontext(records[path.replace(chr(92),'/')])
        w.QueryInfoKey.return_value=(len(names),0,0)
        w.EnumKey.side_effect=lambda key,i:names[i]
        w.QueryValueEx.side_effect=lambda key,name:(key[name],1)
        deleted=[]
        setup.verify_registration(w,'server',0,data,deleted.append)
        self.assertEqual(deleted,[r'server\1.8.0.0'])
        records['server/'+version]['CodeBase']='wrong.dll'
        with self.assertRaises(RuntimeError):
            setup.verify_registration(w,'server',0,data,deleted.append)
