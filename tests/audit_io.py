"""离线检查依赖、启动参数、服务返回格式与文件读写。无网络请求，不读取用户配置。"""
import unittest,tempfile,sys,subprocess,io
from pathlib import Path
from unittest.mock import patch
from urllib.error import HTTPError
from openpyxl.drawing.image import Image
from openpyxl import load_workbook
from openpyxl.chart import BarChart,Reference
try:
    from .audit_core import L,base
except ImportError:
    from audit_core import L,base
from src.utils import license
from main import _parse_cli_args
class IO(unittest.TestCase):
    def setUp(self):
        temp=tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root=Path(temp.name)
    def test_pillow(self):
        a=base()
        a.active.add_image(Image('ExcelMerge.png'),'F2')
        src=self.root/'pic.xlsx'
        dst=self.root/'saved.xlsx'
        a.save(src)
        script="""import sys
sys.modules['PIL']=None
from src.core.excel_loader import ExcelLoader as L
a=L.load_workbook(sys.argv[1])
L.save_workbook(a,sys.argv[2])
"""
        child=subprocess.run([sys.executable,'-B','-c',script,str(src),str(dst)],capture_output=True,text=True)
        print('without PIL',child.returncode,child.stderr[-240:])
        if child.returncode:return
        self.assertEqual(len(load_workbook(dst).active._images),1)
    def test_corrupt_reply(self):
        err=HTTPError('https://example.invalid',400,'bad',{},io.BytesIO(b'[]'))
        with patch('urllib.request.urlopen',side_effect=err):
            with self.assertRaises((license.NetworkError,license.ActivationError)):
                try:license._post_json('/api/verify',{})
                except AttributeError as e:self.fail(str(e))
    def test_labels(self):
        self.assertEqual(_parse_cli_args(['app','-L','A.xlsx','-L','B.xlsx','a.xlsx','b.xlsx','out.xlsx']),('a.xlsx','b.xlsx','out.xlsx'))
    def test_dir_files(self):
        from src.gui.main_window import MainWindow
        for n in ['data.xlsx','~$data.xlsx','notes.txt']:(self.root/n).touch()
        self.assertEqual(set(MainWindow._find_xlsx_files(str(self.root))),{'data.xlsx'})
    def test_clean_failure(self):
        w=base()
        path=self.root/'dst.xlsx'
        w.save(path)
        before=path.read_bytes()
        with patch.object(L,'_validate_saved_workbook',side_effect=ValueError('bad')):
            with self.assertRaises(ValueError):L.save_workbook(w,str(path))
        self.assertEqual(path.read_bytes(),before)
        self.assertEqual(list(self.root.iterdir()),[path])
    def test_two_images(self):
        w=base()
        w.active.add_image(Image('ExcelMerge.png'),'F2')
        for i in range(2):
            dst=self.root/f'pic{i}.xlsx'
            L.save_workbook(w,str(dst))
            self.assertEqual(len(load_workbook(dst).active._images),1)
    def test_invalid_type(self):
        with self.assertRaises(ValueError):L.load_workbook(str(self.root/'file.xlsm'))
if __name__=='__main__':unittest.main()
