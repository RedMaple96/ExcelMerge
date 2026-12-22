"""同一改动的成对检查。用 --samples 在脚本旁新建 pair-samples。"""
import sys,unittest
from pathlib import Path
from unittest.mock import patch
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl import load_workbook
from PySide6.QtWidgets import QMessageBox
try:
    from . import verify_semantics as v
    from .audit_core import base,book,extra
except ImportError:  # unittest discover -s tests
    import verify_semantics as v
    from audit_core import base,book,extra
class Core(unittest.TestCase):
    saved=v.Core.saved
    def test_nested(self):
        a,b=v.lookup()
        a.active['D2']='=VLOOKUP(ROUND(2,0),B2:C3,2,FALSE)'
        a['Summary']['A1']='=VLOOKUP(ROUND(2,0),Details!B2:C3,2,FALSE)'
        w=self.saved(a,b,tag='01-nested')
        print('nested',w.active['E2'].value,w['Summary']['A1'].value)
        self.assertEqual(w.active['E2'].value,w['Summary']['A1'].value.replace('Details!',''))
    def test_literal(self):
        a,b=v.lookup()
        suffix='&"VLOOKUP(2,B2:D3,2,FALSE)"'
        a.active['D2']=a.active['D2'].value+suffix
        f=self.saved(a,b,tag='02-text').active['E2'].value
        self.assertTrue(f.endswith(suffix),f)
    def test_validation(self):
        a=base()
        for f in ['B2>0','Details!B2>0']:
            dv=DataValidation(type="custom",formula1=f)
            a.active.add_data_validation(dv)
            dv.add('C2')
        w=self.saved(a,extra(),tag='03-dv')
        self.assertEqual([(str(d.sqref),d.formula1) for d in w.active.data_validations.dataValidation],[('D2','C2>0'),('D2','Details!C2>0')])
    def test_choose(self):
        a,b=v.lookup()
        a['Summary']['A1']='=INDEX(Details!B2:C2,1,A2)+Details!C2'
        a['Summary']['A2']=2
        self.assertEqual(self.saved(a,b)['Summary']['A1'].value,'=CHOOSE(A2,Details!B2,Details!D2)+Details!D2')
class Gui(unittest.TestCase):
    setUp=v.Window.setUp
    def test_absent_name(self):
        a,b=base(),base()
        b.defined_names.add(DefinedName('UnitPrice',attr_text="'Details'!$B$2"))
        b.active['C2']='=UnitPrice*2'
        self.t.load(a,b)
        self.t.copy_right_cell(1,2)
        if self.w._dirty['left']:self.t.save()
        if v.samples:
            d=v.samples/'04-name'
            d.mkdir()
            for s,blob in zip(('left','right'),self.t.inputs):(d/(s+'.xlsx')).write_bytes(blob)
            (d/'actual.xlsx').write_bytes(Path(self.w.left_path).read_bytes())
        w=load_workbook(self.w.left_path)
        print('absent name',w.active['C2'].value,list(w.defined_names))
        self.assertTrue(w.active['C2'].value==1 or 'UnitPrice' in w.defined_names or 'UnitPrice' in w.active.defined_names)
    def test_external_created(self):
        t=self.t
        a,b=[t.create(k,[['ID','A','B'],[1,n,20]]) for k,n in [('local',10),('remote',88)]]
        path=t.root/'merged.xlsx'
        self.w.load_merge_files(a,b,str(path))
        t.wait()
        t.wins()
        book([['ID','A','B'],[1,10,444]]).save(path)
        with patch.object(QMessageBox,'question',return_value=QMessageBox.No) as q:t.save()
        print('new target prompts',q.call_count)
        self.assertEqual(load_workbook(path).active['C2'].value,444)
    def test_cancel_snapshot(self):
        t=self.t
        t.small()
        with patch.object(v.M,'clone_workbook',side_effect=ValueError('test')),patch.object(v.M,'merge_right_to_left') as go:
            t.wins()
        go.assert_not_called()
        self.assertFalse(self.w._dirty['left'])
        self.assertEqual(Path(self.w.left_path).read_bytes(),t.inputs[0])
if __name__=='__main__':
    if '--samples' in sys.argv:
        sys.argv.remove('--samples')
        v.samples=Path(__file__).parent/'pair-samples'
        v.samples.mkdir(exist_ok=False)
    unittest.main()
