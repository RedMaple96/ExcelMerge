"""复核原审查中的引用目标、对象迁移和失败保护。新目录加 --samples 可生成对照。"""
import sys,unittest,tempfile
from pathlib import Path
from unittest.mock import patch
from openpyxl import load_workbook
from openpyxl.chart import BarChart,Reference
from openpyxl.worksheet.table import Table
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from PySide6.QtWidgets import QMessageBox
try:
    from .audit_core import book,M,L,merge,base,extra,sheet,annotated
    from . import audit_gui
except ImportError:  # unittest discover -s tests
    from audit_core import book,M,L,merge,base,extra,sheet,annotated
    import audit_gui
samples=None
def lookup():
    a=book([['ID','A','B','Result'],[1,2,3,'=VLOOKUP(2,B2:C3,2,FALSE)'],[2,4,5,None]],'Details')
    a.create_sheet('Summary')['A1']='=VLOOKUP(2,Details!B2:C3,2,FALSE)'
    b=book([['ID','A','EX','B','Result'],[1,2,99,3,None],[2,4,98,5,None],[3,6,97,7,None]],'Details')
    return a,b
def chart(w):
    c=BarChart()
    c.add_data(Reference(w.active,min_col=2,min_row=2,max_row=3))
    w.create_sheet('Summary').add_chart(c,'A2')
def collision():
    a=base()
    a.active.add_table(Table(displayName='Prices',ref='A1:C3'))
    a.create_sheet('Summary')['A1']='=SUM(Prices[Price])'
    b=annotated()
    b.active['B2']=100
    return a,b
class Core(unittest.TestCase):
    def saved(self,a,b,mode='append',tag=None):
        with tempfile.TemporaryDirectory() as td:
            d=Path(td)
            if tag and samples:
                d=samples/tag
                d.mkdir(exist_ok=True)
            for k,w in [('left',a),('right',b)]:w.save(d/(k+'.xlsx'))
            a,b=[L.load_workbook(str(d/(k+'.xlsx'))) for k in ('left','right')]
            if mode=='replace':M.replace_sheet_in_workbook(sheet(b),a)
            elif mode=='delete':M.delete_column(sheet(a),1)
            else:a=merge(a,b,mode)
            L.save_workbook(a,str(d/'actual.xlsx'))
            return load_workbook(d/'actual.xlsx')
    def test_lookup_local(self):
        w=self.saved(*lookup(),tag='01-lookup')
        self.assertEqual(w.active['E2'].value,'=VLOOKUP(2,B2:D3,3,FALSE)')
    def test_formula_dynamic_single(self):
        a,b=lookup()
        a['Summary']['A1']='=INDEX(Details!B2:C2,1,A2)'
        a['Summary']['A2']=2
        out=self.saved(a,b,tag='14-dynamic')
        self.assertNotIn(out['Summary']['A1'].value,('=INDEX(Details!B2:C2,1,A2)','=INDEX(Details!B2:D2,1,A2)'))
    def test_lookup_other(self):
        self.assertEqual(self.saved(*lookup())['Summary']['A1'].value,'=VLOOKUP(2,Details!B2:D3,3,FALSE)')
    def test_dynamic(self):
        a,b=lookup()
        a['Summary']['A1']='=INDEX(Details!B2:C2,1,A2)+Details!C2'
        a['Summary']['A2']=2
        self.assertIn('+Details!D2',self.saved(a,b,tag='02-index')['Summary']['A1'].value)
    def test_hlookup(self):
        a=base()
        a.create_sheet('Summary')['A1']='=HLOOKUP("Price",Details!A1:C3,3,FALSE)'
        b=book([['ID','Price','Tax'],[1,10,1],[8,80,8],[2,20,2]],'Details')
        self.assertEqual(self.saved(a,b,'right','03-hlookup')['Summary']['A1'].value,'=HLOOKUP("Price",Details!A1:C4,4,FALSE)')
    def test_table_replace(self):
        w=self.saved(*collision(),'replace','04-replace')
        print('table names after replace',list(w.active.tables),w['Summary']['A1'].value)
        self.assertIn('Prices',w.active.tables)
    def test_table_text(self):
        a,b=collision()
        a.active.tables.clear()
        other=a.create_sheet('Elsewhere')
        other.append(['ID','Price','Tax'])
        other.append([7,8,9])
        other.add_table(Table(displayName='Prices',ref='A1:C2'))
        b.active['D2']='=SUM(Prices[Price])&"Prices[Price]"'
        f=self.saved(a,b,'replace','05-literal').active['D2'].value
        self.assertTrue(f.endswith('&"Prices[Price]"'),f)
    def test_table_filter(self):
        w=self.saved(annotated(),extra(),tag='06-filter').active.tables['Prices']
        self.assertEqual(w.autoFilter.ref,w.ref)
    def test_dimensions(self):
        a=base()
        a.active.column_dimensions['B'].width=21
        a.active.column_dimensions['C'].width=38
        w=self.saved(a,extra(),tag='07-width').active
        self.assertEqual([w.column_dimensions[k].width for k in 'CD'],[21,38])
    def test_chart_other(self):
        a=base()
        chart(a)
        w=self.saved(a,extra(),tag='08-chart')
        self.assertEqual(w['Summary']._charts[0].series[0].val.numRef.f,"'Details'!$C$2:$C$3")
    def test_dv_qualified(self):
        a=base()
        dv=DataValidation(type='custom',formula1='Details!B2>0')
        a.active.add_data_validation(dv)
        dv.add('C2')
        v=self.saved(a,extra(),tag='09-validation').active.data_validations.dataValidation[0]
        self.assertEqual((str(v.sqref),v.formula1),('D2','Details!C2>0'))
    def test_delete_whole(self):
        a=base()
        a.create_sheet('Summary')['A1']='=SUM(Details!B:B)'
        w=self.saved(a,base(),'delete','10-deleted')
        self.assertIn('#REF!',w['Summary']['A1'].value)
    def test_delete_dv(self):
        a=base()
        dv=DataValidation(type='whole',operator='greaterThan',formula1='0')
        a.active.add_data_validation(dv)
        dv.add('C2:C3')
        w=self.saved(a,base(),'delete','11-delete-dv')
        self.assertEqual(str(w.active.data_validations.dataValidation[0].sqref),'B2:B3')
class Window(unittest.TestCase):
    def setUp(self):
        t=audit_gui.Window('test_cancel')
        t.setUpClass()
        t.setUp()
        self.addCleanup(t.doCleanups)
        self.t=t
        self.w=t.w
    def capture(self,name,actual=None):
        if samples:
            d=samples/name
            d.mkdir(exist_ok=True)
            for k,blob in zip(('left','right'),self.t.inputs):(d/(k+'.xlsx')).write_bytes(blob)
            (d/'actual.xlsx').write_bytes(Path(actual or self.w.left_path).read_bytes())
    def test_missing(self):
        a=book([['ID','Price','Total'],[1,10,0]])
        b=book([['ID','Fee','Price','Total'],[1,900,10,'=B2*2']])
        self.t.load(a,b)
        with patch.object(self.w,'update_status',wraps=self.w.update_status) as status:
            self.t.copy_right_cell(1,3)
            print('unmapped status',status.call_args_list)
        self.assertEqual(self.w.left_wb.active['C2'].value,0)
        self.assertEqual(Path(self.w.left_path).read_bytes(),self.t.inputs[0])
        self.assertFalse(self.w._dirty['left'])
    def test_missing_row(self):
        a=book([['ID','v'],[1,10],[3,0]])
        b=book([['ID','v'],[1,10],[2,90],[3,'=B3*2']])
        self.t.load(a,b)
        i=next(i for i,p in enumerate(self.w.diff_result.aligned_rows) if p.right_row==3 and p.left_row==2)
        self.t.copy_right_cell(i,1)
        if self.w._dirty['left']:self.t.save()
        self.capture('12-row')
        self.assertNotEqual(load_workbook(self.w.left_path).active['B3'].value,'=B3*2')
    def test_unmapped_allowed(self):
        self.t.small()
        self.t.copy_right_cell(1,1)
        self.t.save()
        self.assertEqual(load_workbook(self.w.left_path).active['B2'].value,88)
    def test_regular_change(self):
        self.t.small()
        self.t.copy_right_cell(1,1)
        f=Path(self.w.left_path)
        disk=load_workbook(f)
        disk.active['B3']=444
        disk.save(f)
        with patch.object(QMessageBox,'question',return_value=QMessageBox.No):self.t.save()
        self.assertEqual(load_workbook(f).active['B3'].value,444)
    def test_name(self):
        a,b=base(),base()
        for w in (a,b):w.defined_names.add(DefinedName('UnitPrice',attr_text="'Details'!$B$2"))
        b.active['C2']='=UnitPrice*2'
        self.t.load(a,b)
        self.t.copy_right_cell(1,2)
        if self.w._dirty['left']:self.t.save()
        self.capture('13-name')
        self.assertEqual(load_workbook(self.w.left_path).active['C2'].value,'=UnitPrice*2')
    def test_swap_save(self):
        t=self.t
        t.small()
        self.w.swap_sides()
        t.wait()
        t.copy_right_cell(1,1)
        f=Path(self.w.left_path)
        disk=load_workbook(f)
        disk.active['B3']=444
        disk.save(f)
        with patch.object(QMessageBox,'question',return_value=QMessageBox.No) as q:t.save()
        print('swap conflict prompts',q.call_count)
        self.assertEqual(load_workbook(f).active['B3'].value,444)
    def test_merged_change(self):
        t=self.t
        a,b=[t.create(k,[['ID','A','B'],[1,n,20]]) for k,n in [('local',10),('remote',88)]]
        path=t.root/'merged.xlsx'
        book([['ID','A','B'],[1,10,20]]).save(path)
        self.w.load_merge_files(a,b,str(path))
        t.wait()
        t.wins()
        book([['ID','A','B'],[1,10,444]]).save(path)
        with patch.object(QMessageBox,'question',return_value=QMessageBox.No) as q:t.save()
        print('merged conflict prompts',q.call_count)
        self.assertEqual(load_workbook(path).active['C2'].value,444)
    def test_no_snapshot(self):
        t=self.t
        t.small()
        with patch.object(M,'clone_workbook',side_effect=ValueError('simulated')),patch.object(M,'_sync_exclusive_columns',side_effect=ValueError('simulated')):
            t.wins()
        self.assertEqual(self.w.left_wb.active['B2'].value,10)
if __name__=='__main__':
    if '--samples' in sys.argv:
        sys.argv.remove('--samples')
        samples=Path(__file__).parent/'semantic-samples'
        samples.mkdir(exist_ok=False)
    unittest.main()
