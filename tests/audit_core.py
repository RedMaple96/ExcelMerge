"""按最终字段、ID 和落盘对象检查。--samples 导出样本，仅用于空的新目录。"""
import sys,tempfile,unittest
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.worksheet.table import Table
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.chart import BarChart,Reference
from openpyxl.comments import Comment
from openpyxl.styles import PatternFill
try:
    from .test_review_round3 import M,L,C,book,sheet,merge
    from .test_review_round10 import horizontal,value
    from .test_review_round11 import moved
except ImportError:  # unittest discover -s tests
    from test_review_round3 import M,L,C,book,sheet,merge
    from test_review_round10 import horizontal,value
    from test_review_round11 import moved
samples=None
def base():
    return book([['ID','Price','Tax'],[1,10,1],[2,20,2]],'Details')
def extra():
    return book([['ID','Extra','Price','Tax'],[1,900,10,1],[2,800,20,2],[3,700,30,3]],'Details')
def annotated():
    a=base()
    w=a.active
    w.add_table(Table(displayName='Prices',ref='A1:C3'))
    w.auto_filter.ref='A1:C3'
    w.column_dimensions['B'].hidden=True
    w['B2'].comment=Comment('unit price','audit')
    w['B2'].hyperlink='https://example.org/price'
    v=DataValidation(type='whole',operator='between',formula1='1',formula2='100')
    w.add_data_validation(v)
    v.add('B2:B3')
    w.conditional_formatting.add('B2:B3',FormulaRule(formula=['B2>15']))
    w.defined_names.add(DefinedName('UnitPrice',attr_text="'Details'!$B$2"))
    ch=BarChart()
    ch.add_data(Reference(w,min_col=2,min_row=2,max_row=3))
    w.add_chart(ch,'F2')
    return a
def vertical():
    a=book([['ID','Name','Cost'],[1,'a',10]])
    b=book([['ID','Name','Cost'],[1,'a',10],[2,'pair',20],[3,None,'=A4*10'],[4,'next','=A5*10']])
    b.active.merge_cells('B3:B4')
    return a,b
def refs():
    a=base()
    a.create_sheet('Summary')['A1']='=Details!B2'
    return a,extra()
class Audit(unittest.TestCase):
    def setUp(self):
        td=tempfile.TemporaryDirectory()
        self.addCleanup(td.cleanup)
        self.d=Path(td.name)
    def runfile(self,a,b,mode='append',label=None):
        folder=self.d
        if samples and label:
            folder=samples/label
            folder.mkdir(exist_ok=True)
        for name,wb in [('left',a),('right',b)]:wb.save(folder/(name+'.xlsx'))
        a,b=[L.load_workbook(str(folder/(name+'.xlsx'))) for name in ('left','right')]
        if mode=='sheet':M.replace_sheet_in_workbook(sheet(b),a)
        elif mode=='file':a=M.clone_workbook(b)
        else:a=merge(a,b,mode)
        path=folder/'actual.xlsx'
        L.save_workbook(a,str(path))
        return load_workbook(path)
    def test_vertical_ids(self):
        w=self.runfile(*vertical(),label='01-vertical').active
        self.assertEqual([c.value for c in w['A']],['ID',1,2,3,4])
    def test_vertical_links(self):
        w=self.runfile(*vertical()).active
        self.assertEqual([(c.row,c.value) for c in w['C'] if c.data_type=='f'],[(4,'=A4*10'),(5,'=A5*10')])
    def test_split_merge(self):
        a,b=vertical()
        a.active.append([3,'keep',30])
        w=self.runfile(a,b,label='02-split').active
        self.assertEqual(str(w.merged_cells),'')
    def meta(self):
        return self.runfile(annotated(),extra(),label='03-metadata').active
    def test_dv(self):self.assertEqual(str(self.meta().data_validations.dataValidation[0].sqref),'C2:C3')
    def test_cf(self):
        w=self.meta()
        self.assertEqual([(str(k.sqref),k.rules[0].formula) for k in w.conditional_formatting],[('C2:C3',['C2>15'])])
    def test_chart(self):self.assertEqual(self.meta()._charts[0].series[0].val.numRef.f,"'Details'!$C$2:$C$3")
    def test_table(self):
        w=self.meta()
        self.assertEqual((w.tables['Prices'].ref,[c.name for c in w.tables['Prices'].tableColumns]),('A1:D3',['ID','Extra','Price','Tax']))
    def test_filter(self):self.assertEqual(self.meta().auto_filter.ref,'A1:D3')
    def test_hidden(self):self.assertTrue(self.meta().column_dimensions['C'].hidden)
    def test_comment(self):self.assertEqual(self.meta()['C2'].comment.text,'unit price')
    def test_hyperlink(self):
        w=self.meta()
        self.assertEqual([c.coordinate for row in w for c in row if c.hyperlink],['C2'])
    def test_name(self):self.assertEqual(self.meta().defined_names['UnitPrice'].attr_text,"'Details'!$C$2")
    def replace(self):
        return self.runfile(base(),annotated(),'sheet','04-sheet').active
    def test_copy_chart(self):self.assertEqual(len(self.replace()._charts),1)
    def test_copy_local_name(self):self.assertIn('UnitPrice',self.replace().defined_names)
    def test_copy_table(self):self.assertIn('Prices',self.replace().tables)
    def test_clone_control(self):
        w=self.runfile(base(),annotated(),'file').active
        self.assertEqual((len(w._charts),list(w.defined_names)),(1,['UnitPrice']))
    def test_table_conflict(self):
        a=base()
        other=a.create_sheet('Elsewhere')
        other.append(['ID','Price','Tax'])
        other.append([9,999,0])
        other.add_table(Table(displayName='Prices',ref='A1:C2'))
        b=annotated()
        b.active['D2']='=SUM(Prices[Price])'
        w=self.runfile(a,b,'sheet','05-table-conflict').active
        self.assertTrue(w.tables,'structured reference resolves to another sheet')
    def test_array_copy(self):
        a,b=moved()
        w=self.runfile(base(),a,'sheet','06-array-copy')
        self.assertIsInstance(w.active['C2'].value,ArrayFormula)
    def test_array_move(self):
        w=self.runfile(*moved())
        self.assertEqual(w.active['D2'].value.ref,'D2:D3')
    def test_row_height(self):
        a=base()
        a.active.row_dimensions[3].hidden=True
        b=book([['ID','Price','Tax'],[1,10,1],[8,80,8],[2,20,2]],'Details')
        w=self.runfile(a,b,'right','07-row').active
        self.assertEqual([i for i,v in w.row_dimensions.items() if v.hidden],[4])
    def test_cache_type(self):
        a,b=base(),base()
        a.active['B2']='10'
        self.assertIn((1,1),C.compare_sheets(sheet(a),sheet(b),key_cols=[0]).diff_cell_set)
    def test_key_type(self):
        a,b=base(),base()
        a.active['A2']='1'
        a.active['B2']=88
        w=self.runfile(a,b,label='08-key').active
        self.assertEqual([c.value for c in w['A']],['ID','1',2,1])
    def test_empty_append(self):
        w=self.runfile(book([]),book([['ID','Value'],[1,10]]),label='09-empty').active
        self.assertEqual(list(w.values),[('ID','Value'),(1,10)])
    def test_qualified_same(self):
        a,b=refs()
        a.active['C2']='=Details!B2'
        b.active['D2']='=Details!B2'
        diff=C.compare_sheets(sheet(a),sheet(b),key_cols=[0])
        self.assertIn((1,3),diff.diff_cell_set)
    def test_qualified_cover(self):
        a,b=refs()
        a.active['C2']='=Details!B2'
        b.active['D2']='=Details!B2'
        w=self.runfile(a,b,'right','10-qualified').active
        self.assertEqual(w['D2'].value,'=Details!B2')
    def test_ignored(self):
        a,b=base(),base()
        b.active['B2']=33
        d=C.compare_sheets(sheet(a),sheet(b),key_cols=[0],ignore_cols=[1])
        self.assertFalse(d.has_differences())
    def test_formula_whole_column(self):
        a,b=refs()
        a['Summary']['A1']='=SUM(Details!B:B)'
        self.assertEqual(value(self.runfile(a,b,label='11-whole')),'=SUM(Details!C:C)')
    def test_formula_future(self):
        a,b=refs()
        a['Summary']['A1']='=SUM(Details!B2:B100)'
        self.assertEqual(value(self.runfile(a,b,label='12-future')),'=SUM(Details!C2:C100)')
    def test_formula_dynamic(self):
        a,b=horizontal('=INDEX(Details!B2:C2,1,A2)')
        a['Summary']['A2']=2
        self.assertNotEqual(value(self.runfile(a,b,label='13-dynamic')),'=INDEX(Details!B2:D2,1,A2)')
    def test_formula_lookup(self):
        a,b=horizontal('=VLOOKUP(1,Details!A2:C3,3,FALSE)')
        self.assertEqual(value(self.runfile(a,b,label='14-lookup')),'=VLOOKUP(1,Details!A2:D3,4,FALSE)')
    def test_formula_indirect(self):
        a,b=horizontal('=SUM(Details!B2:C2)')
        self.assertIn(value(self.runfile(a,b)),['=SUM(Details!B2,Details!D2)','=SUM(Details!B2:D2)'])
if __name__=='__main__':
    if '--samples' in sys.argv:
        sys.argv.remove('--samples')
        samples=Path(__file__).parent/'audit-samples'
        samples.mkdir(exist_ok=False)
    unittest.main()
