"""第十一轮。保留同目录历史脚本。公式期望给出参考写法，等价修复需核对语义。"""
import sys,tempfile,unittest
from pathlib import Path
from openpyxl.styles import PatternFill
from openpyxl.worksheet.formula import ArrayFormula
try:
    from . import test_review_round10 as p
    from . import test_review_round4 as round4
except ImportError:  # unittest discover -s tests
    import test_review_round10 as p
    import test_review_round4 as round4
book,merge,sig,value=p.book,p.merge,p.sig,p.value
def moved():
    a=book([['ID','Price','Total'],[1,10,None],[2,20,None]],'Details')
    a.active['C2']=ArrayFormula(ref='C2:C3',text='=B2:B3*2')
    b=book([['ID','Extra','Price','Total'],[1,900,10,None],[2,800,20,None],[3,700,30,60]],'Details')
    return a,b
def mixed(style=True):
    a=book([['ID','Price','Note'],[1,10,None]])
    if style:a.active['C2'].fill=PatternFill('solid',fgColor='FFFF0000')
    b=book([['ID','Price','Extra','Note'],[1,10,'x',None],[2,20,30,'n']])
    b.active.merge_cells('C2:D2')
    return a,b
base='=INDEX(Details!B2:C2,1,2)'
fixed='=INDEX(Details!B2:D2,1,3)'
tail='&"INDEX(Details!B2:D2,1,2)"'
rect='=COUNTIFS(Details!B2:C3,">0")'
def hf(f):
    return value(merge(*p.horizontal(f),'append'))
def paired():
    a,b=p.p.cond(p.formulas()[0])
    a['Summary']['A2']='=SUM('+p.formulas()[0][1:]+')'
    return a,b
class Core(unittest.TestCase):
    def test_simple(self): self.assertEqual(hf(base),fixed)
    def test_literal_only(self): self.assertTrue(hf(base+tail).endswith(tail))
    def test_expression(self): self.assertEqual(hf(base.replace(',2)',',1+1)')),fixed)
    def test_matrix(self): self.assertEqual(hf(base.replace('C2','C3')),fixed.replace('D2','D3'))
    def test_array_type(self): self.assertIsInstance(merge(*moved(),'append').active['D2'].value,ArrayFormula)
    def test_array_text(self): self.assertEqual(sig(merge(*moved(),'append').active['D2'].value)[1],'=C2:C3*2')
    def test_no_style(self): self.assertEqual(str(merge(*mixed(False),'append').active.merged_cells),'C2:D2')
    def test_no_merge(self):
        a,b=mixed()
        b.active.unmerge_cells('C2:D2')
        self.assertEqual(merge(a,b,'append').active['D2'].fill.fgColor.rgb,'FFFF0000')
    def test_unrelated(self):
        f=p.formulas()[0]
        other=f+'+0*SUM(COUNTIF(Details!B2:B3,"<0"))'
        self.assertEqual('B2:B4' in value(merge(*p.p.cond(f))),'B2:B4' in value(merge(*p.p.cond(other))))
class Gui(unittest.TestCase):
    setUpClass=classmethod(p.Gui.setUpClass.__func__)
    setUp,close_window,wait=p.Gui.setUp,p.Gui.close_window,p.Gui.wait
    create,pair,open_books=p.Gui.create,p.Gui.pair,p.Gui.open_books
    copy_right_cell,save=p.Gui.copy_right_cell,p.Gui.save
    select_from_right,rename=p.Gui.select_from_right,p.Gui.rename
    load,wins,saved,append=p.Gui.load,p.Gui.wins,p.Gui.saved,p.Gui.append
    def test_moved(self):
        a,b=moved()
        self.load(a,b)
        self.append()
        b.active['D2']=ArrayFormula(ref='D2:D3',text='=C2:C3*2')
        ws=self.saved('left','01-array',b)
        self.assertEqual(sig(ws['D2'].value),sig(b.active['D2'].value))
    def checkformula(self,f,expected,label):
        a,b=p.horizontal(f)
        self.load(a,b)
        self.append()
        b.create_sheet('Summary')['A1']=expected
        self.assertEqual(value(self.saved('left',label,b).parent),expected)
    def test_nested(self):
        self.checkformula(base.replace(',1,',',ROW(A1),'),fixed.replace(',1,',',ROW(A1),'),'02-nested')
    def test_literal(self):
        self.checkformula(base+tail,fixed+tail,'03-literal')
    def test_rectangle(self):
        self.checkformula(rect,rect.replace('C3','D3'),'04-rectangle')
    def test_cross(self):
        a,b=mixed()
        self.load(a,b)
        self.append()
        b.active.unmerge_cells('C2:D2')
        b.active['D2'].fill=PatternFill('solid',fgColor='FFFF0000')
        ws=self.saved('left','05-cross',b)
        self.assertEqual(ws['D2'].fill.fgColor.rgb,'FFFF0000')
    def test_wrapper(self):
        a,b=paired()
        self.load(a,b)
        self.wins()
        w=b.create_sheet('Summary')
        w['A1']='=COUNTIF(Details!B2,">0")+COUNTIF(Details!B4,">0")'
        w['A2']='=SUM(('+w['A1'].value[1:]+'))'
        ws=self.saved('left','06-countif',b).parent['Summary']
        self.assertEqual('B2:B4' in ws['A1'].value,'B2:B4' in ws['A2'].value)
if __name__=='__main__':
    if '--samples' in sys.argv:
        sys.argv.remove('--samples')
        round4.samples=Path(tempfile.mkdtemp(prefix='samples11-'))
        print('samples',round4.samples,flush=True)
    unittest.main()
