"""ExcelMerge 第十轮。运行时保留同目录依赖。公式给出一种参考写法，其他等价写法需另行核对。"""
import sys,unittest,tempfile
from pathlib import Path
try:
    from . import test_review_round9 as p
    from . import test_review_round4 as round4
except ImportError:  # unittest discover -s tests
    import test_review_round9 as p
    import test_review_round4 as round4
from openpyxl.styles import PatternFill
from openpyxl.worksheet.formula import ArrayFormula
book,merge=p.book,p.merge
def existing(kind):
    a=book([['ID','x','y','z'],[1,'keep',None,None]])
    b=book([['ID','x','y','z'],[1,'other',None,None],[2,10,20,30]])
    if kind=='overlap': a.active.merge_cells('C2:D2')
    if kind=='fill':a.active['C2'].fill=PatternFill('solid',fgColor='FFFF0000')
    if kind=='value':a.active['C2']=99
    b.active.merge_cells('B2:C2')
    return a,b
def horizontal(f):
    a=book([['ID','A','B'],[1,2,3],[2,'ok','ok']],'Details')
    b=book([['ID','A','EX','B'],[1,2,99,3],[2,'ok','no','ok'],[3,3,99,4]],'Details')
    a.create_sheet('Summary')['A1']=f
    return a,b
def array():
    a=book([['ID','Price'],[1,10],[2,20]],'Details')
    b=book([['ID','Extra','Price'],[1,900,10],[2,800,20],[3,700,30]],'Details')
    a.create_sheet('Summary')['A1']=ArrayFormula(ref="A1:A2",text="=Details!B2:B3*2")
    return a,b
def value(w):
    return w['Summary']['A1'].value
def sig(v):
    return (getattr(v,'ref',None),getattr(v,'text',v))
h='=COUNTIFS(Details!B2:C2,">0",Details!B3:C3,"ok")'
s='=SUMIF(Details!C2:C3,"ok",Details!B2:B3)'
x='=_xlfn.MAXIFS(Details!B2:B3,Details!C2:C3,"ok")'
def formulas():
    return ['=COUNTIF(Details!B2:B3,">0")'+tail for tail in ('','+0*COUNTIF(Details!B2:B3,"<0")','+0*LEN("COUNTIF(")')]
class Core(unittest.TestCase):
    def test_no_touch(self):
        self.assertEqual(str(merge(*existing('plain'),'append').active.merged_cells),'')
    def test_protected(self):
        self.assertEqual(merge(*existing('value'),'append').active['C2'].value,99)
    def test_new(self):
        self.assertEqual(str(merge(*p.joined(),'append').active.merged_cells),'C2:D2')
    def test_vertical(self):
        self.assertEqual(value(merge(*p.cond(p.multi))),p.expand(p.multi))
    def test_columns(self):
        self.assertEqual(value(merge(*horizontal('=COLUMNS(Details!B2:C2)'),'append')),'=COLUMNS(Details!B2:D2)')
    def test_index(self):
        self.assertEqual(value(merge(*horizontal('=INDEX(Details!B2:C2,1,2)'),'append')),'=INDEX(Details!B2:D2,1,3)')
    def test_array_type(self):
        self.assertIsInstance(value(merge(*array(),'append')),ArrayFormula)
    def test_array_text(self):
        self.assertEqual(sig(value(merge(*array(),'append')))[1],"=Details!C2:C3*2")
    def consistent(self,i):
        before,after=[value(merge(*p.cond(formulas()[k]))) for k in (0,i)]
        print('equivalent',before,after)
        self.assertEqual('B2:B4' in before,'B2:B4' in after)
    def test_sibling(self): self.consistent(1)
    def test_literal(self): self.consistent(2)
class Gui(unittest.TestCase):
    setUpClass=classmethod(p.Gui.setUpClass.__func__)
    setUp,close_window,wait=p.Gui.setUp,p.Gui.close_window,p.Gui.wait
    create,pair,open_books=p.Gui.create,p.Gui.pair,p.Gui.open_books
    copy_right_cell,save=p.Gui.copy_right_cell,p.Gui.save
    select_from_right,rename=p.Gui.select_from_right,p.Gui.rename
    load,wins,saved,append=p.Gui.load,p.Gui.wins,p.Gui.saved,p.Gui.append
    def retained(self,kind,label):
        a,b=existing(kind)
        self.load(a,b)
        self.append()
        a.active.append([2,10,20,30])
        ws=self.saved("left",label,a)
        self.assertEqual(list(ws.values),list(a.active.values))
        return ws
    def test_overlap(self):
        self.assertEqual(str(self.retained('overlap','01-overlap').merged_cells),'C2:D2')
    def test_fill(self):
        self.assertEqual(self.retained('fill','02-fill')['C2'].fill.fgColor.rgb,'FFFF0000')
    def test_array(self):
        a,b=array()
        self.load(a,b)
        self.append()
        b.create_sheet("Summary")["A1"]=ArrayFormula(ref='A1:A2',text='=Details!C2:C3*2')
        self.assertEqual(sig(value(self.saved("left","03-array",b).parent)),sig(value(b)))
    def test_horizontal(self):
        a,b=horizontal(h)
        self.load(a,b)
        self.append()
        expected=h.replace(':C',':D')
        b.create_sheet('Summary')['A1']=expected
        self.assertEqual(value(self.saved('left','04-horizontal',b).parent),expected)
    def check(self,f,label):
        a,b=p.cond(f)
        self.load(a,b)
        self.wins()
        b.create_sheet('Summary')['A1']=p.expand(f)
        self.assertEqual(value(self.saved('left',label,b).parent),p.expand(f))
    def test_sumif(self): self.check(s,'05-sumif')
    def test_maxifs(self): self.check(x,'06-maxifs')
if __name__=="__main__":
    if "--samples" in sys.argv:
        sys.argv.remove("--samples")
        round4.samples=Path(tempfile.mkdtemp(prefix="samples10-"))
        print("samples",round4.samples,flush=True)
    unittest.main()
