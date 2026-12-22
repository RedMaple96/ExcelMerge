"""第九轮。项目副本根目录运行，保留同目录历史脚本。公式断言给出一种参考写法，等价修复须复核。"""
import sys,tempfile,unittest
from pathlib import Path
from unittest.mock import patch
from PySide6.QtWidgets import QMessageBox
from openpyxl.workbook.defined_name import DefinedName
try:
    from . import test_review_round8 as p
    from . import test_review_round4 as round4
except ImportError:  # unittest discover -s tests
    import test_review_round8 as p
    import test_review_round4 as round4
book,merge=p.book,p.merge
def dep():
    return ([["ID","Base"],[1,100],[2,200]],[["ID","Extra","Total","Base"],[1,10,"=B2*2",100],[2,20,"=B3*2",200]])
def mixed():
    return ([["ID","Price","Obsolete","Qty","Fee"],[1,10,999,3,90]],[["ID","Total","Price","Qty","Fee"],[1,"=C2*D2",10,3,90]])
def joined():
    a=book([["ID","Base"],[1,10]])
    b=book([["ID","Base","A","B"],[1,10,"joined",None],[2,20,3,4]])
    b.active.merge_cells("C2:D2")
    return a,b
def refs():
    a,b=p.p.add_col()
    b.active.append([2,800,20,"=Details!C3*2"])
    a.defined_names.add(DefinedName("PriceRef",attr_text="'Details'!$B$2"))
    return a,b
multi='=COUNTIFS(Details!B2:B3,">0",Details!C2:C3,"ok")'
sumif='=SUMIFS(Details!B2:B3,Details!C2:C3,"ok")'
def cond(f):
    a,b=p.p.cross(f)
    for w in a,b:
        w.active["C1"]="State"
        for i in range(2,w.active.max_row+1): w.active.cell(i,3,"ok")
    return a,b
def expand(f):
    return f.replace(":B3",":B4").replace(":C3",":C4")
def collision(v=1):
    return ([['ID','Price','Qty'],[2,20,4],[1,10,3]],
            [['ID','A','B','Price','Qty'],[2,8,7,20,4],[1,v,3,10,3],[3,3,9,30,5]])
class Core(unittest.TestCase):
    def test_header(self):
        a,b=collision()
        self.assertEqual(p.C._select_header_row(p.sheet(book(a)),p.sheet(book(b))),0)
    def test_control(self):
        a,b=collision(700)
        self.assertEqual(list(merge(book(a),book(b),'append').active.values),list(book(b).active.values))
    def test_append_name(self):
        self.assertEqual(list(merge(*refs(),"append").defined_names["PriceRef"].destinations),[("Details","$C$2")])
    def test_append_local(self):
        a,b=refs()
        a.active["C2"]="=B2*2"
        self.assertEqual(merge(a,b,"append").active["D2"].value,"=C2*2")
    def test_append_qualified(self):
        self.assertEqual(merge(*refs(),"append").active["D2"].value,"=Details!C2*2")
    def test_append_validation(self):
        a,b=refs()
        p.add_dv(a,"'Details'!$B$2")
        self.assertEqual(merge(a,b,"append")["Summary"].data_validations.dataValidation[0].formula1,"'Details'!$C$2")
    def test_cover_refs(self):
        w=merge(*refs())
        self.assertEqual(w["Summary"]["A1"].value,"=Details!C2")
        self.assertEqual(list(w.defined_names["PriceRef"].destinations),[("Details","$C$2")])
    def test_single_condition(self):
        f='=COUNTIFS(Details!B2:B3,">0")'
        self.assertEqual(merge(*cond(f))["Summary"]["A1"].value,expand(f))
    def test_nested(self):
        f='=COUNTIF(Details!B2:B3,COUNTIF(Details!C2:C3,"ok"))'
        self.assertEqual(merge(*cond(f))["Summary"]["A1"].value,expand(f))
    def test_cover_merge(self):
        self.assertEqual(str(merge(*joined()).active.merged_cells),"C2:D2")
class Gui(unittest.TestCase):
    setUpClass=classmethod(p.Gui.setUpClass.__func__)
    setUp,close_window,wait=p.Gui.setUp,p.Gui.close_window,p.Gui.wait
    create,pair,open_books=p.Gui.create,p.Gui.pair,p.Gui.open_books
    copy_right_cell,save=p.Gui.copy_right_cell,p.Gui.save
    select_from_right,rename=p.Gui.select_from_right,p.Gui.rename
    load,wins,saved,copy_new=p.Gui.load,p.Gui.wins,p.Gui.saved,p.Gui.copy_new
    def append(self):
        with patch.object(QMessageBox,"question",return_value=QMessageBox.Yes):
            self.w.merge_append()
        self.wait()
    def both(self):
        idx=[i for i,c in enumerate(self.w.diff_result.aligned_cols) if c.status!="same"]
        self.assertEqual(idx,[1,3])
        self.select_from_right([(1,i) for i in idx],self.w._ctx_copy_column)
    def test_duplicate(self):
        a,b=collision()
        self.load(a,b)
        self.append()
        self.assertEqual(list(self.saved("left","07-duplicate",book(b)).values),list(book(b).active.values))
    def test_dep(self):
        a,b=dep()
        self.load(a,b)
        self.copy_new()
        self.assertEqual(list(self.saved("left","01-dep",book(b)).values),list(book(b).active.values))
    def test_bulk_dep(self):
        a,b=dep()
        self.load(a,b)
        self.wins()
        self.assertEqual(list(self.saved().values),list(book(b).active.values))
    def test_reverse(self):
        a,b=dep()
        b=[["ID","Total","Extra","Base"],[1,"=C2*2",10,100],[2,"=C3*2",20,200]]
        self.load(a,b)
        self.copy_new()
        self.assertEqual(list(self.saved().values),list(book(b).active.values))
    def test_mixed(self):
        a,b=mixed()
        self.load(a,b)
        self.both()
        self.assertEqual(list(self.saved("left","02-mixed",book(b)).values),list(book(b).active.values))
    def test_join(self):
        a,b=joined()
        self.load(a,b)
        self.append()
        ws=self.saved("left","03-join",b)
        self.assertEqual(list(ws.values),list(b.active.values))
        self.assertEqual(str(ws.merged_cells),"C2:D2")
    def test_ref(self):
        a,b=refs()
        self.load(a,b)
        self.append()
        b.create_sheet("Summary")["A1"]="=Details!C2"
        b.defined_names.add(DefinedName("PriceRef",attr_text="'Details'!$C$2"))
        ws=self.saved("left","04-ref",b)
        self.assertEqual(ws["C2"].value,10)
        self.assertEqual(ws.parent["Summary"]["A1"].value,"=Details!C2")
    def check_cond(self,f,label):
        a,b=cond(f)
        self.load(a,b)
        self.wins()
        b.create_sheet("Summary")["A1"]=expand(f)
        self.assertEqual(self.saved("left",label,b).parent["Summary"]["A1"].value,expand(f))
    def test_countifs(self):
        self.check_cond(multi,"05-countifs")
    def test_sumifs(self):
        self.check_cond(sumif,"06-sumifs")
if __name__=="__main__":
    if "--samples" in sys.argv:
        sys.argv.remove("--samples")
        round4.samples=Path(tempfile.mkdtemp(prefix="ExcelMerge-9-samples-"))
        print("samples",round4.samples,flush=True)
    unittest.main()
