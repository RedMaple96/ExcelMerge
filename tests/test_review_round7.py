"""第七轮独立验收。项目副本根目录运行 python3 -B /path/to/round7.py -v。
使用合成工作簿及 Qt 离屏窗口，--samples 可另存 6 组样本。保留附件脚本的相对位置。
公式列出常见等价写法。其他等价实现应通过重新核对引用与结果后调整断言。
"""
import sys,tempfile,unittest
from pathlib import Path
from unittest.mock import patch
from openpyxl.comments import Comment
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from PySide6.QtWidgets import QMessageBox
try:
    from . import test_review_round6 as p
except ImportError:  # unittest discover -s tests
    import test_review_round6 as p
try:
    from .member_grid import blank_target, cell_for
except ImportError:  # unittest discover -s tests
    from member_grid import blank_target, cell_for
book,merge,sheet,L,C,M=p.book,p.merge,p.sheet,p.L,p.C,p.M
load_workbook=p.load_workbook

def before():
    return ([["ID","Price"],[1,10],[2,20]],
            [["ID","Total","Price"],[1,"=C2*2",10],[2,"=C3*2",20]])

def middle():
    return ([["ID","Price","Qty"],[1,10,3]],
            [["ID","Price","Total","Qty"],[1,10,"=B2*D2",3]])

def dynamic(expr="=INDEX(B2:C2,1,D2)"):
    return ([["ID","A","Result","B","Pick"],[1,10,0,1,2]],
            [["ID","A","B","Pick","Result"],[1,10,1,2,expr]])

def cross(f):
    a,b=p.p.detail()
    a["Summary"]["A1"]=f
    return a,b

def add_col():
    a=book([["ID","Price","Total"],[1,10,"=Details!B2*2"]],"Details")
    a.create_sheet("Summary")["A1"]="=Details!B2"
    b=book([["ID","Extra","Price","Total"],[1,900,10,"=Details!C2*2"]],"Details")
    return a,b

def with_note(vertical):
    a,b=(p.rows if vertical else p.cols)()
    return blank_target(a,vertical),b

def norm(f):
    return f.replace("'","").replace(" ","")

class Core(unittest.TestCase):
    setUp,read=p.Core.setUp,p.Core.read

    def test_guarded_rows(self):
        """对照。目标独有 ID 9 的非空值必须保留。"""
        ws=self.read(merge(*p.rows())).active
        self.assertEqual(cell_for(ws,9,True).value,"KEEP9")

    def test_guarded_cols(self):
        """对照。Keep 列的原始字段不能被新增列的合并区清空。"""
        ws=self.read(merge(*p.cols())).active
        self.assertEqual(cell_for(ws,"Keep",False).value,"KEEP9")

    def test_note_col(self):
        """独有列内容为空但有批注和数字格式，不能并到 Extra 列。"""
        ws=self.read(merge(*with_note(False))).active
        cell=cell_for(ws,"Keep",False)
        self.assertEqual((getattr(cell.comment,"text",None),cell.number_format),("review owner","0.000"),str(ws.merged_cells))

    def test_blank_identity(self):
        """即使目标 ID 9 完全空白，ID 2 也不得与它合并。"""
        a,b=p.rows()
        a.active["B3"]=None
        ws=self.read(merge(a,b)).active
        for region in ws.merged_cells.ranges:
            self.assertEqual([ws.cell(i,1).value for i in range(region.min_row,region.max_row+1)],[2,3])

    def test_merge_beyond_header(self):
        """字段分离后合并区不能伸到最后一列表头以外。"""
        try:
            from .preserve_grid import cols
        except ImportError:
            from preserve_grid import cols
        a,b,_=cols(("A","Z","Name","Keep"))
        ws=self.read(merge(a,b)).active
        for region in ws.merged_cells.ranges:
            self.assertEqual([ws.cell(1,c).value for c in range(region.min_col,region.max_col+1)],["Extra","Name"])

    def test_cross_sum(self):
        """对照。插入明细后，跨表 SUM 每一项都要带上明细表名。"""
        f=self.read(merge(*p.summary()))["Summary"]["A1"].value
        self.assertIn(norm(f),("=SUM(Details!B2,Details!B4)","=SUM(Details!B2:B4)","=Details!B2+Details!B4"))

    def test_cross_rows(self):
        """跨表 ROWS 只能有一个数组参数，不能变成两个位置参数。"""
        f=self.read(merge(*cross("=ROWS(Details!B2:B3)")))["Summary"]["A1"].value
        self.assertIn(norm(f),("=ROWS(Details!B2)+ROWS(Details!B4)","=ROWS(Details!B2:B4)","=ROWS(Details!B2:B3)","=ROWS(Details!B2:B2)+ROWS(Details!B4:B4)"))

    def test_cross_index(self):
        """跨表 INDEX 的第二条原记录移动后，不能把 B4 填入行号参数。"""
        f=self.read(merge(*cross("=INDEX(Details!B2:B3,2,1)")))["Summary"]["A1"].value
        self.assertIn(norm(f),("=Details!B4","=INDEX(Details!B2:B4,3,1)","=INDEX(Details!B4,1,1)","=INDEX(Details!B2:B4,2,1)"))

    def test_countif_qualified(self):
        """本表中写明表名的 COUNTIF，重排后也必须保留合法参数。"""
        f=self.read(merge(*p.disjoint('=COUNTIF(Data!B2:C2,">0")'))).active["C2"].value
        clean=norm(f).replace("Data!","")
        expect='COUNTIF(B2,">0")+COUNTIF(D2,">0")'
        self.assertIn(clean,("="+expect,"=("+expect+")"),f)

    def test_countif_plain(self):
        """对照。与上例字段相同，省略本表表名。"""
        f=self.read(merge(*p.disjoint('=COUNTIF(B2:C2,">0")'))).active["C2"].value
        expr='COUNTIF(B2,">0")+COUNTIF(D2,">0")'
        self.assertIn(f,("="+expr,"=("+expr+")"))

    def test_pick_fixed(self):
        """动态 INDEX 选择位置使用绝对引用时，仍须移动到对应字段。"""
        a,b=dynamic("=INDEX(B2:C2,1,$D$2)")
        f=self.read(merge(a,b)).active["C2"].value
        self.assertEqual(f,"=CHOOSE($E$2,B2,D2)")

    def test_pick_same(self):
        """对照。动态 INDEX 位置取自未移动的主键列。"""
        a,b=dynamic("=INDEX(B2:C2,1,A2)")
        self.assertEqual(self.read(merge(a,b)).active["C2"].value,"=CHOOSE(A2,B2,D2)")

    def test_pick_row(self):
        """列序不变但主键顺序相反，动态选择参数须与输入一起移到第 3 行。"""
        h=["ID","A","B","Pick","Result"]
        a=[h,[2,30,40,1,0],[1,10,20,2,0]]
        b=[h,[1,10,20,2,"=INDEX(B2:C2,1,D2)"],[2,30,40,1,0]]
        f=self.read(merge(a,b)).active["E3"].value
        self.assertIn(f,("=INDEX(B3:C3,1,D3)","=CHOOSE(D3,B3,C3)"))

    def test_named_insert(self):
        """插入明细后，工作簿名称要跟随被引用的原记录。"""
        a,b=cross("=CurrentValue")
        a.defined_names.add(DefinedName("CurrentValue",attr_text="'Details'!$B$3"))
        wb=self.read(merge(a,b))
        self.assertEqual(list(wb.defined_names["CurrentValue"].destinations),[("Details","$B$4")])

    def test_validation_insert(self):
        """插入明细后，数据验证不能继续读取错误的记录。"""
        a,b=p.p.detail()
        dv=DataValidation(type="list",formula1="'Details'!$B$3:$B$3")
        a["Summary"].add_data_validation(dv)
        dv.add("C1")
        f=self.read(merge(a,b))["Summary"].data_validations.dataValidation[0].formula1
        self.assertIn(norm(f),("Details!$B$4:$B$4","Details!$B$4"))

    def test_cross_array_delete(self):
        """删除被引用表的前一行，保留汇总表中的数组对象和输出范围。"""
        a=book([["ID","v"],[1,10],[2,20],[3,90]],"Details")
        a.create_sheet("Summary")["A1"]=ArrayFormula(ref="A1:A2",text="=Details!B3:B4*2")
        M.delete_row(sheet(a),1)
        v=self.read(a)["Summary"]["A1"].value
        self.assertEqual((type(v).__name__,getattr(v,"ref",None),getattr(v,"text",v)),
                         ("ArrayFormula","A1:A2","=Details!B2:B3*2"))

    def test_insert_qualified_bulk(self):
        """对照。整表差异右覆盖，显式同表和跨表引用应随插列移动。"""
        w=self.read(merge(*add_col()))
        self.assertEqual((norm(w["Details"]["D2"].value),norm(w["Summary"]["A1"].value)),
                         ("=Details!C2*2","=Details!C2"))


class Gui(unittest.TestCase):
    setUpClass=classmethod(p.Gui.setUpClass.__func__)
    setUp,close_window,wait=p.Gui.setUp,p.Gui.close_window,p.Gui.wait
    create,pair,open_books=p.Gui.create,p.Gui.pair,p.Gui.open_books
    copy_right_cell,save=p.Gui.copy_right_cell,p.Gui.save
    select_from_right,rename=p.Gui.select_from_right,p.Gui.rename
    load,wins,saved=p.Gui.load,p.Gui.wins,p.Gui.saved
    delete_data=p.Gui.delete_data

    def from_right(self,i):
        self.assertEqual(self.w.diff_result.aligned_cols[i].status,"right_only")
        self.select_from_right([(1,i)],self.w._ctx_copy_column)

    def test_insert_before(self):
        """右键插入 Total 到 Price 之前，不允许 Total 引用自身。"""
        a,b=before()
        self.load(a,b)
        self.from_right(1)
        ws=self.saved("left","01-before",book(b))
        self.assertEqual(list(ws.values),list(book(b).active.values))

    def test_insert_middle(self):
        """右键将 Total 插到 Price 与 Qty 中间，应引用右移后的 Qty。"""
        a,b=middle()
        self.load(a,b)
        self.from_right(2)
        ws=self.saved("left","02-middle",book(b))
        self.assertEqual(ws["C2"].value,"=B2*D2",list(ws.values))

    def test_before_bulk(self):
        """对照。把同一 Total 列放在 Price 前面，改用批量右覆盖。"""
        a,b=before()
        self.load(a,b)
        self.wins()
        self.assertEqual(list(self.saved().values),list(book(b).active.values))

    def test_insert_last(self):
        """对照。右键插入 Total 到 Price 后面，同时 ID 顺序相反。"""
        self.load(*p.added_column())
        self.from_right(2)
        ws=self.saved()
        self.assertEqual(list(ws.values)[1:],[(2,50,"=B2*2"),(1,10,"=B3*2")])

    def test_insert_cross_manual(self):
        """右键只插入 Extra 一列，汇总与明细本页中的带表名引用都应移动。"""
        self.load(*add_col())
        self.from_right(1)
        expected=add_col()[1]
        expected.create_sheet("Summary")["A1"]="=Details!C2"
        wb=self.saved("left","03-qualified",expected).parent
        self.assertEqual((norm(wb["Details"]["D2"].value),norm(wb["Summary"]["A1"].value)),
                         ("=Details!C2*2","=Details!C2"))

    def test_dynamic_selector(self):
        """右覆盖后选择字段 Pick 从 D 移至 E，动态函数不能用 B 字段当作位置。"""
        a,b=dynamic()
        self.load(a,b)
        self.wins()
        expected=book(a)
        expected.active["C2"]="=CHOOSE(E2,B2,D2)"
        ws=self.saved("left","04-selector",expected)
        self.assertEqual(ws["C2"].value,"=CHOOSE(E2,B2,D2)",list(ws.values))

    def test_comment_in_blank(self):
        """ID 9 单元格只有批注与数字格式，也不能被 ID 2 的合并区覆盖。"""
        self.load(*with_note(True))
        self.assertEqual(self.w.left_wb.active["B3"].comment.text,"review owner")
        self.wins()
        expected=blank_target(book([["ID","Name"],[1,"one"],[2,"joined"],[9,None],[3,None]]),True)
        ws=self.saved("left","05-note",expected)
        cell=cell_for(ws,9,True)
        self.assertEqual((getattr(cell.comment,"text",None),cell.number_format),("review owner","0.000"),str(ws.merged_cells))

    def test_qualified_countif(self):
        """跨表 COUNTIF 被插入的明细分隔，不能把额外地址当成第三个参数。"""
        self.load(*cross('=COUNTIF(Details!B2:B3,">0")'))
        self.wins()
        expected=p.p.detail()[1]
        f='=COUNTIF(Details!B2,">0")+COUNTIF(Details!B4,">0")'
        expected.create_sheet("Summary")["A1"]=f
        ws=self.saved("left","06-countif",expected)
        got=norm(ws.parent["Summary"]["A1"].value)
        self.assertIn(got,(f,"=("+f[1:]+")",'=COUNTIF(Details!B2:B4,">0")'))

    def test_manual_row_cross(self):
        """对照。右键插入明细行后，汇总表中的单格引用跟随 ID 3。"""
        self.load(*p.p.detail())
        self.select_from_right([(2,0)],self.w._ctx_copy_row)
        ws=self.saved()
        self.assertEqual(norm(ws.parent["Summary"]["A1"].value),"=Details!B4")

    def test_manual_row_qualified(self):
        """手动插行时，本表内显式写了工作表名的公式也必须同步。"""
        a,b=p.p.detail()
        a.active["C1"]="Total"
        a.active["C3"]="=Details!B3*2"
        self.load(a,b)
        self.select_from_right([(2,0)],self.w._ctx_copy_row)
        ws=self.saved()
        self.assertEqual((ws["A4"].value,norm(ws["C4"].value)),(3,"=Details!B4*2"))

    def test_manual_row_array(self):
        """右键插入数组上方的行，数组对象与结果范围应一起移动。"""
        a=book([["ID","n","v"],[1,10,None],[3,30,None],[4,40,None]])
        a.active["C3"]=ArrayFormula(ref="C3:C4",text="=B3:B4*2")
        b=book([["ID","n","v"],[1,10,None],[2,20,None],[3,30,None],[4,40,None]])
        self.load(a,b)
        self.assertEqual(self.w.diff_result.aligned_rows[2].status,"right_only")
        self.select_from_right([(2,0)],self.w._ctx_copy_row)
        ws=self.saved()
        v=ws["C4"].value
        self.assertEqual((type(v).__name__,getattr(v,"ref",None),getattr(v,"text",v)),
                         ("ArrayFormula","C4:C5","=B4:B5*2"))

    def test_delete_chinese_prefix(self):
        """只有 旧Data 被引用时，不应误拦未被引用的 Data。"""
        a=book([["=旧Data!A1"]],"Summary")
        a.create_sheet("Data")["A1"]=20
        a.create_sheet("旧Data")["A1"]=40
        wb=self.delete_data(a)
        self.assertNotIn("Data",wb.sheetnames)
        self.assertEqual(wb["旧Data"]["A1"].value,40)

    def test_delete_ascii_prefix(self):
        """对照。只有 OldData 被引用时，允许删除未被使用的 Data。"""
        a=book([["=OldData!A1"]],"Summary")
        a.create_sheet("Data")["A1"]=20
        a.create_sheet("OldData")["A1"]=40
        self.assertNotIn("Data",self.delete_data(a).sheetnames)

    def test_delete_3d(self):
        """删除三维引用的起始页时，需阻止或更新引用，不能残留旧表名。"""
        a=book([["=SUM(Data:End!A1)"]],"Summary")
        for i,name in enumerate(["Data","Mid","End"]):
            a.create_sheet(name)["A1"]=10+i
        wb=self.delete_data(a)
        if "Data" not in wb.sheetnames:
            self.assertNotIn("Data:",str(wb["Summary"]["A1"].value),wb.sheetnames)

if __name__=="__main__":
    if "--samples" in sys.argv:
        sys.argv.remove("--samples")
        p.p.p.samples=Path(tempfile.mkdtemp(prefix="ExcelMerge-7-samples-"))
        print("samples",p.p.p.samples,flush=True)
    unittest.main()
