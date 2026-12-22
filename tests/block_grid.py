"""横向和纵向各插入一块。让完整合并区前后同时出现其他新增项。
保存后按 ID 或字段名核对值、精确合并区、原始批注及数字格式。"""
from collections import Counter,defaultdict
from itertools import product
from tempfile import TemporaryDirectory
from pathlib import Path
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter
try:
    from .test_review_round7 import book, merge, L, load_workbook
except ImportError:  # unittest discover -s tests
    from test_review_round7 import book, merge, L, load_workbook

def layout(axis,before,after,kind):
    keys=[*(f"Before{i}" for i in range(before)),"First","Second",*(f"After{i}" for i in range(after))]
    values=[*(100+i for i in range(before)),"joined",None,*(200+i for i in range(after))]
    last=None if kind=="note" else 900
    if axis=="row":
        dst=book([["ID","Name"],["Head","one"],["Tail",last]])
        src=book([["ID","Name"],["Head","one"],*[[k,v] for k,v in zip(keys,values)],["Tail",last]])
        ref=f"B{before+3}:B{before+4}"
        ends=[dst.active["B3"],src.active.cell(len(keys)+3,2)]
    else:
        dst=book([["ID","Tail"],[1,last]])
        src=book([["ID",*keys,"Tail"],[1,*values,last]])
        ref=f"{get_column_letter(before+2)}2:{get_column_letter(before+3)}2"
        ends=[dst.active["B2"],src.active.cell(2,len(keys)+2)]
    src.active.merge_cells(ref)
    for c in ends:
        c.comment=Comment("preserve me","QA")
        c.number_format="0.000"
    return dst,src

def snapshot(ws,axis):
    cell=ws.cell(next(c.row for c in ws["A"] if c.value=="Tail"),2) if axis=="row" else ws.cell(2,next(c.column for c in ws[1] if c.value=="Tail"))
    return (list(ws.values),sorted(str(x) for x in ws.merged_cells.ranges),getattr(cell.comment,"text",None),cell.number_format)

def main():
    counts=defaultdict(Counter)
    with TemporaryDirectory() as folder:
        root=Path(folder)
        for axis,side,before,after,kind in product(("row","col"),("right","left"),range(4),range(3),("note","number")):
            a,b=layout(axis,before,after,kind)
            a.save(root/"dst.xlsx")
            b.save(root/"src.xlsx")
            a,b=(load_workbook(root/f"{n}.xlsx") for n in ("dst","src"))
            want=snapshot(b.active,axis)
            assert snapshot(a.active,axis)[2:]==want[2:]==("preserve me","0.000")
            wb=merge(a,b,side)
            L.save_workbook(wb,str(root/"out.xlsx"))
            saved=load_workbook(root/"out.xlsx")
            got=snapshot(saved.active,axis)
            ok=got==want
            changed=[(i,x,y) for i,(x,y) in enumerate(zip(want,got)) if x!=y]
            print(axis,side,before,after,kind,"ok",ok,"changed",changed)
            counts[axis,before].update(n=1,correct=int(ok),merge_error=int(got[1]!=want[1]),
                      comment_lost=int(got[2]!=want[2]),format_lost=int(got[3]!=want[3]),
                      value_900_lost=int(kind=="number" and all(900 not in r for r in got[0])))
            saved.close()
    for k,v in sorted(counts.items()):
        print("RESULT",*k,dict(v))
    totals=sum(counts.values(),Counter())
    print("TOTAL",dict(totals))
    return int(totals["correct"]!=totals["n"])
if __name__=="__main__":
    raise SystemExit(main())
