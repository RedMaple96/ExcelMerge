"""复用第六轮 96 种布局，检查合并成员与空白单元格的批注、数字格式。
源表的合并成员分别是 ID 2、3 或列 Extra、Name。仅检查已生成的区域必须对应正确成员。
"""
from itertools import permutations
from collections import Counter
from tempfile import TemporaryDirectory
from pathlib import Path
from openpyxl.comments import Comment
try:
    from .preserve_grid import rows, cols
except ImportError:  # unittest discover -s tests
    from preserve_grid import rows, cols
try:
    from .test_review_round6 import L, merge, load_workbook
except ImportError:  # unittest discover -s tests
    from test_review_round6 import L, merge, load_workbook

def cell_for(ws,key,vertical):
    if vertical:
        r=next(c.row for c in ws["A"] if c.value==key)
        return ws.cell(r,2)
    c=next(c.column for c in ws[1] if c.value==key)
    return ws.cell(2,c)

def blank_target(target,vertical):
    c=cell_for(target.active,9 if vertical else "Keep",vertical)
    c.value=None
    c.comment=Comment("review owner","QA")
    c.number_format="0.000"
    return target

def inspect(ws,vertical):
    c=cell_for(ws,9 if vertical else "Keep",vertical)
    comment=getattr(c.comment,"text",None)
    members=[]
    for region in sorted(ws.merged_cells.ranges,key=str):
        if vertical:
            members.append([ws.cell(i,1).value for i in range(region.min_row,region.max_row+1)])
        else:
            members.append([ws.cell(1,i).value for i in range(region.min_col,region.max_col+1)])
    expected=[2,3] if vertical else ["Extra","Name"]
    wrong=any(item!=expected for item in members)
    return members,wrong,comment!="review owner",c.number_format!="0.000"

def main():
    total=Counter()
    with TemporaryDirectory() as folder:
        path=Path(folder)/"roundtrip.xlsx"
        for make,keys in [(rows,[1,3,4,9]),(cols,["A","Name","Z","Keep"])]:
            for side in ("right","left"):
                group=Counter()
                for order in permutations(keys):
                    a,b,_=make(order)
                    vertical=make==rows
                    blank_target(a,vertical).save(path)
                    a=load_workbook(path)
                    assert inspect(a.active,vertical)[2:]==(False,False)
                    wb=merge(a,b,side)
                    L.save_workbook(wb,str(path))
                    saved=load_workbook(path)
                    members,wrong,lost,fmt=inspect(saved.active,vertical)
                    print(make.__name__,side,order,"merged",members,"wrong",wrong,"comment_lost",lost,"format_lost",fmt)
                    group.update(n=1,wrong_members=int(wrong),comment_lost=int(lost),format_lost=int(fmt),failed=int(wrong or lost or fmt))
                    saved.close()
                print("RESULT",make.__name__,side,dict(group))
                total.update(group)
    print("TOTAL",dict(total))
    return int(total["failed"]>0)

if __name__=="__main__":
    raise SystemExit(main())
