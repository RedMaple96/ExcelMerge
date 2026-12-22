"""考察插入带合并区的记录时，目标内应保留的非空值能否在存盘重读后完整找回。
只核对值与主键/字段，未重建跨行列合并区不单独记错。"""
from itertools import permutations
from collections import Counter
from tempfile import TemporaryDirectory
from pathlib import Path
try:
    from .test_review_round5 import book, merge, L, load_workbook
except ImportError:  # unittest discover -s tests
    from test_review_round5 import book, merge, L, load_workbook

def rows(order):
    values={1:"one",3:None,4:"four",9:"KEEP9"}
    header=["ID","Name"]
    left=book([header]+[[key,values[key]] for key in order])
    right=book([header,[1,"one"],[2,"joined"],[3,None],[4,"four"]])
    right.active.merge_cells("B3:B4")
    return left,right,{**values,2:"joined"}

def cols(order):
    values={"ID":1,"A":"one","Name":None,"Z":"four","Keep":"KEEP9","Spare":"KEEP10"}
    header=["ID",*order,"Spare"]
    left=book([header,[values[key] for key in header]])
    right=book([["ID","A","Extra","Name","Z"],[1,"one","joined",None,"four"]])
    right.active.merge_cells("C2:D2")
    return left,right,{**values,"Extra":"joined"}

def main():
    problems=total=cleared=unique=extra=0
    with TemporaryDirectory() as folder:
        path=Path(folder)/"out.xlsx"
        for make,keys in [(rows,[1,3,4,9]),(cols,["A","Name","Z","Keep"])]:
            for direction in ("right","left"):
                stats=Counter()
                for order in permutations(keys):
                    target,source,expected=make(order)
                    wb=merge(target,source,direction)
                    L.save_workbook(wb,str(path))
                    saved=load_workbook(path)
                    ws=saved.active
                    data=list(ws.values)
                    pairs=data[1:] if make==rows else list(zip(*data))
                    effective=[item for item in pairs if item!=(None,None)]
                    blank_extend=len(pairs)-len(effective)
                    extra+=int(blank_extend>0)
                    actual=dict(effective)
                    lost=[(k,v) for k,v in expected.items() if v is not None and k in actual and actual[k] is None]
                    lost_target_only=any(v in ("KEEP9","KEEP10") for _,v in lost)
                    correct=actual==expected and len(effective)==len(expected)
                    print("case",make.__name__,direction,order,"saved",pairs,"merge",str(ws.merged_cells),"lost",lost,"ok",correct)
                    stats.update(n=1,correct=int(correct),cleared=int(bool(lost)),target_only_cleared=int(lost_target_only),extended_blank=int(blank_extend>0))
                    total+=1
                    problems+=int(not correct)
                    cleared+=int(bool(lost))
                    unique+=int(lost_target_only)
                    saved.close()
                print("RESULT",make.__name__,direction,dict(stats))
    print("TOTAL",total,"correct",total-problems,"failed",problems,"cleared",cleared,"target_only_cleared",unique,"extended_blank",extra)
    return int(problems>0)
if __name__=="__main__":
    raise SystemExit(main())
