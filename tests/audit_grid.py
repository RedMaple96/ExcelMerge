"""仅检查受支持的公式参数结构，输出各模式的原文，不将合法的等价写法强制判错。"""
try:
    from .audit_core import book,merge
except ImportError:
    from audit_core import book,merge
from openpyxl.formula.tokenizer import Tokenizer
from collections import Counter
from openpyxl import load_workbook
from io import BytesIO
def arity(f):
    stack=[]
    calls=[]
    for t in Tokenizer(f).items:
        if t.type=='FUNC':
            if t.subtype=='OPEN':stack.append([t.value[:-1].upper(),1])
            else:calls.append(stack.pop())
        elif t.type=='SEP' and t.subtype=='ARG' and stack:stack[-1][1]+=1
    return calls
specs={'SUM':('R',255),'COUNTIF':('R,">0"',2),'COUNTIFS':('R,">0"',2),'SUMIF':('R,">0",R',3),'SUMIFS':('R,R,">0"',3),'AVERAGEIF':('R,">0",R',3),'AVERAGEIFS':('R,R,">0"',3),'ROWS':('R',1),'COLUMNS':('R',1),'INDEX':('R,1,2',4),'MATCH':('3,R,0',3),'VLOOKUP':('2,R,2,FALSE',4),'HLOOKUP':('2,R,2,FALSE',4),'IFERROR':('R,0',2),'LARGE':('R,1',2),'SMALL':('R,1',2),'RANK':('3,R,0',3),'CORREL':('R,R',2),'SUMPRODUCT':('R,R',255),'MEDIAN':('R',255)}
def run():
    stats=Counter()
    broken=Counter()
    for mode in ('right','left','append'):
        for scope in ('local','cross'):
            a=book([['ID','A','B'],[1,2,3],[2,4,5]],'Details')
            b=book([['ID','A','EX','B'],[1,2,99,3],[2,4,98,5],[3,6,97,7]],'Details')
            if scope=='cross':a.create_sheet('Summary')
            else:
                a.active['D1']='Report'
                b.active['E1']='Report'
            # Local tests only use append, keeping destination formulas.
            if scope=='local' and mode!='append':continue
            for i,(name,(args,limit)) in enumerate(specs.items(),2):
                area='B2:C3' if name in ('VLOOKUP','HLOOKUP','ROWS','CORREL','SUMPRODUCT') else 'B2:C2'
                ref=('Details!' if scope=='cross' else '')+area
                f='='+name+'('+args.replace('R',ref)+')'
                if scope=='cross':a['Summary'].cell(i,1,f)
                else:a.active.cell(2,i+2,f)
            out=merge(a,b,mode)
            buf=BytesIO()
            out.save(buf)
            buf.seek(0)
            w=load_workbook(buf)
            for i,(name,(_,limit)) in enumerate(specs.items(),2):
                f=w['Summary'].cell(i,1).value if scope=='cross' else w.active.cell(2,i+3).value
                calls=arity(f)
                bad=any(n==name and k>limit and (name!='COUNTIFS' or k%2) and (name not in ('SUMIFS','AVERAGEIFS') or k%2==0) for n,k in calls)
                stats[mode+'-'+scope]+=1
                if bad:broken[mode+'-'+scope]+=1
                print(mode,scope,name,f,calls,'INVALID' if bad else 'unchecked')
    print('TOTAL',dict(stats),'invalid',dict(broken))
    return bool(broken)
if __name__=='__main__':raise SystemExit(int(run()))
