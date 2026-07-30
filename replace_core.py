from openpyxl import load_workbook
from pathlib import Path

base=Path(r'C:\Users\Administrator\Documents\上线前确认清单')
src=base/'系统上线前业务功能核验清单_已优化.xlsx'
dst=base/'系统上线前业务功能核验清单_优化完成版.xlsx'
w=load_workbook(src)
before=list(w.sheetnames)
old={'核心流程核验','核心流程汇总','核心业务流程核验','核心流程核验V2','真实业务流程核验旧版'}
deleted=[]
for n in list(w.sheetnames):
    if n in old:
        del w[n]; deleted.append(n)
required=['使用说明','核验统计','上线准入检查','业务功能核验','核心业务场景总览','真实业务流程核验','流程分支与特殊场景','角色权限核验','接口功能核验','打印报表核验','待确认事项','问题整改跟踪']
for n in list(w.sheetnames):
    if n not in required:
        # Remove empty or generation-only worksheets; none of the remaining sheets are needed.
        if w[n].max_row<=3 or n not in required:
            del w[n]; deleted.append(n)
for n in required:
    if n not in w.sheetnames:
        raise RuntimeError('missing required sheet: '+n)
w._sheets=[w[n] for n in required]

# Repair formula references so statistics only uses the three formal sheets.
fixed=0
for ws in w.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value,str) and c.value.startswith('='):
                oldv=c.value
                v=oldv.replace('核心流程核验','真实业务流程核验').replace('核心流程汇总','核心业务场景总览')
                if v!=oldv: c.value=v; fixed+=1

# Remove any formula text that points to deleted sheets or REF errors.
bad=[]
for ws in w.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value,str) and ('#REF!' in c.value or any(('!'+x) in c.value for x in ['核心流程核验','核心流程汇总'])):
                bad.append((ws.title,c.coordinate,c.value))
if bad: raise RuntimeError('bad refs remain: '+repr(bad[:10]))

# Recalculate cached values when opened by Excel.
w.calculation.fullCalcOnLoad=True; w.calculation.forceFullCalc=True; w.calculation.calcMode='auto'
w.save(dst)
print('BEFORE',before)
print('DELETED',deleted)
print('FINAL',w.sheetnames)
print('FIXED',fixed)
print('OUTPUT',dst)
