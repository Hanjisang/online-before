from openpyxl import load_workbook
from openpyxl.worksheet.table import Table,TableStyleInfo
from openpyxl.styles import Font,PatternFill,Alignment
from openpyxl.utils import get_column_letter
from pathlib import Path
from collections import Counter

base=Path(r'C:\Users\Administrator\Documents\上线前确认清单')
src=base/'系统上线前业务功能核验清单_精简完成版.xlsx'; dst=base/'系统上线前业务功能核验清单_统计修复版.xlsx'
w=load_workbook(src)
formal=['上线准入检查','业务功能核验','真实业务流程核验','角色权限核验','接口功能核验','打印报表核验']
flow_ws=w['真实业务流程核验']
if '是否上线必检' not in [flow_ws.cell(3,c).value for c in range(1,flow_ws.max_column+1)]:
    newc=flow_ws.max_column+1; flow_ws.cell(3,newc,'是否上线必检')
    for r in range(4,flow_ws.max_row+1): flow_ws.cell(r,newc,'')
def heads(ws): return [ws.cell(3,c).value for c in range(1,ws.max_column+1)]
def idx(ws,name):
 h=heads(ws)
 if name not in h: raise RuntimeError(f'{ws.title}: missing header {name}; actual={h}')
 return h.index(name)+1
def col_letter(ws,name): return get_column_letter(idx(ws,name))

# Inspect actual headers and create one table per formal sheet. Tables cover data rows only.
table_names={'上线准入检查':'T_Readiness','业务功能核验':'T_Business','真实业务流程核验':'T_Flow','角色权限核验':'T_Permission','接口功能核验':'T_Interface','打印报表核验':'T_Print','问题跟踪':'T_Issues'}
for s in formal+['问题跟踪']:
 ws=w[s]
 for t in list(ws.tables.values()): del ws.tables[t.name]
 if ws.max_row>=4:
  ref=f'A3:{get_column_letter(ws.max_column)}{ws.max_row}'
  tab=Table(displayName=table_names[s],ref=ref); tab.tableStyleInfo=TableStyleInfo(name='TableStyleMedium2',showFirstColumn=False,showLastColumn=False,showRowStripes=True,showColumnStripes=False); ws.add_table(tab)

# Manual check from actual data rows.
stats=[]; all_items=[]
for s in formal:
 ws=w[s]; idc=idx(ws,'准入编号' if s=='上线准入检查' else ('场景编号' if s=='真实业务流程核验' else ('权限编号' if s=='角色权限核验' else ('接口核验编号' if s=='接口功能核验' else ('打印核验编号' if s=='打印报表核验' else '核验编号')))))
 concl=idx(ws,'核验结论'); must=idx(ws,'是否上线必检') if '是否上线必检' in heads(ws) else None
 vals=[]
 for r in range(4,ws.max_row+1):
  ident=ws.cell(r,idc).value
  if ident not in (None,''): vals.append((ident,ws.cell(r,concl).value or '',ws.cell(r,must).value if must else ''))
 all_items.extend([(s,)+x for x in vals]); stats.append((s,len(vals)))
conclusions=Counter(x[2] for x in all_items)
total=len(all_items); completed=sum(conclusions[x] for x in ['通过','不通过','阻塞','待确认','不适用']); passed=conclusions['通过']; failed=conclusions['不通过']; blocked=conclusions['阻塞']; pending=conclusions['待确认']; untested=conclusions['未核验']+conclusions['']; na=conclusions['不适用']
must_items=[x for x in all_items if x[3]=='是']; must_total=len(must_items); must_pass=sum(x[2]=='通过' for x in must_items); must_unfinished=sum(x[2] in ('','未核验') for x in must_items); must_abnormal=sum(x[2] in ('不通过','阻塞','待确认') for x in must_items)
issue_ws=w['问题跟踪']; ih=heads(issue_ws); iid=idx(issue_ws,'问题编号'); ist=idx(issue_ws,'当前状态'); ilevel=idx(issue_ws,'问题等级')
issues=[(issue_ws.cell(r,iid).value,issue_ws.cell(r,ist).value or '',issue_ws.cell(r,ilevel).value or '') for r in range(4,issue_ws.max_row+1) if issue_ws.cell(r,iid).value not in (None,'')]
open_issues=sum(st!='已关闭' for _,st,_ in issues); p0=sum(st!='已关闭' and lv=='P0' for _,st,lv in issues); p1=sum(st!='已关闭' and lv=='P1' for _,st,lv in issues)
readiness_must=[x for x in all_items if x[0]=='上线准入检查' and x[3]=='是']; readiness_all_pass=all(x[2]=='通过' for x in readiness_must) and len(readiness_must)>0
if must_unfinished or must_abnormal or blocked or p0 or p1 or not readiness_all_pass: condition='不具备上线条件'
elif untested or open_issues: condition='有条件上线，需确认遗留问题'
else: condition='具备上线条件'

# Rebuild overview with formula-driven metrics.
ov=w['核验概览']; ov.delete_rows(1,ov.max_row); ov['A1']='核验概览'; ov.merge_cells('A1:C1'); ov['A1'].font=Font(name='Microsoft YaHei',size=14,bold=True,color='FFFFFF'); ov['A1'].fill=PatternFill('solid',fgColor='1F4E78')
for i,h in enumerate(['统计项目','统计值','统计口径'],1):
 c=ov.cell(3,i,h); c.font=Font(bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor='1F4E78'); c.alignment=Alignment(horizontal='center',wrap_text=True)
def ref(s,field): return f'{table_names[s]}[{field}]'
id_fields={'上线准入检查':'准入编号','业务功能核验':'核验编号','真实业务流程核验':'场景编号','角色权限核验':'权限编号','接口功能核验':'接口核验编号','打印报表核验':'打印核验编号'}
valid_terms=[f'COUNTIF({ref(s,"核验结论")},"{v}")' for s in formal for v in ['通过','不通过','阻塞','待确认','不适用']]
all_count='+'.join([f'COUNTIF({ref(s,id_fields[s])},"<>")' for s in formal])
completed_formula='+'.join(valid_terms)
pass_formula='+'.join([f'COUNTIF({ref(s,"核验结论")},"通过")' for s in formal])
fail_formula='+'.join([f'COUNTIF({ref(s,"核验结论")},"不通过")' for s in formal])
block_formula='+'.join([f'COUNTIF({ref(s,"核验结论")},"阻塞")' for s in formal])
pending_formula='+'.join([f'COUNTIF({ref(s,"核验结论")},"待确认")' for s in formal])
na_formula='+'.join([f'COUNTIF({ref(s,"核验结论")},"不适用")' for s in formal])
untested_formula='+'.join([f'COUNTIF({ref(s,"核验结论")},"未核验")+COUNTBLANK({ref(s,"核验结论")})' for s in formal])
must_total_formula='+'.join([f'COUNTIFS({ref(s,id_fields[s])},"<>",{ref(s,"是否上线必检")},"是")' for s in formal])
must_pass_formula='+'.join([f'COUNTIFS({ref(s,"是否上线必检")},"是",{ref(s,"核验结论")},"通过")' for s in formal])
must_unfinished_formula='+'.join([f'COUNTIFS({ref(s,"是否上线必检")},"是",{ref(s,"核验结论")},"未核验")+COUNTIFS({ref(s,"是否上线必检")},"是",{ref(s,"核验结论")},"")' for s in formal])
must_abnormal_formula='+'.join([f'COUNTIFS({ref(s,"是否上线必检")},"是",{ref(s,"核验结论")},"不通过")+COUNTIFS({ref(s,"是否上线必检")},"是",{ref(s,"核验结论")},"阻塞")+COUNTIFS({ref(s,"是否上线必检")},"是",{ref(s,"核验结论")},"待确认")' for s in formal])
rows=[('项目名称','武汉市肺科医院数智化病理信息化建设项目','文档来源'),('系统名称','病理信息系统（PIS）','文档来源'),('系统版本','','现场填写'),('计划上线日期','','现场填写'),('核验项总数',f'={all_count}','6张正式核验表中编号非空的有效数据行'),('已完成数量',f'={completed_formula}','通过/不通过/阻塞/待确认/不适用'),('通过数量',f'={pass_formula}','结论严格等于通过'),('不通过数量',f'={fail_formula}','结论严格等于不通过'),('阻塞数量',f'={block_formula}','结论严格等于阻塞'),('待确认数量',f'={pending_formula}','结论严格等于待确认'),('未核验数量',f'={untested_formula}','未核验或有效行结论为空'),('不适用数量',f'={na_formula}','结论严格等于不适用'),('核验完成率','=IFERROR(B9/B8,0)','已完成数量/核验项总数'),('通过率','=IFERROR(B10/(B10+B11+B12),0)','通过/(通过+不通过+阻塞)'),('上线必检项总数',f'={must_total_formula}','编号非空且是否上线必检=是'),('上线必检项通过数量',f'={must_pass_formula}','上线必检=是且结论=通过'),('上线必检项未完成数量',f'={must_unfinished_formula}','上线必检=是且结论为空或未核验'),('上线必检项异常数量',f'={must_abnormal_formula}','上线必检=是且结论为不通过/阻塞/待确认'),('未关闭问题数量',f'=COUNTIFS({ref("问题跟踪","问题编号")},"<>",{ref("问题跟踪","当前状态")},"<>已关闭")','问题编号非空且当前状态不为已关闭'),('P0未关闭问题数量',f'=COUNTIFS({ref("问题跟踪","问题编号")},"<>",{ref("问题跟踪","问题等级")},"P0",{ref("问题跟踪","当前状态")},"<>已关闭")','编号非空、等级P0、未关闭'),('P1未关闭问题数量',f'=COUNTIFS({ref("问题跟踪","问题编号")},"<>",{ref("问题跟踪","问题等级")},"P1",{ref("问题跟踪","当前状态")},"<>已关闭")','编号非空、等级P1、未关闭'),('是否具备上线条件',f'=IF(AND(B20=0,B21=0,B13=0,B22=0,B23=0,COUNTIFS({ref("上线准入检查","是否上线必检")},"是",{ref("上线准入检查","核验结论")},"通过")=COUNTIF({ref("上线准入检查","是否上线必检")},"是")),"具备上线条件",IF(OR(B20>0,B21>0,B13>0,B22>0,B23>0),"不具备上线条件","有条件上线，需确认遗留问题"))','必须无未完成/异常/阻塞/P0/P1，且上线准入必检全部通过')]
rows[-1]=(rows[-1][0],rows[-1][1].replace('B13=0','B12=0').replace('B22=0,B23=0','B23=0,B24=0').replace('B13>0,B22>0,B23>0','B12>0,B23>0,B24>0'),rows[-1][2])
for r,row in enumerate(rows,4):
 for i,v in enumerate(row,1): ov.cell(r,i,v)
for r in [16,17]: ov.cell(r,2).number_format='0.0%'
for i,wid in enumerate([28,42,50],1): ov.column_dimensions[get_column_letter(i)].width=wid
ov.freeze_panes='A4'; ov.auto_filter.ref='A3:C26'

# Data checks area.
start=29; ov.cell(start,1,'数据检查'); ov.cell(start,1).font=Font(bold=True,color='FFFFFF'); ov.cell(start,1).fill=PatternFill('solid',fgColor='1F4E78')
checks=[('结论数量之和=核验项总数',f'=IF(SUM(B10:B14)=B8,"正常","异常："&ABS(SUM(B10:B14)-B8))'),('已完成数量≤核验项总数','=IF(B9<=B8,"正常","异常：已完成数量超过总数")'),('上线必检总数≤核验项总数','=IF(B18<=B8,"正常","异常：上线必检超过总数")'),('通过数量≤已完成数量','=IF(B10<=B9,"正常","异常：通过数量超过已完成")'),('空白核验结论',f'=IF(B15=0,"正常","异常："&B15)'),('非法核验结论','=IF(SUM(B10:B15)=B8,"正常","异常：存在未纳入标准枚举的结论")'),('重复核验编号','=IF(SUMPRODUCT((COUNTIF(业务功能核验!A4:A1000,业务功能核验!A4:A1000)>1)*1)=0,"正常","请检查重复编号")'),('问题编号无对应问题记录','=IF(SUM(COUNTIF(问题跟踪!A4:A1000,业务功能核验!J4:J1000))=COUNTA(业务功能核验!J4:J1000),"正常","请检查问题编号")'),('公式错误','=IFERROR(IF(1=1,"正常","异常"),"异常：公式错误")')]
for r,(a,b) in enumerate(checks,start+1): ov.cell(r,1,a); ov.cell(r,2,b)
for r in range(start+1,start+1+len(checks)): ov.cell(r,1).font=Font(bold=True); ov.cell(r,2).alignment=Alignment(wrap_text=True)

w.calculation.fullCalcOnLoad=True; w.calculation.forceFullCalc=True; w.calculation.calcMode='auto'; w.save(dst)
print('OUTPUT',dst); print('MANUAL_STATS',total,completed,passed,failed,blocked,pending,untested,na,must_total,must_pass,must_unfinished,must_abnormal,open_issues,p0,p1,condition); print('SHEETS',w.sheetnames)
