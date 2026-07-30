from openpyxl import load_workbook
from openpyxl.styles import Font,PatternFill,Alignment,Border,Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter
from pathlib import Path

base=Path(r'C:\Users\Administrator\Documents\上线前确认清单')
src=base/'系统上线前业务功能核验清单_字段治理完成版.xlsx'; dst=base/'系统上线前业务功能核验清单_精简完成版.xlsx'
w=load_workbook(src)
NAV='1F4E78'; LIGHT='F5F9FC'; side=Side(style='thin',color='B7C9D6')
def clean(name):
 if name in w.sheetnames: del w[name]
def header(ws): return [ws.cell(3,c).value for c in range(1,ws.max_column+1)]
def colmap(ws): return {h:i+1 for i,h in enumerate(header(ws))}
def compact(old, new, wanted):
 ws=w[old]; m=colmap(ws); rows=[]
 for r in range(4,ws.max_row+1): rows.append([ws.cell(r,m[h]).value if h in m else '' for h in wanted])
 if old in w.sheetnames: del w[old]
 x=w.create_sheet(new)
 x['A1']=new; x.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(wanted)); x['A1'].font=Font(name='Microsoft YaHei',size=14,bold=True,color='FFFFFF'); x['A1'].fill=PatternFill('solid',fgColor=NAV)
 for i,h in enumerate(wanted,1):
  c=x.cell(3,i,h); c.font=Font(bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor=NAV); c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True); c.border=Border(bottom=side)
 for r,row in enumerate(rows,4):
  for i,v in enumerate(row,1): x.cell(r,i,v)
  for c in x[r]: c.alignment=Alignment(vertical='top',wrap_text=True); c.border=Border(bottom=side)
  if r%2==0:
   for c in x[r]: c.fill=PatternFill('solid',fgColor=LIGHT)
  x.row_dimensions[r].height=48
 x.freeze_panes='A4'; x.auto_filter.ref=f'A3:{get_column_letter(len(wanted))}{max(3,x.max_row)}'; x.page_setup.orientation='landscape'; x.page_setup.fitToWidth=1; x.sheet_properties.pageSetUpPr.fitToPage=True
 for i in range(1,len(wanted)+1): x.column_dimensions[get_column_letter(i)].width=18
 for h in ['怎么操作','应看到什么','现场怎么做','完成后应看到什么','异常时怎么处理','通过标准','备注']:
  if h in wanted: x.column_dimensions[get_column_letter(wanted.index(h)+1)].width=42
 return x

# Keep only direct-use sheets; old auxiliary sheets are physically removed.
for n in ['使用说明','核心业务场景总览','流程分支与特殊场景','数据清洗记录']:
 clean(n)
if '核验统计' in w.sheetnames: w['核验统计'].title='核验概览'

# Compact the main sheets.
compact('业务功能核验','业务功能核验',['核验编号','一级模块','业务场景','使用角色','操作步骤','预期结果','是否上线必检','实际结果','核验结论','问题编号','备注'])
compact('上线准入检查','上线准入检查',['准入编号','检查分类','检查项目','检查要求','核验方法','通过标准','是否上线必检','现场情况','核验结论','问题编号','备注'])
compact('真实业务流程核验','真实业务流程核验',['场景编号','场景名称','环节序号','业务阶段','操作岗位','当前人员实际要做的事情','系统中的操作','操作完成后的业务结果','系统页面应看到的结果','失败或异常时的处理方式','是否上线阻断点','核验结论','问题编号'])
compact('角色权限核验','角色权限核验',['权限编号','角色名称','功能或数据范围','应允许的操作','应禁止的操作','核验步骤','预期结果','是否上线必检','核验结论','问题编号','备注'])
compact('接口功能核验','接口功能核验',['接口核验编号','接口名称','业务场景','核验步骤','页面预期结果','异常场景','是否上线必检','核验结论','问题编号','核验人','备注'])
compact('打印报表核验','打印报表核验',['打印核验编号','类型','模板或报表名称','使用场景','核验步骤','内容预期','是否上线必检','核验结论','问题编号','核验人','备注'])

# Merge pending confirmations into the single issue-tracking table.
issue=w['问题整改跟踪']; im=colmap(issue); pending=w['待确认事项']; pm=colmap(pending)
issue_wanted=['问题编号','来源编号','问题描述','问题等级','是否阻断上线','责任人','计划解决日期','当前状态','复核结果','备注']
oldrows=[]
for r in range(4,issue.max_row+1): oldrows.append([issue.cell(r,im[h]).value if h in im else '' for h in issue_wanted])
for r in range(4,pending.max_row+1):
 oldrows.append([pending.cell(r,pm.get('待确认编号',1)).value,'待确认事项',pending.cell(r,pm.get('问题描述',4)).value,'P1',pending.cell(r,pm.get('是否影响上线',10)).value,pending.cell(r,pm.get('责任人',13)).value,pending.cell(r,pm.get('计划确认日期',14)).value,'待处理','未复核',pending.cell(r,pm.get('备注',17)).value])
del w['问题整改跟踪']; del w['待确认事项']
x=w.create_sheet('问题跟踪')
x['A1']='问题跟踪'; x.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(issue_wanted)); x['A1'].font=Font(name='Microsoft YaHei',size=14,bold=True,color='FFFFFF'); x['A1'].fill=PatternFill('solid',fgColor=NAV)
for i,h in enumerate(issue_wanted,1):
 c=x.cell(3,i,h); c.font=Font(bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor=NAV); c.alignment=Alignment(horizontal='center',wrap_text=True)
for r,row in enumerate(oldrows,4):
 for i,v in enumerate(row,1): x.cell(r,i,v)
 for c in x[r]: c.alignment=Alignment(vertical='top',wrap_text=True); c.border=Border(bottom=side)
 x.row_dimensions[r].height=48
x.freeze_panes='A4'; x.auto_filter.ref=f'A3:{get_column_letter(len(issue_wanted))}{max(3,x.max_row)}'
for i in range(1,len(issue_wanted)+1): x.column_dimensions[get_column_letter(i)].width=18
x.column_dimensions['C'].width=42; x.column_dimensions['J'].width=36

# Simplify overview and repair formulas to count only compact sheets.
ov=w['核验概览']; ov.delete_rows(1,ov.max_row); ov['A1']='核验概览'; ov.merge_cells('A1:C1'); ov['A1'].font=Font(name='Microsoft YaHei',size=14,bold=True,color='FFFFFF'); ov['A1'].fill=PatternFill('solid',fgColor=NAV)
for i,h in enumerate(['统计项目','统计值','说明'],1): ov.cell(3,i,h).font=Font(bold=True,color='FFFFFF'); ov.cell(3,i).fill=PatternFill('solid',fgColor=NAV)
stats=[('项目名称','武汉市肺科医院数智化病理信息化建设项目','来源于项目文档'),('系统名称','病理信息系统（PIS）','来源于项目文档'),('系统版本','','现场填写'),('计划上线日期','','现场填写'),('核验项总数','=COUNTA(业务功能核验!A4:A1000)+COUNTA(上线准入检查!A4:A1000)+COUNTA(真实业务流程核验!A4:A1000)+COUNTA(角色权限核验!A4:A1000)+COUNTA(接口功能核验!A4:A1000)+COUNTA(打印报表核验!A4:A1000)','自动统计'),('已完成数量','=COUNTIF(业务功能核验!I4:I1000,"<>未核验")+COUNTIF(上线准入检查!I4:I1000,"<>未核验")+COUNTIF(真实业务流程核验!L4:L1000,"<>未核验")+COUNTIF(角色权限核验!I4:I1000,"<>未核验")+COUNTIF(接口功能核验!H4:H1000,"<>未核验")+COUNTIF(打印报表核验!H4:H1000,"<>未核验")','自动统计'),('通过数量','=COUNTIF(业务功能核验!I4:I1000,"通过")+COUNTIF(上线准入检查!I4:I1000,"通过")+COUNTIF(真实业务流程核验!L4:L1000,"通过")+COUNTIF(角色权限核验!I4:I1000,"通过")+COUNTIF(接口功能核验!H4:H1000,"通过")+COUNTIF(打印报表核验!H4:H1000,"通过")','自动统计'),('不通过数量','=COUNTIF(业务功能核验!I4:I1000,"不通过")+COUNTIF(上线准入检查!I4:I1000,"不通过")+COUNTIF(真实业务流程核验!L4:L1000,"不通过")+COUNTIF(角色权限核验!I4:I1000,"不通过")+COUNTIF(接口功能核验!H4:H1000,"不通过")+COUNTIF(打印报表核验!H4:H1000,"不通过")','自动统计'),('阻塞数量','=COUNTIF(业务功能核验!I4:I1000,"阻塞")+COUNTIF(上线准入检查!I4:I1000,"阻塞")+COUNTIF(真实业务流程核验!L4:L1000,"阻塞")+COUNTIF(角色权限核验!I4:I1000,"阻塞")+COUNTIF(接口功能核验!H4:H1000,"阻塞")+COUNTIF(打印报表核验!H4:H1000,"阻塞")','自动统计'),('待确认数量','=COUNTIF(业务功能核验!I4:I1000,"待确认")+COUNTIF(上线准入检查!I4:I1000,"待确认")+COUNTIF(真实业务流程核验!L4:L1000,"待确认")+COUNTIF(角色权限核验!I4:I1000,"待确认")+COUNTIF(接口功能核验!H4:H1000,"待确认")+COUNTIF(打印报表核验!H4:H1000,"待确认")','自动统计'),('上线必检完成情况','=COUNTIFS(业务功能核验!G4:G1000,"是",业务功能核验!I4:I1000,"通过")&" / "&COUNTIF(业务功能核验!G4:G1000,"是")','自动统计')]
for r,row in enumerate(stats,4):
 for i,v in enumerate(row,1): ov.cell(r,i,v)
for i in range(1,4): ov.column_dimensions[get_column_letter(i)].width=[24,32,42][i-1]
ov.freeze_panes='A4'

# Re-add validations for compact sheets using direct standard lists.
for ws in w.worksheets:
 hs=header(ws)
 for h,vals in [('核验结论','未核验,通过,不通过,阻塞,待确认,不适用'),('复核结果','未复核,复核通过,复核不通过,无需复核'),('核验等级','A,B,C'),('是否上线必检','是,否'),('是否上线阻断点','是,否'),('是否阻断上线','是,否'),('问题等级','P0,P1,P2,P3'),('当前状态','待处理,处理中,待复核,已关闭,暂缓处理')]:
  if h in hs:
   c=hs.index(h)+1; dv=DataValidation(type='list',formula1='"'+vals+'"',allow_blank=True); dv.errorTitle='值不符合规范'; dv.error='请从下拉列表选择标准值。'; dv.showErrorMessage=True; ws.add_data_validation(dv); dv.add(f'{get_column_letter(c)}4:{get_column_letter(c)}{max(4,ws.max_row+30)}')

# Keep dictionary as the single source of enumerations; place it last and hide it.
if '数据字典' in w.sheetnames: w['数据字典'].sheet_state='hidden'
ordered=['核验概览','上线准入检查','业务功能核验','真实业务流程核验','角色权限核验','接口功能核验','打印报表核验','问题跟踪','数据字典']
w._sheets=[w[n] for n in ordered]
w.calculation.fullCalcOnLoad=True; w.calculation.forceFullCalc=True; w.calculation.calcMode='auto'
w.save(dst); print(dst); print('BEFORE',len(w.sheetnames)); print('FINAL',w.sheetnames)
