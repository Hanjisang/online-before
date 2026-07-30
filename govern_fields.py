from openpyxl import load_workbook
from openpyxl.styles import Font,PatternFill,Alignment,Border,Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from pathlib import Path

base=Path(r'C:\Users\Administrator\Documents\上线前确认清单')
src=base/'系统上线前业务功能核验清单_优化完成版.xlsx'
dst=base/'系统上线前业务功能核验清单_字段治理完成版.xlsx'
w=load_workbook(src)
U=lambda s:s
NAV='1F4E78'; LIGHT='F5F9FC'; side=Side(style='thin',color='B7C9D6')
before=[]; normalized=0; defaults=0; validation_count=0; cleaning=[]

def headers(ws): return [ws.cell(3,c).value for c in range(1,ws.max_column+1)]
def col(ws,name):
    hs=headers(ws)
    return hs.index(name)+1 if name in hs else None
def setcell(ws,r,c,v,reason,typ):
    global normalized
    old=ws.cell(r,c).value
    if old!=v:
        ws.cell(r,c).value=v; normalized+=1
        cleaning.append([f'CL-{len(cleaning)+1:03d}',ws.title,ws.cell(r,c).coordinate,headers(ws)[c-1],old,v,typ,reason,'否',''])

# Standard dictionaries.
dicts={
'核验结论': [('未核验','默认值'),('通过','现场核验通过'),('不通过','现场核验未通过'),('阻塞','阻断上线'),('待确认','规则或现场条件待确认'),('不适用','经确认不适用')],
'复核结果': [('未复核','默认值'),('复核通过','整改后复核通过'),('复核不通过','整改后复核不通过'),('无需复核','经确认无需复核')],
'核验等级': [('A','核心流程、安全、权限或上线阻断相关'),('B','重要业务功能'),('C','一般或辅助功能')],
'问题等级': [('P0','系统不可用、数据丢失、严重安全问题或核心流程完全中断'),('P1','核心功能异常且无可行替代方案'),('P2','非核心异常或存在临时替代方案'),('P3','界面、提示、排版或体验问题')],
'是否类': [('是','是/启用/纳入'),('否','否/停用/不纳入')],
'接口业务方向': [('外部系统至本系统','外部系统向本系统传入数据'),('本系统至外部系统','本系统向外部系统传出数据'),('双向交互','双方均有数据交互'),('系统内部','系统内部模块或工作站间交互'),('待确认','文档或现场方向未明确')],
'处理状态': [('待分析','问题新建后的默认状态'),('待处理','已确认需要处理'),('处理中','正在处理'),('待复核','处理完成等待复核'),('已关闭','复核通过并关闭'),('暂缓处理','经确认暂缓')],
'待确认处理状态': [('待确认','默认值'),('确认中','正在确认'),('已确认','确认完成'),('已纳入处理','已转入整改或实施'),('已关闭','已完成并关闭'),('暂缓确认','经确认暂缓')],
'打印报表类型': [('标签','条码或业务标签'),('申请单','申请单打印'),('报告','病理报告'),('业务清单','业务清单'),('统计报表','统计类报表'),('数据导出','数据导出文件'),('其他','需在备注说明具体类型')],
'问题分类': [('需求缺失','需求未覆盖'),('设计缺失','设计未覆盖'),('数据库设计缺失','数据库设计未覆盖'),('文档不一致','文档之间不一致'),('业务规则不明确','业务规则未明确'),('状态定义不明确','状态定义未明确'),('权限规则不明确','权限规则未明确'),('接口规则不明确','接口规则未明确'),('打印规则不明确','打印规则未明确'),('上线条件不明确','上线准入条件未明确'),('现场流程不明确','现场交接或操作未明确'),('其他','其他问题')],
'责任部门': [('项目管理','项目统筹与协调'),('实施','现场实施'),('产品','业务规则与产品确认'),('研发','系统实现与配置确认'),('测试','验证与复核支持'),('运维','环境、备份与运行支持'),('接口厂商','外部接口支持'),('医院信息科','院内信息化支持'),('医院业务科室','病理科或临床业务确认'),('第三方厂商','第三方设备或系统支持'),('待确认','责任部门未明确')],
}

# Data dictionary sheet; replace a previous copy if present.
if '数据字典' in w.sheetnames: del w['数据字典']
d=w.create_sheet('数据字典')
dh=['字典分类','字典编码','字典名称','排序号','是否启用','是否默认值','适用工作表','适用字段','使用说明']
d['A1']='数据字典'; d.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(dh)); d['A1'].font=Font(name='Microsoft YaHei',size=14,bold=True,color='FFFFFF'); d['A1'].fill=PatternFill('solid',fgColor=NAV)
for i,h in enumerate(dh,1):
 c=d.cell(3,i,h); c.font=Font(bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor=NAV); c.alignment=Alignment(horizontal='center',wrap_text=True)
dr=4; dictionary_ranges={}
for category,items in dicts.items():
 start=dr
 for order,(value,desc) in enumerate(items,1):
  d.cell(dr,1,category); d.cell(dr,2,f'{category[:2].upper()}-{order:02d}'); d.cell(dr,3,value); d.cell(dr,4,order); d.cell(dr,5,'是'); d.cell(dr,6,'是' if order==1 else '否'); d.cell(dr,7,'全工作簿'); d.cell(dr,8,category); d.cell(dr,9,desc); dr+=1
 dictionary_ranges[category]=(start,dr-1)
for r in d.iter_rows(min_row=4):
 for c in r: c.alignment=Alignment(vertical='top',wrap_text=True); c.border=Border(bottom=side)
for i in range(1,10): d.column_dimensions[get_column_letter(i)].width=20
d.column_dimensions['I'].width=40; d.freeze_panes='A4'; d.auto_filter.ref=f'A3:I{dr-1}'

# Use dictionary-backed validations and normalize existing cells.
enum_map={'核验结论':'核验结论','复核结果':'复核结果','核验等级':'核验等级','问题等级':'问题等级','是否上线必检':'是否类','是否上线阻断':'是否类','是否关键交接点':'是否类','是否影响上线':'是否类','是否涉及接口':'是否类','是否涉及打印':'是否类','是否涉及实物或标本':'是否类','是否需要重新回传':'是否类','是否需要重新打印':'是否类','是否返回主流程':'是否类','是否需要通知其他人员':'是否类','是否涉及数据修改':'是否类','是否影响已完成结果':'是否类','是否上线阻断点':'是否类','是否属于上线必演练场景':'是否类','是否涉及外部接口':'是否类','是否涉及打印':'是否类','是否涉及实物或标本':'是否类','当前状态':'处理状态','处理状态':'处理状态','确认结论':'核验结论','接口业务方向':'接口业务方向','业务方向':'接口业务方向','类型':'打印报表类型','问题分类':'问题分类','责任部门':'责任部门'}
legacy={'正常':'通过','已通过':'通过','合格':'通过','OK':'通过','未测试':'未核验','未检查':'未核验','暂未核验':'未核验','失败':'不通过','卡住':'阻塞','无法继续':'阻塞','需要核实':'待确认','Yes':'是','Y':'是','N':'否','No':'否','必检':'是','非必检':'否','涉及':'是','不涉及':'否'}
for ws in w.worksheets:
 if ws.title in ['数据字典','使用说明']: continue
 hs=headers(ws)
 enum_map.pop('当前状态',None)
 for h,category in enum_map.items():
  if h not in hs: continue
  c=hs.index(h)+1; start,end=dictionary_ranges[category]; formula=f"='数据字典'!$C${start}:$C${end}"
  dv=DataValidation(type='list',formula1=formula,allow_blank=True); dv.errorTitle='值不符合规范'; dv.error='请从下拉列表选择标准值。'; dv.promptTitle='标准值'; dv.prompt='请使用统一枚举值，不要手工输入其他写法。'; dv.showErrorMessage=True; dv.showInputMessage=True; dv.showDropDown=False
  ws.add_data_validation(dv); dv.add(f'{get_column_letter(c)}4:{get_column_letter(c)}{max(4,ws.max_row+50)}'); validation_count+=1
  for r in range(4,ws.max_row+1):
   v=ws.cell(r,c).value
   if v in legacy: setcell(ws,r,c,legacy[v],'同义枚举值标准化','同义值标准化')
   # defaults only for system-result fields, never fieldwork evidence or problem fields.
   if v in (None,'') and h in ['核验结论','复核结果','处理状态','当前状态','确认结论']:
    default='未核验' if h in ['核验结论','确认结论'] else ('未复核' if h=='复核结果' else ('待确认' if h=='处理状态' else '待分析'))
    setcell(ws,r,c,default,'按字段默认值规则补齐','默认值修正'); defaults+=1

# Clear fieldwork-only placeholders and invalid prefilled values.
blank_fields=['实际结果','问题编号','问题描述','责任人','核验人','核验日期','实际完成日期','实际解决日期','复核人','复核日期','确认日期','计划解决日期','临时处理方案','修复版本']
for ws in w.worksheets:
 if ws.title in ['数据字典','使用说明']: continue
 hs=headers(ws)
 for h in blank_fields:
  if h in hs:
   c=hs.index(h)+1
   for r in range(4,ws.max_row+1):
    v=ws.cell(r,c).value
    if v in ['待填写','待确认','暂无','无','未发现','张三','某某','2026-01-01','']:
     if v not in [None,'']: setcell(ws,r,c,None,'现场执行字段不得预填占位内容','占位值清除')

# Date columns as actual dates only; remove text placeholders.
for ws in w.worksheets:
 if ws.title in ['数据字典','使用说明']: continue
 for c in range(1,ws.max_column+1):
  h=ws.cell(3,c).value
  if h and '日期' in str(h):
   for r in range(4,ws.max_row+1):
    v=ws.cell(r,c).value
    if isinstance(v,str) and v in ['待定','今天','尽快','2026/7/29']:
     setcell(ws,r,c,None,'日期未确定时保持空白','日期格式修正')
    ws.cell(r,c).number_format='yyyy-mm-dd'

# Cleaning audit sheet.
if '数据清洗记录' in w.sheetnames: del w['数据清洗记录']
cl=w.create_sheet('数据清洗记录'); ch=['清洗编号','工作表名称','单元格位置','字段名称','原始值','处理后值','处理类型','处理原因','是否需要人工确认','备注']
cl['A1']='数据清洗记录'; cl.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ch)); cl['A1'].font=Font(name='Microsoft YaHei',size=14,bold=True,color='FFFFFF'); cl['A1'].fill=PatternFill('solid',fgColor=NAV)
for i,h in enumerate(ch,1):
 c=cl.cell(3,i,h); c.font=Font(bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor=NAV); c.alignment=Alignment(horizontal='center',wrap_text=True)
for r,row in enumerate(cleaning,4):
 for i,v in enumerate(row,1): cl.cell(r,i,v)
for i in range(1,11): cl.column_dimensions[get_column_letter(i)].width=20
cl.column_dimensions['E'].width=28; cl.column_dimensions['F'].width=28; cl.column_dimensions['H'].width=35; cl.freeze_panes='A4'; cl.auto_filter.ref=f'A3:J{max(3,cl.max_row)}'

# Fix formulas to count only canonical values and avoid accidental legacy values.
formula_fixes=0
for ws in w.worksheets:
 for row in ws.iter_rows():
  for c in row:
   if isinstance(c.value,str) and c.value.startswith('='):
    old=c.value
    for bad,new in [('"正常"','"通过"'),('"已通过"','"通过"'),('"合格"','"通过"'),('"OK"','"通过"'),('"失败"','"不通过"'),('"卡住"','"阻塞"')]: c.value=c.value.replace(bad,new)
    if c.value!=old: formula_fixes+=1

# Reorder: dictionary and cleaning records are appended as controlled data governance sheets.
ordered=['使用说明','核验统计','上线准入检查','业务功能核验','核心业务场景总览','真实业务流程核验','流程分支与特殊场景','角色权限核验','接口功能核验','打印报表核验','待确认事项','问题整改跟踪','数据字典','数据清洗记录']
w._sheets=[w[n] for n in ordered]
w.calculation.fullCalcOnLoad=True; w.calculation.forceFullCalc=True; w.calculation.calcMode='auto'
w.save(dst)
print('OUTPUT',dst); print('NORMALIZED',normalized); print('DEFAULTS',defaults); print('VALIDATIONS',validation_count); print('FORMULA_FIXES',formula_fixes); print('CLEANING_ROWS',len(cleaning))
