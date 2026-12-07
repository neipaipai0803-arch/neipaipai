"""Portable fallback when artifact-tool is unavailable. Write computed values into blank templates."""
import copy
import datetime as dt
import json
from pathlib import Path
import re
import sys

from openpyxl import load_workbook, Workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

ASSETS=Path(__file__).resolve().parents[1]/'assets'
RED='FFFF0000'
COLORS={'休息':'FFFAE39A','例休':'FFFAE39A','事假':'FF00B0F0','调休':'FFC8E5B3','加班':'FFFFFF00'}

def cell_value(cell,value):
    cell.value=value
    if isinstance(value,str) and value.startswith('='):cell.data_type='s'

def metric(p,prefix):
    return next((v for k,v in p['metrics'].items() if k.startswith(prefix)),None)

def leave_text(p):
    if 'leave_display' in p:return p['leave_display']
    h=p.get('leave_hours');day=p.get('hours_per_day')
    if h is None or h==0:return h
    return f'{h/day:g}天' if day and h%day==0 else f'{h:g}小时'

def days_text(value,h):
    if value is None:return None
    if h and abs(value-round(value))>1e-6:
        whole=int(value);remainder=round((value-whole)*h,2)
        return f'{whole}天{remainder:g}小时'
    return value

def rich_missing(text):
    parts=[];start=0
    for m in re.finditer(r'缺卡[（(][^）)]*[）)]',text):
        if m.start()>start:parts.append(text[start:m.start()])
        parts.append(TextBlock(InlineFont(rFont='宋体',sz=9,color=RED),m.group()))
        start=m.end()
    if start<len(text):parts.append(text[start:])
    return CellRichText(parts) if parts else text

def table(book,name,rows):
    s=book.create_sheet(name)
    for r,row in enumerate(rows,1):
        for c,v in enumerate(row,1):
            cell=s.cell(r,c);cell_value(cell,v)
            cell.alignment=Alignment(vertical='center',wrap_text=True)
            cell.font=Font(name='宋体',size=10,color='FFFFFFFF' if r==1 else 'FF000000',bold=r==1)
            cell.border=Border(*( [Side(style='thin',color='FFD9D9D9')]*4 ))
            if r==1:cell.fill=PatternFill('solid',fgColor='FF24476A')
        s.row_dimensions[r].height=45 if r==1 else 54
    for c in s.columns:s.column_dimensions[c[0].column_letter].width=24
    s.freeze_panes='C2'
    return s

def template(name,store):
    w=load_workbook(ASSETS/name);s=w.worksheets[0]
    s.title=re.sub(r'[\\/?*\[\]:]','_',store)[:31] or '门店'
    for row in s:
        for cell in row:cell.value=None
    return w,s

def clone_row(s,source,target,count):
    for c in range(1,count+1):
        dest=s.cell(target,c);origin=s.cell(source,c)
        if target!=source:dest._style=copy.copy(origin._style)
        dest.alignment=Alignment(horizontal=origin.alignment.horizontal,vertical='center',wrap_text=True)
        dest.font=Font(name='宋体',size=9,color='FF000000')

def export(data,out):
    out=Path(out);out.mkdir(parents=True,exist_ok=True)
    people=sorted(data['people'],key=lambda p:float(p['profile'].get('report_order') or 1e9))
    source=data['status'].get('calculation_basis')=='source-statistics'
    days=data['days'];store=data['status']['store'];period=data['status']['period'];month=int(period[5:]);prev=12 if month==1 else month-1
    fields=['应出勤天数','实际出勤天数','休息天数','正常天数','异常天数','标准工作时长','实际工作时长','迟到次数','迟到时长','早退次数','早退时长','旷工次数','旷工时长','缺卡次数','事假（2天内）','调休','丧假','事假连休3天','事假连休5天','例休半天','加班时长']
    w,s=template('打卡报表模板.xlsx',store)
    if days<31:s.delete_cols(25+days,31-days)
    headers=['姓名',None,'职务']+[next((k for k in people[0]['metrics'] if k.startswith(f)),f) for f in fields]
    headers += [f'{d}\n星期{"一二三四五六日"[dt.date.fromisoformat(f"{period}-{d:02}").weekday()]}' for d in range(1,days+1)]
    headers += ['迟到早退','缺卡','事假','调休','加班','工时','提休']
    for c,v in enumerate(headers,1):cell_value(s.cell(1,c),v)
    r=2
    for i,p in enumerate(people,1):
        vals=[p['name'],i,metric(p,'职务'),*[metric(p,f) for f in fields],*[d['text'] for d in p['daily']],
              p['late_minutes'] or None,p['missing_cards'] or None,leave_text(p) or None,
              p['timeoff_hours'] or None,p['overtime_hours'] or None,p.get('source_work_hours') if source else p['credited_hours'],None]
        clone_row(s,2,r,len(headers));s.row_dimensions[r].height=125
        for c,v in enumerate(vals,1):cell_value(s.cell(r,c),v)
        if p['departed']:s.cell(r,1).font=Font(name='宋体',size=9,color=RED)
        for j,d in enumerate(p['daily'],25):
            c=s.cell(r,j);c.fill=PatternFill('solid',fgColor=COLORS.get(d['status'],'FFFFFFFF'))
            if d.get('marked_missing_punches'):c.value=rich_missing(d['text'])
        if p['pay_mode']=='hourly':
            r+=1;clone_row(s,2,r,len(headers));s.row_dimensions[r].height=20
            for c in range(1,len(headers)+1):s.cell(r,c).fill=PatternFill(fill_type=None)
            for j,d in enumerate(p['daily'],25):
                s.cell(r,j).value=d['credited_hours']
                if d.get('used_marked_missing_times'):s.cell(r,j).font=Font(name='宋体',size=9,color=RED)
        r+=1
    s.freeze_panes='A2';s.print_area=f'A1:{s.cell(1,len(headers)).column_letter}{r-1}'
    table(w,'处理说明',[['项目','依据'],['月份',period],['计算口径','系统原文保留在左侧；右侧按已选规则计工。公休取原始整休与半天例休折算，不固定5天，不将缺卡异常直接扣天。' if not source else '用户明确选择原表统计整理'],['缺卡','明确标记时间参与计算并红字；与真实刷卡分开'],['期初','输入缺失时依已选旧规则以0运算、期初显示留空']])
    hourly=[p for p in people if p['pay_mode']=='hourly']
    if hourly:
        table(w,'工时回填',[['员工账号','姓名',*[str(d) for d in range(1,days+1)],'确认人','说明','输入指纹'],*[ [p['id'],p['name'],*[d['credited_hours'] for d in p['daily']],None,None,p['fingerprint']] for p in hourly]])
    leaves=[['员工','假勤类型','申请期间','原申请量','单位','申报小时','原始休息日','排除休息小时','计工事假小时']]
    for p in people:
        for e in p.get('leave_audit',[]):leaves.append([p['name'],e['kind'],e['span'],e['request_amount'],e['request_unit'],e['requested_hours'],'、'.join(e['rest_dates']),e['rest_overlap_hours'],e['leave_hours']])
    if len(leaves)>1:table(w,'事假计算依据',leaves)
    w.save(out/'附件二_打卡报表.xlsx')

    w,s=template('汇总报表模板.xlsx',store)
    s['A1']='当月天数';s['E1']=days;s['F1']=f'{store}{month}月考勤汇总'
    heads=['序号','门店员工',None,None,'姓名','职称','入职日期','出勤时间（小时）','应出勤天数','实际出勤天数','带薪假期天','请假天数','迟到/早退（分钟）','缺卡\n次数',f'{prev}月余假/天',f'{prev}月余假/小时',f'{month}月加班申请/小时',f'{month}月余假补休/小时',f'{month}月余假/小时',f'{month}月余假/天','工衣代扣/退','报餐','备注']
    for c,v in enumerate(heads,1):cell_value(s.cell(2,c),v)
    basis=[['员工账号','姓名','计工方式','日标准小时','认可月工时','应出勤','计薪出勤','采用休息天数','计工事假小时','迟到早退分钟','缺卡次数','期初运算值','加班小时','补休小时','期末余假','资料来源']]
    for i,p in enumerate(people,1):
        prof=p['profile'];h=p['hours_per_day'];balance=p['balance_hours']
        work=p.get('source_work_hours') if source else p['credited_hours'] if p['pay_mode']=='hourly' else h if p['pay_mode']=='monthly' else None
        name=p['name'][len(store):] if p['name'].startswith(store) else p['name']
        vals=[i,p['name'],i,p['id'],name,prof.get('role') or metric(p,'职务'),dt.date.fromisoformat(prof['join_date']) if prof.get('join_date') else None,
              work,p['expected_days'],p['actual_days'] if source else days_text(p['actual_days'],h),p['paid_rest_days'],leave_text(p),p['late_minutes'],p['missing_cards'],None,
              None if p.get('opening_was_blank') else p['opening_hours'],p['overtime_hours'],p['timeoff_hours'],balance,
              days_text(balance/h,h) if not source and balance not in (None,0) and h else None,
              prof.get('uniform') or None,prof.get('meals') if prof.get('meals') not in ('',None) else None,prof.get('remarks') or None]
        row=i+2;clone_row(s,3,row,23);s.row_dimensions[row].height=20
        for c,v in enumerate(vals,1):cell_value(s.cell(row,c),v)
        s.cell(row,7).number_format='yyyy/m/d'
        if p['departed']:
            for c in [2,5]:s.cell(row,c).font=Font(name='宋体',size=9,color=RED)
        basis.append([p['id'],p['name'],p['pay_mode'],h,p['credited_hours'],p['expected_days'],p['actual_days'],p['paid_rest_days'],p['leave_hours'],p['late_minutes'],p['missing_cards'],p['opening_hours'],p['overtime_hours'],p['timeoff_hours'],balance,prof.get('source')])
    s.freeze_panes='A3';s.print_area=f'A1:W{len(people)+2}';table(w,'统计依据' if source else '计工依据',basis)
    w.save(out/'附件三_汇总报表.xlsx')

    w=Workbook();w.remove(w.active)
    items=[['月份','员工账号','姓名','日期','字段','待确认原因','参考值','原始证据','回填值','确认人','说明','输入指纹']]
    for x in data['issues']:items.append([x['period'],x['employee_id'],x['name'],x['date'],data['field_labels'].get(x['field'],x['field']),x['reason'],x.get('suggestion'),x.get('evidence'),None,None,None,x['fingerprint']])
    for x in data.get('confirmations',[]):items.append([x['period'],x['employee_id'],None,x['date'],data['field_labels'].get(x['field'],x['field']),'已回填',None,None,x['value'],x['confirmed_by'],x['reason'],x['fingerprint']])
    if len(items)==1:items.append([None,None,None,None,None,'本次无待确认计算字段；普通资料缺项见另一页'])
    table(w,'待确认事项',items)
    gaps=[['月份','员工账号','姓名','字段','说明'],*[[x['period'],x['employee_id'],x['name'],x['field'],x['reason']] for x in data.get('data_gaps',[])]]
    if len(gaps)>1:table(w,'资料缺项',gaps)
    if any(p.get('rest_audit') for p in people):
        rests=[['姓名','日标准小时','系统休息天数','整天休息日期','整休天数','例休申请次数','例休申报小时','例休折天数','合计休息折天','计薪公休天','核查说明']]
        for p in people:
            a=p['rest_audit']
            rests.append([p['name'],p['hours_per_day'],metric(p,'休息天数'),'、'.join(a['full_rest_dates']),a['full_rest_days'],a['partial_rest_event_count'],a['partial_rest_hours'],a['partial_rest_days'],a['equivalent_rest_days'],p['paid_rest_days'],'；'.join(a['problems']) or a['basis']])
        table(w,'休息核对',rests)
    table(w,'计算口径',[['项目','说明'],['模式',data['status'].get('calculation_basis')],['规则来源',data['configuration'].get('rules_authority')],['公休依据','附件一逐日整休＋去重例休申报小时/个人日标准；不固定5天，异常不算公休'],['期初','原输入缺失时依已选规则0运算，原显示留空'],['导出','便携版写入已计算值，无外链、无公式缓存依赖']])
    w.save(out/'待确认事项.xlsx')
    print('Portable export saved: 3 workbooks')

if __name__=='__main__':
    if len(sys.argv)!=3:raise SystemExit('usage: python export_portable.py data.json output_directory')
    export(json.loads(Path(sys.argv[1]).read_text(encoding='utf-8-sig')),sys.argv[2])
