"""Typed roster input and HR metrics. Payroll and labour-efficiency are separate bases."""
import calendar
import copy
import datetime as dt
import json
import math
import posixpath
from pathlib import Path
import re
import unicodedata
import zipfile
import xml.etree.ElementTree as ET

import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.workbook.properties import CalcProperties
from attendance import number, parse_day, personal_leave_hours, rest_equivalent_audit

ROOT=Path(__file__).resolve().parents[1]
REGIONS=['后勤区','食品区','非食区','蔬菜区','水果区','肉品区','水产区','熟食区','烘焙区']
FRESH=set(REGIONS[3:7])
SUPPLY=['后勤部','分拣员','蔬菜采购','水果采购','肉品采购','水产采购','司机主管','白班司机','蔬果司机','水产司机']
WORKSHOP=['后勤部','烧腊','寿司','面点','凉拌']

def norm(value):
    return re.sub(r'\s+','',unicodedata.normalize('NFKC',str(value or '')))

def field(label):
    v=norm(label)
    exact={'姓名':'name','员工姓名':'name','部门':'store','门店':'store','分店':'store',
      '账号':'account','员工账号':'account','区域':'region','编号':'region_code','职位':'role','职务':'role',
      '入职时间':'join','入职日期':'join','离职日期':'exit','离职时间':'exit','离职原因':'reason',
      '社保情况':'social','离职员工社保':'social','意外险情况':'accident','离职员工意外险':'accident',
      '适用月份':'period','月份':'period','单位类型':'unit','折算天数':'days','定编人数':'staffing',
      '门店人员定编制':'staffing','后勤食百生鲜日标准小时':'regular_hours','熟食烘焙日标准小时':'special_hours',
      '原部门':'previous_store','原岗位':'previous_role','执行时间':'effective'}
    exact['考勤规则别名']='rule_aliases'
    if v in exact:return exact[v]
    if v.startswith('用工形式'):return 'employment'
    if v.startswith('异动'):
        return next((k for text,k in [('原部门','previous_store'),('原岗位','previous_role'),('执行时间','effective')] if text in v),None)
    return None

def blank(v):
    return v is None or str(v).strip() in ('','--','—')

def iso(v):
    if blank(v):return None
    if isinstance(v,(dt.datetime,dt.date)):return v.isoformat()[:10]
    if isinstance(v,(float,int)) and 20000<v<90000:return openpyxl.utils.datetime.from_excel(v).date().isoformat()
    text=str(v).strip().replace('/','-').replace('.','-')
    try:return dt.date.fromisoformat(text[:10]).isoformat()
    except ValueError:raise ValueError('日期格式无法识别')

def name_key(value,store):
    v=norm(value).replace('(已离职)','')
    prefix=norm(store)
    return v[len(prefix):] if prefix and v.startswith(prefix) else v

def sparse_rows(path):
    """Index physically stored rows, including books formatted down to row 1048576."""
    n={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
    result=[]
    with zipfile.ZipFile(path) as z:
        rels=ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
        targets={r.attrib['Id']:r.attrib['Target'] for r in rels}
        manifest=ET.fromstring(z.read('xl/workbook.xml'))
        for sheet in manifest.findall('m:sheets/m:sheet',n):
            rid=sheet.attrib['{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id']
            target=targets[rid];item=target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/'+target)
            root=ET.fromstring(z.read(item))
            ids=[int(row.attrib['r']) for row in root.findall('m:sheetData/m:row',n)
                 if any(c.find('m:v',n) is not None or c.find('m:is',n) is not None for c in row.findall('m:c',n))]
            result.append(ids)
    return result

def read_workbook(path,sheet_names=None):
    path=Path(path).resolve();wb=openpyxl.load_workbook(path,data_only=True)
    indexed=sparse_rows(path);records=[];settings=[];problems=[];sheets=[]
    if sheet_names and not set(sheet_names)<=set(wb.sheetnames):raise ValueError('指定人事工作表不存在')
    for pos,ws in enumerate(wb):
        if sheet_names and ws.title not in sheet_names:continue
        ids=indexed[pos] if pos<len(indexed) else range(1,min(ws.max_row,100000)+1)
        header=None;mapping={}
        for rn in [i for i in ids if i<=15]:
            found={c.column:field(c.value) for c in ws[rn] if field(c.value)}
            if 'name' in found.values() and 'store' in found.values() or 'store' in found.values() and any(v in found.values() for v in ['staffing','days']):
                header=rn;mapping=found;break
        if header is None:
            problems.append({'field':'format','reason':f'{ws.title}未识别姓名/部门或门店设置表头','source':ws.title,'blocking':True});continue
        if len(set(mapping.values()))!=len(mapping):
            problems.append({'field':'format','reason':'表头字段重复，不能可靠映射','source':ws.title,'blocking':True});continue
        kind='departed' if 'exit' in mapping.values() else 'active'
        is_settings='name' not in mapping.values()
        count=0
        for rn in ids:
            if rn<=header:continue
            vals={k:ws.cell(rn,c).value for c,k in mapping.items()}
            if blank(vals.get('store')) or not is_settings and blank(vals.get('name')):continue
            if norm(vals.get('name'))=='姓名':continue
            refs={k:f'{ws.title}!{openpyxl.utils.get_column_letter(c)}{rn}' for c,k in mapping.items()}
            row={k:v for k,v in vals.items() if not blank(v)}
            row.update(source=f'{ws.title}!{rn}',refs=refs,kind=kind)
            row['store']=str(row['store']).strip()
            if not is_settings:row['name']=name_key(row['name'],row['store'])
            for k in ['join','exit','effective']:
                try:row[k]=iso(row.get(k))
                except ValueError:
                    row[k]=None;problems.append({'field':k,'reason':'日期格式无法识别','source':refs[k],'blocking':True,'name':row.get('name')})
            for k in ['social','accident']:
                if k in row and re.fullmatch(r'\d{10,}',str(row[k])):
                    problems.append({'field':k,'reason':'保险字段填入长数字，不能当作参保情况','source':refs[k],'blocking':True,'name':row.get('name')});row[k]=None
            if row.get('region_code') in REGIONS+SUPPLY+WORKSHOP and not row.get('region'):row['region']=row['region_code']
            (settings if is_settings else records).append(row);count+=1
        sheets.append({'sheet':ws.title,'kind':'settings' if is_settings else kind,'records':count})
    wb.close()
    simulated=bool(re.search('模拟|虚构',path.name))
    return {'source':str(path),'records':records,'settings':settings,'problems':problems,'sheets':sheets,'simulated':simulated}

def unit_for(store,settings):
    explicit=settings.get('unit')
    if explicit in ('门店','生鲜事业部','加工间','总部'):return explicit
    if '事业部' in store:return '生鲜事业部'
    if '加工间' in store:return '加工间'
    return '总部' if '总部' in store else '门店'

def settings_for(book,raw):
    cfg=json.loads((ROOT/'assets/人效规则.json').read_text(encoding='utf-8'))
    rows=[r for r in book['settings'] if norm(r['store'])==norm(raw['store']) and (not r.get('period') or str(r['period'])==raw['period'])]
    if len(rows)>1:raise ValueError('同一门店和月份的门店设置重复')
    supplied=rows[0] if rows else {};unit=unit_for(raw['store'],supplied)
    base=cfg['units'][unit];days=number(supplied.get('days'))
    # A reference month's 27 days does not establish a company rule for every month.
    if days is None and unit in ('门店','总部'):days=raw['days']-base['conversion_rest_days']
    regular=number(supplied.get('regular_hours'));special=number(supplied.get('special_hours'))
    regular=base['regular_hours'] if regular is None else regular;special=base['special_hours'] if special is None else special
    if days is not None and not 0<days<=raw['days'] or not 0<regular<=24 or not 0<special<=24:raise ValueError('人效折算天数/日标准无效')
    staffing=number(supplied.get('staffing'))
    if staffing is not None and staffing<0:raise ValueError('定编不能小于0')
    return {'unit':unit,'days':days,'regular_hours':regular,'special_hours':special,'staffing':staffing,
            'source':supplied.get('source','包内人效折算规则；定编未提供留空')}

def resolve_person(book,raw,p):
    start=raw['period']+'-01';end=f'{raw["period"]}-{raw["days"]:02}'
    wanted=name_key(p['name'],raw['store'])
    candidates=[r for r in book['records'] if norm(r['store'])==norm(raw['store']) and
                (str(r.get('account',''))==p['id'] if r.get('account') else r['name']==wanted)]
    live=[]
    for r in candidates:
        if r.get('join') and r['join']>end:continue
        if r.get('exit') and r['exit']<start:continue
        live.append(r)
    if not live:
        if p['departed'] and number(next((v for k,v in p['metrics'].items() if k.startswith('实际出勤天数')),None))==0:
            old=[r for r in candidates if r.get('exit') and r['exit']<start]
            if old:return dict(max(old,key=lambda r:r['exit'])),[]
        return {},[{'field':'roster_match','reason':'未找到覆盖本月的同门店员工记录；不把历史离职记录套到本月','source':f'附件一!A{p["source_row"]}','blocking':True}]
    joins={r.get('join') for r in live if r.get('join')}
    if len(joins)>1:
        return {},[{'field':'employment_cycle','reason':'存在多个重叠任职记录，需确认本次任职；不能只按姓名取第一条','source':','.join(r['source'] for r in live),'blocking':True}]
    merged={};problems=[];conflicts={}
    for r in sorted(live,key=lambda x:x['kind']=='departed'):
        for k,v in r.items():
            if k in ('source','refs','kind') or v is None:continue
            if k in conflicts:
                conflicts[k].append(v);continue
            if k in merged and merged[k]!=v and k in ('region','role','employment','join'):
                conflicts[k]=[merged[k],v]
                problems.append({'field':k,'reason':'在职与离职资料存在同次任职字段冲突','source':','.join(x['source'] for x in live),'blocking':True});merged[k]=None
            else:merged[k]=v
    merged['sources']=[r['source'] for r in live]
    merged['source']=','.join(merged['sources'])
    merged['conflicts']=conflicts
    if merged.get('effective') and merged['effective']>end:
        if merged.get('previous_store') and norm(merged['previous_store'])!=norm(raw['store']):
            problems.append({'field':'transfer','reason':'本月前后部门有调动，需要对应月份人员归属','source':merged['source'],'blocking':True})
        if merged.get('previous_role'):merged['role']=merged['previous_role'];merged['region']=None
    return merged,problems

def region_candidates(role,unit):
    role=str(role or '')
    if unit=='生鲜事业部':
        for text,region in [('分拣','分拣员'),('蔬菜采购','蔬菜采购'),('水果采购','水果采购'),('肉品采购','肉品采购'),('水产采购','水产采购'),('司机主管','司机主管'),('白班司机','白班司机'),('蔬果司机','蔬果司机'),('水产司机','水产司机')]:
            if text in role:return [region]
        return ['后勤部'] if re.search('总监|文员|后勤',role) else SUPPLY[:]
    if unit=='加工间':
        for text in WORKSHOP[1:]:
            if text in role:return [text]
        return ['后勤部'] if re.search('经理|文员|后勤',role) else WORKSHOP[:]
    rules=[('熟食|烧腊','熟食区'),('烘焙|面包','烘焙区'),('水产','水产区'),('猪肉|肉品|鲜禽|禽类|牛肉|牛羊','肉品区'),
           ('后勤|店长|收银|仓管|司机|防损|保洁|清洁','后勤区'),('非食','非食区'),('水果','水果区'),('蔬菜','蔬菜区')]
    for pat,region in rules:
        if re.search(pat,role):return [region]
    if re.search('生鲜|蔬果',role):return ['蔬菜区','水果区']
    return ['食品区','非食区'] if re.search('食百|营业员|导购|促销',role) else REGIONS[:]

def interval_hours(person,daily_standard=8):
    total=0;audit=[];problems=[]
    for d in person['daily']:
        times=sorted(set(d['punches']+d['marked_missing_punches']))
        minutes=[int(t[:2])*60+int(t[3:]) for t in times]
        intervals=[];hours=None
        descending=any(a>b for a,b in zip(d['punches'],d['punches'][1:]))
        if descending or d.get('invalid_times'):
            pass
        elif d['status'] in ('休息','未排班') and not times:hours=0
        elif len(times)%2==0 and times:
            intervals=[{'start':times[i],'end':times[i+1],'minutes':minutes[i+1]-minutes[i],
                        'hours':(minutes[i+1]-minutes[i])/60} for i in range(0,len(times),2)]
            hours=sum(x['minutes'] for x in intervals)//60
        elif not times and d['status']=='疑似旷工':hours=0
        elif not times and d['status'] in ('事假','调休','例休') and any(e['amount']*(daily_standard if e['unit']=='天' else 1)>=daily_standard for e in d['events']):hours=0
        if hours is None:
            problems.append({'field':'hr_hours','reason':'存在无效时间、工作区间无法配对或跨夜含义不明；请核对原记录，不猜测补齐','source':d['source_cell'],'blocking':True})
        else:total+=hours
        audit.append({'date':d['date'],'source_cell':d['source_cell'],'hours':hours,'intervals':intervals,
                      'total_minutes':sum(x['minutes'] for x in intervals) if intervals else 0 if hours==0 else None,
                      'rounding_basis':'当天全部区间分钟合计后除60向下取整；月工时为逐日整数小时之和',
                      'marked_missing_times':d['marked_missing_punches'],'text':d['text']})
    return (None if problems else total),audit,problems

def profiles_with_roster(raw,profiles,book):
    result=copy.deepcopy(profiles);issues=[]
    for p,prof in zip(raw['people'],result):
        r,problems=resolve_person(book,raw,p)
        issues.extend({**i,'employee_id':p['id'],'name':p['name']} for i in problems)
        if r.get('join'):
            if prof.get('join_date') and str(prof['join_date'])!=r['join']:
                issues.append({'employee_id':p['id'],'name':p['name'],'field':'join','reason':'原始/员工档案与人事工作簿入职日期冲突','source':r.get('source'),'blocking':True})
                prof['join_date']=''
            else:prof['join_date']=r['join']
        # Salary job standards remain the selected payroll rules, not the HR conversion denominator.
    return result,issues

def build_hr(raw,book):
    cfg=settings_for(book,raw);start=raw['period']+'-01';end=f'{raw["period"]}-{raw["days"]:02}'
    people=[];issues=list(raw.get('scope_issues',[]));gaps=[]
    if cfg['days'] is None:
        issues.append({'field':'conversion_days','reason':'本部门未提供本月人效折算天数；请填写门店设置。参考表的27天不能自动推断为其他月份制度，天数/工时照算，折算人数留空','source':'门店设置!折算天数','blocking':True})
    def divide_days(value):
        return None if value is None or cfg['days'] is None else value/cfg['days']
    for p in raw['people']:
        row,problems=resolve_person(book,raw,p)
        conflicts=row.get('conflicts',{})
        role=None if 'role' in conflicts else row.get('role') or next((v for k,v in p['metrics'].items() if k.startswith('职务')),'')
        employment=None if 'employment' in conflicts else row.get('employment') or ('临时工' if re.search('临时|小时工|钟点',str(role)) else '正式工')
        temporary=None if employment is None else bool(re.search('临时|小时工|钟点',str(employment)))
        candidates=region_candidates(role,cfg['unit'])
        region=row.get('region')
        valid=SUPPLY if cfg['unit']=='生鲜事业部' else WORKSHOP if cfg['unit']=='加工间' else REGIONS
        if 'region' in conflicts:
            candidates=list(dict.fromkeys(v for v in conflicts['region'] if v in valid)) or valid[:];region=None
        elif region not in valid:region=candidates[0] if len(candidates)==1 else None
        if region:candidates=[region]
        if not region and not any(i['field']=='roster_match' for i in problems):problems.append({'field':'region','reason':'区域无法唯一映射；请确认候选区域：'+','.join(candidates),'source':row.get('source',f'附件一!E{p["source_row"]}'),'blocking':True})
        daily=cfg['special_hours'] if region in ('熟食区','烘焙区') or re.search('熟食|烧腊|烘焙|面包',str(role)) else cfg['regular_hours']
        worked=number(next((v for k,v in p['metrics'].items() if k.startswith('实际出勤天数')),None))
        label_hours=re.findall(r'(\d+(?:\.\d+)?)小时',norm(employment)+' '+norm(role))
        leave_standard=float(label_hours[0]) if label_hours else daily
        hours,audit,hour_issues=interval_hours(p,leave_standard) if temporary else (None,[],[])
        problems.extend(hour_issues)
        _,leave_audit,leave_error=personal_leave_hours(p,leave_standard) if temporary else (None,[],None)
        leave=None if not temporary or leave_error else sum(e['requested_hours'] for e in leave_audit)
        source_standard=number(next((v for k,v in p['metrics'].items() if k.startswith('标准工作时长')),None))
        if temporary and leave_error:problems.append({'field':'hr_leave','reason':leave_error,'source':f'附件一!{p["source_row"]}','blocking':True})
        rest=rest_equivalent_audit(p,leave_standard)
        exited=row.get('exit')
        status='离职' if exited and exited<=end else '在职' if exited or row.get('kind')=='active' or row.get('sources') and row.get('join') else None
        # resolve_person merges kind; an unmatched exported active name still proves it was active after month-end.
        if status is None and not p['departed']:status='在职'
        inactive=bool(exited and exited<start and worked==0)
        if not temporary and worked is None:problems.append({'field':'actual_days','reason':'实际出勤天数缺失','source':f'附件一!H{p["source_row"]}','blocking':True})
        social=row.get('social');accident=row.get('accident')
        if social and '意外险' in str(social):
            if not accident:accident='意外险'
            social=str(social).replace('/意外险','').replace('意外险','') or None
        for k in ['join']+(['social','accident'] if exited and start<=exited<=end else []):
            if not row.get(k):gaps.append({'employee_id':p['id'],'name':p['name'],'field':k,'reason':'名册未提供，留空'})
        people.append({'id':p['id'],'name':name_key(p['name'],raw['store']),'store':raw['store'],'role':role,
          'region':region,'candidates':candidates,'employment':employment,'temporary':temporary,'daily_standard':daily,
          'join':row.get('join'),'exit':exited,'reason':row.get('reason'),'status':status,'social':social,'accident':accident,
          'actual_days':worked,'hours':hours,'source_standard_hours':source_standard,'leave_hours':leave,
          'leave_audit':leave_audit,'insurance_for_month_exit':bool(exited and start<=exited<=end),
          'daily_hours':audit,'rest_audit':rest,
          'inactive':inactive,'source':row.get('source'),'raw_source_row':p['source_row']})
        issues.extend({**i,'employee_id':p['id'],'name':p['name']} for i in problems)
    # Format errors are kept with the source record, without copying unrelated roster/private values.
    sources={src for p in people for src in str(p.get('source') or '').split(',')}
    issues.extend(i for i in book['problems'] if i.get('field')=='format' or
                  re.sub(r'![A-Z]+(\d+)$',r'!\1',i.get('source','')) in sources)
    if cfg['staffing'] is None:gaps.append({'field':'staffing','reason':'未提供公司核定定编；不以职位计数代替，定编留空'})
    active=[p for p in people if not p['inactive']]
    def total(group,temporary):
        if any(p['temporary'] is None and (group is None or group in p['candidates']) for p in active):return None
        chosen=[p for p in active if p['temporary']==temporary and (group is None or group in p['candidates'])]
        if group is not None and any(not p['region'] for p in chosen):return None
        vals=[p['hours'] if temporary else p['actual_days'] for p in chosen]
        return None if any(v is None for v in vals) else sum(vals)
    def count_event(temporary,event):
        if any(p['temporary'] is None for p in active):return None
        chosen=[p for p in active if p['temporary']==temporary]
        if event=='join' and any(not p['join'] for p in chosen):return None
        if event=='exit' and any(p['status'] is None for p in chosen):return None
        return sum(bool(p[event] and start<=p[event]<=end) for p in chosen)
    groups=[]
    group_names=SUPPLY if cfg['unit']=='生鲜事业部' else WORKSHOP if cfg['unit']=='加工间' else REGIONS
    for g in group_names:
        days=total(g,False);hours=total(g,True)
        standard=cfg['special_hours'] if g in ('熟食区','烘焙区') else cfg['regular_hours']
        fte=divide_days(days);tfte=divide_days(hours)
        if tfte is not None:tfte/=standard
        groups.append({'region':g,'days':days,'formal_fte':fte,'hours':hours,'temporary_fte':tfte,'total_fte':None if fte is None or tfte is None else fte+tfte})
    formal=total(None,False);hours=total(None,True)
    fte=divide_days(formal)
    temps=[p for p in active if p['temporary']]
    tfte=None if cfg['days'] is None or any(p['hours'] is None for p in temps) or any(p['temporary'] is None for p in active) else sum(p['hours']/p['daily_standard']/cfg['days'] for p in temps)
    fresh=[p for p in active if set(p['candidates'])<=FRESH]
    ambiguous_fresh=any(set(p['candidates'])&FRESH and (not set(p['candidates'])<=FRESH or p['temporary'] is None) for p in active)
    fd=sum(p['actual_days'] or 0 for p in fresh if not p['temporary']) if not ambiguous_fresh and all(p['actual_days'] is not None for p in fresh if not p['temporary']) else None
    fh=sum(p['hours'] or 0 for p in fresh if p['temporary']) if not ambiguous_fresh and all(p['hours'] is not None for p in fresh if p['temporary']) else None
    ff=divide_days(fd);ft=divide_days(fh)
    if ft is not None:ft/=cfg['regular_hours']
    summary={'formal_days':formal,'formal_fte':fte,'temporary_hours':hours,'temporary_fte':tfte,
             'total_fte':None if fte is None or tfte is None else fte+tfte,
             'fresh_days':fd,'fresh_formal_fte':ff,'fresh_hours':fh,'fresh_temporary_fte':ft,
             'fresh_total_fte':None if ff is None or ft is None else ff+ft,
             'hires_formal':count_event(False,'join'),'exits_formal':count_event(False,'exit'),
             'hires_temporary':count_event(True,'join'),'exits_temporary':count_event(True,'exit')}
    if raw.get('scope_issues'):
        # The unit population is incomplete. Do not present its partial sums as totals.
        summary={k:None for k in summary}
        for group in groups:
            for k in group:
                if k!='region':group[k]=None
    return {'period':raw['period'],'store':raw['store'],'settings':cfg,'people':people,'groups':groups,'summary':summary,'simulated_input':book.get('simulated',False),
            'issues':issues,'data_gaps':gaps,'calculation_complete':not issues,
            'basis':'正式工取原始实际出勤；临时工当天各区间分钟先合计再向下取整，全月按日累加，不封顶、不重复扣请假；O保留原始标准工时、Q填写计算工时；人效分母不扣个人出勤'}

def put(s,row,col,value):
    c=s.cell(row,col);c.value=value
    if isinstance(value,str) and value.startswith(('=','+','@')):c.data_type='s'
    c.alignment=Alignment(horizontal='right' if isinstance(value,(int,float)) else 'left',vertical='center',wrap_text=True)
    return c

def date_cell(s,row,col,value):
    if value:
        c=put(s,row,col,dt.date.fromisoformat(value));c.number_format='yyyy-mm-dd'

def style_body(s,lastrow,lastcol):
    for row in s.iter_rows(min_row=4,max_row=max(lastrow,4),max_col=lastcol):
        for c in row:
            c.font=Font(name='宋体',size=10)
            c.alignment=Alignment(vertical='center',wrap_text=True,horizontal='right' if isinstance(c.value,(float,int)) else 'left')
            if isinstance(c.value,float):c.number_format='0.00'
        s.row_dimensions[row[0].row].height=28

def export_hr(reports,out):
    out=Path(out);out.mkdir(parents=True,exist_ok=True)
    w=openpyxl.load_workbook(ROOT/'assets/人事报表模板.xlsx');month=int(reports[0]['period'][5:])
    for ws in w:ws.title=ws.title.replace('月',f'{month}月',1) if ws.title.startswith('月') else f'{month}{ws.title}'
    main,supply,workshop,detail=w.worksheets
    header_reports=[r for r in reports if r['settings']['unit'] in ('门店','总部')] or reports
    days={r['settings']['days'] for r in header_reports}
    put(main,1,2,next(iter(days)) if len(days)==1 else None);put(main,1,10,f'{reports[0]["period"]}人员数据汇总')
    if any(r.get('simulated_input') for r in reports):
        put(main,1,10,f'{reports[0]["period"]}人员数据汇总（模拟资料验证）')
        put(main,1,4,'模拟')
        w.properties.description='内部模拟验证；人员打卡来自本次附件一，人事模拟字段详见随附说明，不能视为已核定人事事实。'
    main_rows=[];supply_rows=[];workshop_rows=[]
    for report in reports:
        cfg=report['settings'];s=report['summary'];unit=cfg['unit']
        dest=supply_rows if unit=='生鲜事业部' else workshop_rows if unit=='加工间' else main_rows
        dest.append(report)
        if unit not in ('生鲜事业部','加工间'):continue
        sheet=supply if unit=='生鲜事业部' else workshop;r=3+len(dest)
        put(sheet,1,2,cfg['days']);put(sheet,r,1,len(dest));put(sheet,r,2,report['store']);put(sheet,r,3,cfg['regular_hours'])
        for i,g in enumerate(report['groups']):
            start=5+2*i if unit=='生鲜事业部' else 5+5*i
            vals=[g['days'],g['formal_fte']] if unit=='生鲜事业部' else [g['days'],g['formal_fte'],g['hours'],g['temporary_fte'],g['total_fte']]
            for offset,val in enumerate(vals):put(sheet,r,start+offset,val)
        vals=[s['formal_days'],s['formal_fte']] if unit=='生鲜事业部' else [s['formal_days'],s['formal_fte'],s['temporary_hours'],s['temporary_fte'],s['total_fte']]
        for offset,val in enumerate(vals):put(sheet,r,(26 if unit=='生鲜事业部' else 31)+offset,val)
    # The first summary also contains the company departments, as in the supplied reference.
    for index,report in enumerate(reports,1):
        r=index+3;cfg=report['settings'];s=report['summary']
        for c,v in enumerate([index,report['store'],cfg['regular_hours'],cfg['special_hours'],s['hires_formal'],s['exits_formal'],s['hires_temporary'],s['exits_temporary']],1):put(main,r,c,v)
        if cfg['unit'] in ('门店','总部'):
            for i,g in enumerate(report['groups']):
                for off,key in enumerate(['days','formal_fte','hours','temporary_fte','total_fte']):put(main,r,10+5*i+off,g[key])
        for off,key in enumerate(['formal_days','formal_fte','temporary_hours','temporary_fte','total_fte']):put(main,r,56+off,s[key])
        put(main,r,61,cfg['staffing'])
        for off,key in enumerate(['fresh_days','fresh_formal_fte','fresh_hours','fresh_temporary_fte','fresh_total_fte']):put(main,r,64+off,s[key] if cfg['unit']=='门店' else None)
        notes=[]
        if cfg['staffing'] is None:notes.append('核定定编未提供')
        notes.append('人效折算天数未确认' if cfg['days'] is None else f'人效折算标准{cfg["days"]:g}天')
        put(main,r,62,'；'.join(notes))
    for sheet,relevant in [(supply,supply_rows),(workshop,workshop_rows)]:
        values={r['settings']['days'] for r in relevant}
        put(sheet,1,2,next(iter(values)) if len(values)==1 else None)
    total_row=len(reports)+4
    put(main,total_row,1,'合计');main.merge_cells(start_row=total_row,start_column=1,end_row=total_row,end_column=3)
    for col,key in [(5,'hires_formal'),(6,'exits_formal'),(7,'hires_temporary'),(8,'exits_temporary')]:
        vals=[r['summary'][key] for r in reports]
        put(main,total_row,col,None if any(x is None for x in vals) else sum(vals))
    staffing=[r['settings']['staffing'] for r in reports]
    put(main,total_row,61,None if any(x is None for x in staffing) else sum(staffing))
    row=2
    for report in reports:
        for p in report['people']:
            departed_insurance=p.get('insurance_for_month_exit',False)
            vals=[row-1,p['store'],p['region'],p['role'],p['name'],p['employment'],p['store']+p['name'],p['status'],None,p['reason'],None,p['social'] if departed_insurance else None,p['accident'] if departed_insurance else None,p['actual_days'] if p['temporary'] is False else None,p.get('source_standard_hours') if p['temporary'] else None,p['leave_hours'] if p['temporary'] else None,p['hours'] if p['temporary'] else None,None]
            for col,val in enumerate(vals,1):put(detail,row,col,val)
            date_cell(detail,row,9,p['exit']);date_cell(detail,row,11,p['join'])
            if p['status']=='离职':detail.cell(row,5).font=Font(name='宋体',size=10,color='FFFF0000')
            row+=1
    for s,last,col in [(main,total_row,68),(supply,len(supply_rows)+3,28),(workshop,len(workshop_rows)+3,36)]:
        style_body(s,last,col);s.freeze_panes='C4'
        s.print_area=f'A1:{openpyxl.utils.get_column_letter(col)}{max(last,4)}'
    for rr in range(4,total_row+1):
        if rr<total_row:main.row_dimensions[rr].height=48
        main.cell(rr,60).fill=PatternFill('solid',fgColor='FFFFFF00')
        main.cell(rr,68).fill=PatternFill('solid',fgColor='FFA9D18E')
        if rr<total_row and reports[rr-4]['settings']['unit'] in ('生鲜事业部','加工间'):main.cell(rr,2).fill=PatternFill('solid',fgColor='FFFFFF00')
    for rr in range(2,row):
        for c in detail[rr]:
            c.alignment=Alignment(vertical='center',wrap_text=True)
            if c.column!=5 or c.font.color is None or c.font.color.type!='rgb' or c.font.color.rgb!='FFFF0000':c.font=Font(name='宋体',size=10)
        detail.row_dimensions[rr].height=30
    detail.freeze_panes='F2';detail.auto_filter.ref=f'A1:R{max(row-1,2)}';detail.print_area=f'A1:R{max(row-1,2)}'
    for sheet in w:
        sheet.sheet_view.showGridLines=False
        sheet.page_setup.orientation='landscape';sheet.page_setup.fitToWidth=1;sheet.page_setup.fitToHeight=0
        sheet.sheet_properties.pageSetUpPr.fitToPage=True
        sheet.page_margins=openpyxl.worksheet.page.PageMargins(left=.25,right=.25,top=.25,bottom=.25)
        sheet.print_title_rows='1:1' if sheet==detail else '1:3'
    w.calculation=CalcProperties(calcMode='autoNoTable',iterate=True,iterateCount=100,iterateDelta=.001)
    path=out/'人事人效报表.xlsx';w.save(path)
    return path
