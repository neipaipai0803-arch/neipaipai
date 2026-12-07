"""Monthly source layouts and roster-owned unit routing; no calculated HR inputs."""
import calendar
import copy
import datetime as dt
from pathlib import Path
import re
import unicodedata
import openpyxl


def norm(v):
    return re.sub(r'\s+','',unicodedata.normalize('NFKC',str(v or '')))


def header_index(rows):
    return next((i for i,row in enumerate(rows[:12]) if '姓名' in [norm(v) for v in row] and '账号' in [norm(v) for v in row]),None)


def layout(rows):
    index=header_index(rows)
    if index is None:raise ValueError('未找到原始月报姓名/账号表头')
    top=[str(v or '').strip() for v in rows[index]]
    day_pattern=r'(\d{1,2})\s*星期[一二三四五六日天]'
    single=any(re.fullmatch(day_pattern,label) for label in top)
    if single:headers=top;first=index+1
    else:
        if len(rows)<=index+1:raise ValueError('月报缺少第二行表头')
        sub=rows[index+1];headers=[str(sub[i] or top[i] or '').strip() for i in range(len(top))];first=index+2
    days={}
    for col,label in enumerate(headers):
        match=re.fullmatch(day_pattern,label)
        if match:
            day=int(match[1])
            if day in days:raise ValueError('原始月报存在重复日号列')
            days[day]=col
    return {'header':index,'first':first,'headers':headers,'daycols':days,'top':[norm(v) for v in top],'single':single}


def infer_period(rows,info,period=None,filename=''):
    text=' '.join(str(v or '') for row in rows[:info['header']] for v in row)
    span=re.search(r'统计时间[:：]\s*(\d{1,2})-(\d{1,2})\s*[～~至]\s*(\d{1,2})-(\d{1,2})',text)
    made=re.search(r'制表时间[:：]\s*(\d{4})-(\d{2})',text)
    inferred=None
    if span and made:
        month,start,last_month,last=map(int,span.groups());year,export_month=map(int,made.groups());year-=month>export_month
        if not 1<=month<=12 or month!=last_month or start!=1 or last!=calendar.monthrange(year,month)[1]:
            raise ValueError('统计时间不是完整单月，请核查原始月报')
        inferred=f'{year:04d}-{month:02d}'
    file_periods={f'{int(y):04d}-{int(m):02d}' for y,m in re.findall(r'(?<!\d)(20\d{2})[年._-](\d{1,2})(?:月|(?=\D|$))',filename)}
    if not inferred and len(file_periods)==1:inferred=next(iter(file_periods))
    if period and (not re.fullmatch(r'\d{4}-\d{2}',period) or inferred and period!=inferred):
        raise ValueError('指定月份与原始统计时间/文件月份不一致')
    value=period or inferred
    if not value:raise ValueError('原表没有足够信息识别年份/月，请显式传入 --period YYYY-MM')
    year,month=map(int,value.split('-'))
    if not 1<=month<=12:raise ValueError('月份无效')
    count=calendar.monthrange(year,month)[1]
    if span and tuple(map(int,span.groups()))!=(month,1,month,count):raise ValueError('统计时间与所选月份不一致')
    return value,count


def metadata_rows(rows,period=None,store=None,filename=''):
    info=layout(rows);period,_=infer_period(rows,info,period,filename)
    top=info['top'];rc=next((top.index(k) for k in ['所属规则','门店','考勤规则','考勤组'] if k in top),None)
    nc=top.index('姓名')
    if rc is None:
        if not store:raise ValueError('原表缺少门店标识，请显式传入 --store')
        return period,store
    stores=list(dict.fromkeys(str(row[rc]).strip() for row in rows[info['first']:] if row[nc] and row[rc]))
    if store and store not in stores:raise ValueError('指定门店不在原始月报中')
    if not store and len(stores)!=1:raise ValueError('原表包含多门店，请用 --store 选择要生成的门店')
    return period,store or stores[0]


def read_monthly(path,period=None,sheet=None,fallback_store=None):
    from attendance import parse_day,clean_name
    path=Path(path).resolve();wb=openpyxl.load_workbook(path,data_only=True,read_only=True)
    try:
        if sheet:
            if sheet not in wb.sheetnames:raise ValueError('指定原始工作表不存在')
            ws=wb[sheet]
        else:
            candidates=[]
            for s in wb:
                peek=list(s.iter_rows(max_row=12,values_only=True))
                if header_index(peek) is not None:
                    try:
                        info=layout(peek)
                        if len(info['daycols'])>=28:candidates.append(s)
                    except ValueError:continue
            if len(candidates)!=1:raise ValueError('未唯一识别完整原始月报页，请用 --raw-sheet 指定；不读取汇总成品作为原始记录')
            ws=candidates[0]
        rows=list(ws.values);info=layout(rows);period,days=infer_period(rows,info,period,path.name)
        if set(info['daycols'])!=set(range(1,days+1)):raise ValueError('原始表日号与所选月份天数不一致')
        year,month=map(int,period.split('-'))
        for day,col in info['daycols'].items():
            weekday=info['headers'][col].strip()[-1].replace('天','日')
            if weekday!='一二三四五六日'[dt.date(year,month,day).weekday()]:raise ValueError('逐日星期与所选年月不一致，请核对年份/月')
        top=info['top'];namecol,idcol=top.index('姓名'),top.index('账号')
        rulecol=next((top.index(k) for k in ['所属规则','门店','考勤规则','考勤组'] if k in top),None)
        if rulecol is None and not fallback_store:raise ValueError('原表缺少门店/考勤规则标识，请提供 --store')
        people=[];used=set()
        for rn,row in enumerate(rows[info['first']:],info['first']+1):
            if not row[namecol]:continue
            account=str(row[idcol] or '').strip()
            if not account or account in used:raise ValueError(f'账号缺失或重复: {ws.title}第{rn}行')
            used.add(account)
            metrics={label:(row[i].isoformat()[:10] if isinstance(row[i],(dt.date,dt.datetime)) else row[i])
                     for i,label in enumerate(info['headers']) if i not in info['daycols'].values()}
            if '职位' in metrics and '职务' not in metrics:metrics['职务']=metrics['职位']
            rule=str(row[rulecol] or '').strip() if rulecol is not None else fallback_store
            if not rule:raise ValueError(f'考勤规则/门店为空: {ws.title}第{rn}行')
            people.append({'id':account,'name':clean_name(row[namecol]),'raw_name':str(row[namecol]),
                'departed':'已离职' in str(row[namecol]),'source_row':rn,'source_sheet':ws.title,
                'attendance_rule':rule,'metrics':metrics,
                'daily':[{'date':f'{period}-{d:02}','source_cell':f'{openpyxl.utils.get_column_letter(info["daycols"][d]+1)}{rn}',
                          **parse_day(row[info['daycols'][d]])} for d in range(1,days+1)]})
        if not people:raise ValueError('原始月报没有人员数据')
        return {'period':period,'days':days,'source':str(path),'source_sheet':ws.title,'people':people,
                'layout':{'header_row':info['header']+1,'first_data_row':info['first']+1,'single_header':info['single']}}
    finally:wb.close()


def read_group(path,period,store):
    data=read_monthly(path,period,fallback_store=store)
    data['people']=[p for p in data['people'] if p['attendance_rule']==store]
    if not data['people']:raise ValueError('所选门店没有数据')
    data['store']=store
    return data


def route_units(data,book=None,stores=None):
    """Roster defines actual units; attendance rules and department paths provide evidence."""
    from attendance import number
    start=data['period']+'-01';end=f'{data["period"]}-{data["days"]:02}'
    def live(r):return (not r.get('join') or r['join']<=end) and (not r.get('exit') or r['exit']>=start)
    records=(book or {}).get('records',[])
    requested=list(dict.fromkeys(stores or []))
    units=requested or list(dict.fromkeys(r['store'] for r in records if live(r)))
    if not units:units=list(dict.fromkeys(p['attendance_rule'] for p in data['people']))
    aliases={u:{norm(u)} for u in units}
    for r in (book or {}).get('settings',[]):
        if r['store'] in units and (not r.get('period') or str(r['period'])==data['period']):
            aliases[r['store']].update(norm(v) for v in re.split(r'[;；,，\n]+',str(r.get('rule_aliases',''))) if norm(v))
    groups={u:{**{k:copy.deepcopy(v) for k,v in data.items() if k!='people'},'store':u,'people':[],'scope_issues':[]} for u in units}
    audit={'period':data['period'],'source_sheet':data['source_sheet'],'layout':data['layout'],'selected_units':units,
           'mappings':[],'excluded':[],'issues':[]};matched=set()
    known_units={norm(r['store']) for r in records}
    for p in data['people']:
        rawname=norm(re.sub(r'[（(]已离职[）)]','',p['raw_name']))
        path=str(p['metrics'].get('部门') or '')
        segments={norm(v) for v in re.split(r'[/;；>]+',path) if norm(v)}
        prefixes=segments|{norm(p['attendance_rule'])}|{norm(u) for u in units}
        keys={rawname}|{rawname[len(v):] for v in prefixes if v and rawname.startswith(v)}
        eligible=[r for r in records if live(r) or p['departed'] and number(next((v for k,v in p['metrics'].items() if k.startswith('实际出勤天数')),None))==0]
        account=[r for r in eligible if r.get('account') and str(r['account'])==p['id']]
        candidates=account or [r for r in eligible if not r.get('account') and norm(r['name']) in keys]
        owners={r['store'] for r in candidates}
        account_name_conflict=bool(account) and any(norm(r['name']) not in keys for r in account)
        evidence={u for u in units if norm(u) in segments or any(rawname.startswith(v) and rawname[len(v):] in {norm(r['name']) for r in candidates if r['store']==u} for v in aliases[u])}
        if len(owners)>1:
            narrowed=owners&evidence
            if len(narrowed)==1:owners=narrowed;candidates=[r for r in candidates if r['store'] in owners]
        conflicting_path=not account and len(owners)==1 and bool(segments&known_units) and norm(next(iter(owners))) not in segments&known_units
        if len(owners)==1 and not conflicting_path and not account_name_conflict:
            unit=next(iter(owners))
            if unit not in groups:audit['excluded'].append({'name':p['name'],'source_row':p['source_row'],'reason':'名册属于未选择的单位'});continue
            routed=copy.deepcopy(p);routed['name']=unit+next(r['name'] for r in candidates if r['store']==unit)
            groups[unit]['people'].append(routed)
            for r in candidates:
                if r['store']==unit:matched.add((r['store'],norm(r['name']),str(r.get('account') or '')))
            audit['mappings'].append({'name':next(r['name'] for r in candidates if r['store']==unit),'unit':unit,
                'attendance_rule':p['attendance_rule'],'source':f'{data["source_sheet"]}!A{p["source_row"]}',
                'roster_sources':[r['source'] for r in candidates if r['store']==unit],'basis':'账号+任职期间' if account else '姓名+任职期间；部门/姓名前缀核对'})
            continue
        affected=(owners&set(units))|{u for u in units if norm(p['attendance_rule']) in aliases[u] or aliases[u]&segments}
        worked=number(next((v for k,v in p['metrics'].items() if k.startswith('实际出勤天数')),None))
        zero=worked==0 and not any(d['punches'] or d['marked_missing_punches'] for d in p['daily'])
        if not records and p['attendance_rule'] in groups:
            groups[p['attendance_rule']]['people'].append(copy.deepcopy(p));continue
        reason='姓名/账号或实际部门归属冲突' if owners or conflicting_path else '原始人员未匹配到本月名册'
        audit['excluded'].append({'name':p['name'],'source_row':p['source_row'],'reason':reason,'zero_attendance':zero})
        if affected and not zero:
            for u in affected:
                issue={'name':p['name'],'field':'unit_scope','reason':reason+'；相关单位汇总暂留空，请核对本次名册',
                       'source':f'{data["source_sheet"]}!A{p["source_row"]}','blocking':True}
                groups[u]['scope_issues'].append(issue);audit['issues'].append(issue)
    for r in records:
        key=(r['store'],norm(r['name']),str(r.get('account') or ''))
        if r['store'] in groups and live(r) and key not in matched:
            issue={'name':r['name'],'field':'unit_scope','reason':'本月名册人员缺少唯一对应原始月报记录；不能按0出勤填补，相关单位汇总暂留空',
                   'source':r['source'],'blocking':True}
            if issue not in groups[r['store']]['scope_issues']:
                groups[r['store']]['scope_issues'].append(issue);audit['issues'].append(issue)
    if not any(g['people'] for g in groups.values()):raise ValueError('所选单位的名册与原始月报未匹配到人员，请核对输入范围、姓名/账号及月份')
    return list(groups.values()),audit
