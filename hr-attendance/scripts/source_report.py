"""Generic reporting from system statistics; no company pay rules or fixed roster."""
import copy
import datetime as dt
import re
import unicodedata
from attendance import number, fingerprint, FIELD_LABELS


def metric(person,prefix):
    key=next((k for k in person['metrics'] if k.startswith(prefix)),None)
    return person['metrics'].get(key) if key else None


def numeric(person,prefix):
    return number(metric(person,prefix))


def profiles_from_raw(raw,overrides=(),policy=None):
    by_id={r['employee_id']:r for r in overrides}
    if len(by_id)!=len(overrides):raise ValueError('员工资料账号重复')
    result=[]
    for i,p in enumerate(raw['people'],1):
        joined=metric(p,'入职日期')
        if isinstance(joined,(dt.datetime,dt.date)):joined=joined.isoformat()[:10]
        h=numeric(p,'每天计工小时') or numeric(p,'日标准工时')
        standard,expected=numeric(p,'标准工作时长'),numeric(p,'应出勤天数')
        inferred=False
        if h is None and standard is not None and expected and 0<standard/expected<=24:
            h=round(standard/expected,6);inferred=True
        if policy and inferred:h=None  # A system ratio is not an approved company day standard.
        row={'employee_id':p['id'],'name':p['name'],'role':str(metric(p,'职务') or ''),
          'join_date':str(joined or ''),'daily_hours':h,'pay_mode':'','report_order':i,
          'source':'原始月报；日标准仅用于单位折算，不等于公司认可计工规则' if inferred else '原始月报'}
        defaults=(policy or {}).get('profile_defaults',{})
        row.update({k:v for k,v in defaults.items() if v is not None})
        for rule in (policy or {}).get('role_rules',[]):
            if re.search(rule['pattern'],row['role']):
                row.update({k:v for k,v in rule.items() if k not in ('pattern','hours_from_role')})
                if rule.get('hours_from_role'):
                    matches=re.findall(r'(\d+(?:\.\d+)?)\s*小时',unicodedata.normalize('NFKC',row['role']))
                    row['daily_hours']=number(matches[0]) if len(set(matches))==1 else None
                    row['hours_basis']='用户选定的岗位小时标签规则'
        if policy:
            explicit_mode=metric(p,'计工方式') or metric(p,'计薪方式')
            if explicit_mode not in (None,'','--'):
                modes={'月薪':'monthly','小时工':'hourly','计时':'hourly','按小时':'hourly','按天':'daily','日薪':'daily'}
                row['pay_mode']=modes.get(str(explicit_mode),str(explicit_mode))
            explicit_hours=numeric(p,'每天计工小时') or numeric(p,'日标准工时')
            if explicit_hours is not None:row['daily_hours']=explicit_hours
            row['source']='原始月报人员及岗位 + 包内用户选定的通用计工规则；未使用系统工时比率替代日标准'
            if not row['role']:
                row.update(pay_mode='',daily_hours=None)
            if p['departed'] and numeric(p,'实际出勤天数')==0 and all(d['status'] in ('休息','未排班') for d in p['daily']):
                row.update(pay_mode='',daily_hours=None)
        row.update(by_id.get(p['id'],{}));result.append(row)
    return result


def prepare_monthly(rows,period,ids):
    result={}
    for row in rows:
        if row.get('period')!=period:raise ValueError('月度补充必须明确填写匹配的period，禁止沿用其他月份资料')
        if row.get('employee_id') not in ids:continue
        if row['employee_id'] in result:raise ValueError('月度补充账号重复')
        if set(row)-{'period','employee_id','opening_hours','uniform','meals','remarks','source','confirmed_by'}:
            raise ValueError('月度补充只允许期初及报餐/工衣/备注，不能注入本月计算结果')
        result[row['employee_id']]=row
    return result


def calculate_source(raw,profiles=(),monthly=()):
    profiles=profiles_from_raw(raw,profiles)
    by_id={p['employee_id']:p for p in profiles}
    monthly=prepare_monthly(monthly,raw['period'],{p['id'] for p in raw['people']})
    people=[];issues=[]
    def issue(p,field,reason,date='*',evidence=''):
        issues.append({'period':raw['period'],'employee_id':p['id'],'name':p['name'],'date':date,
          'field':field,'reason':reason,'suggestion':'','evidence':evidence,'fingerprint':p['fingerprint']})
    for source in raw['people']:
        p=copy.deepcopy(source);prof=by_id[p['id']];extra=monthly.get(p['id'],{})
        prof={**prof,**{k:extra.get(k,'') for k in ('uniform','meals','remarks')}}
        p['fingerprint']=fingerprint({'period':raw['period'],'store':raw['store'],'person':source,'profile':prof,'monthly':extra})
        h=number(prof.get('daily_hours'))
        events={e['key']:e for day in p['daily'] for e in day['events']}
        leave_columns=[(k,v) for k,v in p['metrics'].items() if k.startswith('事假')]
        day_leave=hour_leave=0
        if leave_columns:
            for key,value in leave_columns:
                amount=number(value) or 0
                if '小时' in key:hour_leave+=amount
                elif '(天)' in key or '（天）' in key:day_leave+=amount
                elif amount:issue(p,'leave_total_hours','原表事假统计缺少明确单位，未猜测换算',evidence=key)
        else:
            for e in events.values():
                if e['kind'].startswith('事假'):
                    if e['unit']=='天':day_leave+=e['amount']
                    else:hour_leave+=e['amount']
            if any(d['status']=='事假' and not any(e['kind'].startswith('事假') for e in d['events']) for d in p['daily']):
                issue(p,'leave_total_hours','原文事假格式不能解析，保留原记录，不编造数量')
        leave_hours=round(hour_leave,6) if not day_leave else None
        components=([f'{day_leave:g}天'] if day_leave else [])+([f'{hour_leave:g}小时'] if hour_leave else [])
        leave_display='+'.join(components) if components else 0
        for day in p['daily']:
            day.update({'expected_punches':None,'credited_hours':None,'flags':[],
              'calculation_punches':sorted(set(day['punches']+day['marked_missing_punches'])),
              'used_marked_missing_times':bool(day['marked_missing_punches']),
              'leave_hours':None,'overtime_hours':None,'timeoff_hours':None})
            if day['duplicate_punches']:day['flags'].append('重复时间已去重')
            if len(day['punches'])%2 and not day['system_missing']:
                issue(p,'punches','单数打卡不能直接判缺卡；需要该日班次或人工说明时再核实，不要求整月排班',day['date'],day['text'])
        late=numeric(p,'迟到时长');early=numeric(p,'早退时长')
        late_total=(late or 0)+(early or 0)
        if late is None and early is None:late_total=sum(d['system_late'] for d in p['daily'])
        missing=numeric(p,'缺卡次数')
        if missing is None:
            ambiguous=any(len(d['punches'])%2 and not d['system_missing'] for d in p['daily'])
            missing=None if ambiguous else sum(d['system_missing'] for d in p['daily'])
        if any(d['status']=='迟到早退' and not d['system_late'] for d in p['daily']) and late is None and early is None:
            issue(p,'late_minutes','原文提示迟到早退但没有分钟数，只对相关日期核实班次或说明')
            late_total=None
        for field,prefix,kind in [('overtime_hours','加班时长','加班'),('timeoff_hours','调休','调休')]:
            value=numeric(p,prefix)
            if value is None:
                group=[e for e in events.values() if e['kind']==kind]
                value=sum(e['amount']*(h if e['unit']=='天' else 1) for e in group) if all(e['unit']=='小时' or h for e in group) else None
            p[field]=value
        opening=number(extra.get('opening_hours'))
        if opening is None:opening=numeric(p,'上月余假/小时')
        if opening is None:opening=numeric(p,'期初余假/小时')
        if opening is None:
            prev=12 if raw['period'].endswith('-01') else int(raw['period'][5:])-1
            opening=numeric(p,f'{prev}月余假/小时')
        if opening is None:issue(p,'opening_hours','原月报没有期初余假，本月余额留空；需要计算余额时补期初资料，排班表不能提供此信息')
        if not prof['join_date']:issue(p,'join_date','原月报没有入职日期，保留空白；不根据首次打卡日期推断')
        paid=numeric(p,'带薪假期天')
        if paid is None:issue(p,'paid_rest_days','系统休息天数不等于带薪公休，未提供公司规则时该栏留空')
        balance=round(opening+p['overtime_hours']-p['timeoff_hours'],6) if all(v is not None for v in (opening,p['overtime_hours'],p['timeoff_hours'])) else None
        p.update({'profile':prof,'hours_per_day':h,'pay_mode':'source','source_work_hours':numeric(p,'实际工作时长'),
          'credited_hours':None,'expected_days':numeric(p,'应出勤天数'),'actual_days':numeric(p,'实际出勤天数'),
          'paid_rest_days':paid,'leave_hours':leave_hours,'leave_display':leave_display,'leave_deduction_hours':None,
          'leave_audit':[],'candidate_leave_hours':leave_hours,'opening_hours':opening,'opening_was_blank':opening is None,
          'late_minutes':late_total,'missing_cards':missing,'balance_hours':balance,'inactive_retained':False,
          'event_count':len(events),'basis':{'attendance':'原表应出勤、实际出勤直接保留，未重算公司计薪出勤',
          'hours':'原表实际工作时长；未进行按日取整、封顶或定额计工','leave':'原表事假申报统计，未扣除休息重叠或重算扣薪假',
          'late_missing':'采用月报系统统计/明确标记，没有另用排班重判'}})
        for field,prefix in [('expected_days','应出勤天数'),('actual_days','实际出勤天数'),('work_hours','实际工作时长')]:
            if numeric(p,prefix) is None:issue(p,field,f'原表没有{prefix}，未推算工资认可值')
        people.append(p)
    status={'period':raw['period'],'store':raw['store'],'raw_people':len(people),'included_people':len(people),'excluded_people':0,
      'pending_items':len(issues),'workflow_complete':not issues,'calculation_complete':not issues,'business_ready':False,
      'validation_scope':'source-month-report','calculation_basis':'source-statistics','version':'2.0',
      'issue_categories':{f:sum(i['field']==f for i in issues) for f in sorted({i['field'] for i in issues})}}
    return {'status':status,'source':raw['source'],'days':raw['days'],'people':people,'issues':issues,
      'field_labels':{**FIELD_LABELS,'join_date':'入职日期','work_hours':'系统实际工作小时'},'excluded':[],'confirmations':[],'review_questions':[]}
