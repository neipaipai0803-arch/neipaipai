"""Read-only XLSX ingestion, deterministic attendance calculations, JSON output."""
import argparse
import calendar
import csv
import datetime as dt
import hashlib
import json
import math
import re
from pathlib import Path

import openpyxl


def dump(path, obj):
    Path(path).write_text(json.dumps(obj, ensure_ascii=False, indent=2), encoding="utf-8")


def number(value):
    if value is None or (isinstance(value, str) and value.strip() in ("", "--", "/")):
        return None
    if isinstance(value, bool):
        raise ValueError("布尔值不能当工时")
    n = float(value)
    if not math.isfinite(n) or n < 0:
        raise ValueError(f"必须为有限非负数: {value}")
    return round(n, 6)


def clean_name(value):
    return re.sub(r"[（(]已离职[）)]", "", str(value or "")).strip()


def fingerprint(obj):
    return hashlib.sha256(json.dumps(obj, sort_keys=True, ensure_ascii=False).encode()).hexdigest()[:20]


def parse_day(text):
    text = str(text or "--")
    first = text.split("\n", 1)[0]
    time_candidates=re.findall(r'(?<!\d)(\d{1,2}:\d{1,2})(?!\d)',text)
    invalid_times=list(dict.fromkeys(t for t in time_candidates if not re.fullmatch(r'(?:[01]\d|2[0-3]):[0-5]\d',t)))
    punches = re.findall(r"(?<!\d)([012]\d:[0-5]\d)(?!\d)", re.sub(r"缺卡[（(][^）)]*[）)]","",first))
    punches = [x for x in punches if int(x[:2]) < 24]
    extra=re.findall(r"(?:迟到|早退)\d+(?:\.\d+)?分钟\s*[-－]\s*([012]\d:[0-5]\d)",text[len(first):])
    if extra:punches=sorted(punches+extra)
    raw_punches=list(punches)
    duplicate_punches=list(dict.fromkeys(t for t in punches if punches.count(t)>1))
    punches=list(dict.fromkeys(punches))
    missing_parts=re.findall(r"缺卡[（(]([^）)]+)[）)]",text)
    marked_missing_punches=[t for part in missing_parts for t in re.findall(r"(?<!\d)(?:[01]\d|2[0-3]):[0-5]\d(?!\d)",part)]
    system_missing=len(marked_missing_punches)
    system_late=sum(float(v) for v in re.findall(r"(?:迟到|早退)(\d+(?:\.\d+)?)分钟",text))
    events = []
    for m in re.finditer(r"(事假(?:（[^）]*）|连休\d+天)?|例休(?:半天|（[^）]*）)?|调休|加班|丧假|外出)(\d+(?:\.\d+)?)(小时|天)（([^）]+)）", text):
        kind, amount, unit, span = m.groups()
        events.append({"kind":kind, "amount":float(amount), "unit":unit, "span":span,
                       "key":f"{kind}|{amount}|{unit}|{span}"})
    if "未排班" in text or text.strip() == "--":
        status = "未排班"
    elif "事假" in text:
        status = "事假"
    elif "例休" in text:
        status = "例休"
    elif "调休" in text:
        status = "调休"
    elif "旷工" in text:
        status = "疑似旷工"
    elif "缺卡" in text:
        status = "缺卡"
    elif "迟到" in text or "早退" in text:
        status = "迟到早退"
    elif "休息" in text:
        status = "休息"
    elif "加班" in text:
        status = "加班"
    elif "外出" in text:
        status = "外出"
    else:
        status = "正常"
    return {"text":text,"punches":punches,"events":events,"status":status,"invalid_times":invalid_times,
            "raw_punches":raw_punches,"duplicate_punches":duplicate_punches,
            "marked_missing_punches":marked_missing_punches,
            "system_missing":system_missing,"system_late":system_late}


def read_raw(path, period, store):
    year, month = map(int, period.split("-"))
    days = calendar.monthrange(year, month)[1]
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        ws = wb.active
        rows = list(ws.values)
        hr = next((i for i,row in enumerate(rows[:12]) if "姓名" in row and "账号" in row), None)
        if hr is None:
            raise ValueError("未找到企业微信姓名/账号表头")
        top, sub = rows[hr], rows[hr+1]
        headers = [str(sub[i] or top[i] or "").strip() for i in range(len(top))]
        namecol, idcol = top.index("姓名"), top.index("账号")
        rulecol = top.index("所属规则") if "所属规则" in top else None
        daycols = {}
        for i, label in enumerate(headers):
            m = re.fullmatch(r"(\d{1,2})\s*星期[一二三四五六日天]", label)
            if m: daycols[int(m.group(1))] = i
        if set(daycols) != set(range(1,days+1)):
            raise ValueError("原始表日号与所选月份天数不一致")
        info = " ".join(str(x or "") for row in rows[:hr] for x in row)
        span = re.search(r"统计时间[:：]\s*(\d{1,2})-(\d{1,2})\s*[～~至]\s*(\d{1,2})-(\d{1,2})",info)
        if span and tuple(map(int,span.groups())) != (month,1,month,days):
            raise ValueError("统计时间与所选月份不一致")
        made = re.search(r"制表时间[:：]\s*(\d{4})-(\d{2})",info)
        if made:
            made_y,made_m = map(int,made.groups())
            inferred_y = made_y - (month > made_m)
            if year != inferred_y: raise ValueError("所选年份与导出时间不一致")
        people, used = [], set()
        for rn,row in enumerate(rows[hr+2:],hr+3):
            if not row[namecol]: continue
            if rulecol is not None and str(row[rulecol] or "").strip() != store: continue
            key = str(row[idcol] or "").strip()
            if not key or key in used: raise ValueError(f"账号缺失或重复: 第{rn}行")
            used.add(key)
            metrics = {headers[i]:(row[i].isoformat()[:10] if isinstance(row[i],(dt.date,dt.datetime)) else row[i]) for i in range(len(headers)) if i not in daycols.values()}
            people.append({"id":key,"name":clean_name(row[namecol]),"raw_name":str(row[namecol]),
                "departed":"已离职" in str(row[namecol]), "source_row":rn,"metrics":metrics,
                "daily":[{"date":f"{period}-{d:02}","source_cell":f"{openpyxl.utils.get_column_letter(daycols[d]+1)}{rn}",
                          **parse_day(row[daycols[d]])} for d in range(1,days+1)]})
        if not people: raise ValueError("所选门店没有数据")
        return {"period":period,"store":store,"days":days,"source":str(Path(path).resolve()),"people":people}
    finally:
        wb.close()


def read_csv(path):
    if not path: return []
    with open(path, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def feedback_rows(path):
    if not path: return []
    if str(path).lower().endswith(".csv"): return read_csv(path)
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        ws = wb["待确认事项"]
        rows = list(ws.values)
        headings = list(rows[0])
        fields = {"月份":"period","员工账号":"employee_id","日期":"date","字段":"field",
                  "回填值":"value","确认人":"confirmed_by","说明":"reason","输入指纹":"fingerprint"}
        result=[{v:row[headings.index(k)] for k,v in fields.items()} for row in rows[1:]
                if row[headings.index("回填值")] is not None]
        reverse={label:field for field,label in FIELD_LABELS.items()}
        for row in result:row["field"]=reverse.get(row["field"],row["field"])
        return result
    finally:
        wb.close()


def hours_feedback(path, period):
    if not path:return []
    wb=openpyxl.load_workbook(path,data_only=True,read_only=True)
    try:
        ws=wb["工时回填"];rows=list(ws.values);head=list(rows[0]);result=[]
        for row in rows[1:]:
            by=row[head.index("确认人")]
            if not by:continue
            for day in range(1,calendar.monthrange(*map(int,period.split('-')))[1]+1):
                val=row[head.index(str(day))]
                if val is not None:
                    result.append({"period":period,"employee_id":row[0],"date":f"{period}-{day:02}","field":"credited_hours","value":val,
                      "confirmed_by":by,"reason":row[head.index("说明")],"fingerprint":row[head.index("输入指纹")]})
        return result
    finally:wb.close()


FIELD_LABELS={"review":"月度出勤核对","employee_profile":"员工资料","policy":"计工规则","record":"每日记录修正","roster":"本月人员范围",
 "punches":"当天应打卡次数","leave_hours":"当天事假小时","overtime_hours":"批准加班小时","timeoff_hours":"余假补休小时",
 "credited_hours":"当天认可工时","late_minutes":"月度迟到早退分钟","missing_cards":"月度缺卡次数","paid_rest_days":"带薪休息天数",
 "expected_days":"应出勤天数","actual_days":"实际计薪出勤天数","leave_total_hours":"事假记录总小时","leave_deduction_hours":"事假扣出勤小时",
 "opening_hours":"上月余假小时","daily_hours":"每天计工小时"}


def shift_result(day, schedule, grace=0):
    """Use explicit daily segments, not a store-wide shift catalogue."""
    if not schedule.get("source") or not (schedule.get("confirmed_by") or schedule.get('source_is_user_supplied') is True):
        raise ValueError("每日排班须有来源，且为明确提供的资料或有确认人")
    segments=[]
    def minutes(t):
        if not re.fullmatch(r"(?:[01]\d|2[0-3]):[0-5]\d",t): raise ValueError("排班时间须为HH:MM")
        h,m=map(int,t.split(":"));return h*60+m
    for segment in str(schedule.get("segments") or "").split(";"):
        if not segment.strip():continue
        parts=segment.strip().split("-")
        if len(parts)!=2: raise ValueError("排班时段格式: 08:00-12:00;18:00-22:00")
        start,end=map(minutes,parts)
        if end<=start:end+=1440
        if segments and start<segments[-1][1]: raise ValueError("排班时段重叠或跨日多段不支持，请人工确认")
        segments.append((start,end))
    punches=[minutes(t) for t in day["punches"]]
    if len(segments)==1 and segments[0][1]>1440:
        start=segments[0][0]
        punches=sorted(value+1440 if value<start-720 else value for value in punches)
    adjusted=[]
    for value in punches:
        if adjusted and value<adjusted[-1]:value+=1440
        adjusted.append(value)
    needed=2*len(segments)
    if len(adjusted)!=needed:
        return {"expected":needed,"missing":max(0,needed-len(adjusted)),"late":None,"credited":None}
    late=0
    for i,(start,end) in enumerate(segments):
        arrival,departure=adjusted[2*i:2*i+2]
        late+=max(0,arrival-start-grace)+max(0,end-departure-grace)
    return {"expected":needed,"missing":0,"late":late,"credited":number(schedule.get("credited_hours"))}


def personal_leave_hours(person, daily_hours):
    """Unique request hours minus full rest days identified in the original daily records."""
    unique={e['key']:e for day in person['daily'] for e in day['events'] if e['kind'].startswith('事假')}
    if any(day['status']=='事假' and not any(e['kind'].startswith('事假') for e in day['events']) for day in person['daily']):
        return None,[], '存在无法解析的事假记录'
    if not unique:return 0,[],None
    if not daily_hours:return None,[],'缺少每天计工小时，无法折算申请天数或休息重叠'
    dates={day['date']:day for day in person['daily']};year=int(next(iter(dates))[:4]);audit=[]
    for event in unique.values():
        endpoints=re.findall(r'(\d{1,2})/(\d{1,2})',event['span'])
        if len(endpoints)!=2:return None,audit,'事假起止日期无法解析'
        try:
            first=dt.date(year,*map(int,endpoints[0]));last=dt.date(year,*map(int,endpoints[1]))
        except ValueError:return None,audit,'事假日期无效'
        if last<first or first.isoformat() not in dates or last.isoformat() not in dates:
            return None,audit,'跨月或跨年事假需要分配到本月，未自动猜测'
        requested=event['amount']*(daily_hours if event['unit']=='天' else 1)
        rest_dates=[date for date,day in dates.items() if first.isoformat()<=date<=last.isoformat() and day['status']=='休息']
        excluded=min(requested,len(rest_dates)*daily_hours)
        audit.append({'kind':event['kind'],'span':event['span'],'request_amount':event['amount'],'request_unit':event['unit'],
            'requested_hours':requested,'rest_dates':rest_dates,'rest_overlap_hours':excluded,'leave_hours':round(requested-excluded,6)})
    return round(sum(e['leave_hours'] for e in audit),6),audit,None


def rest_equivalent_audit(person, daily_hours):
    """Explain whole and partial rests without treating missing cards as absence."""
    full=[d for d in person['daily'] if d['status']=='休息']
    unique={}
    for day in person['daily']:
        for event in day['events']:
            if not event['kind'].startswith('例休'):continue
            item=unique.setdefault(event['key'],{**event,'source_cells':[],'source_dates':[]})
            if day['source_cell'] not in item['source_cells']:item['source_cells'].append(day['source_cell'])
            if day['date'] not in item['source_dates']:item['source_dates'].append(day['date'])
    entries=[];problems=[]
    for item in unique.values():
        hours=item['amount'] if item['unit']=='小时' else item['amount']*daily_hours if daily_hours else None
        equivalent=round(hours/daily_hours,6) if hours is not None and daily_hours else None
        endpoints=re.findall(r'(\d{1,2})/(\d{1,2})',item['span'])
        if len(endpoints)!=2 or endpoints[0][0]!=endpoints[1][0]:
            problems.append('例休跨月或起止日期不明，不能将整笔申报量自动分配到本月')
            equivalent=None
        if hours is None:problems.append('例休按天申报但日标准未知，无法折算小时')
        entries.append({**item,'declared_hours':hours,'equivalent_days':equivalent})
    declared_key=next((k for k in person['metrics'] if k.startswith('例休半天')),None)
    raw_hours=number(person['metrics'].get(declared_key)) if declared_key else None
    hours=sum(e['declared_hours'] for e in entries) if all(e['declared_hours'] is not None for e in entries) else None
    if raw_hours is not None and hours is not None and abs(raw_hours-hours)>1e-6:
        problems.append('原月汇总例休小时与去重申请小时不一致，保留两值不强行补齐')
    partial=sum(e['equivalent_days'] for e in entries) if all(e['equivalent_days'] is not None for e in entries) else None
    if any('例休' in d['text'] and not any(e['kind'].startswith('例休') for e in d['events']) for d in person['daily']):
        problems.append('存在无法解析的例休记录')
    raw_full=number(next((v for k,v in person['metrics'].items() if k.startswith('休息天数')),None))
    proposed=len(full)+partial if partial is not None else None
    inactive_export=person.get('departed') and number(next((v for k,v in person['metrics'].items() if k.startswith('实际出勤天数')),None))==0 and all(d['status']=='未排班' for d in person['daily'])
    if not inactive_export and raw_full is not None and all(v is None or abs(raw_full-v)>1e-6 for v in [len(full),proposed]):
        problems.append('原月汇总休息天数与逐日整休/折算公休均不一致，不能静默按较小值计薪；请核对原记录')
    total=round(len(full)+partial,6) if partial is not None and not problems else None
    return {'full_rest_dates':[d['date'] for d in full],'full_rest_cells':[d['source_cell'] for d in full],
            'full_rest_days':len(full),'partial_rest_event_count':len(entries),'partial_rest_hours':hours,
            'partial_rest_days':round(partial,6) if partial is not None else None,'equivalent_rest_days':total,
            'raw_partial_rest_hours':raw_hours,'raw_rest_days':raw_full,'inactive_unplanned_export':bool(inactive_export),'entries':entries,'problems':problems,
            'basis':'整天休息 + 去重例休申报小时/个人日标准；不用申请时段跨度，不用异常天数，不再次扣已包含的公休'}


TEXT_FIELDS = {"review","employee_profile","policy","record","roster"}
NUM_FIELDS = {"punches","leave_hours","overtime_hours","timeoff_hours","credited_hours",
              "late_minutes","missing_cards","paid_rest_days","expected_days","actual_days",
              "leave_total_hours","leave_deduction_hours","opening_hours","daily_hours"}
MONTH_FIELDS = {"review","employee_profile","policy","roster","late_minutes","missing_cards",
                "paid_rest_days","expected_days","actual_days","leave_total_hours","leave_deduction_hours","opening_hours","daily_hours"}


def calculate(raw, profiles=None, rules=None, confirmations=None, schedules=None):
    profiles, rules, confirmations = profiles or [], rules or {}, confirmations or []
    period, days, store = raw["period"],raw["days"],raw["store"]
    if rules and (rules.get("period") != period or rules.get("store") != store):
        raise ValueError("规则的月份/门店不匹配")
    profilemap = {}
    for p in profiles:
        if not p.get("employee_id") or p["employee_id"] in profilemap: raise ValueError("员工资料账号缺失或重复")
        profilemap[p["employee_id"]] = {k:"" if v is None else str(v) for k,v in p.items()}
    ids = {p["id"] for p in raw["people"]}
    if set(profilemap)-ids: raise ValueError("员工资料中存在原始表没有的账号，请先核查人员名单")
    schedulemap={}
    valid_dates={d["date"] for p in raw["people"] for d in p["daily"]}
    for row in schedules or []:
        key=(row.get("employee_id"),row.get("date"))
        if key in schedulemap or key[0] not in ids or key[1] not in valid_dates:
            raise ValueError("每日排班账号、日期缺失/不匹配或重复")
        schedulemap[key]=row
    fps = {p["id"]:fingerprint({"period":period,"store":store,"person":p,"profile":profilemap.get(p["id"]),"rules":rules,
           "schedules":sorted([row for (pid,_),row in schedulemap.items() if pid==p["id"]],key=lambda x:x["date"])}) for p in raw["people"]}
    conf = {}
    for c in confirmations:
        if c.get("value") is None or str(c.get("value")).strip()=="": continue
        if c.get("period") != period or c.get("employee_id") not in ids: raise ValueError("回填月份或员工账号不匹配")
        if not str(c.get("confirmed_by") or "").strip() or not str(c.get("reason") or "").strip(): raise ValueError("回填必须有确认人和说明")
        if c.get("fingerprint") != fps[c["employee_id"]]: raise ValueError("原始数据/资料/规则已变化，旧回填失效，请使用新疑问清单重新确认")
        f, date = c.get("field"),c.get("date")
        if f not in TEXT_FIELDS|NUM_FIELDS: raise ValueError(f"不支持的回填字段: {f}")
        if f in MONTH_FIELDS:
            if date != "*": raise ValueError("月度字段日期必须为 *")
        elif date not in [d["date"] for p in raw["people"] if p["id"]==c["employee_id"] for d in p["daily"]]:
            raise ValueError("回填日期不在所选月份内")
        key = (c["employee_id"],date,f)
        if key in conf: raise ValueError("重复回填，必须合并后重跑")
        val = number(c["value"]) if f in NUM_FIELDS else str(c["value"]).strip()
        if f=="punches" and val not in (0,2,4,6): raise ValueError("应打卡次数仅支持0/2/4/6")
        if f in ("credited_hours","leave_hours","timeoff_hours","overtime_hours","daily_hours") and (val is None or val>24): raise ValueError("每日小时须在0至24之间")
        if f in ("actual_days","expected_days","paid_rest_days") and (val is None or val>days): raise ValueError("天数超出月份")
        if f=="missing_cards" and not val.is_integer(): raise ValueError("缺卡次数必须是整数")
        if f in ("review","employee_profile","policy") and val!="accept": raise ValueError("确认字段填写 accept")
        if f=="roster" and val not in ("include","exclude"): raise ValueError("人员范围填include/exclude")
        conf[key] = {**c,"value":val}
    issues, results, excluded, issuekeys = [],[],[],set()
    def issue(p,date,field,reason,suggestion="",evidence="",force=False):
        key=(p["id"],date,field)
        if key in conf and not force: return
        if key in issuekeys:return
        issuekeys.add(key)
        issues.append({"period":period,"employee_id":p["id"],"name":p["name"],"date":date,
            "field":field,"reason":reason,"suggestion":suggestion,"evidence":evidence,
            "value":None,"confirmed_by":None,"note":None,"fingerprint":fps[p["id"]]})
    for person in raw["people"]:
        p = json.loads(json.dumps(person,ensure_ascii=False))
        pid,m = p["id"],p["metrics"]
        prof=profilemap.get(pid,{})
        get=lambda field,date="*": conf.get((pid,date,field),{}).get("value")
        def metric(prefix):
            key=next((x for x in m if x.startswith(prefix)),None)
            return number(m.get(key)) if key else None
        source_mode=rules.get('validation_mode') in ('sample-inferred','user-selected-rules') and rules.get('defaults',{}).get('trust_provided_source_facts') is True
        inactive_retained=person['departed'] and rules.get('defaults',{}).get('retain_departed_employees') is True and metric('实际出勤天数')==0 and all(day['status'] in ('休息','未排班') for day in p['daily'])
        if person["departed"]:
            roster=get("roster")
            if roster=="exclude": excluded.append({"employee_id":pid,"name":p["name"],"reason":conf[(pid,"*","roster")]["reason"]});continue
            if roster is None and rules.get('defaults',{}).get('retain_departed_employees') is not True: issue(p,"*","roster","原始姓名标记已离职，请核实本月是否仍需结算","include / exclude")
        required_profile=('name','role','pay_mode') if rules.get('defaults',{}).get('allow_missing_join_date') else ('name','role','join_date','pay_mode')
        missing_profile=any(not prof.get(f) for f in required_profile)
        if not inactive_retained and (missing_profile or not prof or not prof.get('confirmed_by') and not (source_mode and prof.get('source'))):
            issue(p,"*","employee_profile","员工姓名、岗位或计工方式不足以可靠核算，请核实缺失字段","accept",prof.get("source",""),force=missing_profile)
        if prof.get("pay_mode") and prof["pay_mode"] not in ("monthly","hourly","daily"):
            raise ValueError("计工方式须为monthly/hourly/daily")
        joined=dt.date.fromisoformat(prof["join_date"]) if prof.get("join_date") else None
        active_calendar_days=sum(day['status']!='未排班' for day in p['daily'])
        # An exported "departed" label describes the export date, not necessarily a departure in this month.
        partial_month=(p["departed"] and active_calendar_days<days) or bool(joined and joined>dt.date.fromisoformat(period+"-01"))
        if not rules.get("confirmed_by") and not source_mode:
            issue(p,"*","policy","公司计工规则尚未经人事确认","accept",rules.get("source",""))
        complete_schedule=all((pid,d["date"]) in schedulemap for d in p["daily"])
        if not complete_schedule and not source_mode: issue(p,"*","review","缺少完整每日排班，需核对系统统计与实际出勤","accept")
        h=get("daily_hours")
        if h is None: h=number(prof.get("daily_hours"))
        if h==0: raise ValueError("每天计工小时必须大于0")
        if h is None and not inactive_retained: issue(p,"*","daily_hours","缺少公司认可的每天计工小时")
        opening=get("opening_hours")
        if opening is None: opening=number(prof.get("opening_hours"))
        opening_was_blank=opening is None
        if opening is None and rules.get('defaults',{}).get('opening_blank_as_zero') is True:opening=0
        if opening is None: issue(p,"*","opening_hours","缺少上月余假；空白不能当0")
        rest=get("paid_rest_days")
        needs_rest=prof.get("pay_mode")=="monthly" and not partial_month
        rest_from_raw=rules.get('defaults',{}).get('paid_rest_source')=='raw-rest-equivalent'
        if rest is None and needs_rest and not rest_from_raw:
            if rules.get('defaults',{}).get('paid_rest_source')=='raw-rest-days':rest=metric('休息天数')
            else:rest=number(rules.get("employees",{}).get(pid,{}).get("paid_rest_days",rules.get("defaults",{}).get("paid_rest_days")))
        if rest is None and needs_rest and not rest_from_raw: issue(p,"*","paid_rest_days","本次规则要求的休息天数缺失，请核实该员工原始字段；不自动回退固定5天")
        seen=set();events=[];odd=[];schedule_late=[];schedule_missing=[];allocated_events=set()
        for d in p["daily"]:
            date=d["date"]
            correction=get("record",date)
            if correction is not None:
                original=d["text"];d.update(parse_day(correction));d["original_text"]=original
            for ev in d["events"]:
                if ev["key"] not in seen: seen.add(ev["key"]);events.append(ev)
            punch_count=get("punches",date)
            sr=None
            if (pid,date) in schedulemap:
                sr=shift_result(d,schedulemap[(pid,date)],number(rules.get("defaults",{}).get("grace_minutes")) or 0)
                if punch_count is None:punch_count=sr["expected"]
                schedule_late.append(sr["late"]);schedule_missing.append(sr["missing"])
                d["schedule"]=schedulemap[(pid,date)]
                if sr["late"] is None and get("late_minutes") is None:
                    issue(p,"*","late_minutes","排班与打卡数量不一致，无法确定迟到早退，需人事确认")
            elif punch_count is not None and get("late_minutes") is None:
                # A punch count confirms missing cards, not the timing of arrivals/departures.
                pass
            if punch_count is None and len(d["punches"])%2 and not d["system_missing"]:
                odd.append(date)
                if get("missing_cards") is None: issue(p,date,"punches","打卡次数为单数，需要实际排班核查；可能多卡或缺卡","0 / 2 / 4 / 6",d["text"])
            d["expected_punches"]=punch_count
            d["flags"]=[]
            if d["duplicate_punches"]:d["flags"].append("重复时间已去重")
            if sr and sr["late"] is not None and sr["late"]>0:d["flags"].append("迟到早退")
            if sr and sr["missing"]>0:d["flags"].append("缺卡")
            elif punch_count is None and len(d["punches"])%2 and not d["system_missing"]:d["flags"].append("打卡次数待核实")
            d["credited_hours"]=get("credited_hours",date)
            d['calculation_punches']=list(d['punches'])
            d['used_marked_missing_times']=False
            if rules.get('defaults',{}).get('use_marked_missing_times') is True and d['marked_missing_punches']:
                d['calculation_punches']=sorted(set(d['punches']+d['marked_missing_punches']))
                d['used_marked_missing_times']=True
                d['flags'].append('按缺卡标记时间计工')
            if d["credited_hours"] is None and sr and sr["late"]==0 and d["status"] not in ("事假","调休","例休","疑似旷工"):
                d["credited_hours"]=sr["credited"]
            d["leave_hours"]=get("leave_hours",date)
            d["overtime_hours"]=get("overtime_hours",date)
            d["timeoff_hours"]=get("timeoff_hours",date)
            if rules.get("defaults",{}).get("use_recorded_approvals") is True:
                for word,field in [("加班","overtime_hours"),("调休","timeoff_hours")]:
                    evs=[e for e in d["events"] if e["kind"]==word]
                    if evs and d[field] is None:
                        fresh=[e for e in evs if e["key"] not in allocated_events]
                        if all(e["unit"]=="小时" or h is not None for e in fresh):
                            d[field]=sum(e["amount"]*(h if e["unit"]=="天" else 1) for e in fresh)
                            allocated_events.update(e["key"] for e in fresh)
                            d[field+"_basis"]="原始申请记录，按事件去重汇总"
            if prof.get("pay_mode")=="hourly" and d["credited_hours"] is None:
                if d.get('invalid_times'):
                    issue(p,date,'credited_hours','时间格式无效，请核对后再计算，不忽略错误时间',evidence=d['text'])
                elif d["status"] in ("休息","未排班"): d["credited_hours"]=0
                elif rules.get("defaults",{}).get("hourly_calculation")=="capped-floor":
                    times=[int(t[:2])*60+int(t[3:]) for t in d['calculation_punches']]
                    if not times and d['status']=='疑似旷工' and rules.get('defaults',{}).get('no_punch_absence_zero') is True:
                        d['credited_hours']=0;d['credited_basis']='样本候选：系统旷工且无打卡，当日计工为0，保留原旷工标注'
                    elif times and len(times)%2==0 and all(times[i+1]>=times[i] for i in range(0,len(times),2)):
                        hours=sum(times[i+1]-times[i] for i in range(0,len(times),2))/60
                        d["credited_hours"]=min(number(rules.get("defaults",{}).get("hourly_cap_hours",7)),math.floor(hours+1e-9))
                        d["credited_basis"]="样本候选：分段时长合计后向下取整，按上限封顶"
                        if d['used_marked_missing_times']:d['credited_basis']+='；依用户要求纳入缺卡标记时间，非真实刷卡'
                    elif not times and d["status"]=="事假" and any(e["kind"].startswith("事假") and (e['unit']=='天' and e['amount']>=1 or e['unit']=='小时' and h is not None and e['amount']>=h) for e in d["events"]):
                        d["credited_hours"]=0;d["credited_basis"]="样本候选：全天事假且无打卡"
                if d["credited_hours"] is None: issue(p,date,"credited_hours","需按有效计工标准确认当天工时，不能采用首末打卡差",evidence=d["text"])
            if d["status"]=="疑似旷工" and d["leave_hours"] is None and not source_mode:
                issue(p,date,"leave_hours","系统旷工需结合换班、假勤核实，不自动扣款",evidence=d["text"])
        leave_events=[e for e in events if e["kind"].startswith("事假")]
        candidate_leave=(sum(e["amount"]*(h if e["unit"]=="天" else 1) for e in leave_events)
                         if h is not None or all(e["unit"]=="小时" for e in leave_events) else None)
        derived_leave,leave_audit,leave_error=(personal_leave_hours(p,h) if rules.get('defaults',{}).get('leave_exclude_recorded_rest_days') is True else (None,[],None))
        leave=get("leave_total_hours")
        if leave is None:
            if prof.get("pay_mode")=="hourly" and rules.get("defaults",{}).get("hourly_leave_in_credited_hours") is True:leave=0
            elif rules.get('defaults',{}).get('leave_exclude_recorded_rest_days') is True:
                leave=derived_leave
                if leave is None:issue(p,'*','leave_total_hours',leave_error or '无法确定事假小时')
            elif not any(d["status"] in ("事假","疑似旷工") for d in p["daily"]): leave=0
            elif all(d["leave_hours"] is not None for d in p["daily"] if d["status"] in ("事假","疑似旷工")):
                leave=sum(d["leave_hours"] or 0 for d in p["daily"])
            else: issue(p,"*","leave_total_hours","事假申请跨度可能含例休或非计工时段，需核实应扣小时",str(candidate_leave) if candidate_leave is not None else "",json.dumps(leave_events,ensure_ascii=False))
        deduction=get("leave_deduction_hours")
        if deduction is None:
            if leave==0:deduction=0
            elif rules.get('defaults',{}).get('leave_exclude_recorded_rest_days') is True and derived_leave is not None:deduction=derived_leave
            elif rules.get("defaults",{}).get("leave_report_equals_deduction") is True:deduction=leave
            elif prof.get("pay_mode")=="monthly":
                issue(p,"*","leave_deduction_hours","请假记录的日历天数可能含例休，需确认实际扣出勤小时；不可直接用请假天数相减")
        overtime_events=[e for e in events if e["kind"]=="加班"]
        off_events=[e for e in events if e["kind"]=="调休"]
        for evs,field in [(overtime_events,"overtime_hours"),(off_events,"timeoff_hours")]:
            for d in p["daily"]:
                if any(ev["key"] in {x["key"] for x in evs} for ev in d["events"]) and d[field] is None:
                    issue(p,d["date"],field,"需核实申请已批准及实际计入小时",evidence=d["text"])
        for d in p["daily"]:
            for word,field in [("加班","overtime_hours"),("调休","timeoff_hours")]:
                if word in d["text"] and not any(e["kind"]==word for e in d["events"]) and d[field] is None:
                    issue(p,d["date"],field,"原文包含假勤但申请格式无法解析，需确认小时",evidence=d["text"])
            if d["status"]=="缺卡" and not d["system_missing"] and get("missing_cards") is None:
                issue(p,"*","missing_cards","原始记录明确提示缺卡，请核实次数")
            if d["status"]=="迟到早退" and not d["system_late"] and not complete_schedule and get("late_minutes") is None:
                issue(p,"*","late_minutes","原始记录提示迟到早退，请结合排班核实分钟")
        ot=None if any(x["field"]=="overtime_hours" and x["employee_id"]==pid for x in issues) else sum(d["overtime_hours"] or 0 for d in p["daily"])
        off=None if any(x["field"]=="timeoff_hours" and x["employee_id"]==pid for x in issues) else sum(d["timeoff_hours"] or 0 for d in p["daily"])
        late=get("late_minutes")
        if late is None:
            late=sum(schedule_late) if complete_schedule and all(x is not None for x in schedule_late) else ((metric("迟到时长") or 0)+(metric("早退时长") or 0)+sum(d['system_late'] for d in p['daily']) if not complete_schedule else None)
            if not complete_schedule:
                # Prefer the explicit daily annotations when present, avoiding aggregate double counting.
                annotated=sum(d['system_late'] for d in p['daily'])
                if annotated:late=annotated
        missing=get("missing_cards")
        if missing is None:
            if odd and any(d["expected_punches"] is None for d in p["daily"] if d["date"] in odd): missing=None
            else: missing=sum(max(0,int(d["expected_punches"])-len(d["punches"])) if d["expected_punches"] is not None else d['system_missing'] for d in p['daily'])
        rest_audit=rest_equivalent_audit(p,h)
        if rest_from_raw and rest is None and prof.get('pay_mode') in ('monthly','daily'):
            rest=rest_audit['equivalent_rest_days']
            if rest is None:
                issue(p,'*','paid_rest_days','；'.join(rest_audit['problems']) or '无法从附件一核定整休与半天例休')
        expected=get("expected_days")
        incomplete_period=not inactive_retained and prof.get('pay_mode')=='monthly' and metric('应出勤天数') is None and any(d['status']=='未排班' for d in p['daily'])
        if expected is None and incomplete_period:
            issue(p,'*','expected_days','缺少应出勤且含未排班日期，无法确认完整计薪期间；不自动按整月计算，请核对有效在职/排班期间')
        if expected is None and not incomplete_period and rest is not None and not partial_month and prof.get("pay_mode")=="monthly": expected=days-rest
        if expected is None and partial_month and source_mode and prof.get('pay_mode')=='monthly': expected=metric('应出勤天数')
        if expected is None and partial_month and not source_mode: issue(p,"*","expected_days","当月入离职，应出勤天数须按有效在职期间确认")
        mode=prof.get("pay_mode")
        actual=get("actual_days")
        credited=None
        if inactive_retained and actual is None:actual=0
        if mode=="hourly":
            if all(d["credited_hours"] is not None for d in p["daily"]): credited=sum(d["credited_hours"] for d in p["daily"])
        elif mode=="monthly" and h and expected is not None and deduction is not None and not partial_month:
            if actual is None: actual=round(expected-deduction/h,6)
        elif mode=='daily' or mode=='monthly' and partial_month:
            if actual is None:actual=metric('实际出勤天数')
            if actual is None:issue(p,'*','actual_days','原始月报缺少该人员的实际出勤天数，需核实')
        elif mode!="hourly" and actual is None: issue(p,"*","actual_days","按天、离职或计工方式不明，需确认实际计薪出勤天数")
        if actual is not None and actual<0: raise ValueError("事假超过应出勤，需核对规则与原始数据")
        balance=round(opening+ot-off,6) if all(x is not None for x in [opening,ot,off]) else None
        p.update({"profile":prof,"hours_per_day":h,"opening_hours":opening,"paid_rest_days":rest,
            "pay_mode":mode,"expected_days":expected,"actual_days":actual,"leave_hours":leave,"leave_deduction_hours":deduction,
            'opening_was_blank':opening_was_blank,'inactive_retained':inactive_retained,'leave_audit':leave_audit,'rest_audit':rest_audit,
            "candidate_leave_hours":candidate_leave,"late_minutes":late,"missing_cards":missing,
            "overtime_hours":ot,"timeoff_hours":off,"balance_hours":balance,"credited_hours":credited,
            "event_count":len(events),"fingerprint":fps[pid]})
        results.append(p)
    status={"period":period,"store":store,"raw_people":len(raw["people"]),"included_people":len(results),
        "excluded_people":len(excluded),"pending_items":len(issues),"workflow_complete":not issues,'calculation_complete':not issues,
        "business_ready":not issues and rules.get("validation_mode") not in ("historical-replay","sample-inferred"),
        "validation_scope":rules.get("validation_mode","current-inputs"),
        "version":"1.0","issue_categories":{f:sum(i["field"]==f for i in issues) for f in sorted({i["field"] for i in issues})}}
    return {"status":status,"source":raw["source"],"days":days,"people":results,"issues":issues,"field_labels":FIELD_LABELS,
        "excluded":excluded,"confirmations":list(conf.values())}


def main():
    ap=argparse.ArgumentParser()
    ap.add_argument("--raw",required=True);ap.add_argument("--period",required=True);ap.add_argument("--store",required=True)
    ap.add_argument("--out",required=True);ap.add_argument("--profiles");ap.add_argument("--rules")
    ap.add_argument("--confirmations");ap.add_argument("--feedback");ap.add_argument("--schedules");ap.add_argument("--hours-feedback");ap.add_argument('--questions')
    args=ap.parse_args()
    if not re.fullmatch(r"\d{4}-\d{2}",args.period): raise ValueError("月份应为YYYY-MM")
    out=Path(args.out);out.mkdir(parents=True,exist_ok=True)
    if Path(args.raw).resolve().parent==out.resolve(): raise ValueError("输出目录须与原始文件目录分开")
    raw=read_raw(args.raw,args.period,args.store)
    rules=json.loads(Path(args.rules).read_text(encoding="utf-8-sig")) if args.rules else {}
    merged={}
    for group in [read_csv(args.confirmations),feedback_rows(args.feedback),hours_feedback(args.hours_feedback,args.period)]:
        groupkeys=set()
        for row in group:
            key=tuple(row.get(k) for k in ("period","employee_id","date","field"))
            if key in groupkeys:raise ValueError("同一个输入文件中有重复回填")
            groupkeys.add(key);merged[key]=row
    confirmations=list(merged.values())
    result=calculate(raw,read_csv(args.profiles),rules,confirmations,read_csv(args.schedules))
    if args.questions:
        questions=json.loads(Path(args.questions).read_text(encoding='utf-8-sig'))
        if any(q.get('period')!=args.period or not q.get('id') or not q.get('question') for q in questions):raise ValueError('询问清单月份或必需字段不匹配')
        result['review_questions']=questions
        pending=sum(q.get('status') not in ('已解决','已核实','取消') for q in questions)
        result['status']['reference_questions_pending']=pending
        if pending:
            result['status']['pending_items']+=pending
            result['status']['issue_categories']['reference_questions']=pending
            result['status']['workflow_complete']=False;result['status']['business_ready']=False
    dump(out/"data.json",result);dump(out/"status.json",result["status"])
    print(json.dumps(result["status"],ensure_ascii=False))


if __name__=="__main__": main()
