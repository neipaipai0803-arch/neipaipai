"""Generic monthly reports. The packaged user-selected payroll rules run by default."""
import argparse
import calendar
import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys

import openpyxl
from attendance import read_raw, read_csv, calculate, dump, feedback_rows, hours_feedback
from source_report import calculate_source, profiles_from_raw, prepare_monthly
from shift_info import read_shift_information, attach_shift_analysis

PACKAGE=Path(__file__).resolve().parents[1]
STATIC_FIELDS={'employee_id','name','role','join_date','pay_mode','daily_hours','report_order','source','confirmed_by'}
MONTH_FIELDS={'employee_id','opening_hours','uniform','meals','remarks','source'}


def metadata_from_rows(rows,period=None,store=None):
    hr=next((i for i,row in enumerate(rows[:12]) if '姓名' in row and '账号' in row),None)
    if hr is None:raise ValueError('未找到原始月报姓名/账号表头')
    info=' '.join(str(v or '') for row in rows[:hr] for v in row)
    span=re.search(r'统计时间[:：]\s*(\d{1,2})-(\d{1,2})\s*[～~至]\s*(\d{1,2})-(\d{1,2})',info)
    made=re.search(r'制表时间[:：]\s*(\d{4})-(\d{2})',info)
    inferred=None
    if span and made:
        month,start,last_month,last=map(int,span.groups())
        year,export_month=map(int,made.groups());year-=month>export_month
        if not 1<=month<=12 or month!=last_month or start!=1 or last!=calendar.monthrange(year,month)[1]:
            raise ValueError('统计时间不是完整单月，请核查原始月报')
        inferred=f'{year:04d}-{month:02d}'
    if period and (not re.fullmatch(r'\d{4}-\d{2}',period) or inferred and period!=inferred):
        raise ValueError('指定月份与原始统计时间不一致')
    period=period or inferred
    if not period:raise ValueError('原表没有足够信息识别年份/月，请显式传入 --period YYYY-MM')
    header=rows[hr]
    if '所属规则' not in header and not store:raise ValueError('原表缺少门店标识，请显式传入 --store')
    if '所属规则' in header:
        rc,nc=header.index('所属规则'),header.index('姓名')
        stores={str(r[rc]).strip() for r in rows[hr+2:] if r[nc] and r[rc]}
        if store and store not in stores:raise ValueError('指定门店不在原始月报中')
        if not store:
            if len(stores)!=1:raise ValueError('原表包含多门店，请用 --store 选择要生成的门店')
            store=next(iter(stores))
    return period,store


def read_metadata(raw_path,period=None,store=None):
    wb=openpyxl.load_workbook(raw_path,data_only=True,read_only=True)
    try:return metadata_from_rows(list(wb.active.values),period,store)
    finally:wb.close()


def load_configuration(raw,package=PACKAGE,profiles_path=None,monthly_path=None,rules_path=None,mode='payroll'):
    files=[]
    overrides=read_csv(profiles_path)
    if profiles_path:
        files.append(Path(profiles_path).resolve())
        if any(set(row)-STATIC_FIELDS for row in overrides):
            raise ValueError('员工档案只允许静态字段；期初余额、报餐等须在有period的月度补充中提供')
    monthly=read_csv(monthly_path)
    if monthly_path:files.append(Path(monthly_path).resolve())
    extras=prepare_monthly(monthly,raw['period'],{p['id'] for p in raw['people']})
    bundled=package/'assets/公司规则.json'
    policy_file=Path(rules_path).resolve() if rules_path else bundled
    policy=None
    if policy_file.exists():
        files.append(policy_file)
        candidate=json.loads(policy_file.read_text(encoding='utf-8-sig'))
        if mode=='payroll' and candidate and candidate.get('enabled',True):
            policy=candidate
            if policy.get('period') not in (None,raw['period']) or policy.get('store') not in (None,raw['store']):
                raise ValueError('计工规则限定的月份或门店与原表不匹配')
            policy['period']=raw['period'];policy['store']=raw['store']
            policy.setdefault('validation_mode','sample-inferred')
            policy.setdefault('defaults',{}).setdefault('trust_provided_source_facts',True)
            policy['defaults'].setdefault('retain_departed_employees',True)
            policy['defaults'].setdefault('use_marked_missing_times',True)
    elif rules_path:raise FileNotFoundError(policy_file)
    if mode=='payroll' and policy is None:
        raise ValueError('默认任务必须启用公司计工规则；规则缺失或关闭时不能偷偷改成系统统计。仅用户明确要求原表整理时使用--mode source')
    profiles=profiles_from_raw(raw,overrides,policy)
    for profile in profiles:
        extra=extras.get(profile['employee_id'],{})
        person=next(p for p in raw['people'] if p['id']==profile['employee_id'])
        aliases={'opening_hours':('期初余假/小时','上月余假/小时',f'{12 if raw["period"].endswith("-01") else int(raw["period"][5:])-1}月余假/小时'),
                 'uniform':('工衣代扣/退',),'meals':('报餐',),'remarks':('备注',)}
        for k,names in aliases.items():
            source_value=next((v for name,v in person['metrics'].items() if any(name.startswith(prefix) for prefix in names) and v not in (None,'','--')),'')
            profile[k]=extra.get(k,source_value)
    config={'package_version':'3.1','input_mode':'generic-raw-report','store':raw['store'],'period':raw['period'],
      'mode':'company-policy' if policy else 'source-statistics','embedded_employee_records':0,
      'source':'原始月报 + 包内用户选定的旧版通用计工规则；不读取历史人工成品，不预置固定门店、人员或月份',
      'rules_authority':(policy or {}).get('confirmed_by','用户明确选择原表统计整理'),
      'monthly_snapshot_loaded':bool(monthly),'monthly_snapshot_period':raw['period'] if monthly else None,
      'schedule_required_for_default_report':False}
    return profiles,policy,files,config


def build_result(raw_path,period=None,store=None,package=PACKAGE,confirmations=(),schedules=(),
                 profiles_path=None,monthly_path=None,rules_path=None,shift_paths=(),mode='payroll'):
    period,store=read_metadata(raw_path,period,store)
    raw=read_raw(raw_path,period,store)
    profiles,policy,files,config=load_configuration(raw,package,profiles_path,monthly_path,rules_path,mode)
    shift_paths=list(dict.fromkeys(Path(p).resolve() for p in shift_paths))
    shift_info=read_shift_information(shift_paths,raw) if shift_paths else None
    assigned=[*schedules,*(shift_info['roster'] if shift_info else [])]
    files.extend(shift_paths)
    if policy:
        result=calculate(raw,profiles,policy,list(confirmations),assigned)
        result['status']['calculation_basis']='company-policy'
        result['data_gaps']=[{'period':period,'employee_id':p['employee_id'],'name':p['name'],'field':'join_date',
                             'reason':'附件一未提供入职日期；保留空白，不从首次打卡推断，不阻塞按已选规则计算'}
                             for p in profiles if not p.get('join_date')]
        if result['data_gaps']:result['status']['business_ready']=False
        result['status']['optional_data_gaps']=len(result['data_gaps'])
        if any(not r.get('confirmed_by') for r in assigned):
            result['status']['business_ready']=False
            result['status']['schedule_authority']='按提供的排班试算，未冒充单独的人事签核'
    else:
        if confirmations:
            raise ValueError('读取计工回填前须通过--rules明确公司规则；读取排班作独立对照本身无需启用计薪规则')
        result=calculate_source(raw,profiles,read_csv(monthly_path))
    if shift_info:
        result=attach_shift_analysis(result,shift_info)
        config['source']+='；已读取本次提供的排班信息并记录识别类型与单元格出处'
    config['shift_information_supplied']=bool(shift_paths)
    config['shift_input_types']=list(dict.fromkeys(k for f in (shift_info or {}).get('files',[]) for k in f['kinds']))
    result['configuration']=config
    result['review_questions']=[]
    return result,files


def node_runtime():
    bundled=Path(sys.executable).resolve().parent.parent/'node/bin/node.exe'
    node=os.environ.get('CODEX_NODE') or (str(bundled) if bundled.is_file() else shutil.which('node'))
    if not node:raise RuntimeError('未找到Node；请用工作区依赖工具取得运行时路径并设置CODEX_NODE')
    modules=os.environ.get('CODEX_NODE_MODULES')
    if not modules:
        guess=Path(node).resolve().parent.parent/'node_modules'
        if (guess/'@oai/artifact-tool').exists():modules=str(guess)
    if not modules:raise RuntimeError('请用工作区依赖工具取得Node包路径并设置CODEX_NODE_MODULES')
    return node,modules


def all_stores(raw_path,period=None,store=None):
    wb=openpyxl.load_workbook(raw_path,data_only=True,read_only=True)
    try:rows=list(wb.active.values)
    finally:wb.close()
    if store:
        p,s=metadata_from_rows(rows,period,store)
        return p,[s]
    hr=next(i for i,row in enumerate(rows[:12]) if '姓名' in row and '账号' in row)
    if '所属规则' not in rows[hr]:
        raise ValueError('原表没有门店标识，请用--store提供名称')
    nc,rc=rows[hr].index('姓名'),rows[hr].index('所属规则')
    stores=list(dict.fromkeys(str(row[rc]).strip() for row in rows[hr+2:] if row[nc] and row[rc]))
    if not stores:raise ValueError('原表没有可用的门店数据')
    p,_=metadata_from_rows(rows,period,stores[0])
    return p,stores


def main():
    ap=argparse.ArgumentParser(description='输入原始月报及排班信息，识别班次目录或员工逐日排班并生成两张报表。')
    ap.add_argument('--raw',required=True);ap.add_argument('--out',required=True)
    ap.add_argument('--period');ap.add_argument('--store')
    ap.add_argument('--profiles');ap.add_argument('--monthly');ap.add_argument('--rules')
    ap.add_argument('--mode',choices=['payroll','source'],default='payroll',help='默认按包内旧版规则计工；仅明确要求复制系统统计时选择source')
    ap.add_argument('--exporter',choices=['auto','artifact','portable'],default='auto')
    ap.add_argument('--calculate-only',action='store_true',help='只输出可审计计算JSON，不导出Excel')
    ap.add_argument('--feedback');ap.add_argument('--hours-feedback');ap.add_argument('--confirmations')
    ap.add_argument('--shift-info','--schedules',dest='shift_info',action='append',default=[])
    args=ap.parse_args();out=Path(args.out).resolve();raw_path=Path(args.raw).resolve()
    if raw_path.parent==out:raise ValueError('输出目录须与原始文件目录分开')
    period,stores=all_stores(raw_path,args.period,args.store)
    node=modules=None
    if not args.calculate_only and args.exporter!='portable':
        try:
            node,modules=node_runtime()
            if not (Path(modules)/'@oai/artifact-tool').exists():raise RuntimeError('未找到artifact-tool')
        except RuntimeError:
            if args.exporter=='artifact':raise
    exporter='artifact' if node and modules else 'portable'
    summaries=[];used=set()
    for store in stores:
        safe=re.sub(r'[<>:"/\\\\|?*]','_',store).strip(' .') or '门店'
        if safe in used:safe+='_'+hashlib.sha256(store.encode()).hexdigest()[:8]
        used.add(safe)
        target=out/safe if len(stores)>1 else out
        merged={}
        for rows in [read_csv(args.confirmations),feedback_rows(args.feedback),hours_feedback(args.hours_feedback,period)]:
            seen=set()
            for row in rows:
                key=tuple(row.get(k) for k in ('period','employee_id','date','field'))
                if key in seen:raise ValueError('同一个输入文件有重复回填')
                seen.add(key);merged[key]=row
        result,files=build_result(raw_path,period,store,PACKAGE,list(merged.values()),(),
                                  args.profiles,args.monthly,args.rules,shift_paths=args.shift_info,mode=args.mode)
        result['configuration']['exporter']='none' if args.calculate_only else exporter
        target.mkdir(parents=True,exist_ok=True)
        dump(target/'data.json',result);dump(target/'status.json',result['status'])
        if result.get('shift_information'):dump(target/'排班解析.json',result['shift_information'])
        files=[raw_path,*files,PACKAGE/'assets/打卡报表模板.xlsx',PACKAGE/'assets/汇总报表模板.xlsx']
        files.extend(Path(p).resolve() for p in (args.confirmations,args.feedback,args.hours_feedback) if p)
        dump(target/'输入来源.json',{'mode':result['configuration']['mode'],'configuration':result['configuration'],
          'files':[{'path':str(p),'sha256':hashlib.sha256(p.read_bytes()).hexdigest()} for p in files]})
        if not args.calculate_only:
            if exporter=='artifact':
                env={**os.environ,'CODEX_NODE_MODULES':modules,'CODEX_PYTHON':sys.executable}
                subprocess.run([node,str(PACKAGE/'scripts/export.mjs'),str(target/'data.json'),str(target)],env=env,check=True)
            else:
                subprocess.run([sys.executable,str(PACKAGE/'scripts/export_portable.py'),str(target/'data.json'),str(target)],check=True)
        summaries.append({'store':store,'status':result['status'],'output':str(target)})
    print(json.dumps(summaries,ensure_ascii=False))


if __name__=='__main__':main()
