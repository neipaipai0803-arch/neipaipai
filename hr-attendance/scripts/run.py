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
from hr_workbook import read_workbook, profiles_with_roster, build_hr, export_hr
from raw_input import read_monthly, route_units, metadata_rows

PACKAGE=Path(__file__).resolve().parents[1]
STATIC_FIELDS={'employee_id','name','role','join_date','pay_mode','daily_hours','report_order','source','confirmed_by'}
MONTH_FIELDS={'employee_id','opening_hours','uniform','meals','remarks','source'}


def metadata_from_rows(rows,period=None,store=None):
    return metadata_rows(rows,period,store)


def read_metadata(raw_path,period=None,store=None):
    raw=read_monthly(raw_path,period,fallback_store=store)
    stores=list(dict.fromkeys(p['attendance_rule'] for p in raw['people']))
    if not store and len(stores)!=1:raise ValueError('原表包含多门店，请用 --store 选择')
    if store and store not in stores:raise ValueError('指定门店不在原始月报中')
    return raw['period'],store or stores[0]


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
    config={'package_version':'4.2','input_mode':'generic-raw-report','store':raw['store'],'period':raw['period'],
      'mode':'company-policy' if policy else 'source-statistics','embedded_employee_records':0,
      'source':'本次原始月报 + 包内明确计工规则；公休取原始休息与例休，不读取历史人工成品，不预置员工、门店、月份',
      'rules_authority':(policy or {}).get('confirmed_by','用户明确选择原表统计整理'),
      'monthly_snapshot_loaded':bool(monthly),'monthly_snapshot_period':raw['period'] if monthly else None,
      'schedule_required_for_default_report':False}
    return profiles,policy,files,config


def build_result(raw_path,period=None,store=None,package=PACKAGE,confirmations=(),schedules=(),
                 profiles_path=None,monthly_path=None,rules_path=None,shift_paths=(),mode='payroll',hr_book=None,prepared_raw=None):
    if prepared_raw is None:
        period,store=read_metadata(raw_path,period,store)
        raw=read_raw(raw_path,period,store)
    else:
        raw=prepared_raw;period=raw['period'];store=raw['store']
    profiles,policy,files,config=load_configuration(raw,package,profiles_path,monthly_path,rules_path,mode)
    roster_profile_issues=[]
    if hr_book is not None:
        profiles,roster_profile_issues=profiles_with_roster(raw,profiles,hr_book)
        files.append(Path(hr_book['source']))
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
    result['review_questions']=list(result['issues'])
    if hr_book is not None:
        result['hr_report']=build_hr(raw,hr_book)
        result['hr_report']['issues'].extend(roster_profile_issues)
        disputed_joins={i['employee_id'] for i in roster_profile_issues if i['field']=='join'}
        if disputed_joins:
            for p in result['people']:
                if p['id'] in disputed_joins and p['pay_mode']=='monthly':p['expected_days']=None;p['actual_days']=None
            for p in result['hr_report']['people']:
                if p['id'] in disputed_joins:
                    p['join']=None
                    key='hires_temporary' if p['temporary'] else 'hires_formal'
                    result['hr_report']['summary'][key]=None
            result['issues'].extend(i for i in roster_profile_issues if i['field']=='join')
            result['status'].update(calculation_complete=False,pending_items=len(result['issues']))
            result['status']['issue_categories']['join']=len(disputed_joins)
        result['hr_report']['calculation_complete']=not result['hr_report']['issues']
        result['review_questions'].extend(result['hr_report']['issues'])
        result['status']['hr_calculation_complete']=result['hr_report']['calculation_complete']
        result['status']['hr_pending_items']=len(result['hr_report']['issues'])
        result['status']['hr_data_gaps']=len(result['hr_report']['data_gaps'])
        result['status']['simulated_input']=hr_book.get('simulated',False)
        if result['hr_report']['data_gaps'] or hr_book.get('simulated'):
            result['status']['business_ready']=False
        config['hr_workbook_supplied']=True
        if result['hr_report']['issues']:
            result['status']['workflow_complete']=False
            result['status']['business_ready']=False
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


def build_hr_result(raw,book):
    if book is None:raise ValueError('--reports hr需要提供本次人事工作簿')
    hr=build_hr(raw,book);complete=hr['calculation_complete']
    return {'source':raw['source'],'source_sheet':raw.get('source_sheet'),'period':raw['period'],'store':raw['store'],
        'days':raw['days'],'people':raw['people'],'hr_report':hr,'issues':hr['issues'],'review_questions':hr['issues'],
        'data_gaps':hr['data_gaps'],
        'status':{'period':raw['period'],'store':raw['store'],'raw_people':len(raw['people']),
            'calculation_basis':'company-policy','calculation_scope':'hr-only','calculation_complete':complete,
            'workflow_complete':complete,'business_ready':complete and not hr['data_gaps'] and not book.get('simulated'),
            'hr_calculation_complete':complete,'hr_pending_items':len(hr['issues']),'hr_data_gaps':len(hr['data_gaps']),
            'simulated_input':book.get('simulated',False)},
        'configuration':{'package_version':'4.2','period':raw['period'],'store':raw['store'],'mode':'hr-efficiency',
            'source':'仅本次原始月报+花名册静态字段+本月门店设置；未读取人工计算成品'}},[Path(book['source'])]


def all_stores(raw_path,period=None,store=None):
    raw=read_monthly(raw_path,period,fallback_store=store)
    stores=list(dict.fromkeys(p['attendance_rule'] for p in raw['people']))
    if store and store not in stores:raise ValueError('指定门店不在原始月报中')
    return raw['period'],[store] if store else stores


def main():
    ap=argparse.ArgumentParser(description='原始月报生成附件二三；补充人事工作簿后生成四张人事人效表。')
    ap.add_argument('--raw',required=True);ap.add_argument('--out',required=True)
    ap.add_argument('--period');ap.add_argument('--store',action='append',help='可重复指定实际部门，如 --store 生鲜事业部 --store 加工间')
    ap.add_argument('--raw-sheet',help='原始打卡页；不指定时自动识别唯一完整月报页')
    ap.add_argument('--hr-sheet',action='append',help='仅读取指定人事/门店设置页，可重复；不选时按表头识别全部页')
    ap.add_argument('--reports',choices=['all','hr'],default='all',help='all生成工资附件及人事；hr仅生成四张人事人效表，不追问无关计薪问题')
    ap.add_argument('--profiles');ap.add_argument('--monthly');ap.add_argument('--rules')
    ap.add_argument('--hr-workbook',help='在职/离职花名册Excel，可附门店设置；不读取历史成品作为运行输入')
    ap.add_argument('--mode',choices=['payroll','source'],default='payroll',help='默认按包内旧版规则计工；仅明确要求复制系统统计时选择source')
    ap.add_argument('--exporter',choices=['auto','artifact','portable'],default='auto')
    ap.add_argument('--calculate-only',action='store_true',help='只输出可审计计算JSON，不导出Excel')
    ap.add_argument('--feedback');ap.add_argument('--hours-feedback');ap.add_argument('--confirmations')
    ap.add_argument('--shift-info','--schedules',dest='shift_info',action='append',default=[])
    args=ap.parse_args();out=Path(args.out).resolve();raw_path=Path(args.raw).resolve()
    if raw_path.parent==out:raise ValueError('输出目录须与原始文件目录分开')
    hr_book=read_workbook(args.hr_workbook,args.hr_sheet) if args.hr_workbook else None
    fallback=args.store[0] if args.store and len(args.store)==1 else None
    loaded=read_monthly(raw_path,args.period,args.raw_sheet,fallback_store=fallback)
    grouped,routing=route_units(loaded,hr_book,args.store)
    period=loaded['period'];stores=[raw['store'] for raw in grouped]
    out.mkdir(parents=True,exist_ok=True);dump(out/'部门映射依据.json',routing)
    node=modules=None
    if not args.calculate_only and args.exporter!='portable' and args.reports=='all':
        try:
            node,modules=node_runtime()
            if not (Path(modules)/'@oai/artifact-tool').exists():raise RuntimeError('未找到artifact-tool')
        except RuntimeError:
            if args.exporter=='artifact':raise
    exporter='artifact' if node and modules else 'portable'
    summaries=[];used=set();hr_reports=[];ask_back=[]
    for raw in grouped:
        store=raw['store']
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
        if args.reports=='hr':result,files=build_hr_result(raw,hr_book)
        else:
            result,files=build_result(raw_path,period,store,PACKAGE,list(merged.values()),(),
                                      args.profiles,args.monthly,args.rules,shift_paths=args.shift_info,mode=args.mode,hr_book=hr_book,prepared_raw=raw)
        result['configuration']['exporter']='none' if args.calculate_only else exporter
        target.mkdir(parents=True,exist_ok=True)
        dump(target/'data.json',result);dump(target/'status.json',result['status'])
        if result.get('hr_report'):
            hr_reports.append(result['hr_report']);dump(target/'人事计算依据.json',result['hr_report'])
        questions=['# 本次需要确认的问题','只暂停依赖以下字段的结果，其余结果已继续计算。','']
        if result['review_questions']:
            for q in result['review_questions']:
                questions.append(f'- {q.get("name", "")} {q.get("date", "")} {q.get("source", q.get("evidence", ""))}：{q["reason"]}')
        else:questions.append('本次没有影响计算的待确认问题。普通资料缺项保留空白，详见待确认事项工作簿。')
        (target/'待确认问题.md').write_text('\n'.join(questions),encoding='utf-8')
        ask_back.extend(result['review_questions'])
        if result.get('shift_information'):dump(target/'排班解析.json',result['shift_information'])
        files=[raw_path,*files]
        if args.reports=='all':files.extend([PACKAGE/'assets/打卡报表模板.xlsx',PACKAGE/'assets/汇总报表模板.xlsx'])
        if hr_book:files.extend([PACKAGE/'assets/人效规则.json',PACKAGE/'assets/人事报表模板.xlsx'])
        files.extend(Path(p).resolve() for p in (args.confirmations,args.feedback,args.hours_feedback) if p)
        dump(target/'输入来源.json',{'mode':result['configuration']['mode'],'configuration':result['configuration'],
          'files':[{'path':str(p),'sha256':hashlib.sha256(p.read_bytes()).hexdigest()} for p in files]})
        if not args.calculate_only:
            if args.reports=='hr':pass
            elif exporter=='artifact':
                env={**os.environ,'CODEX_NODE_MODULES':modules,'CODEX_PYTHON':sys.executable}
                subprocess.run([node,str(PACKAGE/'scripts/export.mjs'),str(target/'data.json'),str(target)],env=env,check=True)
            else:
                subprocess.run([sys.executable,str(PACKAGE/'scripts/export_portable.py'),str(target/'data.json'),str(target)],check=True)
            if result.get('hr_report'):
                from export_portable import table
                review_path=target/'待确认事项.xlsx'
                review=openpyxl.load_workbook(review_path) if review_path.exists() else openpyxl.Workbook()
                if args.reports=='hr' and review.active.title=='Sheet':review.remove(review.active)
                hr=result['hr_report']
                table(review,'人事待确认',[['员工','字段','问题','原始位置']]+[[x.get('name'),x.get('field'),x['reason'],x.get('source')] for x in hr['issues']])
                table(review,'人事资料缺项',[['员工','字段','说明']]+[[x.get('name'),x.get('field'),x['reason']] for x in hr['data_gaps']])
                review.save(review_path)
        summaries.append({'store':store,'status':result['status'],'output':str(target)})
    if hr_reports and not args.calculate_only:export_hr(hr_reports,out)
    print(json.dumps(summaries,ensure_ascii=False))
    if ask_back:
        grouped={}
        for q in ask_back:grouped.setdefault(q['reason'],[]).append(q)
        print('需要直接向用户询问以下问题；相关结果暂留空，其他计算已继续：')
        for reason,items in grouped.items():
            examples='、'.join(f'{q.get("name", "")} {q.get("source", "")}' for q in items[:5])
            print(f'- {reason}。涉及{len(items)}项，例如：{examples}；全部原位置见待确认问题.md。')


if __name__=='__main__':main()
