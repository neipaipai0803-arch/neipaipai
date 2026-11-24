"""Read supplied shift catalogs and explicit employee-date rosters without guessing assignments."""
import csv
import datetime as dt
from pathlib import Path
import re
import unicodedata

import openpyxl
from attendance import clean_name, number, shift_result

TIME=re.compile(r'(?<!\d)(\d{1,2}):([0-5]\d)(?!\d)')
ALIASES={'employee_id':('employee_id','账号','员工账号'),'employee_no':('employee_no','工号','员工工号'),
 'name':('name','姓名','员工姓名'),'date':('date','日期','排班日期'),
 'store':('store','门店','所属规则'),'segments':('segments','应上班时段','排班时段','时段'),
 'shift_name':('shift_name','班次','班次名称'),'credited_hours':('credited_hours','认可工时','认可小时'),
 'confirmed_by':('confirmed_by','确认人'),'source':('source','来源','原始位置')}


def normalize(text):
    return unicodedata.normalize('NFKC',str(text or '')).replace('—','-').replace('–','-').replace('－','-')


def parse_segments(text):
    """Pair explicit times; report malformed or implausible spans, never repair them."""
    segments=[];problems=[];total=0;previous=None
    for line in normalize(text).splitlines():
        if not line.strip():continue
        points=TIME.findall(line)
        if re.search(r'(?<!\d)\d{3,4}\s*-',line):problems.append('存在没有冒号的时间写法，未自动补冒号')
        if not points:
            if re.search(r'\d\s*[-:]\s*\d',line):problems.append('存在不能识别的时间格式')
            continue
        if len(points)%2:
            problems.append(f'一行含{len(points)}个时间点，无法明确配对：{line.strip()}');continue
        for i in range(0,len(points),2):
            a,b=points[i],points[i+1]
            if int(a[0])>23 or int(b[0])>23:problems.append('小时超出00至23');continue
            start=int(a[0])*60+int(a[1]);end=int(b[0])*60+int(b[1])
            if end==start:problems.append('起止时间相同，未猜测是否24小时班次');continue
            adjusted=end+1440 if end<start else end
            if previous is not None and start<previous:problems.append('多段时段重叠或跨日顺序不明确')
            previous=adjusted;total+=adjusted-start
            segments.append(f'{int(a[0]):02d}:{a[1]}-{int(b[0]):02d}:{b[1]}')
    if not segments and not problems:problems.append('没有可用的完整时段')
    if total>16*60:problems.append('时段跨度合计超过16小时，请核对原文；未擅自改成其他时间')
    return {'segments':';'.join(segments),'span_hours':round(total/60,6) if segments and not problems else None,
            'issues':list(dict.fromkeys(problems)),'usable':bool(segments) and not problems}


def parse_catalog_cell(text,store,section,file,sheet,cell):
    result=[];label=None;lines=[]
    def flush():
        if label is None:return
        raw='\n'.join(lines);parsed=parse_segments(raw)
        result.append({'store':store,'section':section,'name':label,'raw_text':raw,
          'source_file':str(file),'source_sheet':sheet,'source_cell':cell,**parsed})
    for original in str(text or '').splitlines():
        line=normalize(original).strip()
        if not line:continue
        match=TIME.search(line)
        prefix=line[:match.start()].strip(' :.-') if match else line.strip(' :')
        # A malformed time such as 1700-21:00 belongs to the preceding shift.
        is_annotation=(line.startswith(('(','（')) or re.fullmatch(r'[\d\s:-]+',prefix or '') is not None)
        new_label=bool(prefix) and not is_annotation and not (not match and '周' in line)
        if new_label:
            flush();label=prefix;lines=[original]
        else:
            if label is None:label='未命名班次'
            lines.append(original)
    flush();return result


def _headers(row):
    values=[str(x or '').strip() for x in row];found={}
    for field,aliases in ALIASES.items():
        for alias in aliases:
            if alias in values:found[field]=values.index(alias);break
    return found


def _date(value):
    if isinstance(value,(dt.date,dt.datetime)):return value.isoformat()[:10]
    value=str(value or '').strip()
    for fmt in ('%Y-%m-%d','%Y/%m/%d','%Y年%m月%d日'):
        try:return dt.datetime.strptime(value,fmt).date().isoformat()
        except ValueError:pass
    raise ValueError('日期必须包含明确年月日，未根据文件更新时间猜排班日期')


def read_shift_information(paths,raw):
    info={'files':[],'catalog':[],'roster':[],'problems':[],'notes':[],'comparisons':[]}
    pending=[]
    for path in paths:
        path=Path(path).resolve()
        if path.suffix.lower()=='.csv':
            with path.open(encoding='utf-8-sig',newline='') as f:surfaces=[('CSV',list(csv.reader(f)))]
        elif path.suffix.lower()=='.xlsx':
            wb=openpyxl.load_workbook(path,data_only=True,read_only=True)
            try:surfaces=[(s.title,list(s.values)) for s in wb if s.max_row>1]
            finally:wb.close()
        else:raise ValueError('排班信息直接支持xlsx/csv；其他格式需读取并按明确字段整理后再用，不能静默忽略')
        kinds=[]
        for sheet,rows in surfaces:
            long=None
            for i,row in enumerate(rows[:15]):
                heads=_headers(row)
                if 'date' in heads and any(k in heads for k in ('employee_id','employee_no','name')) and ('segments' in heads or 'shift_name' in heads):
                    long=(i,heads);break
            if long:
                i,heads=long;kinds.append('员工逐日排班')
                for rn,row in enumerate(rows[i+1:],i+2):
                    record={k:(row[c] if c<len(row) else None) for k,c in heads.items()}
                    if not any(v not in ('',None) for v in record.values()):continue
                    pending.append((path,sheet,rn,record))
                continue
            # Store-column catalogs: select by explicit store header, not fixed K.
            candidates=[(i,c) for i,row in enumerate(rows[:15]) for c,v in enumerate(row) if str(v or '').strip()==raw['store']]
            if len(candidates)==1:
                hr,col=candidates[0];kinds.append('门店班次目录')
                for rn,row in enumerate(rows[hr+1:],hr+2):
                    text=row[col] if col<len(row) else None
                    if text in (None,''):continue
                    section=str(row[0] or '')
                    cell=f'{openpyxl.utils.get_column_letter(col+1)}{rn}'
                    info['catalog'].extend(parse_catalog_cell(text,raw['store'],section,path,sheet,cell))
            elif len(candidates)>1:
                info['problems'].append({'file':str(path),'sheet':sheet,'cell':'','raw':'','reason':'同门店出现多个表头，未猜测使用哪一列'})
        if not kinds:info['problems'].append({'file':str(path),'sheet':'','cell':'','raw':'','reason':'未识别当前门店班次目录或员工日期长表；其他格式需先按原文规范化，不推断员工日期对应'})
        info['files'].append({'path':str(path),'kinds':list(dict.fromkeys(kinds))})
    for item in info['catalog']:
        for message in item['issues']:
            info['problems'].append({'file':item['source_file'],'sheet':item['source_sheet'],'cell':item['source_cell'],
              'raw':item['raw_text'],'reason':item['name']+'：'+message})
    ids={p['id']:p for p in raw['people']};names={};numbers={}
    for p in raw['people']:
        name=clean_name(p['name']);short=name[len(raw['store']):] if name.startswith(raw['store']) else name
        for key in set((name,short)):names.setdefault(key,[]).append(p['id'])
        employee_no=str(p['metrics'].get('工号') or '').strip()
        if employee_no and employee_no!='--':numbers.setdefault(employee_no,[]).append(p['id'])
    used=set()
    for file,sheet,rn,row in pending:
        location=f'第{rn}行'
        def problem(message):info['problems'].append({'file':str(file),'sheet':sheet,'cell':location,'raw':str(row),'reason':message})
        if row.get('store') and str(row['store']).strip()!=raw['store']:continue
        pid=str(row.get('employee_id') or '').strip()
        if pid and pid not in ids:problem('员工账号不在当前门店原始月报中，未改用相似姓名匹配');continue
        if not pid and row.get('employee_no'):
            found=numbers.get(str(row['employee_no']).strip(),[])
            if len(found)!=1:problem('工号不能唯一对应原始月报，未当成账号或模糊匹配');continue
            pid=found[0]
        if not pid:
            found=names.get(clean_name(row.get('name')),[])
            if len(found)!=1:problem('姓名不存在或同名多账号，未模糊匹配');continue
            pid=found[0]
        try:date=_date(row.get('date'))
        except ValueError as e:problem(str(e));continue
        if not date.startswith(raw['period']+'-'):problem('排班日期不在考勤月份，未跨月套用');continue
        key=(pid,date)
        if key in used:
            # Remove both assignments: first-row-wins would silently choose a conflict.
            info['roster']=[r for r in info['roster'] if (r['employee_id'],r['date'])!=key]
            problem('同员工同日期重复/冲突排班，未选用其中一条');continue
        used.add(key)
        value=str(row.get('segments') or '').strip();shift=str(row.get('shift_name') or '').strip()
        if value in ('休','休息','例休','OFF','off') or shift in ('休','休息','例休','OFF','off'):
            parsed={'segments':'','span_hours':0,'usable':True,'issues':[]}
        elif value:parsed=parse_segments(value)
        else:
            matches=[c for c in info['catalog'] if normalize(c['name']).strip()==normalize(shift).strip()]
            if len(matches)!=1:problem('班次名称未唯一对应目录；没有根据岗位或打卡最近时间选班次');continue
            parsed=matches[0]
        if not parsed['usable']:problem('排班时段存在问题，未用于独立核算：'+'；'.join(parsed['issues']));continue
        try:credited=number(row.get('credited_hours'))
        except (ValueError,TypeError):problem('认可工时不是有效非负数');continue
        if credited is not None and credited>24:problem('认可工时大于24小时，未采用');continue
        info['roster'].append({'employee_id':pid,'date':date,'shift_name':shift,'segments':parsed['segments'],
          'span_hours':parsed['span_hours'],'credited_hours':credited,'confirmed_by':str(row.get('confirmed_by') or ''),
          'source':str(row.get('source') or f'{file.name}!{sheet}!{location}'),'source_is_user_supplied':True})
    if info['catalog'] and not info['roster']:
        info['notes'].append('本次文件提供门店班次目录，未提供员工×日期对应；保留原月报统计，不按打卡最近时段猜班次。')
    return info


def attach_shift_analysis(result,info):
    by_id={p['id']:p for p in result['people']}
    for row in info['roster']:
        person=by_id[row['employee_id']];day=next(d for d in person['daily'] if d['date']==row['date'])
        if day['status']=='休息' and row['segments']:
            check={'expected':2*len(row['segments'].split(';')),'missing':None,'late':None}
            note='原月报休息与排班工作冲突，先核对换班/排休，不直接认定缺卡'
        elif day['status'] in ('事假','例休','调休','外出') or any(e['kind']=='丧假' for e in day['events']):
            check={'expected':2*len(row['segments'].split(';')) if row['segments'] else 0,'missing':None,'late':None}
            note='有假勤/外出，需调整应打卡时段后再判异常；未机械计迟到或缺卡'
        else:
            check=shift_result(day,row)
            note='按明确员工日期排班独立对照；不自动覆盖原月报累计统计'
            if check['late'] is None:note='打卡数量/休息排班不匹配，不能完整重算迟到；保留原文'
        info['comparisons'].append({'employee_id':person['id'],'name':person['name'],'date':row['date'],
          'segments':row['segments'],'source':row['source'],'raw_cell':day['source_cell'],
          'real_punches':';'.join(day['punches']),'marked_missing':';'.join(day['marked_missing_punches']),
          'expected_punches':check['expected'],'actual_punches':len(day['punches']),
          'schedule_missing':check['missing'],'schedule_late':check['late'],
          'system_missing':day['system_missing'],'system_late':day['system_late'],'note':note})
    result['shift_information']=info
    result['status'].update({'shift_catalog_entries':len(info['catalog']),'employee_date_assignments':len(info['roster']),
      'shift_data_problems':len(info['problems']),'shift_comparisons':len(info['comparisons'])})
    return result
