"""Create an entirely fictional same-format monthly workbook for a chosen month."""
import argparse,calendar,datetime as dt
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font,Alignment

def create(period,out,extended=False,single_header=False,flexible_groups=False):
    year,month=map(int,period.split('-'));days=calendar.monthrange(year,month)[1]
    fields=['应出勤天数(天)','实际出勤天数(天)','休息天数(天)','正常天数(天)','异常天数(天)',
            '标准工作时长(小时)','实际工作时长(小时)','迟到次数(次)','迟到时长(分钟)','早退次数(次)',
            '早退时长(分钟)','旷工次数(次)','旷工时长(分钟)','缺卡次数(次)','事假（2天内）(小时)',
            '调休(小时)','丧假(天)','事假连休3天(天)','事假连休5天(天)','例休半天(小时)','加班时长(小时)']
    headers=['姓名','账号','所属规则','部门','职务','工号',*fields,
             *[f'{d}\n星期{"一二三四五六日"[dt.date(year,month,d).weekday()]}' for d in range(1,days+1)]]
    w=Workbook();s=w.active;s.title='上下班打卡_月报'
    s.append(['上下班打卡_月报（全为虚构示例）'])
    s.append([f'统计时间:{month:02d}-01 ～ {month:02d}-{days:02d}     制表时间:{year}-{month:02d}-{days:02d} 18:00'])
    if not single_header:s.append(['姓名','账号','所属规则','基础信息',None,None,'考勤概况',*[None]*(len(headers)-7)])
    s.append(headers)
    employees=[('示例员工甲','营业员','示例门店'),('示例员工乙','熟食营业员','示例门店'),('示例员工丙','熟食临时工（7小时）','示例门店')]
    if extended:employees.extend([('示例员工丁','分拣员','示例生鲜事业部'),('示例员工戊','烧腊技工','示例加工间'),('示例员工己','熟食临时工（7小时）','示例加工间')])
    for index,(name,role,store) in enumerate(employees):
        rests={1,8,15,22,days} if index!=1 else {1,8,15,22}
        halves={7,21} if index==1 else set()
        texts=[];minutes=0
        for day in range(1,days+1):
            if day in rests:text='正常（休息）'
            elif day in halves:
                text=f'正常(请假)- 08:00; 12:30;\n 例休半天4.5小时（{month}/{day} 12:30 - {month}/{day} 17:00）';minutes+=270
            elif '临时' in role:text='正常- 08:01; 12:13; 17:00; 20:05';minutes+=437
            elif role.startswith(('熟食','烧腊')):text='正常- 08:00; 17:00';minutes+=540
            else:text='正常- 08:00; 16:00';minutes+=480
            texts.append(text)
        worked=days-len(rests);h=8 if index==0 else 9 if index==1 else 7
        stats=[worked,worked,len(rests),worked,0,round(minutes/60,6),round(minutes/60,6),
               *['--']*12,9 if index==1 else '--','--']
        assert len(stats)==21
        rule='示例灵活打卡组' if flexible_groups and store!='示例门店' else store
        s.append([name,f'demo-{index+1:03d}',rule,'示例部门',role,f'DEMO{index+1}',*stats,*texts])
    headerrow=3 if single_header else 4
    for c in s[headerrow]:c.font=Font(bold=True);c.alignment=Alignment(wrap_text=True)
    s.row_dimensions[headerrow].height=45;s.freeze_panes=f'AB{headerrow+1}'
    for key in ['A','B','C','D','E']:s.column_dimensions[key].width=22
    out=Path(out);out.parent.mkdir(parents=True,exist_ok=True);w.save(out)
    hr=Workbook();a=hr.active;a.title='在职名册';d=hr.create_sheet('离职名册');settings=hr.create_sheet('门店设置')
    a.append(['部门','区域','职位','姓名','用工形式','入职时间','社保情况','意外险情况','账号'])
    d.append(['离职日期','离职原因','部门','区域','职位','姓名','用工形式','入职时间','社保情况','意外险情况','账号'])
    settings.append(['门店','适用月份','单位类型','折算天数','后勤食百生鲜日标准小时','熟食烘焙日标准小时','定编人数'])
    for index,(name,role,store) in enumerate(employees):
        region='食品区' if index==0 else '熟食区' if store=='示例门店' else '分拣员' if '事业部' in store else '烧腊'
        a.append([store,region,role,name,'7小时临时工' if '临时' in role else '正式工',dt.date(year-1,1,1),None,'意外险' if '临时' in role else None,f'demo-{index+1:03d}'])
    for store in dict.fromkeys(x[2] for x in employees):
        unit='生鲜事业部' if '事业部' in store else '加工间' if '加工间' in store else '门店'
        settings.append([store,period,unit,days-(5 if unit=='门店' else 4),9 if unit=='加工间' else 8,9 if unit!='生鲜事业部' else 8,None])
    for ws in hr:
        for row in ws:
            for c in row:
                if isinstance(c.value,dt.date):c.number_format='yyyy-mm-dd'
        for col in ws.columns:ws.column_dimensions[col[0].column_letter].width=22
    hr.save(out.parent/'人事工作簿_虚构示例.xlsx')

if __name__=='__main__':
    p=argparse.ArgumentParser();p.add_argument('--period',default='2026-10');p.add_argument('--out',required=True)
    p.add_argument('--with-departments',action='store_true')
    p.add_argument('--single-header',action='store_true');p.add_argument('--flexible-groups',action='store_true')
    a=p.parse_args();create(a.period,a.out,a.with_departments,a.single_header,a.flexible_groups);print('Created fictional sample:',a.out)
