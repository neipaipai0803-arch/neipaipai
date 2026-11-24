"""Create an entirely fictional same-format monthly workbook for a chosen month."""
import argparse,calendar,datetime as dt
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font,Alignment

def create(period,out):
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
    s.append(['姓名','账号','所属规则','基础信息',None,None,'考勤概况',*[None]*(len(headers)-7)])
    s.append(headers)
    for index,(name,role) in enumerate([('示例员工甲','营业员'),('示例员工乙','熟食营业员'),('示例员工丙','熟食临时工（7小时）')]):
        rests={1,8,15,22,days} if index!=1 else {1,8,15,22}
        halves={7,21} if index==1 else set()
        texts=[];minutes=0
        for day in range(1,days+1):
            if day in rests:text='正常（休息）'
            elif day in halves:
                text=f'正常(请假)- 08:00; 12:30;\n 例休半天4.5小时（{month}/{day} 12:30 - {month}/{day} 17:00）';minutes+=270
            elif index==0:text='正常- 08:00; 16:00';minutes+=480
            elif index==1:text='正常- 08:00; 17:00';minutes+=540
            else:text='正常- 08:01; 12:13; 17:00; 20:05';minutes+=437
            texts.append(text)
        worked=days-len(rests);h=8 if index==0 else 9 if index==1 else 7
        stats=[worked,worked,len(rests),worked,0,round(minutes/60,6),round(minutes/60,6),
               *['--']*12,9 if index==1 else '--','--']
        assert len(stats)==21
        s.append([name,f'demo-{index+1:03d}','示例门店','示例部门',role,f'DEMO{index+1}',*stats,*texts])
    for c in s[4]:c.font=Font(bold=True);c.alignment=Alignment(wrap_text=True)
    s.row_dimensions[4].height=45;s.freeze_panes='AB5'
    for key in ['A','B','C','D','E']:s.column_dimensions[key].width=22
    out=Path(out);out.parent.mkdir(parents=True,exist_ok=True);w.save(out)

if __name__=='__main__':
    p=argparse.ArgumentParser();p.add_argument('--period',default='2026-10');p.add_argument('--out',required=True)
    a=p.parse_args();create(a.period,a.out);print('Created fictional sample:',a.out)
