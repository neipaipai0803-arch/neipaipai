import calendar
import datetime as dt
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
import openpyxl
from raw_input import read_monthly,route_units
from hr_workbook import build_hr,read_workbook


def source(path,rows=None,period='2026-10',extra=False):
    days=calendar.monthrange(*map(int,period.split('-')))[1]
    w=openpyxl.Workbook();s=w.active;s.title='月报'
    labels=[f'{d}\n星期'+ '一二三四五六日'[dt.date(*map(int,period.split('-')),d).weekday()] for d in range(1,days+1)]
    s.append(['姓名','账号','门店','部门','职务','实际出勤天数(天)','休息天数(天)','标准工作时长(小时)',*labels])
    for name,account,rule,department,role in rows or [('事业甲张甲','a','灵活组','公司/事业甲','分拣员')]:
        s.append([name,account,rule,department,role,days,0,days*8,*(['正常- 08:00; 12:30; 13:00; 17:45']*days)])
    if extra:
        w.copy_worksheet(s).title='另一月报'
    w.save(path)


def book(records):
    return {'source':'roster.xlsx','problems':[],'settings':[],'records':[
        {'store':unit,'name':name,'role':'分拣员','region':'分拣员','employment':'正式工','join':'2025-01-01','kind':'active','source':f'人员!{i+2}'}
        for i,(unit,name) in enumerate(records)]}


class SourceInputTests(unittest.TestCase):
    def test_single_header_keeps_first_employee_and_original_group(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/'2026年10月.xlsx';source(p);raw=read_monthly(p)
            self.assertEqual(len(raw['people']),1);self.assertEqual(raw['people'][0]['source_row'],2)
            self.assertEqual(raw['people'][0]['attendance_rule'],'灵活组')
            self.assertEqual(raw['layout']['first_data_row'],2)

    def test_auto_finds_source_on_nonactive_sheet(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/'2026年10月.xlsx';source(p);w=openpyxl.load_workbook(p)
            w.create_sheet('说明',0);w.active=0;w.save(p)
            self.assertEqual(read_monthly(p)['source_sheet'],'月报')

    def test_multiple_source_sheets_require_selection(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/'2026年10月.xlsx';source(p,extra=True)
            with self.assertRaisesRegex(ValueError,'raw-sheet'):read_monthly(p)
            self.assertEqual(read_monthly(p,sheet='另一月报')['source_sheet'],'另一月报')

    def test_year_is_not_guessed_from_sheet_or_current_date(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/'原始.xlsx';source(p)
            with self.assertRaisesRegex(ValueError,'识别年份'):read_monthly(p)
            self.assertEqual(read_monthly(p,period='2026-10')['period'],'2026-10')

    def test_period_conflict_with_file_is_not_ignored(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/'2026年10月.xlsx';source(p)
            with self.assertRaisesRegex(ValueError,'月份'):read_monthly(p,period='2026-11')

    def test_28_29_30_31_day_single_headers(self):
        with tempfile.TemporaryDirectory() as tmp:
            for period in ['2025-02','2024-02','2026-11','2026-10']:
                p=Path(tmp)/(period+'.xlsx');source(p,period=period)
                self.assertEqual(read_monthly(p)['days'],calendar.monthrange(*map(int,period.split('-')))[1])

    def test_weekdays_disagreeing_with_period_are_rejected(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/'2026年10月.xlsx';source(p);w=openpyxl.load_workbook(p)
            w.active.cell(1,9).value='1\n星期五';w.save(p)
            with self.assertRaisesRegex(ValueError,'星期'):read_monthly(p)

    def test_roster_maps_flexible_group_and_prefixed_names_to_actual_units(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/'2026年10月.xlsx'
            source(p,[('事业甲张甲','a','灵活组','公司/事业甲','分拣员'),('生产部李乙','b','总部','公司/生产部;公司/车间乙','寿司')])
            b=book([('事业甲','张甲'),('车间乙','李乙')]);groups,audit=route_units(read_monthly(p),b)
            self.assertEqual([len(g['people']) for g in groups],[1,1]);self.assertFalse(audit['issues'])
            self.assertEqual(groups[1]['people'][0]['name'],'车间乙李乙')
            self.assertEqual(groups[1]['people'][0]['raw_name'],'生产部李乙')
            self.assertEqual(audit['mappings'][1]['attendance_rule'],'总部')

    def test_same_name_in_two_units_uses_department_evidence(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/'2026年10月.xlsx';source(p,[('张甲','a','灵活组','公司/事业甲','分拣员')])
            b=book([('事业甲','张甲'),('乙店','张甲')]);groups,_=route_units(read_monthly(p),b,['事业甲'])
            self.assertEqual(len(groups[0]['people']),1);self.assertFalse(groups[0]['scope_issues'])

    def test_ambiguous_name_is_not_assigned_to_first_roster_row(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/'2026年10月.xlsx';source(p,[('张甲','a','灵活组','公司','分拣员'),('事业甲王丙','b','灵活组','公司/事业甲','分拣员')])
            b=book([('事业甲','张甲'),('乙店','张甲'),('事业甲','王丙')]);groups,audit=route_units(read_monthly(p),b)
            self.assertEqual(sum(len(g['people']) for g in groups),1);self.assertTrue(audit['issues'])

    def test_missing_roster_person_blocks_only_affected_unit_totals(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/'2026年10月.xlsx';source(p)
            b=book([('事业甲','张甲'),('事业甲','缺少者')]);groups,_=route_units(read_monthly(p),b)
            hr=build_hr(groups[0],b)
            self.assertEqual(len(hr['people']),1);self.assertIsNone(hr['summary']['formal_days'])
            self.assertFalse(hr['calculation_complete'])

    def test_active_unmatched_person_in_selected_group_is_not_dropped_silently(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/'2026年10月.xlsx';source(p,[('事业甲张甲','a','事业甲','公司/事业甲','分拣员'),('事业甲李乙','b','事业甲','公司/事业甲','分拣员')])
            groups,audit=route_units(read_monthly(p),book([('事业甲','张甲')]))
            self.assertTrue(groups[0]['scope_issues']);self.assertTrue(audit['issues'])

    def test_account_does_not_fall_back_to_wrong_account_name_match(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/'2026年10月.xlsx';source(p)
            b=book([('事业甲','张甲')]);b['records'][0]['account']='different'
            with self.assertRaisesRegex(ValueError,'未匹配'):route_units(read_monthly(p),b)

    def test_same_account_with_different_name_requires_confirmation(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/'2026年10月.xlsx'
            source(p,[('事业甲张甲','a','灵活组','公司/事业甲','分拣员'),('事业甲王丙','b','灵活组','公司/事业甲','分拣员')])
            b=book([('事业甲','李乙'),('事业甲','王丙')]);b['records'][0]['account']='a'
            groups,audit=route_units(read_monthly(p),b)
            self.assertEqual(len(groups[0]['people']),1);self.assertTrue(audit['issues'])

    def test_selected_roster_sheets_skip_unrelated_workbook_sheets(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/'roster.xlsx';w=openpyxl.Workbook();w.active.title='说明'
            s=w.create_sheet('人员');s.append(['部门','姓名']);s.append(['甲店','甲']);w.save(p)
            self.assertFalse(read_workbook(p,['人员'])['problems'])

    def test_cli_hr_mode_populates_both_department_sheets(self):
        with tempfile.TemporaryDirectory() as tmp:
            tmp=Path(tmp);p=tmp/'2026年10月.xlsx'
            source(p,[('生鲜事业部张甲','a','灵活组','公司/生鲜事业部','分拣员'),('生产部李乙','b','总部','公司/生产部;公司/加工间','寿司临时工（6小时）')])
            h=tmp/'人员.xlsx';w=openpyxl.Workbook();s=w.active
            s.append(['部门','区域','职位','姓名','用工形式','入职时间'])
            s.append(['生鲜事业部','分拣员','分拣员','张甲','正式工',dt.date(2025,1,1)])
            s.append(['加工间','寿司','寿司临时工','李乙','6小时临时工',dt.date(2025,1,1)])
            s=w.create_sheet('设置');s.append(['门店','折算天数']);s.append(['生鲜事业部',27]);s.append(['加工间',27]);w.save(h)
            out=tmp/'out';r=subprocess.run([sys.executable,str(Path(__file__).with_name('run.py')),'--raw',str(p),'--hr-workbook',str(h),'--reports','hr','--out',str(out),'--exporter','portable'],capture_output=True,text=True,encoding='utf-8')
            self.assertEqual(r.returncode,0,r.stdout+r.stderr)
            result=openpyxl.load_workbook(out/'人事人效报表.xlsx',data_only=True)
            self.assertEqual(len(result.worksheets),4);self.assertEqual(result.worksheets[1]['Z4'].value,31)
            self.assertEqual(result.worksheets[2]['AG4'].value,31*9)
            self.assertFalse((out/'生鲜事业部/附件二_打卡报表.xlsx').exists())
            for unit in ['生鲜事业部','加工间']:
                status=json.loads((out/unit/'status.json').read_text(encoding='utf-8'))
                self.assertTrue(status['hr_calculation_complete']);self.assertEqual(status['calculation_scope'],'hr-only')


if __name__=='__main__':unittest.main()
