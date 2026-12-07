import copy
import datetime as dt
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch
import openpyxl
from attendance import parse_day
from hr_workbook import build_hr,read_workbook,resolve_person,interval_hours,export_hr,profiles_with_roster,sparse_rows
from test_package import raw_fixture

def book_for(raw,region='食品区',employment='正式工'):
    return {'source':'fixture.xlsx','sheets':[],'problems':[],'settings':[], 'records':[
        {'name':'新员工','store':raw['store'],'region':region,'role':raw['people'][0]['metrics']['职务'],
         'employment':employment,'join':'2025-01-01','kind':'active','source':'在职!3'}]}

class HRTests(unittest.TestCase):
    def test_actual_attendance_is_not_salary_attendance(self):
        raw=raw_fixture();h=build_hr(raw,book_for(raw))
        self.assertEqual(h['summary']['formal_days'],19)
        self.assertAlmostEqual(h['summary']['formal_fte'],19/26)
        self.assertIsNone(h['settings']['staffing'])

    def test_floor_daily_sum_and_do_not_cap_seven(self):
        raw=raw_fixture();p=raw['people'][0]
        for d in p['daily']:d.update(parse_day('正常（休息）'))
        p['daily'][0].update(parse_day('正常- 08:00; 12:30; 13:00; 17:45'))
        p['daily'][1].update(parse_day('正常- 08:00; 20:00'))
        h,a,issues=interval_hours(p)
        self.assertEqual(h,21);self.assertEqual([a[0]['hours'],a[1]['hours']],[9,12]);self.assertFalse(issues)
        self.assertEqual(a[0]['total_minutes'],555)

    def test_segment_remainders_carry_within_day_but_not_across_days(self):
        raw=raw_fixture();p=raw['people'][0]
        for d in p['daily']:d.update(parse_day('正常（休息）'))
        p['daily'][0].update(parse_day('正常- 05:55; 09:32; 16:52; 20:32'))
        # An arrival printed on the late-tag line is still a work clock.
        p['daily'][1].update(parse_day('正常- 06:52; 10:03; 21:00;\n迟到2分钟- 17:02'))
        p['daily'][2].update(parse_day('正常- 08:00; 08:50'))
        p['daily'][3].update(parse_day('正常- 08:00; 08:50'))
        hours,a,issues=interval_hours(p)
        self.assertEqual(hours,14);self.assertEqual([d['hours'] for d in a[:4]],[7,7,0,0]);self.assertFalse(issues)

    def test_invalid_time_not_silently_dropped_from_valid_pairs(self):
        raw=raw_fixture();p=raw['people'][0]
        p['daily'][0].update(parse_day('正常- 08:00; 12:00; 25:30; 29:00'))
        self.assertIsNone(interval_hours(p)[0])
        self.assertEqual(p['daily'][0]['invalid_times'],['25:30','29:00'])

    def test_marked_missing_and_duplicate_times(self):
        raw=raw_fixture();p=raw['people'][0]
        for d in p['daily']:d.update(parse_day('正常（休息）'))
        p['daily'][0].update(parse_day('正常- 08:00; 12:01; 12:01; 缺卡(13:00); 缺卡(17:00);'))
        hours,a,issues=interval_hours(p)
        self.assertEqual(hours,8);self.assertFalse(issues);self.assertEqual(len(a[0]['marked_missing_times']),2)

    def test_single_clock_keeps_month_hours_unavailable(self):
        raw=raw_fixture();p=raw['people'][0];p['daily'][0].update(parse_day('正常- 08:00'))
        hours,a,issues=interval_hours(p)
        self.assertIsNone(hours);self.assertIsNone(a[0]['hours']);self.assertTrue(issues)

    def test_cross_midnight_not_silently_sorted(self):
        raw=raw_fixture();p=raw['people'][0];p['daily'][0].update(parse_day('正常- 22:00; 06:00'))
        self.assertIsNone(interval_hours(p)[0])

    def test_partial_leave_without_clocks_is_not_automatically_zero(self):
        raw=raw_fixture();p=raw['people'][0]
        p['daily'][0].update(parse_day('正常(请假)\n事假（2天内）2.0小时（10/1 08:00 - 10/1 10:00）'))
        self.assertIsNone(interval_hours(p)[0])

    def test_full_day_leave_uses_contract_hours_not_fte_denominator(self):
        raw=raw_fixture();p=raw['people'][0]
        for d in p['daily']:d.update(parse_day('正常（休息）'))
        p['daily'][0].update(parse_day('正常(请假)\n事假（2天内）7.0小时（10/1 08:00 - 10/1 16:00）'))
        self.assertEqual(interval_hours(p,7)[0],0)

    def test_regions_ambiguous_but_store_and_combined_fresh_available(self):
        raw=raw_fixture();raw['people'][0]['metrics']['职务']='生鲜员'
        book=book_for(raw,region=None)
        h=build_hr(raw,book)
        self.assertEqual(h['summary']['formal_days'],19);self.assertEqual(h['summary']['fresh_days'],19)
        self.assertIsNone(next(g for g in h['groups'] if g['region']=='蔬菜区')['days'])
        self.assertEqual(next(g for g in h['groups'] if g['region']=='肉品区')['days'],0)

    def test_name_does_not_match_another_store(self):
        raw=raw_fixture();book=book_for(raw);book['records'][0]['store']='乙店'
        row,issues=resolve_person(book,raw,raw['people'][0])
        self.assertFalse(row);self.assertTrue(issues)

    def test_past_departure_not_applied_to_new_employment(self):
        raw=raw_fixture();book=book_for(raw)
        book['records'].append({**book['records'][0],'join':'2022-01-01','exit':'2023-01-01','kind':'departed','source':'离职!6'})
        row,issues=resolve_person(book,raw,raw['people'][0])
        self.assertFalse(issues);self.assertEqual(row['join'],'2025-01-01');self.assertIsNone(row.get('exit'))

    def test_overlapping_different_employment_intervals_require_decision(self):
        raw=raw_fixture();book=book_for(raw)
        book['records'].append({**book['records'][0],'join':'2026-01-01','kind':'departed','exit':'2026-11-10','source':'离职!7'})
        row,issues=resolve_person(book,raw,raw['people'][0])
        self.assertFalse(row);self.assertEqual(issues[0]['field'],'employment_cycle')

    def test_departed_after_month_end_is_active_for_this_month(self):
        raw=raw_fixture();book=book_for(raw)
        book['records'][0].update(kind='departed',exit='2026-11-10')
        h=build_hr(raw,book)
        self.assertEqual(h['people'][0]['status'],'在职');self.assertEqual(h['summary']['exits_formal'],0)

    def test_this_month_departure_count(self):
        raw=raw_fixture();book=book_for(raw)
        book['records'][0].update(kind='departed',exit='2026-10-19')
        h=build_hr(raw,book)
        self.assertEqual(h['people'][0]['status'],'离职');self.assertEqual(h['summary']['exits_formal'],1)

    def test_inactive_retained_not_counted_as_this_month_departure(self):
        raw=raw_fixture();p=raw['people'][0];p['departed']=True;p['metrics']['实际出勤天数(天)']=0
        book=book_for(raw);book['records'][0].update(kind='departed',exit='2026-09-30')
        h=build_hr(raw,book)
        self.assertTrue(h['people'][0]['inactive']);self.assertEqual(h['summary']['formal_days'],0);self.assertEqual(h['summary']['exits_formal'],0)

    def test_missing_join_does_not_become_zero_hires(self):
        raw=raw_fixture();book=book_for(raw);book['records'][0].pop('join')
        self.assertIsNone(build_hr(raw,book)['summary']['hires_formal'])

    def test_insurance_blank_remains_blank(self):
        raw=raw_fixture();h=build_hr(raw,book_for(raw))
        self.assertIsNone(h['people'][0]['social']);self.assertIsNone(h['people'][0]['accident'])

    def test_month_settings_override_and_wrong_month_not_reused(self):
        raw=raw_fixture();book=book_for(raw)
        book['settings']=[{'store':raw['store'],'period':'2026-10','days':25,'staffing':8.5,'regular_hours':8.5}]
        h=build_hr(raw,book)
        self.assertEqual(h['settings']['days'],25);self.assertEqual(h['settings']['staffing'],8.5)
        book['settings'][0]['period']='2026-09'
        h=build_hr(raw,book);self.assertEqual(h['settings']['days'],26);self.assertIsNone(h['settings']['staffing'])

    def test_zero_staffing_is_preserved(self):
        raw=raw_fixture();book=book_for(raw);book['settings']=[{'store':raw['store'],'staffing':0}]
        self.assertEqual(build_hr(raw,book)['settings']['staffing'],0)

    def test_supply_and_workshop_have_valid_units(self):
        for store,role,region in [('示例生鲜事业部','分拣员','分拣员'),('示例加工间','烧腊技工','烧腊')]:
            raw=raw_fixture(store=store);raw['people'][0]['metrics']['职务']=role
            book=book_for(raw,region);book['settings']=[{'store':store,'days':27}]
            h=build_hr(raw,book)
            self.assertEqual(h['settings']['days'],27);self.assertEqual(h['summary']['formal_days'],19)

    def test_missing_department_conversion_does_not_invent_fte_or_drop_days(self):
        raw=raw_fixture(store='生鲜事业部');raw['people'][0]['metrics']['职务']='分拣员'
        h=build_hr(raw,book_for(raw,'分拣员'))
        self.assertEqual(h['summary']['formal_days'],19);self.assertIsNone(h['summary']['formal_fte'])
        self.assertTrue(any(i['field']=='conversion_days' for i in h['issues']))

    def test_standard_hours_declared_leave_and_computed_hours_remain_distinct(self):
        raw=raw_fixture();p=raw['people'][0];book=book_for(raw,'食品区','7小时临时工')
        for d in p['daily']:d.update(parse_day('正常（休息）'))
        p['daily'][0].update(parse_day('正常- 08:00; 12:30; 13:00; 17:45'))
        event='正常(请假)\n事假（2天内）14.0小时（10/2 08:00 - 10/3 17:00）'
        p['daily'][1].update(parse_day(event))
        # Oct3 is a full rest; requested14 differs from salary deduction7.
        with tempfile.TemporaryDirectory() as td:
            h=build_hr(raw,book);w=openpyxl.load_workbook(export_hr([h],td),data_only=True)
            self.assertEqual(h['people'][0]['leave_hours'],14)
            self.assertEqual([w.worksheets[3].cell(2,c).value for c in [15,16,17]],[160,14,9])

    def test_departure_insurance_columns_only_for_report_month_departures(self):
        raw=raw_fixture();book=book_for(raw);book['records'][0].update(social='五险',accident='意外险')
        with tempfile.TemporaryDirectory() as td:
            for exit_date,expected in [(None,None),('2026-11-10',None),('2026-10-19','五险')]:
                book['records'][0].update(exit=exit_date)
                h=build_hr(raw,book);w=openpyxl.load_workbook(export_hr([h],td),data_only=True)
                self.assertEqual(w.worksheets[3]['L2'].value,expected)
                self.assertEqual(h['people'][0]['social'],'五险')

    def test_salary_profile_only_receives_real_join_metadata(self):
        raw=raw_fixture();book=book_for(raw)
        profiles=[{'employee_id':'x01','daily_hours':8,'pay_mode':'monthly'}]
        result,issues=profiles_with_roster(raw,profiles,book)
        self.assertEqual(result[0]['join_date'],'2025-01-01');self.assertEqual(result[0]['daily_hours'],8)

    def test_four_sheets_export_typed_dates_and_red_departed(self):
        raw=raw_fixture();book=book_for(raw);book['records'][0].update(kind='departed',exit='2026-10-08')
        with tempfile.TemporaryDirectory() as td:
            p=export_hr([build_hr(raw,book)],td);w=openpyxl.load_workbook(p,data_only=True)
            self.assertEqual(len(w.worksheets),4)
            detail=w.worksheets[3];self.assertIsInstance(detail['K2'].value,dt.datetime)
            self.assertEqual(detail['E2'].font.color.rgb,'FFFF0000')
            self.assertEqual(w.worksheets[0]['BD4'].value,19)
            self.assertIsNone(w.worksheets[0]['BI4'].value)

    def test_full_column_formatting_does_not_read_million_blank_records(self):
        with tempfile.TemporaryDirectory() as td:
            p=Path(td)/'book.xlsx';w=openpyxl.Workbook();s=w.active
            s.append(['部门','姓名','区域','入职时间','社保情况','意外险情况']);s.append(['甲店','甲','食品区',dt.date(2025,1,1),'五险',None])
            s.cell(1048576,6).number_format='@';w.save(p)
            result=read_workbook(p);self.assertEqual(len(result['records']),1)
            self.assertIsNone(result['records'][0].get('accident'))

    def test_long_numeric_insurance_is_rejected_without_exposing_value(self):
        with tempfile.TemporaryDirectory() as td:
            p=Path(td)/'book.xlsx';w=openpyxl.Workbook();s=w.active
            s.append(['部门','姓名','社保情况','意外险情况']);s.append(['甲店','甲','五险','1234567890123456789']);w.save(p)
            result=read_workbook(p)
            self.assertIsNone(result['records'][0]['accident']);self.assertEqual(result['problems'][0]['source'],'Sheet!D2')

    def test_reordered_sheets_still_read_correct_rows(self):
        with tempfile.TemporaryDirectory() as td:
            p=Path(td)/'book.xlsx';w=openpyxl.Workbook();a=w.active;a.title='在职';b=w.create_sheet('离职')
            a.append(['部门','姓名','入职时间']);a.append(['甲店','甲',dt.date(2025,1,1)])
            b.append(['部门','姓名','入职时间','离职日期']);b.append(['甲店','乙',dt.date(2025,1,1),dt.date(2026,10,8)])
            w.move_sheet(b,offset=-1);w.save(p)
            result=read_workbook(p)
            self.assertEqual({x['name'] for x in result['records']},{'甲','乙'})

    def test_four_sheet_export_includes_populated_supply_and_workshop(self):
        reports=[]
        for store,role,region in [('甲店','营业员','食品区'),('生鲜事业部','分拣员','分拣员'),('加工间','烧腊技工','烧腊')]:
            raw=raw_fixture(store=store);raw['people'][0]['metrics']['职务']=role
            reports.append(build_hr(raw,book_for(raw,region)))
        with tempfile.TemporaryDirectory() as td:
            w=openpyxl.load_workbook(export_hr(reports,td),data_only=True)
            self.assertEqual(w.worksheets[1]['Z4'].value,19);self.assertEqual(w.worksheets[2]['AE4'].value,19)
            self.assertEqual(w.worksheets[3].max_row,4)

    def test_unknown_temporary_hours_does_not_become_zero_total(self):
        raw=raw_fixture();raw['people'][0]['metrics']['职务']='熟食临时工（7小时）'
        raw['people'][0]['daily'][0].update(parse_day('正常- 08:00'))
        h=build_hr(raw,book_for(raw,'熟食区','7小时临时工'))
        self.assertIsNone(h['summary']['temporary_hours']);self.assertIsNone(h['summary']['total_fte'])
        self.assertEqual(h['summary']['formal_days'],0)

    def test_conflicting_employment_type_does_not_understate_totals(self):
        raw=raw_fixture();book=book_for(raw)
        book['records'].append({**book['records'][0],'kind':'departed','exit':'2026-10-31','employment':'7小时临时工','source':'离职!7'})
        h=build_hr(raw,book)
        self.assertIsNone(h['people'][0]['employment']);self.assertIsNone(h['summary']['formal_days'])
        self.assertIsNone(h['summary']['temporary_hours']);self.assertTrue(h['issues'])

    def test_conflicting_region_does_not_select_first_row(self):
        raw=raw_fixture();book=book_for(raw)
        book['records'].append({**book['records'][0],'kind':'departed','exit':'2026-10-31','region':'非食区','source':'离职!7'})
        h=build_hr(raw,book)
        self.assertIsNone(h['people'][0]['region']);self.assertEqual(h['summary']['formal_days'],19)
        self.assertIsNone(next(g for g in h['groups'] if g['region']=='食品区')['days'])

    def test_conflicting_join_sources_pause_only_dependent_values(self):
        from run import build_result
        raw=raw_fixture();book=book_for(raw)
        with tempfile.TemporaryDirectory() as td:
            profile=Path(td)/'profiles.csv'
            profile.write_text('employee_id,join_date\nx01,2026-10-15\n',encoding='utf-8')
            with patch('run.read_metadata',return_value=('2026-10','甲店')),patch('run.read_raw',return_value=raw):
                result,_=build_result('fixture.xlsx',profiles_path=profile,hr_book=book)
            self.assertIsNone(result['people'][0]['actual_days'])
            self.assertIsNone(result['hr_report']['summary']['hires_formal'])
            self.assertEqual(result['hr_report']['summary']['formal_days'],19)
            self.assertFalse(result['status']['calculation_complete'])

if __name__=='__main__':unittest.main()
