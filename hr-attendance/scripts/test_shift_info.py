import copy
import csv
from pathlib import Path
import tempfile
import unittest

from attendance import parse_day
from test_package import raw_fixture
from source_report import calculate_source
from shift_info import parse_segments, parse_catalog_cell, read_shift_information, attach_shift_analysis


class ShiftTests(unittest.TestCase):
    def csvfile(self,folder,name,rows):
        p=Path(folder)/name
        with p.open('w',encoding='utf-8-sig',newline='') as f:csv.writer(f).writerows(rows)
        return p

    def test_normalizes_colons_and_four_point_chain(self):
        p=parse_segments('06：00-10：00-17:00-21:00')
        self.assertTrue(p['usable']);self.assertEqual(p['segments'],'06:00-10:00;17:00-21:00')
        self.assertEqual(p['span_hours'],8)

    def test_odd_time_chain_not_repaired(self):
        p=parse_segments('08:00-13:15-18:30')
        self.assertFalse(p['usable']);self.assertIsNone(p['span_hours'])

    def test_1700_not_silently_changed(self):
        p=parse_segments('07:00-10:00\n1700-21:00')
        self.assertFalse(p['usable']);self.assertNotIn('17:00',p['segments'])

    def test_implausible_overnight_kept_for_review(self):
        p=parse_segments('06:30-10:30\n14:00-8:00')
        self.assertFalse(p['usable']);self.assertIn('14:00-08:00',p['segments'])

    def test_valid_overnight_is_supported(self):
        p=parse_segments('20:00-04:00');self.assertTrue(p['usable']);self.assertEqual(p['span_hours'],8)

    def test_catalog_keeps_raw_and_no_employee_assignment(self):
        raw=raw_fixture()
        with tempfile.TemporaryDirectory() as d:
            file=self.csvfile(d,'catalog.csv',[['分区','甲店'],['营运','A班\n08:00-12:00\n13:00-17:00']])
            info=read_shift_information([file],raw)
            self.assertEqual(len(info['catalog']),1);self.assertEqual(info['roster'],[])
            self.assertEqual(info['catalog'][0]['source_cell'],'B2')
            self.assertEqual(info['catalog'][0]['raw_text'],'A班\n08:00-12:00\n13:00-17:00')

    def test_direct_daily_assignment_and_late_comparison(self):
        raw=raw_fixture();raw['people'][0]['metrics']['迟到时长(分钟)']=3
        raw['people'][0]['daily'][0].update(parse_day('正常- 08:02; 12:00; 13:00; 17:00'))
        with tempfile.TemporaryDirectory() as d:
            file=self.csvfile(d,'roster.csv',[['账号','日期','排班时段'],['x01','2026-10-01','08:00-12:00;13:00-17:00']])
            info=read_shift_information([file],raw)
            result=attach_shift_analysis(calculate_source(raw),info)
            self.assertEqual(info['comparisons'][0]['schedule_late'],2)
            self.assertEqual(result['people'][0]['late_minutes'],3) # Original aggregate stays distinct.
            self.assertEqual(info['comparisons'][0]['schedule_missing'],0)

    def test_shift_name_needs_unique_explicit_catalog_match(self):
        raw=raw_fixture()
        with tempfile.TemporaryDirectory() as d:
            catalog=self.csvfile(d,'c.csv',[['分区','甲店'],['营业','A班\n08:00-17:00']])
            roster=self.csvfile(d,'r.csv',[['姓名','日期','班次'],['新员工','2026-10-01','A班']])
            info=read_shift_information([roster,catalog],raw)
            self.assertEqual(info['roster'][0]['employee_id'],'x01')
            self.assertEqual(info['roster'][0]['segments'],'08:00-17:00')

    def test_unrecognized_shift_is_not_guessed_from_punches(self):
        with tempfile.TemporaryDirectory() as d:
            f=self.csvfile(d,'r.csv',[['账号','日期','班次'],['x01','2026-10-01','早班']])
            info=read_shift_information([f],raw_fixture());self.assertFalse(info['roster']);self.assertTrue(info['problems'])

    def test_wrong_month_not_applied(self):
        with tempfile.TemporaryDirectory() as d:
            f=self.csvfile(d,'r.csv',[['账号','日期','排班时段'],['x01','2026-09-01','08:00-17:00']])
            info=read_shift_information([f],raw_fixture());self.assertFalse(info['roster'])

    def test_duplicate_assignments_both_excluded(self):
        with tempfile.TemporaryDirectory() as d:
            f=self.csvfile(d,'r.csv',[['账号','日期','排班时段'],['x01','2026-10-01','08:00-17:00'],['x01','2026-10-01','09:00-18:00']])
            info=read_shift_information([f],raw_fixture());self.assertFalse(info['roster']);self.assertTrue(info['problems'])

    def test_employee_number_not_treated_as_account(self):
        raw=raw_fixture();raw['people'][0]['metrics']['工号']='0012'
        with tempfile.TemporaryDirectory() as d:
            f=self.csvfile(d,'r.csv',[['工号','日期','排班时段'],['0012','2026-10-01','08:00-17:00']])
            self.assertEqual(read_shift_information([f],raw)['roster'][0]['employee_id'],'x01')

    def test_leave_not_mechanically_marked_late_or_missing(self):
        raw=raw_fixture();raw['people'][0]['daily'][0].update(parse_day('正常(请假)\n事假（2天内）8.0小时（10/1 08:00 - 10/1 17:00）'))
        with tempfile.TemporaryDirectory() as d:
            f=self.csvfile(d,'r.csv',[['账号','日期','排班时段'],['x01','2026-10-01','08:00-17:00']])
            info=read_shift_information([f],raw);attach_shift_analysis(calculate_source(raw),info)
            self.assertIsNone(info['comparisons'][0]['schedule_late']);self.assertIsNone(info['comparisons'][0]['schedule_missing'])

    def test_same_name_ambiguity_not_resolved_fuzzily(self):
        raw=raw_fixture();p=copy.deepcopy(raw['people'][0]);p['id']='other';raw['people'].append(p)
        with tempfile.TemporaryDirectory() as d:
            f=self.csvfile(d,'r.csv',[['姓名','日期','排班时段'],['新员工','2026-10-01','08:00-17:00']])
            info=read_shift_information([f],raw);self.assertFalse(info['roster'])

    def test_rest_work_conflict_not_automatically_missing(self):
        raw=raw_fixture();raw['people'][0]['daily'][0].update(parse_day('正常（休息）'))
        with tempfile.TemporaryDirectory() as d:
            f=self.csvfile(d,'r.csv',[['账号','日期','排班时段'],['x01','2026-10-01','08:00-17:00']])
            info=read_shift_information([f],raw);attach_shift_analysis(calculate_source(raw),info)
            self.assertIsNone(info['comparisons'][0]['schedule_missing'])
            self.assertIn('冲突',info['comparisons'][0]['note'])


if __name__=='__main__':unittest.main(verbosity=2)
