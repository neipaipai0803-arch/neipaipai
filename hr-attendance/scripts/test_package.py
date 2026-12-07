import calendar
import copy
import json
from pathlib import Path
import tempfile
import unittest

from attendance import calculate, parse_day, rest_equivalent_audit
from run import PACKAGE, metadata_from_rows, load_configuration
from source_report import calculate_source


def rows(info='统计时间:10-01 ～ 10-31 制表时间:2026-11-13 16:42'):
    return [['月报'],[info],['姓名','账号','所属规则'],[None,None,None],['员工','x01','甲店']]


def raw_fixture(period='2026-10',store='甲店',pid='x01'):
    days=calendar.monthrange(*map(int,period.split('-')))[1]
    return {'period':period,'store':store,'days':days,'source':'fixture.xlsx','people':[
      {'id':pid,'name':store+'新员工','raw_name':store+'新员工','departed':False,'source_row':5,
       'metrics':{'职务':'营业员','应出勤天数(天)':20,'实际出勤天数(天)':19,
          '休息天数(天)':0,'标准工作时长(小时)':160,'实际工作时长(小时)':151.7,
          '迟到时长(分钟)':'--','早退时长(分钟)':'--','缺卡次数(次)':'--'},
       'daily':[{'date':f'{period}-{d:02}','source_cell':f'X{d}',**parse_day('正常- 08:00; 17:00')} for d in range(1,days+1)]}]}


class PackageTests(unittest.TestCase):
    def test_metadata(self):
        self.assertEqual(metadata_from_rows(rows()),('2026-10','甲店'))

    def test_year_rollover(self):
        self.assertEqual(metadata_from_rows(rows('统计时间:12-01 ～ 12-31 制表时间:2026-01-02')),('2025-12','甲店'))

    def test_wrong_month_rejected(self):
        with self.assertRaisesRegex(ValueError,'月份'):metadata_from_rows(rows(),period='2026-11')

    def test_missing_year_not_guessed(self):
        with self.assertRaisesRegex(ValueError,'识别年份'):metadata_from_rows(rows('统计时间:10-01 ～ 10-31'))

    def test_month_lengths_and_unseen_store_people(self):
        for period,n in [('2025-02',28),('2024-02',29),('2026-11',30),('2026-10',31)]:
            raw=raw_fixture(period,store='从未配置的店',pid=period)
            r=calculate_source(raw)
            self.assertEqual(r['days'],n)
            self.assertEqual(r['people'][0]['id'],period)
            self.assertEqual(r['people'][0]['actual_days'],19)

    def test_preserves_source_stats_without_pay_caps(self):
        r=calculate_source(raw_fixture());p=r['people'][0]
        self.assertEqual((p['expected_days'],p['actual_days'],p['source_work_hours']),(20,19,151.7))
        self.assertIsNone(p['paid_rest_days'])
        self.assertIsNone(p['credited_hours'])
        self.assertEqual(p['pay_mode'],'source')

    def test_schedule_not_required_to_copy_system_results(self):
        raw=raw_fixture()
        raw['people'][0]['metrics'].update({'迟到时长(分钟)':3,'缺卡次数(次)':2})
        r=calculate_source(raw)
        self.assertEqual(r['people'][0]['late_minutes'],3)
        self.assertEqual(r['people'][0]['missing_cards'],2)
        self.assertFalse(any(i['field']=='review' for i in r['issues']))

    def test_duplicate_times_do_not_create_missing_cards(self):
        raw=raw_fixture();raw['people'][0]['daily'][0].update(parse_day('正常- 08:00; 12:00; 13:00; 17:00; 17:00'))
        r=calculate_source(raw)
        self.assertEqual(r['people'][0]['missing_cards'],0)
        self.assertFalse(any(i['field']=='punches' for i in r['issues']))

    def test_ambiguous_single_punch_is_not_invented_missing(self):
        raw=raw_fixture();raw['people'][0]['daily'][0].update(parse_day('正常- 08:00'))
        r=calculate_source(raw)
        self.assertIsNone(r['people'][0]['missing_cards'])
        self.assertTrue(any(i['field']=='punches' for i in r['issues']))

    def test_marked_time_remains_separate(self):
        raw=raw_fixture();raw['people'][0]['daily'][0].update(parse_day('正常- 08:00; 缺卡(12:00)'))
        p=calculate_source(raw)['people'][0]
        self.assertEqual(p['missing_cards'],1)
        self.assertEqual(p['daily'][0]['punches'],['08:00'])
        self.assertEqual(p['daily'][0]['calculation_punches'],['08:00','12:00'])
        self.assertIsNone(p['daily'][0]['credited_hours'])

    def test_unknown_opening_never_zero(self):
        p=calculate_source(raw_fixture())['people'][0]
        self.assertIsNone(p['opening_hours'])
        self.assertIsNone(p['balance_hours'])
        self.assertEqual(p['profile']['join_date'],'')

    def test_explicit_monthly_opening_and_empty_static_fields(self):
        raw=raw_fixture();raw['people'][0]['metrics'].update({'加班时长(小时)':2,'调休(小时)':1})
        r=calculate_source(raw,monthly=[{'period':'2026-10','employee_id':'x01','opening_hours':'3'}])
        self.assertEqual(r['people'][0]['balance_hours'],4)

    def test_old_month_supplement_rejected(self):
        with self.assertRaisesRegex(ValueError,'匹配的period'):
            calculate_source(raw_fixture(),monthly=[{'period':'2026-09','employee_id':'x01','opening_hours':'3'}])

    def test_no_embedded_roster_or_snapshot(self):
        assets=PACKAGE/'assets'
        self.assertFalse(list(assets.glob('*.csv')))
        cfg=json.loads((assets/'公司规则.json').read_text(encoding='utf-8'))
        self.assertTrue(cfg['enabled'])
        _,policy,_,c=load_configuration(raw_fixture())
        self.assertIsNotNone(policy)
        self.assertEqual(c['mode'],'company-policy')
        self.assertEqual(policy['defaults']['paid_rest_source'],'raw-rest-equivalent')
        self.assertNotIn('paid_rest_days',policy['defaults'])
        self.assertFalse(policy.get('employees'))
        self.assertEqual(c['embedded_employee_records'],0)

    def test_default_rules_calculate_payroll_in_new_store_and_months(self):
        for period in ['2025-02','2024-02','2026-11','2026-10']:
            raw=raw_fixture(period,store='新门店',pid='new-'+period)
            raw['people'][0]['metrics']['休息天数(天)']=3
            for d in raw['people'][0]['daily'][:3]:d.update(parse_day('正常（休息）'))
            prof,rules,_,cfg=load_configuration(raw)
            p=calculate(raw,prof,rules)['people'][0]
            self.assertEqual(p['expected_days'],raw['days']-3)
            self.assertEqual(p['actual_days'],raw['days']-3)
            self.assertEqual(p['hours_per_day'],8)
            self.assertEqual(p['paid_rest_days'],3)
            self.assertEqual(p['balance_hours'],0)

    def test_role_standards_and_actual_hourly_work_not_daily_quota(self):
        for role,mode,h in [('熟食营业员','monthly',9),('烘焙技师','monthly',9),
                            ('营业员','monthly',8),('熟食临时工（7小时）','hourly',7),
                            ('蔬果临时工（4小时）','hourly',4),('熟食飞饼临时工（6小时）','daily',6)]:
            raw=raw_fixture();raw['people'][0]['metrics']['职务']=role
            for d in raw['people'][0]['daily']:d.update(parse_day('正常- 08:00; 12:11'))
            prof,rules,_,_=load_configuration(raw)
            p=calculate(raw,prof,rules)['people'][0]
            self.assertEqual((p['pay_mode'],p['hours_per_day']),(mode,h))
            if mode=='hourly':self.assertEqual(p['credited_hours'],31*4)

    def test_missing_hourly_label_is_not_silently_eight_hours(self):
        raw=raw_fixture();raw['people'][0]['metrics']['职务']='新岗位临时工'
        prof,rules,_,_=load_configuration(raw)
        self.assertIsNone(prof[0]['daily_hours'])
        r=calculate(raw,prof,rules)
        self.assertTrue(any(x['field']=='daily_hours' for x in r['issues']))

    def test_invalid_hourly_time_blocks_hours_instead_of_ignoring_bad_pair(self):
        raw=raw_fixture();p=raw['people'][0];p['metrics']['职务']='熟食临时工（7小时）'
        p['daily'][0].update(parse_day('正常- 08:00; 12:00; 25:30; 29:00'))
        prof,rules,_,_=load_configuration(raw)
        result=calculate(raw,prof,rules)
        self.assertIsNone(result['people'][0]['credited_hours'])
        self.assertTrue(any(i['field']=='credited_hours' for i in result['issues']))

    def test_disabled_rule_cannot_silently_become_source_mode(self):
        with tempfile.TemporaryDirectory() as d:
            f=Path(d)/'rules.json';f.write_text('{"enabled":false}',encoding='utf-8')
            with self.assertRaisesRegex(ValueError,'不能偷偷'):
                load_configuration(raw_fixture(),rules_path=f)
            _,policy,_,cfg=load_configuration(raw_fixture(),rules_path=f,mode='source')
            self.assertIsNone(policy)
            self.assertEqual(cfg['mode'],'source-statistics')

    def test_daily_rests_work_even_when_source_summary_is_blank(self):
        raw=raw_fixture();raw['people'][0]['metrics']['休息天数(天)']='--'
        for d in raw['people'][0]['daily'][:2]:d.update(parse_day('正常（休息）'))
        prof,rules,_,_=load_configuration(raw)
        r=calculate(raw,prof,rules)
        self.assertEqual(r['people'][0]['expected_days'],29)
        self.assertEqual(r['people'][0]['paid_rest_days'],2)
        self.assertFalse(any(x['field']=='paid_rest_days' for x in r['issues']))

    def test_missing_card_days_are_not_deducted_as_absent_days(self):
        raw=raw_fixture();raw['people'][0]['metrics'].update({'休息天数(天)':3,'实际出勤天数(天)':28,'正常天数(天)':26,'异常天数(天)':2})
        for i in [0,8]:raw['people'][0]['daily'][i].update(parse_day('正常- 14:46 缺卡(06:00);'))
        for i in [4,22,26]:raw['people'][0]['daily'][i].update(parse_day('正常（休息）'))
        prof,rules,_,_=load_configuration(raw)
        p=calculate(raw,prof,rules)['people'][0]
        self.assertEqual(p['expected_days'],28)
        self.assertEqual(p['actual_days'],28)
        self.assertEqual(p['missing_cards'],2)

    def test_default_missing_join_date_does_not_block_computation(self):
        raw=raw_fixture();prof,rules,_,_=load_configuration(raw)
        r=calculate(raw,prof,rules)
        self.assertEqual(prof[0]['join_date'],'')
        self.assertFalse(any(x['field']=='employee_profile' for x in r['issues']))

    def test_three_full_rests_and_four_halves_make_five_without_extra_deduction(self):
        raw=raw_fixture();p=raw['people'][0]
        p['metrics']['休息天数(天)']=3
        for i in [4,22,26]:p['daily'][i].update(parse_day('正常（休息）'))
        for i in [11,16,18,28]:
            day=i+1
            p['daily'][i].update(parse_day(f'正常(请假)- 05:59; 10:06;\n例休半天4.0小时（10/{day} 10:00 - 10/{day} 18:30）'))
        p['metrics']['例休半天(小时)']=16
        prof,rules,_,_=load_configuration(raw)
        result=calculate(raw,prof,rules)['people'][0];audit=result['rest_audit']
        self.assertEqual((audit['full_rest_days'],audit['partial_rest_event_count'],audit['partial_rest_hours'],audit['partial_rest_days'],audit['equivalent_rest_days']),(3,4,16,2,5))
        self.assertEqual(result['actual_days'],26)
        self.assertEqual(result['leave_deduction_hours'],0)

    def test_rest_requests_deduplicated_and_span_not_used_as_declared_hours(self):
        raw=raw_fixture();p=raw['people'][0]
        event='例休半天4.0小时（10/1 10:00 - 10/1 18:30）'
        for i in [0,1]:p['daily'][i].update(parse_day('正常(请假)\n'+event))
        audit=rest_equivalent_audit(p,8)
        self.assertEqual(audit['partial_rest_event_count'],1)
        self.assertEqual(audit['partial_rest_hours'],4)
        self.assertEqual(audit['equivalent_rest_days'],0.5)

    def test_mismatched_rest_summary_is_not_fitted_to_five(self):
        raw=raw_fixture();p=raw['people'][0]
        p['daily'][0].update(parse_day('正常(请假)\n例休半天4.0小时（10/1 10:00 - 10/1 18:30）'))
        p['metrics']['例休半天(小时)']=8
        audit=rest_equivalent_audit(p,8)
        self.assertEqual(audit['partial_rest_hours'],4)
        self.assertTrue(audit['problems'])
        self.assertIsNone(audit['equivalent_rest_days'])

    def test_conflicting_whole_rest_summary_pauses_salary(self):
        raw=raw_fixture();p=raw['people'][0];p['metrics']['休息天数(天)']=5
        p['daily'][0].update(parse_day('正常（休息）'))
        prof,rules,_,_=load_configuration(raw);result=calculate(raw,prof,rules)
        self.assertIsNone(result['people'][0]['paid_rest_days'])
        self.assertIsNone(result['people'][0]['actual_days'])

    def test_retained_old_departure_unplanned_does_not_inherit_old_rest_metric(self):
        raw=raw_fixture();p=raw['people'][0];p.update(departed=True)
        p['metrics'].update({'实际出勤天数(天)':0,'休息天数(天)':6})
        for d in p['daily']:d.update(parse_day('--'))
        audit=rest_equivalent_audit(p,8)
        self.assertEqual(audit['equivalent_rest_days'],0);self.assertTrue(audit['inactive_unplanned_export'])

    def test_missing_expected_days_and_unplanned_period_does_not_assume_full_month(self):
        raw=raw_fixture();p=raw['people'][0];p['metrics']['应出勤天数(天)']=None
        p['daily'][0].update(parse_day('--'))
        prof,rules,_,_=load_configuration(raw);result=calculate(raw,prof,rules)
        self.assertIsNone(result['people'][0]['expected_days']);self.assertIsNone(result['people'][0]['actual_days'])
        self.assertTrue(any(i['field']=='expected_days' for i in result['issues']))

    def test_leave_units_are_preserved_not_deducted(self):
        raw=raw_fixture();raw['people'][0]['metrics'].update({'事假（2天内）(小时)':4,'事假连休3天(天)':3})
        p=calculate_source(raw)['people'][0]
        self.assertEqual(p['leave_display'],'3天+4小时')
        self.assertIsNone(p['leave_hours'])
        self.assertIsNone(p['leave_deduction_hours'])
        self.assertEqual(p['actual_days'],19)

    def test_policy_configuration_reusable_without_named_employees(self):
        policy={'enabled':True,'profile_defaults':{'pay_mode':'monthly','daily_hours':8},
          'defaults':{'paid_rest_days':4,'leave_report_equals_deduction':True}}
        with tempfile.TemporaryDirectory() as d:
            file=Path(d)/'rules.json';file.write_text(json.dumps(policy),encoding='utf-8')
            raw=raw_fixture()
            prof,rules,_,cfg=load_configuration(raw,rules_path=file)
            self.assertEqual(cfg['mode'],'company-policy')
            result=calculate(raw,prof,rules)
            self.assertEqual(result['people'][0]['actual_days'],27)

    def test_results_not_allowed_in_monthly_supplement(self):
        with self.assertRaisesRegex(ValueError,'不能注入'):
            calculate_source(raw_fixture(),monthly=[{'period':'2026-10','employee_id':'x01','actual_days':'26'}])


if __name__=='__main__':unittest.main(verbosity=2)
