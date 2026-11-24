import copy
import unittest

from attendance import calculate, parse_day, shift_result


def fixture():
    person={"id":"a01","name":"测试员工","raw_name":"测试员工","departed":False,"source_row":5,
        "metrics":{"职务":"营业员","迟到时长(分钟)":"--","早退时长(分钟)":"--"},
        "daily":[{"date":f"2026-10-{d:02}","source_cell":f"{d}5",**parse_day("正常- 08:00; 17:00")} for d in range(1,32)]}
    raw={"period":"2026-10","store":"测试店","days":31,"source":"test.xlsx","people":[person]}
    profiles=[{"employee_id":"a01","name":"测试员工","role":"营业员","join_date":"2020-01-01",
        "pay_mode":"monthly","daily_hours":"8","opening_hours":"0","confirmed_by":"测试人","source":"测试档案"}]
    rules={"period":"2026-10","store":"测试店","confirmed_by":"测试人","source":"测试规则","defaults":{"paid_rest_days":5,"leave_report_equals_deduction":True}}
    return raw,profiles,rules


def confirm(result,field,value,date="*",employee_id="a01"):
    fp=next(p["fingerprint"] for p in result["people"] if p["id"]==employee_id)
    return {"period":"2026-10","employee_id":employee_id,"date":date,"field":field,"value":value,
        "reason":"独立测试确认","confirmed_by":"测试人","fingerprint":fp}


class Tests(unittest.TestCase):
    def test_normal_month(self):
        a,b,c=fixture();r=calculate(a,b,c)
        r=calculate(a,b,c,[confirm(r,"review","accept")])
        self.assertTrue(r["status"]["business_ready"])
        self.assertEqual(r["people"][0]["actual_days"],26)
        self.assertEqual(r["people"][0]["balance_hours"],0)

    def test_zero_different_from_missing(self):
        a,b,c=fixture();b[0]["opening_hours"]=""
        r=calculate(a,b,c);self.assertIsNone(r["people"][0]["balance_hours"])
        r=calculate(a,b,c,[confirm(r,"opening_hours",0)])
        self.assertEqual(r["people"][0]["balance_hours"],0)
        self.assertFalse(r["status"]["business_ready"])

    def test_cross_day_leave_deduplicated(self):
        a,b,c=fixture()
        text="正常(请假) \n 事假（2天内）16.0小时（10/20 09:00 - 10/21 19:00）"
        for d in [19,20]:a["people"][0]["daily"][d].update(parse_day(text))
        r=calculate(a,b,c)
        self.assertEqual(r["people"][0]["candidate_leave_hours"],16)
        self.assertIsNone(r["people"][0]["leave_hours"])
        r=calculate(a,b,c,[confirm(r,"leave_total_hours",16)])
        self.assertEqual(r["people"][0]["actual_days"],24)

    def test_odd_punch_is_not_final_missing(self):
        a,b,c=fixture();a["people"][0]["daily"][0].update(parse_day("正常- 08:00; 12:00; 17:00"))
        r=calculate(a,b,c);self.assertIsNone(r["people"][0]["missing_cards"])
        r=calculate(a,b,c,[confirm(r,"missing_cards",0)])
        self.assertEqual(r["people"][0]["missing_cards"],0)
        self.assertFalse(any(i["field"]=="punches" for i in r["issues"]))

    def test_expected_punch_count(self):
        a,b,c=fixture();a["people"][0]["daily"][0].update(parse_day("正常- 08:00; 12:00; 17:00"))
        r=calculate(a,b,c)
        r=calculate(a,b,c,[confirm(r,"punches",4,"2026-10-01")])
        self.assertEqual(r["people"][0]["missing_cards"],1)

    def test_approved_overtime_only(self):
        a,b,c=fixture();a["people"][0]["daily"][0].update(parse_day("正常- 08:00; 22:00\n 加班2.0小时（10/1 20:00 - 10/1 22:00）"))
        r=calculate(a,b,c);self.assertIsNone(r["people"][0]["overtime_hours"])
        r=calculate(a,b,c,[confirm(r,"overtime_hours",2,"2026-10-01")])
        self.assertEqual(r["people"][0]["balance_hours"],2)

    def test_late_clock_out_does_not_create_overtime(self):
        a,b,c=fixture();a["people"][0]["daily"][0].update(parse_day("正常- 08:00; 23:00"))
        self.assertEqual(calculate(a,b,c)["people"][0]["overtime_hours"],0)

    def test_hourly_rates_can_change(self):
        a,b,c=fixture();b[0]["pay_mode"]="hourly"
        r=calculate(a,b,c)
        self.assertIsNone(r["people"][0]["credited_hours"])
        cs=[confirm(r,"credited_hours",7 if d<14 else 4,f"2026-10-{d:02}") for d in range(1,32)]
        r=calculate(a,b,c,cs)
        self.assertEqual(r["people"][0]["credited_hours"],13*7+18*4)

    def test_stale_confirmation_rejected(self):
        a,b,c=fixture();r=calculate(a,b,c);cs=[confirm(r,"review","accept")]
        a["people"][0]["daily"][0].update(parse_day("正常- 08:01; 17:00"))
        with self.assertRaisesRegex(ValueError,"旧回填失效"):calculate(a,b,c,cs)

    def test_duplicate_and_wrong_month_rejected(self):
        a,b,c=fixture();r=calculate(a,b,c);x=confirm(r,"review","accept")
        with self.assertRaisesRegex(ValueError,"重复回填"):calculate(a,b,c,[x,x])
        x["period"]="2026-09"
        with self.assertRaisesRegex(ValueError,"月份或员工"):calculate(a,b,c,[x])

    def test_incomplete_review_keeps_pending(self):
        a,b,c=fixture();b[0]["opening_hours"]="";c["confirmed_by"]=""
        r=calculate(a,b,c);r=calculate(a,b,c,[confirm(r,"review","accept")])
        self.assertFalse(r["status"]["business_ready"])
        self.assertIsNone(r["people"][0]["balance_hours"])

    def test_departed_not_silently_deleted(self):
        a,b,c=fixture();a["people"][0]["departed"]=True
        r=calculate(a,b,c);self.assertEqual(len(r["people"]),1)
        self.assertTrue(any(i["field"]=="roster" for i in r["issues"]))
        r=calculate(a,b,c,[confirm(r,"roster","exclude")])
        self.assertEqual(len(r["people"]),0)

    def test_nonfinite_negative_overflow_rejected(self):
        a,b,c=fixture();r=calculate(a,b,c)
        for value in [-1,"nan","inf",25]:
            with self.assertRaises(ValueError):calculate(a,b,c,[confirm(r,"credited_hours",value,"2026-10-01")])

    def test_input_mutation_changes_output(self):
        a,b,c=fixture();r=calculate(a,b,c)
        r1=calculate(a,b,c,[confirm(r,"leave_total_hours",8)])
        r2=calculate(a,b,c,[confirm(r,"leave_total_hours",16)])
        self.assertEqual(r1["people"][0]["actual_days"]-r2["people"][0]["actual_days"],1)

    def test_order_independent_accounts(self):
        a,b,c=fixture();other=copy.deepcopy(a["people"][0]);other["id"]="b02";a["people"].append(other)
        p=copy.deepcopy(b[0]);p["employee_id"]="b02";b.append(p)
        r=calculate(a,b,c);cs=[confirm(r,"leave_total_hours",8)]
        a["people"].reverse();r=calculate(a,b,c,cs)
        self.assertEqual(next(p for p in r["people"] if p["id"]=="a01")["actual_days"],25)
        self.assertEqual(next(p for p in r["people"] if p["id"]=="b02")["actual_days"],26)

    def test_actual_schedule_overrides_system_lateness(self):
        a,b,c=fixture();a["people"][0]["metrics"]["迟到时长(分钟)"]=60
        schedules=[{"employee_id":"a01","date":f"2026-10-{d:02}","segments":"08:00-17:00","source":"已确认换班","confirmed_by":"测试人"} for d in range(1,32)]
        r=calculate(a,b,c,schedules=schedules)
        self.assertEqual(r["people"][0]["late_minutes"],0)
        self.assertTrue(r["status"]["business_ready"])

    def test_split_shift_late_and_early(self):
        day=parse_day("正常- 08:02; 11:59; 18:00; 21:58")
        shift={"segments":"08:00-12:00;18:00-22:00","source":"实际排班","confirmed_by":"测试人"}
        self.assertEqual(shift_result(day,shift)["late"],5)
        self.assertEqual(shift_result(day,shift,grace=1)["late"],2)

    def test_overnight_shift(self):
        shift={"segments":"20:00-04:00","source":"实际排班","confirmed_by":"测试人"}
        self.assertEqual(shift_result(parse_day("正常- 19:59; 04:02"),shift)["late"],0)

    def test_joining_mid_month_needs_confirmation(self):
        a,b,c=fixture();b[0]["join_date"]="2026-10-15"
        r=calculate(a,b,c);self.assertIsNone(r["people"][0]["expected_days"])
        self.assertIsNone(r["people"][0]["actual_days"])

    def test_profile_accept_does_not_create_missing_data(self):
        a,b,c=fixture();b[0]["join_date"]=""
        r=calculate(a,b,c)
        r=calculate(a,b,c,[confirm(r,"employee_profile","accept"),confirm(r,"review","accept")])
        self.assertFalse(r["status"]["business_ready"])

    def test_replay_is_never_formal_business_acceptance(self):
        a,b,c=fixture();c["validation_mode"]="historical-replay"
        r=calculate(a,b,c);r=calculate(a,b,c,[confirm(r,"review","accept")])
        self.assertTrue(r["status"]["workflow_complete"])
        self.assertFalse(r["status"]["business_ready"])

    def test_calendar_leave_and_deducted_workdays_separate(self):
        a,b,c=fixture();c['defaults']['leave_report_equals_deduction']=False
        r=calculate(a,b,c)
        cs=[confirm(r,'leave_total_hours',48),confirm(r,'leave_deduction_hours',40)]
        r=calculate(a,b,c,cs)
        self.assertEqual(r['people'][0]['leave_hours'],48)
        self.assertEqual(r['people'][0]['actual_days'],21)

    def test_csv_roundtrip_preserves_confirmation_fingerprint(self):
        a,b,c=fixture();b[0]['daily_hours']=8;b[0]['opening_hours']=0
        r=calculate(a,b,c);cs=[confirm(r,'review','accept')]
        b[0]['daily_hours']='8';b[0]['opening_hours']='0'
        self.assertTrue(calculate(a,b,c,cs)['status']['business_ready'])

    def test_unparsed_leave_not_silently_zero(self):
        a,b,c=fixture();a['people'][0]['daily'][0].update(parse_day('事假一天，另申请加班两小时'))
        r=calculate(a,b,c)
        self.assertIsNone(r['people'][0]['leave_hours'])
        self.assertIsNone(r['people'][0]['overtime_hours'])

    def test_daily_late_annotation_is_real_punch(self):
        a,b,c=fixture();a['people'][0]['daily'][0].update(parse_day('正常- 12:04\n 迟到2分钟-08:02;'))
        r=calculate(a,b,c)
        self.assertEqual(r['people'][0]['late_minutes'],2)
        self.assertEqual(r['people'][0]['missing_cards'],0)
        self.assertEqual(r['people'][0]['daily'][0]['punches'],['08:02','12:04'])

    def test_missing_annotation_is_not_real_punch(self):
        a,b,c=fixture();a['people'][0]['daily'][0].update(parse_day('正常- 14:49\n 缺卡(06:00);'))
        r=calculate(a,b,c)
        self.assertEqual(r['people'][0]['missing_cards'],1)
        self.assertEqual(len(r['people'][0]['daily'][0]['punches']),1)

    def test_exact_duplicate_time_not_missing_card(self):
        a,b,c=fixture();a['people'][0]['daily'][0].update(parse_day('正常- 13:07; 18:31; 19:06; 22:01; 22:01'))
        r=calculate(a,b,c);day=r['people'][0]['daily'][0]
        self.assertEqual(len(day['raw_punches']),5)
        self.assertEqual(len(day['punches']),4)
        self.assertEqual(day['duplicate_punches'],['22:01'])
        self.assertEqual(r['people'][0]['missing_cards'],0)
        self.assertFalse(any(i['field']=='punches' for i in r['issues']))

    def test_hourly_not_given_monthly_paid_rest(self):
        a,b,c=fixture();b[0]['pay_mode']='hourly'
        self.assertIsNone(calculate(a,b,c)['people'][0]['paid_rest_days'])

    def test_recorded_applications_aggregate_without_double_count(self):
        a,b,c=fixture();c['defaults']['use_recorded_approvals']=True
        text='正常- 08:00; 20:00\n 加班2.0小时（10/1 18:00 - 10/1 20:00）'
        a['people'][0]['daily'][0].update(parse_day(text));a['people'][0]['daily'][1].update(parse_day(text))
        r=calculate(a,b,c)
        self.assertEqual(r['people'][0]['overtime_hours'],2)
        self.assertFalse(any(i['field']=='overtime_hours' for i in r['issues']))

    def test_sample_hourly_floor_with_cap(self):
        a,b,c=fixture();b[0]['pay_mode']='hourly';c['defaults']['hourly_calculation']='capped-floor';c['defaults']['hourly_cap_hours']=7
        a['people'][0]['daily'][0].update(parse_day('正常- 07:58; 16:32'))
        a['people'][0]['daily'][1].update(parse_day('正常- 15:45; 20:01'))
        r=calculate(a,b,c)
        self.assertEqual(r['people'][0]['daily'][0]['credited_hours'],7)
        self.assertEqual(r['people'][0]['daily'][1]['credited_hours'],4)

    def test_sample_inference_not_formal_acceptance(self):
        a,b,c=fixture();c['validation_mode']='sample-inferred'
        r=calculate(a,b,c);r=calculate(a,b,c,[confirm(r,'review','accept')])
        self.assertTrue(r['status']['workflow_complete'])
        self.assertFalse(r['status']['business_ready'])

    def test_role_label_does_not_force_target_hours(self):
        a,b,c=fixture();b[0].update(pay_mode='hourly',daily_hours='7')
        c['defaults'].update(hourly_calculation='capped-floor')
        a['people'][0]['daily'][0].update(parse_day('正常- 07:54; 12:05'))
        self.assertEqual(calculate(a,b,c)['people'][0]['daily'][0]['credited_hours'],4)

    def test_marked_missing_time_used_but_keeps_missing_count(self):
        a,b,c=fixture();b[0].update(pay_mode='hourly',daily_hours='4')
        c['defaults'].update(hourly_calculation='capped-floor',use_marked_missing_times=True)
        a['people'][0]['daily'][0].update(parse_day('正常- 05:55; 09:00; 20:30\n 缺卡(16:30);'))
        r=calculate(a,b,c);d=r['people'][0]['daily'][0]
        self.assertEqual(d['credited_hours'],7)
        self.assertEqual(d['punches'],['05:55','09:00','20:30'])
        self.assertEqual(d['calculation_punches'],['05:55','09:00','16:30','20:30'])
        self.assertTrue(d['used_marked_missing_times'])
        self.assertEqual(r['people'][0]['missing_cards'],1)

    def test_marked_time_does_not_restore_quota_exception(self):
        a,b,c=fixture();b[0].update(pay_mode='hourly',daily_hours='7')
        c['defaults'].update(hourly_calculation='capped-floor',use_marked_missing_times=True)
        a['people'][0]['daily'][0].update(parse_day('正常- 07:57\n 缺卡(12:00);'))
        r=calculate(a,b,c)
        self.assertEqual(r['people'][0]['daily'][0]['credited_hours'],4)
        self.assertEqual(r['people'][0]['missing_cards'],1)

    def test_missing_without_marked_time_is_not_guessed(self):
        a,b,c=fixture();b[0]['pay_mode']='hourly'
        c['defaults'].update(hourly_calculation='capped-floor',use_marked_missing_times=True)
        a['people'][0]['daily'][0].update(parse_day('正常- 08:00\n 缺卡;'))
        r=calculate(a,b,c)
        self.assertIsNone(r['people'][0]['daily'][0]['credited_hours'])

    def test_explicit_absence_zero_only_when_configured(self):
        a,b,c=fixture();b[0]['pay_mode']='hourly'
        c['defaults'].update(hourly_calculation='capped-floor',no_punch_absence_zero=True)
        a['people'][0]['daily'][0].update(parse_day('旷工240分钟;'))
        self.assertEqual(calculate(a,b,c)['people'][0]['daily'][0]['credited_hours'],0)

    def test_departed_label_does_not_erase_complete_month(self):
        a,b,c=fixture();a['people'][0]['departed']=True
        r=calculate(a,b,c)
        self.assertEqual(r['people'][0]['expected_days'],26)
        self.assertEqual(r['people'][0]['paid_rest_days'],5)
        self.assertEqual(r['people'][0]['actual_days'],26)

    def test_daily_worker_carries_raw_attendance_days(self):
        a,b,c=fixture();b[0]['pay_mode']='daily';a['people'][0]['metrics']['实际出勤天数(天)']=28
        self.assertEqual(calculate(a,b,c)['people'][0]['actual_days'],28)

    def test_partial_month_carries_existing_days_without_full_month_formula(self):
        a,b,c=fixture();a['people'][0]['departed']=True;a['people'][0]['metrics']['实际出勤天数(天)']=6
        for day in a['people'][0]['daily'][6:]:day.update(parse_day('--'))
        r=calculate(a,b,c)
        self.assertIsNone(r['people'][0]['expected_days'])
        self.assertEqual(r['people'][0]['actual_days'],6)

    def test_opening_blank_follows_template_zero_arithmetic(self):
        a,b,c=fixture();b[0]['opening_hours']='';c['defaults']['opening_blank_as_zero']=True
        r=calculate(a,b,c)
        self.assertEqual(r['people'][0]['balance_hours'],0)
        self.assertTrue(r['people'][0]['opening_was_blank'])
        self.assertFalse(any(i['field']=='opening_hours' for i in r['issues']))

    def test_recorded_leave_half_hour_is_calculated(self):
        a,b,c=fixture();c['defaults']['leave_exclude_recorded_rest_days']=True
        a['people'][0]['daily'][0].update(parse_day('正常(请假)- 13:33; 22:09\n 事假（2天内）0.5小时（10/1 13:15 - 10/1 13:45）'))
        r=calculate(a,b,c)
        self.assertEqual(r['people'][0]['leave_hours'],0.5)
        self.assertEqual(r['people'][0]['actual_days'],25.9375)

    def test_leave_crossing_original_rest_excludes_rest(self):
        a,b,c=fixture();c['defaults']['leave_exclude_recorded_rest_days']=True
        a['people'][0]['daily'][10].update(parse_day('正常（休息）'))
        for i in [11,12]:a['people'][0]['daily'][i].update(parse_day('正常(请假)\n 事假连休3天3.0天（10/11 上午 - 10/13 下午）'))
        r=calculate(a,b,c);p=r['people'][0]
        self.assertEqual(p['leave_hours'],16)
        self.assertEqual(p['leave_audit'][0]['requested_hours'],24)
        self.assertEqual(p['leave_audit'][0]['rest_dates'],['2026-10-11'])
        self.assertEqual(p['actual_days'],24)

    def test_retaining_inactive_departed_does_not_require_archive_fields(self):
        a,b,c=fixture();a['people'][0]['departed']=True;a['people'][0]['metrics']['实际出勤天数(天)']=0
        for day in a['people'][0]['daily']:day.update(parse_day('--'))
        c['validation_mode']='sample-inferred';c['defaults'].update(trust_provided_source_facts=True,retain_departed_employees=True,opening_blank_as_zero=True,leave_exclude_recorded_rest_days=True)
        r=calculate(a,[],c)
        self.assertEqual(len(r['people']),1)
        self.assertEqual(r['people'][0]['actual_days'],0)
        self.assertEqual(r['status']['pending_items'],0)
        self.assertFalse(r['status']['business_ready'])


if __name__=="__main__": unittest.main(verbosity=2)
