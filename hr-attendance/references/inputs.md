# 输入和维护

生成附件二三需Skill包和同类企业微信原始月报.xlsx；同时生成人事人效表需本次人事工作簿。默认按包内已选方法计工，不要人工附件二/三，不要求另一份全员排班。计算方法见rules.md，真实争议按decisions.md处理。

原生支持两行表头、姓名/账号/所属规则、职务/考勤统计及“1 星期X”日明细的月报。账号唯一，日号覆盖整月；从统计时间及制表日期识别年月，多门店分目录，不固定31天。其他表头/列顺序可无歧义映射时由Agent整理并保留出处；不能可靠对应才问，不因固定脚本布局要求用户重做文件。

--hr-workbook 人事工作簿.xlsx：在职/离职花名册，可附门店设置；原生支持Excel，字段与匹配见[人事说明](hr-reports.md)。

其他可选补充仅在本次明确提供时读取，不搜索电脑旧文件：
- --profiles 员工资料.csv：employee_id,name,role,join_date,pay_mode,daily_hours,report_order,source,confirmed_by；仅静态资料，不能包含本月计算目标。
- --monthly 当月资料.csv：period,employee_id,opening_hours,uniform,meals,remarks,source,confirmed_by；明确匹配本月，不沿用旧月数据。
- --rules 规则.json：替代已启用的包内配置。无period/store限制时按明确制度适用，有限制时须匹配。
- --feedback/--hours-feedback：读取本次生成文件回填，保留月份、账号、日期、字段、指纹，填写答复人及说明；输入改变后旧回填失效。
- --shift-info（--schedules同义）可重复提供班次目录或实际逐日排班。目录不等于员工日期对应，不按打卡最近时段套班。长表字段employee_id（或employee_no/name）、date、segments（或shift_name）；可选store、credited_hours、confirmed_by、source。其他明确宽表由Agent规范化。排班不是默认必需输入。

运行：python scripts/run.py --raw 附件一.xlsx --out 输出目录。默认--mode payroll，规则缺失/关闭报错；仅用户明确要求复制系统统计时--mode source。

--exporter auto优先artifact-tool，缺少组件则使用包内openpyxl便携导出器；--exporter portable可强制便携输出，无需Codex专用工具。依赖Python和openpyxl>=3.1,<4，便携版写已计算值，避免公式缓存为空。--calculate-only只输出计算JSON。

输入来源.json记录实际业务输入与规则校验值；data.json含原文、逐日计工和事假依据；status.json说明状态。普通资料缺项在data_gaps及“资料缺项”页，与影响核算的issues区分。缺入职日等不编造、不阻塞其余计算；期初缺失依已选规则0运算、原显示留空。能生成Excel不等于数据全部齐全或人事已核实。

## 格式与部门归属边界

当前入口要求企业微信完整月报的双行表头、姓名/账号/所属规则及全月逐日列。只有单行表头的全公司汇总、缺年份或多个候选原始页时，先询问并核对映射，不能擅自删首人或错列后计算。所属规则是考勤规则分组，可能不是实际部门；遇到灵活打卡、总部打卡、熟食/烧腊加工间等分组，必须用本次名册核对真实归属。需重排输入时只复制静态名册和原始打卡字段，保留原单元格映射；人工成品的出勤/工时/折算人数不得作为计算输入。不能直接把门店员工替代事业部/加工间人员。
