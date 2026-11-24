import fs from 'node:fs/promises';
import path from 'node:path';
import {pathToFileURL,fileURLToPath} from 'node:url';
import {createRequire} from 'node:module';
import {execFileSync} from 'node:child_process';

const [input,out]=process.argv.slice(2);
if(!input || !out) throw Error('用法: node export.mjs data.json 输出目录');
const moduleRoot=process.env.CODEX_NODE_MODULES;
if(!moduleRoot) throw Error('请将 CODEX_NODE_MODULES 设为工作区依赖工具返回的 Node 包目录');
const require=createRequire(path.join(moduleRoot,'_attendance_resolve.cjs'));
const {Workbook,SpreadsheetFile,FileBlob}=await import(pathToFileURL(require.resolve('@oai/artifact-tool')).href);
const data=JSON.parse(await fs.readFile(input,'utf8'));
const sourceMode=data.status.calculation_basis==='source-statistics';
await fs.mkdir(out,{recursive:true});
const qa=path.join(out,'_qa');await fs.mkdir(qa,{recursive:true});
// Display order is employee metadata, never a monthly result used for fitting.
const people=[...data.people].sort((a,b)=>(Number(a.profile.report_order)||1e9)-(Number(b.profile.report_order)||1e9));
const count=people.length, period=data.status.period;
const assets=path.resolve(path.dirname(fileURLToPath(import.meta.url)),'../assets');
async function reportTemplate(file){
 const book=await SpreadsheetFile.importXlsx(await FileBlob.load(path.join(assets,file)));
 book.worksheets.getItemAt(0).name=data.status.store.replace(/[\\/?*\[\]:]/g,'_').slice(0,31)||'门店';
 return book;
}
const reportState=sourceMode?'按原始月报整理':data.status.business_ready?'已核实':data.status.calculation_complete?(data.status.reference_questions_pending?`已计算，${data.status.reference_questions_pending}项待询问`:'已按资料计算'):'待核实版';
const month=Number(period.slice(5)),prev=month===1?12:month-1;
const pending=id=>data.issues.filter(x=>x.employee_id===id);
const fieldLabel=f=>data.field_labels?.[f]||f;
const shown=v=>v===undefined?null:v;
const metric=(p,prefix)=>{const key=Object.keys(p.metrics).find(k=>k.startsWith(prefix));return key?p.metrics[key]:null;};
const label=p=>p.profile.role||metric(p,'职务');
const leaveText=p=>p.leave_display!==undefined?p.leave_display:p.leave_hours===null?null:p.leave_hours===0?0:p.hours_per_day&&p.leave_hours%p.hours_per_day===0?`${p.leave_hours/p.hours_per_day}天`:`${p.leave_hours}小时`;
const fonts={name:'Microsoft YaHei',size:10};
const redMarkers=[];

function col(i){let s='';for(i++;i>0;i=Math.floor((i-1)/26))s=String.fromCharCode(65+(i-1)%26)+s;return s;}
function height(text,width=28){return Math.max(...String(text||'').split('\n').map(s=>Math.ceil([...s].reduce((n,c)=>n+(c.charCodeAt(0)>255?2:1),0)/width)),1)*14+12;}
function style(sheet,rows,cols,{headerRows=1,width=14}={}){
  sheet.showGridLines=false;
  const all=sheet.getRangeByIndexes(0,0,rows,cols);
  all.format.font=fonts;all.format.verticalAlignment='center';all.format.rowHeight=26;
  all.format.columnWidth=width;
  all.format.borders={preset:'all',style:'thin',color:'#D9D9D9'};
  const head=sheet.getRangeByIndexes(0,0,headerRows,cols);
  head.format.fill='#24476A';head.format.font={...fonts,bold:true,color:'#FFFFFF'};
  head.format.wrapText=true;head.format.rowHeight=48;
  sheet.freezePanes.freezeRows(headerRows);sheet.freezePanes.freezeColumns(2);
  sheet.tabColor='#24476A';
}
async function save(wb,name,previews){
  wb.recalculate();
  const check=await wb.inspect({kind:'match',searchTerm:'#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!|#SPILL!|#CALC!',options:{useRegex:true,maxResults:30},summary:'导出前公式错误检查'});
  await fs.writeFile(path.join(qa,`${name}.inspect.txt`),check.ndjson||'');
  const file=await SpreadsheetFile.exportXlsx(wb);await file.save(path.join(out,`${name}.xlsx`));
  if(name==='附件二_打卡报表'&&redMarkers.length){
    const manifest=path.join(qa,'红字标记.json');await fs.writeFile(manifest,JSON.stringify(redMarkers));
    const python=process.env.CODEX_PYTHON||path.resolve(path.dirname(process.execPath),'../../python/python.exe');
    execFileSync(python,[path.join(path.dirname(fileURLToPath(import.meta.url)),'red_missing_text.py'),path.join(out,`${name}.xlsx`),manifest]);
  }
  try{await fs.rename(path.join(out,`${name}.xlsx.inspect.ndjson`),path.join(qa,`${name}.xlsx.inspect.ndjson`));}catch(e){if(e.code!=='ENOENT')throw e;}
  if(process.env.ATTENDANCE_SKIP_RENDER!=='1'){
    for(const [sheetName,range,suffix] of previews){
      const blob=await wb.render({sheetName,range,scale:1.3,format:'png'});
      await fs.writeFile(path.join(qa,`${name}_${suffix}.png`),new Uint8Array(await blob.arrayBuffer()));
    }
  }
  console.log(`${name}: saved`);
}

const rawFields=['应出勤天数','实际出勤天数','休息天数','正常天数','异常天数','标准工作时长','实际工作时长','迟到次数','迟到时长','早退次数','早退时长','旷工次数','旷工时长','缺卡次数','事假（2天内）','调休','丧假','事假连休3天','事假连休5天','例休半天','加班时长'];
const first=people[0];
const rawHeaders=rawFields.map(f=>Object.keys(first.metrics).find(k=>k.startsWith(f))||f);
const dayHeaders=Array.from({length:data.days},(_,i)=>`${i+1}\n星期${'日一二三四五六'[new Date(`${period}-${String(i+1).padStart(2,'0')}T12:00:00Z`).getUTCDay()]}`);
const nonzero=v=>v===0?null:v;
const dheads=['姓名',null,'职务',...rawHeaders,...dayHeaders,'迟到早退','缺卡','事假','调休','加班','工时','提休'];
let wb=await reportTemplate('打卡报表模板.xlsx'),sheet=wb.worksheets.getItemAt(0);
let drows=[dheads],employeeRows=[];
for(const [i,p] of people.entries()){
  employeeRows.push([p,drows.length+1]);
  drows.push([p.name,i+1,metric(p,'职务')||label(p),...rawFields.map(f=>shown(metric(p,f))),...p.daily.map(d=>d.text),nonzero(p.late_minutes),nonzero(p.missing_cards),nonzero(leaveText(p)),nonzero(p.timeoff_hours),nonzero(p.overtime_hours),sourceMode?p.source_work_hours:p.credited_hours,null]);
  if(p.pay_mode==='hourly')drows.push([...Array(24).fill(null),...p.daily.map(d=>d.credited_hours),...Array(7).fill(null)]);
}
// The template has 31 day columns. Rebuild the tail for shorter months.
if(data.days!==31){
 sheet.getRange(`${col(24+data.days)}1:${col(dheads.length-1)}2`).copyFrom(sheet.getRange('BD1:BJ2'),'all');
 sheet.getRange(`${col(dheads.length)}1:BJ${Math.max(95,drows.length)}`).clear({applyTo:'all'});
 sheet.getRange(`Y1:${col(23+data.days)}${drows.length}`).format.columnWidth=5.625;
 sheet.getRange(`${col(24+data.days)}1:${col(24+data.days)}${drows.length}`).format.columnWidth=4.5;
 sheet.getRange(`${col(25+data.days)}1:${col(dheads.length-1)}${drows.length}`).format.columnWidth=4.625;
}
for(let r=3;r<=drows.length;r++)sheet.getRange(`A${r}:${col(dheads.length-1)}${r}`).copyFrom(sheet.getRange(`A2:${col(dheads.length-1)}2`),'all');
sheet.getRangeByIndexes(0,0,drows.length,dheads.length).values=drows;
sheet.getRange(`A2:${col(dheads.length-1)}${drows.length}`).format.rowHeight=125;
sheet.freezePanes.unfreeze();sheet.freezePanes.freezeRows(1);
const reportFont={name:'宋体',size:9};
const colors={'休息':'#FAE39A','例休':'#FAE39A','事假':'#00B0F0','调休':'#C8E5B3','加班':'#FFFF00'};
for(const [p,r] of employeeRows){
  if(p.departed)sheet.getRange(`A${r}`).format.font={...reportFont,color:'#FF0000'};
  for(let i=0;i<p.daily.length;i++)if(colors[p.daily[i].status])sheet.getRange(`${col(24+i)}${r}`).format.fill=colors[p.daily[i].status];
  for(let i=0;i<p.daily.length;i++)for(const flag of p.daily[i].flags||[])if(colors[flag])sheet.getRange(`${col(24+i)}${r}`).format.fill=colors[flag];
  for(let i=0;i<p.daily.length;i++){
    const d=p.daily[i];
    if(d.marked_missing_punches?.length)redMarkers.push({sheet:sheet.name,cell:`${col(24+i)}${r}`,text:d.text,font_name:'宋体',font_size:9});
    if(p.pay_mode==='hourly'&&d.used_marked_missing_times)sheet.getRange(`${col(24+i)}${r+1}`).format.font={...reportFont,color:'#FF0000'};
  }
  // Keep the attachment's narrow columns; expand only rows whose approvals
  // would otherwise be cut off at its 125-point default height.
  const approvalHeight=d=>String(d.text||'').split('\n').reduce((n,line)=>n+Math.max(1,Math.ceil([...line].reduce((v,c)=>v+(c.charCodeAt(0)>255?2:1),0)/5)),0)*11+8;
  sheet.getRange(`A${r}:${col(dheads.length-1)}${r}`).format.rowHeight=Math.max(125,...p.daily.map(approvalHeight));
}
const basis=wb.worksheets.add('处理说明');
basis.getRange('A1:B6').values=[['项目','说明'],['月份',period],['报表状态',reportState],['原始来源',path.basename(data.source)],['统计口径',sourceMode?'用户明确选择原月报统计整理，不重算工资。':'左侧保留系统原始统计；右侧按包内已选规则计工。完整月月薪带薪公休统一5天，原系统休息/异常统计另保留。明确缺卡标记时间参与计工并红字。'],['颜色','沿用原附件：浅黄为休息，蓝为事假，浅绿为调休，亮黄为加班。离职姓名、缺卡标记及据此计算的日工时红字，缺卡次数保留。']];
style(basis,6,2);basis.getRange('A:A').format.columnWidth=18;basis.getRange('B:B').format.columnWidth=88;basis.getRange('B1:B6').format.wrapText=true;basis.getRange('A2:B6').format.rowHeight=42;
if(sourceMode)basis.getRange('A5:B5').format.rowHeight=72;
const detailPreviews=[[sheet.name,'A1:J7','人员统计'],[sheet.name,'Y1:AE7','逐日记录'],[sheet.name,`${col(24+data.days)}1:${col(dheads.length-1)}7`,'确认统计'],['处理说明','A1:B6','处理说明']];
const hourly=people.filter(p=>p.pay_mode==='hourly');
if(hourly.length){
 const grid=wb.worksheets.add('工时回填');
 const heads=['员工账号','姓名',...Array.from({length:data.days},(_,i)=>String(i+1)),'确认人','说明','输入指纹'];
 const rows=[heads,...hourly.map(p=>[p.id,p.name,...p.daily.map(d=>d.credited_hours),null,null,p.fingerprint])];
 grid.getRangeByIndexes(0,0,rows.length,heads.length).values=rows;style(grid,rows.length,heads.length,{width:8});
 grid.getRange('A:B').format.columnWidth=24;grid.getRange(`A2:A${rows.length}`).format.wrapText=true;
 grid.getRange(`A2:${col(heads.length-1)}${rows.length}`).format.rowHeight=66;
 grid.getRange(`C2:${col(data.days+3)}${rows.length}`).format.fill='#E2F0D9';
 grid.getRange(`${col(data.days+2)}1:${col(data.days+2)}${rows.length}`).format.columnWidth=20;
 grid.getRange(`${col(data.days+3)}1:${col(data.days+3)}${rows.length}`).format.columnWidth=40;
 grid.getRange(`${col(data.days+4)}1:${col(data.days+4)}${rows.length}`).format.columnWidth=24;
 for(let i=0;i<hourly.length;i++)for(let j=0;j<hourly[i].daily.length;j++)if(hourly[i].daily[j].used_marked_missing_times)grid.getCell(i+1,j+2).format.font={...fonts,color:'#FF0000'};
 detailPreviews.push(['工时回填','A1:J6','工时回填']);
}
if(people.some(p=>p.leave_audit?.length)){
 const ls=wb.worksheets.add('事假计算依据');
 const rows=[['员工','假勤类型','申请期间','原申请量','单位','申报小时','原始休息日','排除休息小时','用于计算事假小时'],...people.flatMap(p=>(p.leave_audit||[]).map(e=>[p.name,e.kind,e.span,e.request_amount,e.request_unit,e.requested_hours,e.rest_dates.join('、'),e.rest_overlap_hours,e.leave_hours]))];
 ls.getRangeByIndexes(0,0,rows.length,9).values=rows;style(ls,rows.length,9);ls.getRange('A:A').format.columnWidth=23;ls.getRange('B:B').format.columnWidth=22;ls.getRange('C:C').format.columnWidth=44;ls.getRange('G:G').format.columnWidth=35;ls.getRange(`A2:I${rows.length}`).format.wrapText=true;ls.getRange(`A2:I${rows.length}`).format.rowHeight=58;
 detailPreviews.push(['事假计算依据','A1:I7','事假计算依据']);
}
await save(wb,'附件二_打卡报表',detailPreviews);

wb=await reportTemplate('汇总报表模板.xlsx');sheet=wb.worksheets.getItemAt(0);const build=wb.worksheets.add(sourceMode?'统计依据':'计工依据');
const sheads=['序号','门店员工',null,null,'姓名','职称','入职日期','出勤时间（小时）','应出勤天数','实际出勤天数','带薪假期天','请假天数','迟到/早退（分钟）','缺卡\n次数',`${prev}月余假/天`,`${prev}月余假/小时`,`${month}月加班申请/小时`,`${month}月余假补休/小时`,`${month}月余假/小时`,`${month}月余假/天`,'工衣代扣/退','报餐','备注'];
const bheads=['员工账号','姓名','计工方式','每日计工小时','认可工时','应出勤天数','折算出勤天数','带薪休息天','事假计算小时','迟到早退分钟','缺卡次数','上月余假计算小时','批准加班小时','余假补休小时','本月余假小时','资料来源','扣出勤事假小时'];
if(sourceMode){bheads[2]='报表口径';bheads[3]='源标准日小时（仅折算）';bheads[4]='系统实际工作小时';bheads[6]='系统实际出勤天数';bheads[8]='原表申报事假折合小时';bheads[12]='原表加班统计小时';bheads[16]='公司扣假小时（未配置）';}
const brows=[bheads],srows=[['当月天数',null,null,null,data.days,`${data.status.store}${month}月考勤汇总`,...Array(17).fill(null)],sheads];
for(let i=0;i<count;i++){
 const p=people[i],r=i+3,br=i+2;
 brows.push([p.id,p.name,p.pay_mode,p.hours_per_day,sourceMode?p.source_work_hours:p.credited_hours,p.expected_days,p.actual_days,p.paid_rest_days,p.leave_hours,p.late_minutes,p.missing_cards,p.opening_hours,p.overtime_hours,p.timeoff_hours,p.balance_hours,p.profile.source||'待补员工资料',p.leave_deduction_hours]);
 srows.push([i+1,p.name,i+1,p.id,p.name.startsWith(data.status.store)?p.name.slice(data.status.store.length):p.name,label(p),p.profile.join_date?new Date(`${p.profile.join_date}T00:00:00Z`):null,null,null,null,null,leaveText(p),null,null,null,null,null,null,null,null,p.profile.uniform||null,p.profile.meals===''?null:shown(p.profile.meals),p.profile.remarks||null]);
}
for(let r=4;r<=srows.length;r++)sheet.getRange(`A${r}:W${r}`).copyFrom(sheet.getRange('A3:W3'),'all');
sheet.getRangeByIndexes(0,0,srows.length,23).values=srows;
build.getRangeByIndexes(0,0,brows.length,bheads.length).values=brows;
style(build,brows.length,bheads.length);
for(let i=0;i<count;i++){
 const p=people[i],r=i+3,br=i+2;
 const map={...(sourceMode||p.pay_mode==='hourly'?{H:'E'}:p.pay_mode==='monthly'?{H:'D'}:{}),I:'F',J:'G',K:'H',M:'J',N:'K',P:'L',Q:'M',R:'N',S:'O'};
 for(const [dest,src] of Object.entries(map)){
   if(dest==='P'&&p.opening_was_blank)continue;
   const val=brows[br-1][src.charCodeAt(0)-65];
   if(val!==null&&val!==undefined)sheet.getRange(`${dest}${r}`).formulas=[[`='${build.name}'!${src}${br}`]];
 }
 if(p.departed){sheet.getRange(`B${r}`).format.font={...reportFont,color:'#FF0000'};sheet.getRange(`E${r}`).format.font={...reportFont,color:'#FF0000'};}
 if(!sourceMode&&p.actual_days!==null&&p.actual_days%1!==0&&p.hours_per_day)sheet.getRange(`J${r}`).formulas=[[`=INT('${build.name}'!G${br})&"天"&ROUND(MOD('${build.name}'!G${br},1)*'${build.name}'!D${br},2)&"小时"`]];
 if(p.balance_hours!==null)build.getRange(`O${br}`).formulas=[[`=L${br}+M${br}-N${br}`]];
 if(!sourceMode&&p.balance_hours!==null&&p.balance_hours!==0&&p.hours_per_day)sheet.getRange(`T${r}`).formulas=[[`=INT(S${r}/'${build.name}'!D${br})&"天"&ROUND(MOD(S${r},'${build.name}'!D${br}),2)&"小时"`]];
}
sheet.getRange(`G3:G${count+2}`).setNumberFormat('yyyy/m/d');
sheet.getRange('F1').format.wrapText=false;
sheet.getRange('A1:W1').format.rowHeight=14.25;
sheet.getRange('A2:W2').format.rowHeight=45;
sheet.getRange(`A3:W${count+2}`).format.rowHeight=20;
if(sourceMode){sheet.getRange(`L3:L${count+2}`).format.wrapText=true;for(let i=0;i<count;i++)sheet.getRange(`A${i+3}:W${i+3}`).format.rowHeight=Math.max(20,height(leaveText(people[i]),7)*0.75,height(label(people[i]),12)*0.75);}
sheet.freezePanes.unfreeze();sheet.freezePanes.freezeRows(2);
build.getRange('A:B').format.columnWidth=23;build.getRange('P:P').format.columnWidth=65;build.getRange(`P2:P${count+1}`).format.wrapText=true;build.getRange(`A2:P${count+1}`).format.rowHeight=42;
build.getRange(`A2:A${count+1}`).format.wrapText=true;build.getRange(`A2:P${count+1}`).format.rowHeight=66;
await save(wb,'附件三_汇总报表',[[sheet.name,'A1:W8','汇总全貌'],[build.name,'A1:H7','计工依据']]);

wb=Workbook.create();sheet=wb.worksheets.add('待确认事项');
const iheads=['月份','员工账号','姓名','日期','字段','待确认原因','参考值','原始证据','回填值','确认人','说明','输入指纹'];
const irows=[iheads,...data.issues.map(x=>[x.period,x.employee_id,x.name,x.date,fieldLabel(x.field),x.field==='credited_hours'?`${x.reason}；可在附件二“工时回填”页批量填写。`:x.reason,x.suggestion,x.evidence,null,null,null,x.fingerprint]),...data.confirmations.map(x=>[x.period,x.employee_id,people.find(p=>p.id===x.employee_id)?.name||x.employee_id,x.date,fieldLabel(x.field),'已回填（保留以便下一次重跑）',null,null,x.value,x.confirmed_by,x.reason,x.fingerprint])];
sheet.getRangeByIndexes(0,0,irows.length,12).values=irows;style(sheet,irows.length,12);
sheet.getRange('B:B').format.columnWidth=24;sheet.getRange('C:C').format.columnWidth=22;sheet.getRange('D:E').format.columnWidth=19;
sheet.getRange('F:F').format.columnWidth=44;sheet.getRange('H:H').format.columnWidth=52;sheet.getRange('K:K').format.columnWidth=32;sheet.getRange('L:L').format.columnWidth=24;
sheet.getRange(`F2:H${Math.max(2,irows.length)}`).format.wrapText=true;sheet.getRange(`A2:L${Math.max(2,irows.length)}`).format.rowHeight=60;
for(let i=1;i<irows.length;i++)sheet.getRange(`A${i+1}:L${i+1}`).format.rowHeight=Math.max(60,height(irows[i][5],48),height(irows[i][7],56));
sheet.getRange(`I2:K${Math.max(2,irows.length)}`).format.fill='#E2F0D9';
const hasReview=Boolean(data.review_questions?.length);
const noIssuesMessage=hasReview?'计算字段已补齐。剩余人工参考问题请看“人工结果待询问”页；本页无需回填。':'本次没有需回填的计算字段；已按当前资料及配置生成。配置适用范围见“回填说明”。';
if(irows.length===1){sheet.mergeCells('A2:L2');sheet.getRange('A2').values=[[noIssuesMessage]];sheet.getRange('A2').format.fill='#FFFFFF';sheet.getRange('A2').format.wrapText=true;sheet.getRange('A2').format.rowHeight=66;}
const blankOpeningAsZero=people.some(p=>p.opening_was_blank&&p.opening_hours===0);
const guide=wb.worksheets.add('回填说明');guide.getRange('A1:B8').values=[['项目','说明'],['状态',reportState],['编辑位置',sourceMode?'此清单记录原月报缺项，可补员工或当月资料后重跑；不要求提供人工成品表或整月排班。':irows.length===1?noIssuesMessage:'仅填写绿色的回填值、确认人、说明三列。'],['空白与零',blankOpeningAsZero?'普通输入空白与0不同；本配置的空白期初按0参与运算，并保留原空白显示。':'空白与0不同；未知期初余额留空并列清单，不自动沿用旧月资料。'],['月份和账号','保留月份、账号、日期、字段和输入指纹，程序按这些字段匹配。'],['回填后',sourceMode?'补正原始文件或提供明确的员工/当月资料再生成；重算工资或改变系统判定时需明确公司规则及相关异常日依据。':'重新运行处理程序并导出，会更新统计和待办；已回填的记录会保留。'],['最终状态','原表统计与公司计薪结果分开；不把原表没有的期初、公休或入职资料猜成数值。'],['配置来源',sourceMode?'通用模式：使用本次原始月报，不绑定固定门店、人员或月份；公司工资规则默认未启用。':data.configuration?`${data.configuration.source}。当月资料${data.configuration.monthly_snapshot_loaded?'已补充':'未额外提供'}。`:'按本次提供的员工资料及计工规则计算。']];
style(guide,8,2);guide.getRange('A:A').format.columnWidth=18;guide.getRange('B:B').format.columnWidth=88;guide.getRange('B1:B8').format.wrapText=true;guide.getRange('A2:B8').format.rowHeight=42;
const issuePreviews=[['待确认事项',irows.length===1?'A1:L4':'C1:K7','回填'],['回填说明','A1:B8','回填说明']];
if(data.data_gaps?.length){
 const gs=wb.worksheets.add('资料缺项');
 const rows=[['月份','员工账号','姓名','字段','说明'],...data.data_gaps.map(x=>[x.period,x.employee_id,x.name,x.field,x.reason])];
 gs.getRangeByIndexes(0,0,rows.length,5).values=rows;style(gs,rows.length,5);gs.getRange('B:C').format.columnWidth=24;gs.getRange('E:E').format.columnWidth=70;gs.getRange(`A2:E${rows.length}`).format.wrapText=true;gs.getRange(`A2:E${rows.length}`).format.rowHeight=54;
}
if(people.some(p=>p.rest_audit)){
 const rs=wb.worksheets.add('休息核对');
 const rows=[['姓名','日标准小时','系统休息天数','整天休息日期','整休天数','例休申请次数','例休申报小时','例休折天数','合计休息折天','计薪公休天','核查说明'],...people.map(p=>{const a=p.rest_audit;return [p.name,p.hours_per_day,metric(p,'休息天数'),a.full_rest_dates.join('、'),a.full_rest_days,a.partial_rest_event_count,a.partial_rest_hours,a.partial_rest_days,a.equivalent_rest_days,p.paid_rest_days,a.problems.join('；')||a.basis];})];
 rs.getRangeByIndexes(0,0,rows.length,11).values=rows;style(rs,rows.length,11);rs.getRange('A:A').format.columnWidth=23;rs.getRange('D:D').format.columnWidth=36;rs.getRange('K:K').format.columnWidth=70;rs.getRange(`A2:K${rows.length}`).format.wrapText=true;rs.getRange(`A2:K${rows.length}`).format.rowHeight=66;
}
if(data.review_questions?.length){
 const qs=wb.worksheets.add('人工结果待询问');
 const rows=[['编号','员工或范围','月份','问题','原始依据','人工参考','本次计算','状态','答复','答复人'],...data.review_questions.map(q=>[q.id,q.employee,q.period,q.question,q.raw||null,q.reference||null,q.current||null,q.status,null,null])];
 qs.getRangeByIndexes(0,0,rows.length,10).values=rows;style(qs,rows.length,10);
 qs.getRange('A:A').format.columnWidth=8;qs.getRange('B:B').format.columnWidth=24;qs.getRange('C:C').format.columnWidth=12;qs.getRange('D:G').format.columnWidth=42;qs.getRange('H:H').format.columnWidth=12;qs.getRange('I:I').format.columnWidth=40;qs.getRange('J:J').format.columnWidth=16;
 qs.getRange(`B2:J${rows.length}`).format.wrapText=true;qs.getRange(`A2:J${rows.length}`).format.rowHeight=120;qs.getRange(`I2:J${rows.length}`).format.fill='#E2F0D9';
 issuePreviews.push(['人工结果待询问','A1:H4','人工结果待询问']);
}
if(data.shift_information){
 const info=data.shift_information;
 const problemEntries=new Set(info.problems.map(p=>`${p.file}|${p.sheet}|${p.cell}|${p.raw}`)).size;
 const literal=v=>typeof v==='string'&&v.startsWith('=')?"'"+v:v;
 function auditSheet(name,rows,widths){
  const s=wb.worksheets.add(name);s.getRangeByIndexes(0,0,rows.length,rows[0].length).values=rows.map(r=>r.map(literal));
  style(s,rows.length,rows[0].length);s.getRangeByIndexes(1,0,Math.max(1,rows.length-1),rows[0].length).format.wrapText=true;
  for(let c=0;c<widths.length;c++)s.getRange(`${col(c)}1:${col(c)}${Math.max(2,rows.length)}`).format.columnWidth=widths[c];
  for(let r=1;r<rows.length;r++)s.getRange(`A${r+1}:${col(rows[0].length-1)}${r+1}`).format.rowHeight=Math.max(54,...rows[r].map((v,c)=>height(v,(widths[c]||20)*1.5)));
  return s;
 }
 const summary=[['项目','本次识别','处理方式'],
  ['文件',info.files.map(f=>path.basename(f.path)).join('；'),'只读取用户本次提供的文件，不搜索历史人工成品。'],
  ['类型',info.files.flatMap(f=>f.kinds).join('；')||'未识别','区分门店班次目录与员工×日期排班。'],
  ['当前门店',data.status.store,'班次汇总按门店表头匹配，不固定列号。'],
  ['班次目录',`${info.catalog.length}项，其中${info.catalog.filter(c=>c.usable).length}项时段可解析`,'时段跨度不是认可计薪小时，不根据实打卡最接近哪个班来分配。'],
  ['员工日期对应',`${info.roster.length}条明确排班`,'只有明确账号/唯一姓名、日期、时段或班次对应才采用。'],
  ['独立核对',`${info.comparisons.length}条`,'默认作旁列核查，不自动覆盖原月报累计统计；工资重算仍需明确公司规则。'],
  ['写法问题',`${problemEntries}处记录，${info.problems.length}条提示`,'保留原文与单元格出处，不把1700、14:00-8:00等自行改写。'],
  ['说明',info.notes.join('；')||'按本次明确资料处理。','入职、期初余假、带薪公休等不从班次目录推定。']];
 auditSheet('排班识别',summary,[20,65,80]);issuePreviews.push(['排班识别','A1:C9','排班识别']);
 if(info.catalog.length){
  const rows=[['门店','分区','班次名称','解析时段','时段跨度小时（非计工）','时段可用','需核对写法','原文','来源文件','工作表','单元格'],...info.catalog.map(c=>[c.store,c.section,c.name,c.segments,c.span_hours,c.usable?'是':'否',c.issues.join('；'),c.raw_text,path.basename(c.source_file),c.source_sheet,c.source_cell])];
  auditSheet('班次目录',rows,[16,16,22,42,18,10,50,50,36,16,12]);issuePreviews.push(['班次目录','A1:H7','班次目录']);
 }
 if(info.problems.length){
  const rows=[['文件','工作表/位置','原始内容','问题'],...info.problems.map(p=>[path.basename(p.file),`${p.sheet}!${p.cell}`,p.raw,p.reason])];
  auditSheet('排班数据问题',rows,[38,22,68,80]);issuePreviews.push(['排班数据问题','A1:D6','排班数据问题']);
 }
 if(info.comparisons.length){
  const rows=[['员工账号','姓名','日期','明确排班时段','真实打卡','缺卡标记时间','应卡数','实卡数','按排班缺卡','按排班迟早分钟','系统标缺','系统注迟分钟','处理说明','排班来源','原月报位置'],...info.comparisons.map(c=>[c.employee_id,c.name,c.date,c.segments,c.real_punches,c.marked_missing,c.expected_punches,c.actual_punches,c.schedule_missing,c.schedule_late,c.system_missing,c.system_late,c.note,c.source,c.raw_cell])];
  auditSheet('逐日排班核对',rows,[24,22,15,40,36,20,10,10,15,18,12,18,65,48,14]);issuePreviews.push(['逐日排班核对','B1:M6','逐日排班核对']);
 }
}
await save(wb,'待确认事项',issuePreviews);
