import {test} from 'node:test';
import assert from 'node:assert/strict';
import vm from 'node:vm';
import fs from 'node:fs';
function setup() {
 const sheets={};
 class Sheet {
  constructor(rows=[]){this.rows=rows;}
  getLastRow(){return this.rows.length;}
  getDataRange(){return {getValues:()=>this.rows.map(r=>[...r])};}
  appendRow(row){this.rows.push(row);}
  setFrozenRows(){}
  getRange(row,col){return {setNumberFormat(){return this;},setValues:values=>values.forEach((r,i)=>{this.rows[row-1+i]||=[];r.forEach((v,j)=>this.rows[row-1+i][col-1+j]=v);})};}
 }
 sheets.Tasks=new Sheet([['日期','早','午','晚','更新','完成'],['2026/10/20','讀書','🌿 已請假 (休息)','無','','[true,false,false]']]);
 sheets.Goals=new Sheet([['開始','結束','內容'],['2026/10/20','2026/10/29','準備證照']]);
 const ss={getSheetByName:name=>sheets[name],insertSheet:name=>sheets[name]=new Sheet()};
 const props={OWNER_EMAIL:'owner@example.com'};
 const ctx=vm.createContext({SPREADSHEET_ID:'test',Date,Set,JSON,PropertiesService:{getScriptProperties:()=>({getProperty:key=>props[key]})},Session:{getActiveUser:()=>({getEmail:()=> 'owner@example.com'}),getEffectiveUser:()=>({getEmail:()=> 'owner@example.com'})},Utilities:{getUuid:()=>crypto.randomUUID(),formatDate:(_d,_tz,pattern)=>pattern==='HH:mm'?'14:30':'2026-10-20'},SpreadsheetApp:{openById:()=>ss},LockService:{getScriptLock:()=>({waitLock(){},releaseLock(){}})},ContentService:{MimeType:{JSON:'json'},createTextOutput:text=>({text,setMimeType(){return this;}})}});
 vm.runInContext(fs.readFileSync(new URL('../planner.gs',import.meta.url),'utf8'),ctx);
 vm.runInContext(fs.readFileSync(new URL('../upgrade.gs',import.meta.url),'utf8'),ctx);
 const context=()=>ctx.plannerWeb('context',{date:'2026-10-20'});
 const doc=(tasks,revision=context().day.revision)=>({date:'2026-10-20',revision,tasks,unscheduled:[]});
 const imp=(data,decisions={},extra={})=>({date:data.date,text:JSON.stringify(data),decisions,...extra});
 return {ctx,sheets,props,ss,context,doc,imp};
}
const plain=value=>JSON.parse(JSON.stringify(value));
const task=(title='做題',start='14:30',duration=30)=>({title,start,duration,note:'',slot:'anytime',goalId:'legacy-goal-2'});
function seed15(env){
 const {ctx,ss}=env;ctx.plannerSheet_(ss,'PlannerDays',['日期','JSON','更新']);
 const tasks=Array.from({length:15},(_,i)=>({...task('任務'+(i+1),'',null),id:'task-'+i,slot:i<5?'morning':i<10?'afternoon':'evening',done:[0,1,5].includes(i)}));
 ctx.writePlannerDay_(ss,{date:'2026-10-20',revision:1,tasks,unscheduled:[],notices:[],request:''});return tasks;
}
test('舊任務保留時段，無預設時長；讀取不建立工作表',()=>{
 const e=setup(),d=e.context();assert.equal(d.day.tasks[0].start,'');assert.equal(d.day.tasks[0].duration,null);assert.equal(d.day.tasks[0].slot,'morning');assert.equal(d.day.tasks[0].done,true);assert.equal(d.day.notices.length,1);assert.equal(e.sheets.PlannerDays,undefined);
 assert.equal(e.ctx.plannerWeb('context',{date:'2026-10-29'}).activeGoals.length,1);
});
test('舊多行計劃拆成獨立任務，保留整時段已知完成狀態',()=>{
 const e=setup();e.sheets.Tasks.rows[1][1]='1. 第一項\n2. 第二項\n3. 第三項';const tasks=e.context().day.tasks;assert.equal(tasks.length,3);assert.equal(new Set(tasks.map(t=>t.id)).size,3);assert.equal(tasks[1].title,'第二項');assert.equal(tasks.every(t=>t.done&&t.start===''&&t.duration===null),true);
});
test('可辨認的前版自動暫估在讀取時清除，不改舊工作表',()=>{
 const e=setup();e.ctx.writePlannerDay_(e.ss,{date:'2026-10-20',revision:2,tasks:[{...task('讀書','09:00',60),id:'legacy-2026-10-20-0',note:'舊時段任務：時間暫估，可調整。',done:true}],unscheduled:[]});
 const before=e.sheets.PlannerDays.rows[1][1],t=e.context().day.tasks[0];assert.equal(t.start,'');assert.equal(t.duration,null);assert.equal(t.done,true);assert.equal(e.sheets.PlannerDays.rows[1][1],before);
});
test('15 項完成 3 項：重排其他 12 項，完成紀錄、ID、目標不變',()=>{
 const e=setup(),original=seed15(e);const remaining=original.filter(t=>!t.done).map((t,i)=>({...t,start:String(10+Math.floor(i/2)).padStart(2,'0')+':'+(i%2?'30':'00'),duration:20,title:t.title+'（新順序）',done:false}));
 const document=e.doc(remaining),payload=e.imp(document),before=e.sheets.PlannerDays.rows[1][1];
 const preview=e.ctx.plannerWeb('previewImport',payload);assert.equal(preview.completedCount,3);assert.equal(preview.edits.length,12);assert.equal(preview.missing.length,0);assert.equal(e.sheets.PlannerDays.rows[1][1],before);
 const result=e.ctx.plannerWeb('import',payload).day;assert.equal(result.tasks.length,15);assert.equal(result.tasks.filter(t=>t.done).length,3);
 for(const t of original.filter(t=>t.done))assert.deepEqual(plain(result.tasks.find(n=>n.id===t.id)),t);
 assert.equal(result.revision,2);
});
test('匯入不能覆寫完成項，也不會把同名新任務重複新增',()=>{
 const e=setup();const d=e.doc([{...task('讀書','10:00',30),done:false},task()]);const p=e.ctx.plannerWeb('previewImport',e.imp(d));assert.equal(p.completedCount,1);assert.equal(p.edits.length,1);assert.match(p.warnings.join(),/保留已完成/);
 const day=e.ctx.plannerWeb('import',e.imp(d)).day;assert.equal(day.tasks.filter(t=>t.title==='讀書').length,1);assert.equal(day.tasks.find(t=>t.title==='讀書').start,'');
});
test('新排程省略的未完成任務直接移除，不需確認；預覽不寫入且保留已完成',()=>{
 const e=setup();e.ctx.plannerWeb('import',e.imp(e.doc([task()])));const before=e.sheets.PlannerDays.rows[1][1],d=e.doc([]);
 const preview=e.ctx.plannerWeb('previewImport',e.imp(d));assert.equal(preview.removed.length,1);assert.equal(preview.day.tasks.length,1);assert.equal(e.sheets.PlannerDays.rows[1][1],before);
 const day=e.ctx.plannerWeb('import',e.imp(d)).day;assert.equal(day.tasks.length,1);assert.equal(day.tasks[0].done,true);
});
test('新任務取代省略舊任務，不因舊時段擋下；清除舊未安排提醒',()=>{
 const e=setup();e.ctx.plannerWeb('import',e.imp(e.doc([task('舊項')])));const d=e.doc([task('新項')]);d.unscheduled=['已取消的舊事'];
 const p=e.ctx.plannerWeb('previewImport',e.imp(d));assert.equal(p.conflicts.length,0);assert.equal(p.day.unscheduled.length,0);
 const day=e.ctx.plannerWeb('import',e.imp(d)).day;assert.equal(day.tasks.length,2);assert.equal(day.tasks.some(t=>t.title==='舊項'),false);
});
test('匯出後勾選造成版本變化，舊匯入不能蓋掉完成進度',()=>{
 const e=setup();e.ctx.plannerWeb('import',e.imp(e.doc([task()])));const current=e.context().day,oldDoc=e.doc(current.tasks.filter(t=>!t.done));const id=current.tasks.find(t=>!t.done).id;
 e.ctx.plannerWeb('task',{date:current.date,revision:current.revision,id,task:{done:true}});
 assert.throws(()=>e.ctx.plannerWeb('import',e.imp(oldDoc)),/已更新/);assert.equal(e.context().day.tasks.find(t=>t.id===id).done,true);
});
test('JSON code fence 可以匯入；錯日期、錯ID、重複ID、無版本、一般文字皆拒絕',()=>{
 const e=setup(),d=e.doc([task()]);const p=e.imp(d);p.text='```json\n'+p.text+'\n```';assert.equal(e.ctx.plannerWeb('previewImport',p).edits.length,1);
 assert.throws(()=>e.ctx.plannerWeb('previewImport',{...e.imp({...d,date:'2026-10-21',tasks:[]}),date:d.date}),/日期/);
 assert.throws(()=>e.ctx.plannerWeb('previewImport',e.imp({...d,tasks:[{...task(),id:'unknown'}]})),/找不到任務/);
 const known=e.context().day.tasks[0];assert.throws(()=>e.ctx.plannerWeb('previewImport',e.imp({...d,tasks:[known,known]})),/重複/);
 assert.throws(()=>e.ctx.plannerWeb('previewImport',e.imp({...d,revision:undefined})),/revision/);
 assert.throws(()=>e.ctx.plannerWeb('previewImport',{date:d.date,text:'今天先讀書'}),/完整 JSON/);
});
test('錯誤時長、跨午夜、無時長的已排時段及無效目標被拒絕',()=>{
 const e=setup();for(const t of [task('無時長','10:00',null),task('小數','10:00',1.5),task('跨日','23:50',30),{...task(),goalId:'bad'}])assert.throws(()=>e.ctx.plannerWeb('previewImport',e.imp(e.doc([t]))));
 assert.equal(e.ctx.plannerWeb('previewImport',e.imp(e.doc([task('待安排','',null)]))).edits[0].task.start,'');
});
test('手動新增、編輯、獨立勾選、取消完成和移除可保存',()=>{
 const e=setup();let day=e.context().day;day=e.ctx.plannerWeb('createTask',{date:day.date,revision:day.revision,task:task('未排','',null)}).day;const t=day.tasks.find(t=>!t.done);
 day=e.ctx.plannerWeb('task',{date:day.date,revision:day.revision,id:t.id,task:{start:'16:00',duration:45,goalId:'legacy-goal-2',done:true}}).day;assert.equal(day.tasks.find(n=>n.id===t.id).done,true);
 day=e.ctx.plannerWeb('task',{date:day.date,revision:day.revision,id:t.id,task:{done:false}}).day;assert.equal(day.tasks.find(n=>n.id===t.id).done,false);
 day=e.ctx.plannerWeb('task',{date:day.date,revision:day.revision,id:t.id,remove:true}).day;assert.equal(day.tasks.length,1);
});
test('十日目標可修改期限與每日投入；目標版本衝突被擋下',()=>{
 const e=setup();const g=e.ctx.plannerWeb('goal',{title:'作品集',start:'2026-10-20',end:'2026-10-29',dailyMinutes:40}).goal;
 const updated=e.ctx.plannerWeb('goal',{...g,end:'2026-11-01',dailyMinutes:50}).goal;assert.equal(updated.dailyMinutes,50);assert.equal(updated.end,'2026-11-01');assert.throws(()=>e.ctx.plannerWeb('goal',{...g,dailyMinutes:60}),/已變更/);
});
test('目標連結分類，舊任務連結推導分類；無效分類被拒絕',()=>{
 const e=setup(),Sheet=e.sheets.Tasks.constructor;e.sheets.RulesV2=new Sheet([['id','name','category','unit','points','active'],['reading','看書','學習','hour',2,true]]);
 const g=e.ctx.plannerWeb('goal',{title:'學習',start:'2026-10-20',end:'2026-10-29',dailyMinutes:40,upgradeCategory:'學習'}).goal;
 assert.equal(g.upgradeCategory,'學習');assert.equal(e.ctx.plannerWeb('goal',{...g,title:'新名稱'}).goal.upgradeCategory,'學習');
 assert.throws(()=>e.ctx.plannerWeb('goal',{...e.context().goals.find(x=>x.id===g.id),upgradeCategory:'不存在'}),/分類/);
 e.sheets.PlannerGoals.rows.push(['old',JSON.stringify({...g,id:'old',upgradeCategory:undefined,upgradeRuleId:'reading'})]);assert.equal(e.context().goals.find(x=>x.id==='old').upgradeCategory,'學習');
});
function settlementSetup(){const e=setup(),Sheet=e.sheets.Tasks.constructor;e.sheets.RulesV2=new Sheet([['id','name','category','unit','points','active'],['reading','看書','學習','hour',2,true],['chat','Coffee chat','學習','count',15,true],['sport','運動','健康','count',3,true]]);e.sheets.UpgradeCheckpoint=new Sheet([['checkpoint'],[JSON.stringify({lifetimeScore:10,balance:10,applied:[]})]]);return e}
function finishPlan(e,title='讀書',duration=90,goalId=''){let d=e.context().day;d=e.ctx.plannerWeb('createTask',{date:d.date,revision:d.revision,task:{...task(title,'',duration),goalId}}).day;const id=d.tasks.find(t=>t.title===title).id;return e.ctx.plannerWeb('completeTasks',{date:d.date,revision:d.revision,changes:[{id,done:true}]}).day}
function settle(e,day,entries,requestId='settlement-test-123'){return e.ctx.plannerWeb('settleDay',{date:day.date,revision:day.revision,entries,requestId})}
test('完成先不加分，整批時數與次數結算，重試不重複，取消扣回原分數',()=>{
 const e=settlementSetup();let d=finishPlan(e);const id=d.tasks.find(t=>t.title==='讀書').id;d=finishPlan(e,'聊天',null);const chat=d.tasks.find(t=>t.title==='聊天').id;
 assert.equal(e.context().upgradeProgress.balance,10);assert.equal(d.upgradeEvents.length,0);
 const entries=[{taskId:id,ruleId:'reading',amount:1.5},{taskId:chat,ruleId:'chat',amount:2}];const result=settle(e,d,entries);assert.equal(result.upgradeProgress.balance,43);assert.equal(result.day.upgradeEvents.length,2);
 assert.equal(settle(e,d,entries).upgradeProgress.balance,43);assert.throws(()=>settle(e,d,[{taskId:id,skip:true}]),/已變更/);
 e.sheets.RulesV2.rows[1][4]=100;d=result.day;d=e.ctx.plannerWeb('completeTasks',{date:d.date,revision:d.revision,changes:[{id,done:false}]}).day;
 assert.equal(e.context().upgradeProgress.balance,40);assert.equal(d.upgradeAwards[id],undefined);
 d=e.ctx.plannerWeb('completeTasks',{date:d.date,revision:d.revision,changes:[{id,done:true}]}).day;assert.equal(e.context().upgradeProgress.balance,40);
});
test('點數事件可重試，取消允許負數，重算不重複套用',()=>{
 const e=setup();e.sheets.UpgradeCheckpoint=new (e.sheets.Tasks.constructor)([['checkpoint'],[JSON.stringify({lifetimeScore:5,balance:1,applied:[]})]]);
 e.ctx.writePlannerDay_(e.ss,{date:'2026-10-20',revision:1,tasks:[],upgradeEvents:[{id:'event-a',points:3}],unscheduled:[]});
 let p=e.ctx.reconcileUpgradeScores_(e.ss);assert.equal(p.balance,4);assert.equal(p.lifetimeScore,8);
 p=e.ctx.reconcileUpgradeScores_(e.ss);assert.equal(p.balance,4);
 const day=JSON.parse(e.sheets.PlannerDays.rows[1][1]);day.upgradeEvents.push({id:'event-b',points:-10});e.ctx.writePlannerDay_(e.ss,day);
 p=e.ctx.reconcileUpgradeScores_(e.ss);assert.equal(p.balance,-6);assert.equal(p.lifetimeScore,-2);
 assert.equal(e.ctx.reconcileUpgradeScores_(e.ss).balance,-6);
});
test('結算可補時數、略過一般計劃；無效批次與過期版本不部分寫入',()=>{
 const e=settlementSetup();const g=e.ctx.plannerWeb('goal',{title:'學習',start:'2026-10-20',end:'2026-10-29',dailyMinutes:30,upgradeCategory:'學習'}).goal;
 let d=finishPlan(e,'無時長',null,g.id),id=d.tasks.find(t=>t.title==='無時長').id;d=finishPlan(e,'一般計劃',null);const general=d.tasks.find(t=>t.title==='一般計劃').id;
 const before=e.sheets.PlannerDays.rows[1][1];
 for(const entries of [[{taskId:id,ruleId:'sport',amount:1}],[{taskId:id,ruleId:'reading',amount:0}],[{taskId:id,ruleId:'chat',amount:1.5}],[{taskId:id,skip:true},{taskId:'missing',skip:true}],[{taskId:id,skip:true},{taskId:id,skip:true}]])assert.throws(()=>settle(e,d,entries));
 assert.equal(e.sheets.PlannerDays.rows[1][1],before);assert.throws(()=>settle(e,{...d,revision:d.revision-1},[{taskId:id,skip:true}]),/更新/);
 const r=settle(e,d,[{taskId:id,ruleId:'reading',amount:2},{taskId:general,skip:true}]);assert.equal(r.upgradeProgress.balance,14);assert.equal(r.day.upgradeSkipped[general],true);
 assert.throws(()=>settle(e,r.day,[{taskId:id,ruleId:'reading',amount:2}],'another-settle-123'),/已結算/);
});
test('手動記錄與兌換可安全重試，兌換不減少累積分數',()=>{
 const e=setup();e.sheets.RulesV2=new (e.sheets.Tasks.constructor)([['id','name','category','unit','points','active'],['reading','看書','學習','hour',2,true]]);
 e.sheets.Rewards=new (e.sheets.Tasks.constructor)([['name','cost','count'],['咖啡',5,0]]);
 e.sheets.UpgradeCheckpoint=new (e.sheets.Tasks.constructor)([['checkpoint'],[JSON.stringify({lifetimeScore:10,balance:10,applied:[]})]]);
 const input={date:'2026-10-20',kind:'record',ruleId:'reading',amount:6,requestId:'record-12345'};
 assert.equal(e.ctx.plannerWeb('upgradeAction',input).upgradeProgress.balance,22);
 assert.equal(e.ctx.plannerWeb('upgradeAction',input).upgradeProgress.balance,22);
 const redeem={date:'2026-10-20',kind:'redeem',name:'咖啡',requestId:'redeem-12345'};
 const result=e.ctx.plannerWeb('upgradeAction',redeem);assert.equal(result.upgradeProgress.balance,17);assert.equal(result.upgradeProgress.lifetimeScore,22);
 assert.equal(e.ctx.plannerWeb('upgradeAction',redeem).upgradeProgress.balance,17);
});
test('完成已儲存但餘額寫入中斷，下一次讀取可補回且不重複',()=>{
 const e=setup();const Sheet=e.sheets.Tasks.constructor;
 e.sheets.RulesV2=new Sheet([['id','name','category','unit','points','active'],['reading','看書','學習','hour',2,true]]);
 e.sheets.UpgradeCheckpoint=new Sheet([['checkpoint'],[JSON.stringify({lifetimeScore:10,balance:10,applied:[]})]]);
 const goal=e.ctx.plannerWeb('goal',{title:'學習',start:'2026-10-20',end:'2026-10-29',dailyMinutes:30,upgradeRuleId:'reading'}).goal;
 let day=e.context().day;day=e.ctx.plannerWeb('createTask',{date:day.date,revision:day.revision,task:{...task('讀書','',60),goalId:goal.id}}).day;
 const id=day.tasks.find(t=>t.title==='讀書'&&!t.done).id,checkpoint=e.sheets.UpgradeCheckpoint,original=checkpoint.getRange;
 let fail=true;checkpoint.getRange=function(...args){const range=original.apply(this,args),write=range.setValues;range.setValues=values=>{if(fail){fail=false;throw Error('模擬中斷');}return write(values);};return range;};
 day=e.ctx.plannerWeb('completeTasks',{date:day.date,revision:day.revision,changes:[{id,done:true}]}).day;
 assert.throws(()=>settle(e,day,[{taskId:id,ruleId:'reading',amount:1}]),/模擬中斷/);
 assert.equal(e.context().upgradeProgress.balance,12);assert.equal(e.context().upgradeProgress.balance,12);
});
test('成長紀錄合併新事件與舊資料，依日期排列並分頁',()=>{
 const e=setup(),Sheet=e.sheets.Tasks.constructor;e.sheets.Activities=new Sheet([['日期','活動','類型','分數'],['2026/10/01 上午 9:00:00','舊紀錄','App輸入',1],['2026/10/22 下午 2:00:00','較新紀錄','App輸入',2]]);
 e.ctx.writePlannerDay_(e.ss,{date:'2026-10-23',revision:1,tasks:[],unscheduled:[],upgradeEvents:[{id:'e1',name:'新紀錄',points:3}]});
 const history=e.ctx.plannerWeb('upgradeHistory',{date:'2026-10-20',offset:0});assert.deepEqual(plain(history.records.map(x=>x.name)),['新紀錄','較新紀錄','舊紀錄']);assert.equal(history.nextOffset,null);
});
test('不再比對帳號或讀取電子郵件；登入限制交由部署，外部 POST 仍停用',()=>{
 const e=setup();e.ctx.Session.getActiveUser=()=>{throw new Error('不應讀取帳號');};e.ctx.Session.getEffectiveUser=()=>{throw new Error('不應讀取帳號');};assert.equal(e.context().today,'2026-10-20');
 e.ctx.SpreadsheetApp.openById=()=>{throw new Error('不應存取資料');};assert.equal(JSON.parse(e.ctx.doPost().text).ok,false);
});

test('前版任務若已改過時間或時長，不誤清使用者設定',()=>{
 const e=setup();e.ctx.writePlannerDay_(e.ss,{date:'2026-10-20',revision:2,tasks:[{...task('讀書','10:20',45),id:'legacy-2026-10-20-0',note:'舊時段任務：時間暫估，可調整。',done:false}],unscheduled:[]});const t=e.context().day.tasks[0];assert.equal(t.start,'10:20');assert.equal(t.duration,45);
});
test('連續完成可批次儲存，只增加一次版本，拒絕過期版本及無效項目且不部分寫入',()=>{
 const e=setup();seed15(e);const day=e.ctx.plannerWeb('completeTasks',{date:'2026-10-20',revision:1,changes:[{id:'task-2',done:true},{id:'task-3',done:true},{id:'task-0',done:false}]}).day;
 assert.equal(day.revision,2);assert.equal(day.tasks.find(t=>t.id==='task-2').done,true);assert.equal(day.tasks.find(t=>t.id==='task-3').done,true);assert.equal(day.tasks.find(t=>t.id==='task-0').done,false);
 const before=e.sheets.PlannerDays.rows[1][1];assert.throws(()=>e.ctx.plannerWeb('completeTasks',{date:day.date,revision:1,changes:[{id:'task-4',done:true}]}),/已更新/);
 assert.throws(()=>e.ctx.plannerWeb('completeTasks',{date:day.date,revision:2,changes:[{id:'task-4',done:true},{id:'missing',done:true}]}),/不存在/);assert.equal(e.sheets.PlannerDays.rows[1][1],before);
});

test('匯入採用新任務與原未完成任務的 done，原已完成不被取消；預覽不寫入',()=>{
 const e=setup();e.ctx.plannerWeb('import',e.imp(e.doc([task('既有未完成','',null)])));const old=e.context().day.tasks.find(t=>!t.done);
 const d=e.doc([{...old,done:true},{...task('補記完成','',null),done:true},{...task('未指定完成','',null)},{...task('未完成','',null),done:false}]);
 const before=e.sheets.PlannerDays.rows[1][1],p=e.ctx.plannerWeb('previewImport',e.imp(d));assert.equal(p.edits.filter(t=>t.task.done).length,2);assert.equal(e.sheets.PlannerDays.rows[1][1],before);
 const day=e.ctx.plannerWeb('import',e.imp(d)).day;assert.equal(day.tasks.filter(t=>t.done).length,3);assert.equal(day.tasks.find(t=>t.title==='補記完成').done,true);assert.equal(day.tasks.find(t=>t.title==='未指定完成').done,false);
 const bad=e.doc([{...task('錯誤','',null),done:'true'}]);assert.throws(()=>e.ctx.plannerWeb('previewImport',e.imp(bad)),/done/);
});

test('成長月曆完整彙總超過50筆的新舊紀錄，點日期明細分頁，查詢不改資料',()=>{
 const e=setup(),Sheet=e.sheets.Tasks.constructor;
 e.sheets.Activities=new Sheet([['日期','活動','類型','分數'],...Array.from({length:61},(_,i)=>['2026/10/05 上午 9:00:00','舊紀錄'+i,'App輸入',1]),['2026/09/30','上月','App輸入',99],['2026/11/01','下月','App輸入',100]]);
 e.ctx.writePlannerDay_(e.ss,{date:'2026-10-05',revision:1,tasks:[],unscheduled:[],upgradeEvents:[{id:'x',name:'讀書',points:2.5},{id:'y',name:'取消完成',points:-2.5}]});
 e.ctx.writePlannerDay_(e.ss,{date:'2026-10-06',revision:1,tasks:[],unscheduled:[],upgradeEvents:[{id:'r',type:'redeem',name:'獎勵',points:-5}]});
 const before=JSON.stringify(Object.fromEntries(Object.entries(e.sheets).map(([k,s])=>[k,s.rows])));
 const calendar=e.ctx.plannerWeb('upgradeCalendar',{date:'2026-10-20',month:'2026-10'});
 assert.deepEqual(plain(calendar),{month:'2026-10',days:[{date:'2026-10-05',count:63,points:61},{date:'2026-10-06',count:1,points:-5}]});
 const first=e.ctx.plannerWeb('upgradeHistory',{date:'2026-10-20',historyDate:'2026-10-05',offset:0});assert.equal(first.records.length,50);assert.equal(first.nextOffset,50);
 const last=e.ctx.plannerWeb('upgradeHistory',{date:'2026-10-20',historyDate:'2026-10-05',offset:50});assert.equal(last.records.length,13);assert.equal(last.nextOffset,null);
 assert.equal([...first.records,...last.records].reduce((n,r)=>n+r.points,0),61);assert.equal([...first.records,...last.records].every(r=>e.ctx.upgradeRecordDate_(r.date)==='2026-10-05'),true);
 assert.equal(JSON.stringify(Object.fromEntries(Object.entries(e.sheets).map(([k,s])=>[k,s.rows]))),before);
});
test('成長月曆處理空月份、閏日與零點數紀錄，拒絕無效日期月份',()=>{
 const e=setup(),Sheet=e.sheets.Tasks.constructor;
 e.sheets.Activities=new Sheet([['日期','活動','類型','分數'],['2024/2/29 下午 3:00:00','閏日','App輸入',0],['2024/2/30','無效日期','App輸入',9]]);
 const result=e.ctx.plannerWeb('upgradeCalendar',{date:'2026-10-20',month:'2024-02'});assert.deepEqual(plain(result.days),[{date:'2024-02-29',count:1,points:0}]);
 assert.equal(e.ctx.plannerWeb('upgradeCalendar',{date:'2026-10-20',month:'2026-12'}).days.length,0);
 for(const month of ['2026-13','2026-00','2026-1','2026-10-01',null])assert.throws(()=>e.ctx.plannerWeb('upgradeCalendar',{date:'2026-10-20',month}),/月份|日期/);
 assert.throws(()=>e.ctx.plannerWeb('upgradeHistory',{date:'2026-10-20',historyDate:'2026-02-30'}),/日期/);
});

test('可新增量化任務並重試，保留原規則，分類與點數驗證，新增後可直接計分',()=>{
 const e=setup(),Sheet=e.sheets.Tasks.constructor;e.sheets.UpgradeCheckpoint=new Sheet([['checkpoint'],[JSON.stringify({lifetimeScore:10,balance:10,applied:[]})]]);
 e.sheets.RulesV2=new Sheet([['id','name','category','unit','points','active'],['old','原有任務','健康','count',3,true]]);
 const p={requestId:'rule-request-123',name:'日文練習',category:'學習',unit:'hour',points:1.5};
 const r=e.ctx.plannerWeb('createUpgradeRule',p);assert.equal(r.upgradeRules.length,2);assert.equal(r.upgradeRules[0].points,3);const added=r.upgradeRules[1];assert.equal(added.unit,'hour');
 e.ctx.plannerWeb('createUpgradeRule',p);assert.equal(e.sheets.RulesV2.rows.length,3);
 assert.throws(()=>e.ctx.plannerWeb('createUpgradeRule',{...p,points:2}),/已變更/);
 assert.throws(()=>e.ctx.plannerWeb('createUpgradeRule',{...p,requestId:'another-request-123'}),/同名/);
 for(const points of [-1,NaN,Infinity,'2'])assert.throws(()=>e.ctx.plannerWeb('createUpgradeRule',{...p,requestId:'invalid-request-123',points}),/點數/);
 assert.throws(()=>e.ctx.plannerWeb('createUpgradeRule',{...p,unit:'sleep'}),/單位/);
 assert.throws(()=>e.ctx.plannerWeb('createUpgradeRule',{...p,category:' '}),/文字/);
 const result=e.ctx.plannerWeb('upgradeAction',{date:'2026-10-20',kind:'record',requestId:'newrule-record-123',ruleId:added.id,amount:2});assert.equal(result.upgradeProgress.balance,13);
 assert.equal(e.ctx.plannerWeb('context',{date:'2026-10-20'}).upgradeRules.length,2);
});
test('新增獎勵可重試且不能覆寫既有獎勵，新增後能兌換',()=>{
 const e=setup(),Sheet=e.sheets.Tasks.constructor;e.sheets.UpgradeCheckpoint=new Sheet([['checkpoint'],[JSON.stringify({lifetimeScore:100,balance:100,applied:[]})]]);
 e.sheets.Rewards=new Sheet([['名稱','點數','次數'],['原獎勵',5,7]]);
 const result=e.ctx.plannerWeb('createReward',{name:'看電影',cost:25});assert.equal(result.rewards.length,2);assert.equal(e.sheets.Rewards.rows[1][2],7);
 e.ctx.plannerWeb('createReward',{name:'看電影',cost:25});assert.equal(e.sheets.Rewards.rows.length,3);
 assert.throws(()=>e.ctx.plannerWeb('createReward',{name:'看電影',cost:30}),/同名/);
 for(const cost of [-1,NaN,Infinity,'2'])assert.throws(()=>e.ctx.plannerWeb('createReward',{name:'無效',cost}),/點數/);
 const r=e.ctx.plannerWeb('upgradeAction',{date:'2026-10-20',kind:'redeem',requestId:'newreward-redeem-123',name:'看電影'});assert.equal(r.upgradeProgress.balance,75);assert.equal(r.upgradeProgress.lifetimeScore,100);
});
test('單次context不重複讀取PlannerDays，歷史查詢不讀取無關目標與Config',()=>{
 const e=setup(),Sheet=e.sheets.Tasks.constructor;
 e.sheets.PlannerDays=new Sheet([['date','JSON'],['2026-10-20',JSON.stringify({date:'2026-10-20',revision:1,tasks:[],unscheduled:[],upgradeEvents:[]})]]);
 e.sheets.UpgradeCheckpoint=new Sheet([['checkpoint'],[JSON.stringify({lifetimeScore:10,balance:10,applied:[]})]]);
 e.sheets.Activities=new Sheet([['date','name','source','points'],['2026/10/20','閱讀','manual',1]]);
 const reads={};for(const [name,sheet] of Object.entries(e.sheets)){const fn=sheet.getDataRange.bind(sheet);sheet.getDataRange=()=>{reads[name]=(reads[name]||0)+1;return fn()};}
 e.context();assert.equal(reads.PlannerDays,1);assert.equal(reads.Activities,1);
 for(const k of Object.keys(reads))delete reads[k];
 e.ctx.plannerWeb('upgradeCalendar',{month:'2026-10'});assert.equal(reads.PlannerDays,1);assert.equal(reads.Activities,1);assert.equal(reads.UpgradeCheckpoint,undefined);assert.equal(reads.Goals,undefined);
 e.sheets.Activities.rows.push(['2026/10/20','運動','manual',2]);
 const next=e.ctx.plannerWeb('upgradeCalendar',{month:'2026-10'});assert.equal(next.days[0].count,2);assert.equal(next.days[0].points,3);
});

test('既有已計分紀錄保留，改目標分類或重勾不補分；取消仍扣回舊實得',()=>{
 const e=settlementSetup(),date='2026-10-20';
 e.ctx.writePlannerDay_(e.ss,{date,revision:4,tasks:[{...task('舊已完成','',60),id:'old-scored',done:true}],unscheduled:[],upgradeAwards:{'old-scored':{points:7,ruleId:'old-rule',name:'原任務'}},upgradeEvents:[{id:'old-event',taskId:'old-scored',type:'award',points:7,name:'原任務'}]});
 let d=e.context().day;assert.equal(e.context().upgradeProgress.balance,17);
 d=e.ctx.plannerWeb('task',{date,revision:d.revision,id:'old-scored',task:{duration:120}}).day;assert.equal(d.upgradeAwards['old-scored'].points,7);assert.equal(d.upgradeEvents.length,1);
 d=e.ctx.plannerWeb('completeTasks',{date,revision:d.revision,changes:[{id:'old-scored',done:false}]}).day;assert.equal(e.context().upgradeProgress.balance,10);assert.equal(d.upgradeEvents[1].points,-7);
});
test('匯入完成計劃也只待結算；不計分後取消完成可再次結算',()=>{
 const e=settlementSetup();let d=e.ctx.plannerWeb('import',e.imp(e.doc([{...task('匯入已完成','',60),goalId:'',done:true}]))).day;
 const id=d.tasks.find(t=>t.title==='匯入已完成').id;assert.equal(e.context().upgradeProgress.balance,10);assert.equal(d.upgradePending[id],'awaiting_settlement');
 d=settle(e,d,[{taskId:id,skip:true}]).day;
 d=e.ctx.plannerWeb('completeTasks',{date:d.date,revision:d.revision,changes:[{id,done:false}]}).day;assert.equal(d.upgradeSkipped[id],undefined);
 d=e.ctx.plannerWeb('completeTasks',{date:d.date,revision:d.revision,changes:[{id,done:true}]}).day;
 assert.equal(settle(e,d,[{taskId:id,ruleId:'reading',amount:1}],'new-settlement-123').upgradeProgress.balance,12);
});

test('不涉及點數的勾選與調整不讀取點數基準或活動歷史；當天資料只讀一次',()=>{
 const e=settlementSetup();let d=finishPlan(e,'測速',60);const id=d.tasks.find(t=>t.title==='測速').id;
 const reads={};for(const [name,sheet] of Object.entries(e.sheets)){const original=sheet.getDataRange.bind(sheet);sheet.getDataRange=()=>{reads[name]=(reads[name]||0)+1;return original()};}
 const result=e.ctx.plannerWeb('completeTasks',{date:d.date,revision:d.revision,changes:[{id,done:false}]});
 assert.equal(reads.PlannerDays,1);assert.equal(reads.UpgradeCheckpoint,undefined);assert.equal(reads.Activities,undefined);assert.equal(result.upgradeProgress,undefined);assert.equal(result.recentUpgradeRecords,undefined);
 for(const k of Object.keys(reads))delete reads[k];d=result.day;
 e.ctx.plannerWeb('task',{date:d.date,revision:d.revision,id,task:{note:'僅改備註'}});assert.equal(reads.PlannerDays,1);assert.equal(reads.UpgradeCheckpoint,undefined);assert.equal(reads.Activities,undefined);
});
test('單筆記錄只讀一次當天資料及基準，不載入目標，寫入後不重讀整表',()=>{
 const e=settlementSetup();finishPlan(e,'既有任務',60);
 const reads={};for(const [name,sheet] of Object.entries(e.sheets)){const original=sheet.getDataRange.bind(sheet);sheet.getDataRange=()=>{reads[name]=(reads[name]||0)+1;return original()};}
 const payload={date:'2026-10-20',kind:'record',ruleId:'reading',amount:2,requestId:'speed-record-123'};
 const result=e.ctx.plannerWeb('upgradeAction',payload);assert.equal(result.upgradeProgress.balance,14);assert.equal(result.recentUpgradeRecords[0].points,4);
 assert.equal(reads.PlannerDays,1);assert.equal(reads.UpgradeCheckpoint,1);assert.equal(reads.Goals,undefined);assert.equal(reads.PlannerGoals,undefined);
 assert.equal(e.ctx.plannerWeb('upgradeAction',payload).upgradeProgress.balance,14);
});
test('結算日資料已寫入但點數中斷，可用同一請求重試並僅補入一次',()=>{
 const e=settlementSetup();const d=finishPlan(e,'重試計分',60),id=d.tasks.find(t=>t.title==='重試計分').id,entries=[{taskId:id,ruleId:'reading',amount:1}];
 const checkpoint=e.sheets.UpgradeCheckpoint,original=checkpoint.getRange;let fail=true;
 checkpoint.getRange=function(...args){const range=original.apply(this,args),write=range.setValues;range.setValues=values=>{if(fail){fail=false;throw Error('暫時中斷')}return write(values)};return range};
 assert.throws(()=>settle(e,d,entries),/暫時中斷/);assert.equal(settle(e,d,entries).upgradeProgress.balance,12);assert.equal(settle(e,d,entries).upgradeProgress.balance,12);
});

test('結算逐項四捨五入成整數，重試不重複，取消扣回四捨五入後的實得點數',()=>{
 const e=settlementSetup();let d=finishPlan(e,'低於半點',12),a=d.tasks.find(t=>t.title==='低於半點').id;
 d=finishPlan(e,'半點',15);const b=d.tasks.find(t=>t.title==='半點').id;
 d=finishPlan(e,'小數時長',35);const c=d.tasks.find(t=>t.title==='小數時長').id;
 const entries=[{taskId:a,ruleId:'reading',amount:12/60},{taskId:b,ruleId:'reading',amount:15/60},{taskId:c,ruleId:'reading',amount:35/60}];
 const r=settle(e,d,entries);assert.equal(r.day.upgradeAwards[a].points,0);assert.equal(r.day.upgradeAwards[b].points,1);assert.equal(r.day.upgradeAwards[c].points,1);assert.equal(r.upgradeProgress.balance,12);
 assert.equal(settle(e,d,entries).upgradeProgress.balance,12);
 d=e.ctx.plannerWeb('completeTasks',{date:d.date,revision:r.day.revision,changes:[{id:b,done:false}]}).day;assert.equal(d.upgradeEvents.at(-1).points,-1);assert.equal(e.context().upgradeProgress.balance,11);
});

test('獎勵可改名改點數、刪除與重試，保留歷史兌換、計數及點數',()=>{
 const e=settlementSetup(),Sheet=e.sheets.Tasks.constructor;e.sheets.Rewards=new Sheet([['名稱','點數','次數'],['原獎勵',3,7],['別的獎勵',2,1]]);
 e.ctx.plannerWeb('upgradeAction',{date:'2026-10-20',kind:'redeem',name:'原獎勵',requestId:'reward-history-123'});
 const reward=e.context().rewards.find(r=>r.name==='原獎勵'),before=e.sheets.PlannerDays.rows[1][1],checkpoint=e.sheets.UpgradeCheckpoint.rows[1][0];
 const input={id:reward.id,revision:reward.revision,name:'新名稱',cost:5,requestId:'reward-update-123'};
 const changed=e.ctx.plannerWeb('updateReward',input).rewards.find(r=>r.id===reward.id);assert.equal(changed.name,'新名稱');assert.equal(changed.cost,5);assert.equal(e.sheets.Rewards.rows[1][2],7);
 assert.equal(e.ctx.plannerWeb('updateReward',input).rewards.find(r=>r.id===reward.id).revision,1);
 assert.throws(()=>e.ctx.plannerWeb('updateReward',{...input,cost:6}),/已變更/);
 assert.throws(()=>e.ctx.plannerWeb('updateReward',{...input,requestId:'stale-update-123'}),/已被更新/);
 assert.throws(()=>e.ctx.plannerWeb('updateReward',{...input,revision:1,name:'別的獎勵',requestId:'duplicate-name-123'}),/同名/);
 const del={id:changed.id,revision:changed.revision,requestId:'reward-delete-123'};assert.equal(e.ctx.plannerWeb('deleteReward',del).rewards.some(r=>r.id===changed.id),false);assert.equal(e.ctx.plannerWeb('deleteReward',del).rewards.length,1);
 assert.throws(()=>e.ctx.plannerWeb('upgradeAction',{date:'2026-10-20',kind:'redeem',name:'新名稱',requestId:'deleted-redeem-123'}),/找不到/);
 assert.equal(e.sheets.PlannerDays.rows[1][1],before);assert.equal(e.sheets.UpgradeCheckpoint.rows[1][0],checkpoint);assert.equal(e.sheets.Rewards.rows[1][2],7);
 const added=e.ctx.plannerWeb('createReward',{name:'新名稱',cost:1}).rewards.find(r=>r.name==='新名稱');assert.notEqual(added.id,changed.id);assert.equal(e.sheets.Rewards.rows.length,4);
});

function reorderSetup(){const e=settlementSetup();e.ctx.writePlannerDay_(e.ss,{date:'2026-10-20',revision:4,tasks:[{...task('A','16:00',30),id:'a',done:false,note:'保留備註'},{...task('B','16:30',5),id:'b',done:false},{...task('C','16:35',10),id:'c',done:false},{...task('已完成','17:00',15),id:'done',done:true}],unscheduled:[],upgradeAwards:{done:{points:3,name:'舊活動',ruleId:'reading'}},upgradeEvents:[]});return e}
test('交換相接行程，時間自動重算；只改順序時間且重試不重做',()=>{
 const e=reorderSetup(),payload={date:'2026-10-20',revision:4,requestId:'reorder-request-123',moves:[{id:'b',targetId:'a',placement:'before'}]},before=e.context().day;
 const r=e.ctx.plannerWeb('reorderTasks',payload),tasks=r.day.tasks;
 assert.deepEqual(plain(tasks.map(t=>[t.id,t.start,t.duration])),[['b','16:00',5],['a','16:05',30],['c','16:35',10],['done','17:00',15]]);
 assert.equal(tasks.find(t=>t.id==='a').note,'保留備註');assert.equal(tasks.find(t=>t.id==='a').goalId,'legacy-goal-2');assert.deepEqual(plain(tasks.find(t=>t.id==='done')),plain(before.tasks.find(t=>t.id==='done')));assert.deepEqual(plain(r.day.upgradeAwards),plain(before.upgradeAwards));assert.deepEqual(plain(r.day.upgradeEvents),[]);assert.equal(r.day.revision,5);assert.equal(e.ctx.plannerWeb('reorderTasks',payload).day.revision,5);
 assert.throws(()=>e.ctx.plannerWeb('reorderTasks',{...payload,moves:[{id:'c',targetId:'a',placement:'before'}]}),/已變更/);
});
test('順序批次不跨空檔、完成項或未知時間；錯誤不部分寫入，舊版本不覆寫',()=>{
 const e=reorderSetup(),before=e.sheets.PlannerDays.rows[1][1];
 for(const move of [{id:'a',targetId:'done',placement:'after'},{id:'done',targetId:'a',placement:'before'},{id:'a',targetId:'missing',placement:'before'},{id:'a',targetId:'a',placement:'after'},{id:'a',targetId:'b',placement:'invalid'}])assert.throws(()=>e.ctx.plannerWeb('reorderTasks',{date:'2026-10-20',revision:4,requestId:'invalid-reorder-123',moves:[{id:'b',targetId:'a',placement:'before'},move]}));
 assert.equal(e.sheets.PlannerDays.rows[1][1],before);assert.throws(()=>e.ctx.plannerWeb('reorderTasks',{date:'2026-10-20',revision:3,requestId:'stale-reorder-123',moves:[{id:'b',targetId:'a',placement:'before'}]}),/已更新/);
 assert.throws(()=>e.ctx.reorderPlannerTasks_([{id:'x',start:'15:00',duration:30,done:false},{id:'y',start:'16:00',duration:5,done:false}],{id:'y',targetId:'x',placement:'before'}),/空檔/);
 assert.throws(()=>e.ctx.reorderPlannerTasks_([{id:'x',start:'',duration:null,done:false},{id:'y',start:'16:00',duration:5,done:false}],{id:'y',targetId:'x',placement:'before'}),/設定時間/);
});
test('多次調整只增加一次版本，完整保留該連續時段的起迄與各活動時長',()=>{
 const e=reorderSetup(),r=e.ctx.plannerWeb('reorderTasks',{date:'2026-10-20',revision:4,requestId:'multi-reorder-123',moves:[{id:'b',targetId:'a',placement:'before'},{id:'c',targetId:'b',placement:'before'},{id:'b',targetId:'a',placement:'after'}]});
 assert.equal(r.day.revision,5);assert.deepEqual(plain(r.day.tasks.slice(0,3).map(t=>[t.id,t.start,t.duration])),[['c','16:00',10],['a','16:10',30],['b','16:40',5]]);
});

test('任務可重新命名及刪除，固定ID、分類、單位、點數與歷史原分數均保留',()=>{
 const e=settlementSetup();let d=finishPlan(e,'舊讀書計劃',60),id=d.tasks.find(t=>t.title==='舊讀書計劃').id;settle(e,d,[{taskId:id,ruleId:'reading',amount:1}]);
 const before=e.sheets.PlannerDays.rows[1][1],checkpoint=e.sheets.UpgradeCheckpoint.rows[1][0],rule=e.context().upgradeRules.find(r=>r.id==='reading');
 const payload={id:rule.id,revision:rule.revision,name:'閱讀與學習',requestId:'rename-rule-123'};
 const renamed=e.ctx.plannerWeb('renameUpgradeRule',payload).upgradeRules.find(r=>r.id==='reading');assert.equal(renamed.name,'閱讀與學習');assert.equal(renamed.category,'學習');assert.equal(renamed.points,2);assert.equal(renamed.unit,'hour');assert.equal(renamed.revision,1);
 assert.equal(e.ctx.plannerWeb('renameUpgradeRule',payload).upgradeRules.length,3);assert.throws(()=>e.ctx.plannerWeb('renameUpgradeRule',{...payload,name:'其他'}),/已變更/);assert.throws(()=>e.ctx.plannerWeb('renameUpgradeRule',{...payload,requestId:'stale-rename-rule-123'}),/已被更新/);
 assert.throws(()=>e.ctx.plannerWeb('renameUpgradeRule',{...payload,revision:1,name:'Coffee chat',requestId:'duplicate-rule-name-123'}),/同名/);
 const del={id:'reading',revision:1,requestId:'delete-rule-123'};assert.equal(e.ctx.plannerWeb('deleteUpgradeRule',del).upgradeRules.some(r=>r.id==='reading'),false);assert.equal(e.ctx.plannerWeb('deleteUpgradeRule',del).upgradeRules.length,2);
 assert.throws(()=>e.ctx.plannerWeb('upgradeAction',{date:'2026-10-20',kind:'record',ruleId:'reading',amount:1,requestId:'deleted-rule-record-123'}),/找不到/);
 assert.equal(e.sheets.PlannerDays.rows[1][1],before);assert.equal(e.sheets.UpgradeCheckpoint.rows[1][0],checkpoint);
 const current=e.context().day;e.ctx.plannerWeb('completeTasks',{date:current.date,revision:current.revision,changes:[{id,done:false}]});assert.equal(e.context().upgradeProgress.balance,10);
});
