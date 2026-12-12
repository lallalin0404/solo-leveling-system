const fs=require('fs'),vm=require('vm'),assert=require('node:assert/strict');
const html=fs.readFileSync(require('path').join(__dirname,'../index.html'),'utf8');
const code=html.slice(html.indexOf('// Growth calendar loads'),html.indexOf('\nfunction renderPlans'));
class Node{constructor(tag,text,cls){this.tag=tag;this.textContent=text;this.className=cls||'';this.children=[];this.attrs={};this.hidden=false}append(...children){this.children.push(...children)}replaceChildren(...children){this.children=children}setAttribute(k,v){this.attrs[k]=v}}
let clock=1000;class ClockDate extends Date{static now(){return clock}}
const nodes={},calls=[];let ctx;
ctx=vm.createContext({Date:ClockDate,Map,state:{today:'2026-11-26',day:{date:'2026-11-26'}},busy:false,completionFailed:false,historyItems:[],historyOffset:null,today:()=> '2026-11-26',$:id=>nodes[id]??=new Node('div'),el:(...a)=>new Node(...a),recordLine:r=>new Node('div',r.name),setBusy:v=>ctx.busy=v,status(){},rpc:async(op,p)=>{calls.push({op,p});return op==='upgradeCalendar'?{month:p.month,days:[{date:'2026-11-25',count:1,points:2}]}:{records:[{date:p.historyDate,name:'閱讀',points:2}],nextOffset:null}}});
vm.runInContext(code,ctx);
(async()=>{
 await vm.runInContext('loadHistoryCalendar()',ctx);await vm.runInContext('loadHistoryCalendar()',ctx);assert.equal(calls.length,1);
 vm.runInContext("openHistoryDate('2026-11-25')",ctx);await new Promise(setImmediate);assert.equal(calls.length,2);assert.equal(nodes['history-detail-panel'].hidden,false);assert.equal(nodes['history-list'].children[0].textContent,'閱讀');assert.equal(calls[1].p.historyDate,'2026-11-25');
 vm.runInContext("openHistoryDate('2026-11-25')",ctx);await new Promise(setImmediate);assert.equal(calls.length,2);
 await vm.runInContext("loadHistoryCalendar('2026-12')",ctx);assert.equal(nodes['history-detail-panel'].hidden,true);
 clock+=31000;await vm.runInContext("loadHistoryCalendar('2026-11')",ctx);assert.equal(calls.length,4);
 vm.runInContext('clearHistoryCache()',ctx);await vm.runInContext('loadHistoryCalendar()',ctx);assert.equal(calls.length,5);
 console.log('PASS: 30-second monthly/day cache, inline details, selected-date request, month switch hides prior details, expiry and invalidation re-fetch');
})().catch(e=>{console.error(e);process.exitCode=1});
