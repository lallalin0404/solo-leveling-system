const fs=require('fs'),vm=require('vm'),assert=require('node:assert/strict');
const html=fs.readFileSync(require('path').join(__dirname,'../index.html'),'utf8');
const nodes={},node=()=>({value:'',dataset:{},options:[],replaceChildren(){this.options=[]},append(o){this.options.push(o)},showModal(){}});
const ctx=vm.createContext({state:{day:{date:'2026-11-27'},goals:[{id:'past',title:'過去',start:'2026-11-01',end:'2026-11-26'},{id:'current',title:'當期',start:'2026-11-27',end:'2026-11-29'},{id:'future',title:'未來',start:'2026-11-28',end:'2026-12-01'}]},editingTask:null,setTaskStart:()=>{},$:id=>nodes[id]??=node(),el:(_tag,text)=>({...node(),textContent:text})});
vm.runInContext(html.match(/^function openTask.*$/m)[0]+'\n'+html.match(/^function taskGoalId.*$/m)[0],ctx);
ctx.openTask(null);assert.deepEqual(nodes['task-goal'].options.map(o=>o.value),['','current']);ctx.openTask({goalId:'past'});assert.deepEqual(nodes['task-goal'].options.map(o=>o.value),['','current']);assert.equal(ctx.taskGoalId(),'past');nodes['task-goal'].value='';nodes['task-goal'].onchange();assert.equal(ctx.taskGoalId(),'');ctx.state.day.date='2026-11-26';ctx.openTask(null);assert.deepEqual(nodes['task-goal'].options.map(o=>o.value),['','past']);
console.log('PASS: actual deployed UI filters goals by selected date, inclusive end, expired/future exclusion, historical link preserved until user changes it');
