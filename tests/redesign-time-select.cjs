const fs=require('fs'),vm=require('vm'),assert=require('node:assert/strict');
const source=fs.readFileSync(require('path').join(__dirname,'../index.html'),'utf8'),nodes={};
const ctx=vm.createContext({$:id=>nodes[id]??={children:[],append(x){this.children.push(x)}},el:(tag,text)=>({textContent:text})});
vm.runInContext(source.slice(source.indexOf('function setTaskStart('),source.indexOf('function openTask(')),ctx);
assert.equal(nodes['task-start-hour'].children.length,25);assert.equal(nodes['task-start-minute'].children.length,61);assert.equal(ctx.taskStart(),'');
for(const time of ['00:00','13:07','23:59']){ctx.setTaskStart(time);assert.equal(ctx.taskStart(),time);assert.equal(nodes['task-start-hour'].required,true);assert.equal(nodes['task-start-minute'].required,true)}
nodes['clear-task-start'].onclick();assert.equal(ctx.taskStart(),'');assert.equal(nodes['task-start-hour'].required,false);nodes['task-start-hour'].value='16';nodes['task-start-hour'].onchange();assert.equal(nodes['task-start-minute'].required,true);assert.equal(nodes['task-start-hour'].required,false);assert.equal(source.includes('id="task-start"'),false);
console.log('PASS: start-hour/minute dropdowns, all 60 minutes, exact existing times, paired selection validation, clear optional time');
