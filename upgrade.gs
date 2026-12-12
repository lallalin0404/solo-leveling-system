// RulesV2 is intentionally separate from the historical Rules sheet.
function readUpgradeRules_(ss) {
  return plannerRows_(ss, 'RulesV2').map(row => ({
    id: String(row[0] || ''), name: String(row[1] || ''), category: String(row[2] || ''),
    unit: String(row[3] || ''), points: Number(row[4]), revision:Number(row[6])||0, active: row[5] !== false && String(row[5]).toLowerCase() !== 'false'
  })).filter(rule => rule.id && rule.name && rule.active);
}
function readRewards_(ss) {
  return plannerRows_(ss, 'Rewards').filter(row=>row[5]!==false&&String(row[5]).toLowerCase()!=='false').map(row => ({id:String(row[3] || 'legacy:'+row[0]),name:String(row[0] || ''),cost:Number(row[1]),revision:Number(row[4])||0})).filter(r => r.name && Number.isFinite(r.cost));
}
function createUpgradeRule_(ss, p) {
  if (!ss.getSheetByName('UpgradeCheckpoint')) throw new Error('請先完成資料匯入，再新增任務');
  const name = plannerText_(p.name, 100, true), category = plannerText_(p.category, 60, true);
  if (!['hour','count'].includes(p.unit)) throw new Error('計分單位須為小時或次數');
  if (typeof p.points !== 'number' || !Number.isFinite(p.points) || p.points < 0) throw new Error('請輸入有效的任務點數');
  if (typeof p.requestId !== 'string' || !/^[a-zA-Z0-9-]{8,100}$/.test(p.requestId)) throw new Error('新增任務識別碼無效');
  const id = 'custom-' + p.requestId, rules = readUpgradeRules_(ss), existing = rules.find(r => r.id === id);
  if (existing) {
    if (existing.name !== name || existing.category !== category || existing.unit !== p.unit || existing.points !== p.points) throw new Error('這次新增內容已變更，請重新送出');
    return {upgradeRules:rules, message:'任務已儲存。'};
  }
  if (rules.some(r => r.name === name && r.category === category)) throw new Error('此分類已有同名任務');
  const sheet = plannerSheet_(ss, 'RulesV2', ['ID','任務名稱','分類','單位','點數','啟用']);
  sheet.getRange(sheet.getLastRow()+1,1,1,6).setNumberFormat('@').setValues([[id,sheetLiteral_(name),sheetLiteral_(category),p.unit,p.points,true]]);
  invalidatePlannerRows_('RulesV2');
  return {upgradeRules:readUpgradeRules_(ss), message:'已新增任務。'};
}
function manageUpgradeRule_(ss,p,remove){
  if(!ss.getSheetByName('UpgradeCheckpoint'))throw new Error('請先完成資料匯入');
  if(typeof p.requestId!=='string'||!/^[a-zA-Z0-9-]{8,100}$/.test(p.requestId))throw new Error('任務管理識別碼無效');
  const rows=plannerRows_(ss,'RulesV2'),index=rows.findIndex(r=>String(r[0])===p.id);
  if(index<0)throw new Error('找不到此任務，請重新整理');
  const old=rows[index],name=remove?String(old[1]):plannerText_(p.name,100,true),signature=JSON.stringify({remove:!!remove,name:remove?'':name}),receipt=old[7]?JSON.parse(String(old[7])):null;
  if(receipt&&receipt.id===p.requestId){if(receipt.signature!==signature)throw new Error('這次管理內容已變更，請重新送出');return {upgradeRules:readUpgradeRules_(ss),message:remove?'任務已刪除。':'任務已重新命名。'};}
  if(old[5]===false||String(old[5]).toLowerCase()==='false')throw new Error('此任務已刪除，請重新整理');
  if(p.revision!==(Number(old[6])||0))throw new Error('任務已被更新，請重新整理再修改');
  if(!remove&&readUpgradeRules_(ss).some(r=>r.id!==p.id&&r.category===String(old[2])&&r.name===name))throw new Error('此分類已有同名任務');
  const sheet=ss.getSheetByName('RulesV2');sheet.getRange(1,7,1,2).setValues([['版本','最近管理請求']]);
  sheet.getRange(index+2,1,1,8).setNumberFormat('@').setValues([[old[0],sheetLiteral_(name),sheetLiteral_(String(old[2]||'')),old[3],old[4],!remove,(Number(old[6])||0)+1,JSON.stringify({id:p.requestId,signature})]]);
  invalidatePlannerRows_('RulesV2');return {upgradeRules:readUpgradeRules_(ss),message:remove?'任務已刪除，歷史紀錄與點數保留。':'任務已重新命名。'};
}
function createReward_(ss, p) {
  if (!ss.getSheetByName('UpgradeCheckpoint')) throw new Error('請先完成資料匯入，再新增獎勵');
  const name = plannerText_(p.name, 100, true);
  if (typeof p.cost !== 'number' || !Number.isFinite(p.cost) || p.cost < 0) throw new Error('請輸入有效的兌換點數');
  const rewards = readRewards_(ss), existing = rewards.find(r => r.name === name);
  if (existing) {
    if (existing.cost !== p.cost) throw new Error('已有同名獎勵，請換一個名稱');
    return {rewards, message:'同名獎勵已存在，已保留原資料。'};
  }
  const sheet = plannerSheet_(ss, 'Rewards', ['獎勵名稱','兌換點數','已兌換次數']);
  sheet.getRange(1,4,1,4).setValues([['獎勵ID','版本','啟用','最近管理請求']]);
  sheet.getRange(sheet.getLastRow()+1,1,1,7).setNumberFormat('@').setValues([[sheetLiteral_(name),p.cost,0,Utilities.getUuid(),1,true,'']]);
  invalidatePlannerRows_('Rewards');
  return {rewards:readRewards_(ss), message:'已新增獎勵。'};
}
function manageReward_(ss, p, remove) {
  if (!ss.getSheetByName('UpgradeCheckpoint')) throw new Error('請先完成資料匯入');
  if (typeof p.requestId !== 'string' || !/^[a-zA-Z0-9-]{8,100}$/.test(p.requestId)) throw new Error('獎勵管理識別碼無效');
  const rows=plannerRows_(ss,'Rewards'),index=rows.findIndex(row=>String(row[3] || 'legacy:'+row[0])===p.id);
  if(index<0) throw new Error('找不到此獎勵，請重新整理');
  const old=rows[index],name=remove?String(old[0]):plannerText_(p.name,100,true),cost=remove?Number(old[1]):p.cost;
  if(typeof cost!=='number'||!Number.isFinite(cost)||cost<0) throw new Error('請輸入有效的兌換點數');
  const signature=JSON.stringify({remove:!!remove,name:remove?'':name,cost:remove?null:cost});
  const receipt=old[6]?JSON.parse(String(old[6])):null;
  if(receipt&&receipt.id===p.requestId){if(receipt.signature!==signature)throw new Error('這次管理內容已變更，請重新送出');return {rewards:readRewards_(ss),message:remove?'獎勵已刪除。':'獎勵已更新。'};}
  if(old[5]===false||String(old[5]).toLowerCase()==='false') throw new Error('此獎勵已刪除，請重新整理');
  if(p.revision!==(Number(old[4])||0)) throw new Error('獎勵已被更新，請重新整理再修改');
  if(!remove&&readRewards_(ss).some(r=>r.id!==p.id&&r.name===name))throw new Error('已有同名獎勵，請換一個名稱');
  const sheet=ss.getSheetByName('Rewards');
  sheet.getRange(1,4,1,4).setValues([['獎勵ID','版本','啟用','最近管理請求']]);
  sheet.getRange(index+2,1,1,7).setNumberFormat('@').setValues([[sheetLiteral_(name),cost,old[2]||0,p.id,(Number(old[4])||0)+1,!remove,JSON.stringify({id:p.requestId,signature})]]);
  invalidatePlannerRows_('Rewards');
  return {rewards:readRewards_(ss),message:remove?'獎勵已刪除，歷史兌換紀錄保留。':'獎勵已更新。'};
}
function sheetLiteral_(value) { return value.startsWith('=') ? "'" + value : value; }

function upgradeRecordDate_(value) {
  const match = String(value || '').match(/(\d{4})[\/-](\d{1,2})[\/-](\d{1,2})/);
  if (!match) return '';
  try { return plannerDate_(match[1] + '-' + match[2].padStart(2,'0') + '-' + match[3].padStart(2,'0')); }
  catch (_) { return ''; }
}
function upgradeCalendar_(ss, month) {
  if (typeof month !== 'string' || !/^\d{4}-\d{2}$/.test(month)) throw new Error('月份格式須為 YYYY-MM');
  plannerDate_(month + '-01');
  const days = new Map();
  upgradeHistory_(ss, {month}).forEach(record => {
    const date = upgradeRecordDate_(record.date);
    if (!date || date.slice(0,7) !== month) return;
    const day = days.get(date) || { date, count: 0, points: 0 };
    day.count++;
    day.points += record.points;
    days.set(date, day);
  });
  return { month, days: [...days.values()].sort((a,b) => a.date.localeCompare(b.date)) };
}
function upgradeHistory_(ss, filter) {
  const recent = [];
  filter = filter || {};
  const matches = date => (!filter.date || date === filter.date) && (!filter.month || date.slice(0,7) === filter.month);
  plannerRows_(ss, 'PlannerDays').forEach(row => {
    if (!matches(upgradeRecordDate_(row[0]))) return;
    const day = JSON.parse(String(row[1] || '{}'));
    (day.upgradeEvents || []).slice().reverse().forEach(event => recent.push({ date: day.date, name: event.name || event.ruleId || '計劃完成', points: event.points }));
  });
  plannerRows_(ss, 'Activities').slice().reverse().forEach(row => {if(matches(upgradeRecordDate_(row[0]))) recent.push({date:String(row[0] || ''),name:String(row[1] || ''),points:Number(row[3]) || 0});});
  recent.sort((a,b) => upgradeRecordDate_(b.date).localeCompare(upgradeRecordDate_(a.date)));
  return recent;
}
function recentUpgradeRecords_(ss) { return upgradeHistory_(ss).slice(0,10); }

// Stored in the same daily JSON as completion, so a retry sees the same award state.
function applyCompletionScores_(before, after, goals, rules) {
  const prior = new Map((before.tasks || []).map(task => [task.id, task]));
  const next = new Map((after.tasks || []).map(task => [task.id, task]));
  const awards = Object.assign({}, before.upgradeAwards || {});
  const pending = Object.assign({}, before.upgradePending || {});
  const events = (before.upgradeEvents || []).slice();
  const missing = [];
  const ids = new Set([...prior.keys(), ...next.keys()]);
  ids.forEach(id => {
    const oldTask = prior.get(id), task = next.get(id);
    const oldDone = !!(oldTask && oldTask.done), done = !!(task && task.done);
    if (oldDone === done && !(done && pending[id])) return;
    if (!done) {
      if (awards[id]) {
        events.push({ id: after.date + ':' + id + ':' + events.length, taskId: id, type: 'reverse', points: -awards[id].points, ruleId: awards[id].ruleId, name: awards[id].name || '取消完成' });
        delete awards[id];
      }
      delete pending[id];
      if (after.upgradeSkipped) delete after.upgradeSkipped[id];
      return;
    }
    if (!awards[id]) pending[id] = 'awaiting_settlement';
  });
  after.upgradeAwards = awards;
  after.upgradePending = pending;
  after.upgradeEvents = events;
  return missing;
}

// Validate the whole batch before writing its single daily JSON record.
function settlePlannerDay_(ss, day, goals, p, progress) {
  if (!progress) throw new Error('升級資料尚未初始化');
  if (typeof p.requestId !== 'string' || !/^[a-zA-Z0-9-]{8,100}$/.test(p.requestId)) throw new Error('結算識別碼無效');
  const receipt = (day.upgradeSettlements || []).find(r => r.id === p.requestId);
  const signature = JSON.stringify(p.entries);
  if (receipt) {
    if (receipt.signature !== signature) throw new Error('此結算內容已變更，請重新開啟結算');
    return {day, upgradeProgress:progress, recentUpgradeRecords:recentUpgradeRecords_(ss), message:'這批計劃已結算，不會重複計分。'};
  }
  if (p.revision !== day.revision) throw new Error('時間表已更新，請重新開啟結算');
  if (!Array.isArray(p.entries) || !p.entries.length || p.entries.length > 100) throw new Error('結算清單無效');
  const next = JSON.parse(JSON.stringify(day)), rules = readUpgradeRules_(ss), seen = new Set();
  next.upgradeAwards = next.upgradeAwards || {};
  next.upgradeSkipped = next.upgradeSkipped || {};
  next.upgradePending = next.upgradePending || {};
  next.upgradeEvents = next.upgradeEvents || [];
  p.entries.forEach(entry => {
    if (!entry || seen.has(entry.taskId)) throw new Error('結算項目重複或格式錯誤');
    seen.add(entry.taskId);
    const task = next.tasks.find(t => t.id === entry.taskId);
    if (!task || !task.done) throw new Error('只能結算已完成的計劃');
    if (next.upgradeAwards[task.id] || next.upgradeSkipped[task.id]) throw new Error('此計劃已結算，請重新開啟結算');
    if (entry.skip === true) {
      next.upgradeSkipped[task.id] = true;
    } else {
      const rule = rules.find(r => r.id === entry.ruleId);
      if (!rule || !['hour','count'].includes(rule.unit)) throw new Error('請選擇有效的計分任務');
      const goal = goals.find(g => g.id === task.goalId);
      if (goal && goal.upgradeCategory && rule.category !== goal.upgradeCategory) throw new Error('計分任務不屬於目標設定的分類');
      const amount = entry.amount;
      if (typeof amount !== 'number' || !Number.isFinite(amount) || amount <= 0 || amount > 1000 || (rule.unit === 'count' && !Number.isInteger(amount))) throw new Error('請填入有效的時數或次數');
      const rawPoints = rule.points * amount;
      if (!Number.isFinite(rawPoints) || rawPoints < 0) throw new Error('任務點數設定無效');
      const points = Math.round(rawPoints);
      next.upgradeAwards[task.id] = {points, ruleId:rule.id, name:rule.name, amount, unit:rule.unit};
      next.upgradeEvents.push({id:next.date+':'+task.id+':'+next.upgradeEvents.length, taskId:task.id, type:'award', points, ruleId:rule.id, name:rule.name, amount, unit:rule.unit});
    }
    delete next.upgradePending[task.id];
  });
  next.upgradeSettlements = (next.upgradeSettlements || []).concat({id:p.requestId, signature});
  next.revision++;
  writePlannerDay_(ss, next);
  return {day:next, upgradeProgress:reconcileUpgradeScores_(ss, next), recentUpgradeRecords:recentUpgradeRecords_(ss), message:'已完成結算。'};
}

// The authoritative checkpoint is saved in one cell. Event IDs make retries safe.
function completionScoreResult_(ss, before, after) {
  if ((before.upgradeEvents || []).length === (after.upgradeEvents || []).length) return {};
  // Reversals need recovery as well as the new event; the initial scan runs once.
  return {upgradeProgress:reconcileUpgradeScores_(ss), recentUpgradeRecords:recentUpgradeRecords_(ss)};
}
function reconcileUpgradeScores_(ss, changedDay) {
  const checkpointSheet = ss.getSheetByName('UpgradeCheckpoint');
  if (!checkpointSheet) return null;
  const cached = plannerRowCache_ && plannerRowCache_.get('__upgradeCheckpoint');
  let checkpoint;
  if (cached) checkpoint = cached;
  else {
    const rows = checkpointSheet.getDataRange().getValues();
    if (!rows[1] || !rows[1][0]) throw new Error('尚未設定升級資料基準');
    checkpoint = JSON.parse(String(rows[1][0]));
    if (!Number.isFinite(checkpoint.lifetimeScore) || !Number.isFinite(checkpoint.balance) || !Array.isArray(checkpoint.applied)) throw new Error('升級資料基準格式錯誤');
  }
  if (cached && !changedDay) return {lifetimeScore:checkpoint.lifetimeScore, balance:checkpoint.balance};
  const applied = new Set(checkpoint.applied);
  let changed = false;
  const days = cached && changedDay ? [changedDay] : plannerRows_(ss, 'PlannerDays').map(row => JSON.parse(String(row[1] || '{}')));
  days.forEach(day => {
    (day.upgradeEvents || []).forEach(event => {
      if (!event.id || !Number.isFinite(event.points)) throw new Error('計分事件格式錯誤');
      if (applied.has(event.id)) return;
      if (event.type !== 'redeem') checkpoint.lifetimeScore += event.points;
      checkpoint.balance += event.points;
      checkpoint.applied.push(event.id);
      applied.add(event.id);
      changed = true;
    });
  });
  if (changed) checkpointSheet.getRange(2, 1).setValues([[JSON.stringify(checkpoint)]]);
  if (plannerRowCache_) plannerRowCache_.set('__upgradeCheckpoint', checkpoint);
  return { lifetimeScore: checkpoint.lifetimeScore, balance: checkpoint.balance };
}

function saveUpgradeAction_(ss, day, p, initialProgress) {
  const progress = initialProgress === undefined ? reconcileUpgradeScores_(ss) : initialProgress;
  if (!progress) throw new Error('升級資料尚未初始化');
  if (typeof p.requestId !== 'string' || !/^[a-zA-Z0-9-]{8,100}$/.test(p.requestId)) throw new Error('記錄識別碼無效');
  const id = day.date + ':manual:' + p.requestId;
  const events = (day.upgradeEvents || []).slice();
  if (events.some(event => event.id === id)) return { day, upgradeProgress: progress, message: '這筆記錄已儲存。' };
  let event;
  if (p.kind === 'record') {
    const rule = readUpgradeRules_(ss).find(r => r.id === p.ruleId);
    if (!rule) throw new Error('找不到升級任務');
    let amount, points;
    if (rule.unit === 'sleep') {
      if (typeof p.time !== 'string' || !/^([01]\d|2[0-3]):[0-5]\d$/.test(p.time)) throw new Error('請輸入睡覺時間');
      const hour = Number(p.time.slice(0,2));
      if (hour === 22) points = 10; else if (hour === 23) points = 8; else if (hour <= 11) points = 6; else throw new Error('此時間尚未設定睡眠計分');
      amount = p.time;
    } else {
      amount = Number(p.amount);
      if (!Number.isFinite(amount) || amount <= 0 || amount > 1000 || (rule.unit === 'count' && !Number.isInteger(amount))) throw new Error('請輸入有效的時間或次數');
      points = rule.points * amount;
    }
    event = { id, type: 'manual', points, ruleId: rule.id, name: rule.name, amount, unit: rule.unit };
  } else if (p.kind === 'redeem') {
    const reward = readRewards_(ss).find(r=>r.name===p.name);
    const row = reward ? [reward.name,reward.cost] : null;
    if (!row) throw new Error('找不到這項獎勵');
    const cost = Number(row[1]);
    if (!Number.isFinite(cost) || cost < 0) throw new Error('獎勵點數設定有誤');
    if (progress.balance < cost) throw new Error('目前點數不足');
    event = { id, type: 'redeem', points: -cost, name: String(row[0]) };
  } else throw new Error('不支援的記錄類型');
  events.push(event);
  day.upgradeEvents = events;
  day.revision++;
  writePlannerDay_(ss, day);
  return { day, recentUpgradeRecords: recentUpgradeRecords_(ss), upgradeProgress: reconcileUpgradeScores_(ss, day), message: p.kind === 'redeem' ? '已兌換獎勵。' : '已記錄完成。' };
}
