// 複製貼上版：由部署設定允許的 Google 登入使用者操作，不呼叫 AI，也不開放外部讀寫接口。
const PLANNER_TZ = 'Asia/Taipei';
// Request-local only: never reuse rows across Apps Script invocations.
let plannerRowCache_ = null;
function invalidatePlannerRows_(name) { if (plannerRowCache_) plannerRowCache_.delete(name); }
function ownerSpreadsheet_() {
  // 登入限制由網頁部署 access=ANYONE 處理，不比對帳號或要求電子郵件權限。
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}
function plannerDate_(value) {
  if (value instanceof Date) return Utilities.formatDate(value, PLANNER_TZ, 'yyyy-MM-dd');
  const m = String(value || '').match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
  if (!m) throw new Error('日期格式須為 YYYY-MM-DD');
  const d = new Date(Date.UTC(+m[1], +m[2] - 1, +m[3]));
  if (d.getUTCFullYear() !== +m[1] || d.getUTCMonth() !== +m[2] - 1 || d.getUTCDate() !== +m[3]) throw new Error('日期不存在');
  return m[1] + '-' + m[2].padStart(2, '0') + '-' + m[3].padStart(2, '0');
}
function plannerText_(value, max, required) {
  if (typeof value !== 'string' || value.length > max || (required && !value.trim())) throw new Error('文字內容為空、格式錯誤或過長');
  return value.trim();
}
function plannerMinutes_(value) {
  if (typeof value !== 'string' || !/^([01]\d|2[0-3]):[0-5]\d$/.test(value)) throw new Error('時間格式須為 HH:mm');
  return Number(value.slice(0, 2)) * 60 + Number(value.slice(3));
}
function plannerSheet_(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) { sheet = ss.insertSheet(name); sheet.appendRow(headers); sheet.setFrozenRows(1); invalidatePlannerRows_(name); }
  return sheet;
}
function plannerRows_(ss, name) {
  if (plannerRowCache_ && plannerRowCache_.has(name)) return plannerRowCache_.get(name);
  const sheet = ss.getSheetByName(name);
  const rows = sheet && sheet.getLastRow() > 1 ? sheet.getDataRange().getValues().slice(1) : [];
  if (plannerRowCache_) plannerRowCache_.set(name, rows);
  return rows;
}
function legacyDay_(ss, date) {
  const rows = plannerRows_(ss, 'Tasks');
  const row = rows.find(r => { try { return plannerDate_(r[0]) === date; } catch (_) { return false; } });
  const tasks = [], notices = [];
  if (row) {
    let done = [];
    try { done = JSON.parse(String(row[5] || '[]')); } catch (_) { done = String(row[5]).split(',').map(v => v.trim() === 'true'); }
    if (!Array.isArray(done)) done = [];
    ['morning', 'afternoon', 'evening'].forEach((slot, i) => {
      const text = String(row[i + 1] || '').trim();
      if (!text || ['無', '無計畫'].includes(text)) return;
      if (text.includes('🌿')) { notices.push(text); return; }
      // 舊系統只有整個時段的完成狀態，不猜測合併文字內的個別完成情形。
      const lines = text.split(/\r?\n/).map(t => t.replace(/^\s*(?:[-*•]|\d+[.、)）])\s*/, '').trim()).filter(Boolean);
      lines.forEach((title, n) => tasks.push({ id: 'legacy-' + date + '-' + i + (lines.length > 1 ? '-' + n : ''), title, start: '', duration: null, slot, note: '', goalId: '', done: done[i] === true }));
    });
  }
  return { date, revision: 0, tasks, unscheduled: [], request: '', notices };
}
function readPlannerDay_(ss, date) {
  const row = plannerRows_(ss, 'PlannerDays').find(r => { try { return plannerDate_(r[0]) === date; } catch (_) { return false; } });
  const day = row ? JSON.parse(row[1]) : legacyDay_(ss, date);
  // 只移除前一版程式可辨識的自動暫估；不影響使用者已另行編輯的時間。
  day.tasks.forEach(t => {
    const legacySlot = String(t.id).match(/^legacy-\d{4}-\d{2}-\d{2}-([012])$/);
    if (legacySlot && t.note === '舊時段任務：時間暫估，可調整。' && t.duration === 60 && t.start === ['09:00', '14:00', '19:00'][Number(legacySlot[1])]) {
      t.slot = { '09:00': 'morning', '14:00': 'afternoon', '19:00': 'evening' }[t.start] || 'anytime';
      t.start = ''; t.duration = null; t.note = '';
    }
  });
  day.unscheduled = day.unscheduled || [];
  day.notices = day.notices || [];
  return day;
}
function readPlannerGoals_(ss) {
  const goals = plannerRows_(ss, 'PlannerGoals').map(r => JSON.parse(r[1]));
  plannerRows_(ss, 'Goals').forEach((r, index) => {
    const id = 'legacy-goal-' + (index + 2);
    if (!r[0] || goals.some(g => g.id === id)) return;
    try { goals.push({ id, start: plannerDate_(r[0]), end: plannerDate_(r[1]), title: String(r[2] || ''), dailyMinutes: 30, revision: 0 }); } catch (_) { /* 無效來源日期留在舊表，不匯入 */ }
  });
  const rules = readUpgradeRules_(ss);
  goals.forEach(g => { if (g.upgradeCategory === undefined) g.upgradeCategory = (rules.find(r => r.id === g.upgradeRuleId) || {}).category || ''; });
  return goals;
}
function plannerConflicts_(tasks) {
  const timed = tasks.filter(t => t.start && t.duration).sort((a, b) => plannerMinutes_(a.start) - plannerMinutes_(b.start));
  const conflicts = [];
  for (let i = 0; i < timed.length; i++) for (let j = i + 1; j < timed.length; j++) {
    if (plannerMinutes_(timed[j].start) >= plannerMinutes_(timed[i].start) + timed[i].duration) break;
    conflicts.push(timed[i].title + ' / ' + timed[j].title);
  }
  return conflicts;
}
function validatePlannerTasks_(tasks, goals, allowOverlap) {
  if (!Array.isArray(tasks) || tasks.length > 100) throw new Error('每日最多 100 項任務');
  const ids = new Set();
  const result = tasks.map(t => {
    if (!t || typeof t !== 'object' || Array.isArray(t)) throw new Error('任務格式錯誤');
    const id = t.id ? plannerText_(t.id, 100, true) : Utilities.getUuid();
    if (ids.has(id)) throw new Error('任務 ID 重複'); ids.add(id);
    const title = plannerText_(t.title, 200, true);
    const start = t.start == null || t.start === '' ? '' : plannerText_(t.start, 5, true);
    const duration = t.duration == null || t.duration === '' ? null : t.duration;
    if (duration !== null && (!Number.isInteger(duration) || duration < 1 || duration > 1440)) throw new Error('時長須為 1～1440 的整數分鐘，或留空');
    if (start) {
      plannerMinutes_(start);
      if (duration === null) throw new Error('有開始時間的任務也需要時長：' + title);
      if (plannerMinutes_(start) + duration > 1440) throw new Error('任務超過當天午夜：' + title);
    }
    const slot = t.slot || 'anytime';
    if (!['morning', 'afternoon', 'evening', 'anytime'].includes(slot)) throw new Error('時段格式錯誤');
    const goalId = t.goalId || '';
    if (typeof goalId !== 'string' || (goalId && !goals.some(g => g.id === goalId))) throw new Error('找不到關聯目標，請在預覽中重新選擇');
    return { id, title, start, duration, slot, note: plannerText_(t.note || '', 500, false), goalId, done: t.done === true };
  });
  const rank = { morning: 0, afternoon: 1, evening: 2, anytime: 3 };
  result.sort((a, b) => a.start && b.start ? plannerMinutes_(a.start) - plannerMinutes_(b.start) : a.start ? -1 : b.start ? 1 : rank[a.slot] - rank[b.slot]);
  const conflicts = plannerConflicts_(result);
  if (!allowOverlap && conflicts.length) throw new Error('時間重疊：' + conflicts.join('；'));
  return result;
}
function reorderPlannerTasks_(tasks, move) {
  const ordered=tasks.slice().sort((a,b)=>a.start&&b.start?a.start.localeCompare(b.start):a.start?-1:b.start?1:0);
  const valid=t=>t&&!t.done&&/^([01]\d|2[0-3]):[0-5]\d$/.test(t.start||'')&&Number.isInteger(t.duration)&&t.duration>0;
  const minutes=t=>Number(t.start.slice(0,2))*60+Number(t.start.slice(3));
  if(!move||!['before','after'].includes(move.placement)||move.id===move.targetId)throw new Error('請選擇不同的行程位置');
  const from=ordered.findIndex(t=>t.id===move.id),target=ordered.findIndex(t=>t.id===move.targetId);
  if(from<0||target<0||!valid(ordered[from])||!valid(ordered[target]))throw new Error('只能移動尚未完成且已設定時間、時長的行程');
  let first=from,last=from;
  while(first>0&&valid(ordered[first-1])&&minutes(ordered[first-1])+ordered[first-1].duration===minutes(ordered[first]))first--;
  while(last<ordered.length-1&&valid(ordered[last+1])&&minutes(ordered[last])+ordered[last].duration===minutes(ordered[last+1]))last++;
  if(target<first||target>last)throw new Error('只能在連續相接的行程內移動，不能跨越空檔或已完成行程');
  const block=ordered.slice(first,last+1),start=minutes(block[0]),item=block.splice(from-first,1)[0];
  const destination=block.findIndex(t=>t.id===move.targetId)+(move.placement==='after'?1:0);
  block.splice(destination,0,item);let cursor=start;
  const updated=block.map(t=>{const start=String(Math.floor(cursor/60)).padStart(2,'0')+':'+String(cursor%60).padStart(2,'0');cursor+=t.duration;if(cursor>1440)throw new Error('調整後行程超過當天午夜');return Object.assign({},t,{start})});
  ordered.splice(first,last-first+1,...updated);return ordered;
}
function writePlannerDay_(ss, day) {
  const json = JSON.stringify(day);
  if (json.length > 45000) throw new Error('當天資料過大，請縮短備註');
  const sheet = plannerSheet_(ss, 'PlannerDays', ['日期', '時間表 JSON', '更新時間']);
  const rows = plannerRows_(ss, 'PlannerDays');
  const index = rows.findIndex(r => plannerDate_(r[0]) === day.date);
  const target = index < 0 ? rows.length + 2 : index + 2;
  if (index < 0) sheet.getRange(target, 1).setNumberFormat('@');
  const updated = [day.date, json, new Date()];
  sheet.getRange(target, 1, 1, 3).setValues([updated]);
  // Refresh the invocation snapshot after a successful write; no second sheet read.
  if (plannerRowCache_) {
    const next = rows.slice();
    if (index < 0) next.push(updated); else next[index] = updated;
    plannerRowCache_.set('PlannerDays', next);
  }

}
function parsePlannerImport_(text) {
  let raw = plannerText_(text, 45000, true);
  if (raw.startsWith('```')) raw = raw.replace(/^```(?:json)?\s*\n?/i, '').replace(/\n?```\s*$/, '');
  let doc;
  try { doc = JSON.parse(raw); } catch (_) { throw new Error('請貼上完整 JSON 排程，可包含 ```json 外框；不要貼一般文字或截圖。'); }
  if (!doc || Array.isArray(doc) || typeof doc !== 'object' || !Array.isArray(doc.tasks)) throw new Error('排程需要 date、revision 與 tasks 清單');
  if (!Number.isInteger(doc.revision) || doc.revision < 0) throw new Error('缺少有效 revision，請先複製目前進度給 GPT');
  return doc;
}
function taskTitleKey_(title) { return String(title || '').replace(/\s+/g, '').toLowerCase(); }
function buildPlannerImport_(day, goals, p) {
  const doc = parsePlannerImport_(p.text);
  if (plannerDate_(doc.date) !== day.date) throw new Error('匯入日期與目前查看日期不同，請先切換日期');
  if (doc.revision !== day.revision) throw new Error('時間表已更新，請重新複製最新進度給 GPT；已完成狀態不會被覆蓋。');
  if (doc.tasks.length > 100) throw new Error('每日最多 100 項任務');
  const incoming = [], edits = [], seen = new Set(), warnings = [];
  const completed = day.tasks.filter(t => t.done);
  doc.tasks.forEach((raw, index) => {
    if (!raw || typeof raw !== 'object' || Array.isArray(raw)) throw new Error('任務格式錯誤');
    let existing = null;
    if (raw.id) {
      existing = day.tasks.find(t => t.id === raw.id);
      if (!existing) throw new Error('找不到任務 ID，請保留原 ID，新任務請省略 id：' + raw.id);
    } else {
      const matches = day.tasks.filter(t => taskTitleKey_(t.title) === taskTitleKey_(raw.title));
      if (matches.length > 1) throw new Error('有多個同名任務，請使用原 ID：' + raw.title);
      if (matches.length === 1) { existing = matches[0]; warnings.push('已依同名任務連回原 ID：' + existing.title); }
    }
    if (existing) {
      if (seen.has(existing.id)) throw new Error('同一任務被重複匯入：' + existing.title);
      seen.add(existing.id);
      if (existing.done) { warnings.push('保留已完成紀錄，忽略匯入修改：' + existing.title); return; }
    }
    if (raw.done !== undefined && typeof raw.done !== 'boolean') throw new Error('完成狀態 done 必須是 true 或 false');
    const normalized = validatePlannerTasks_([{
      id: existing ? existing.id : undefined, title: raw.title, start: raw.start, duration: raw.duration,
      slot: raw.slot || (existing && existing.slot) || 'anytime', note: raw.note || '', goalId: raw.goalId || '', done: raw.done === true
    }], goals, true)[0];
    incoming.push(normalized); edits.push({ index, task: normalized, isNew: !existing });
  });
  const missing = day.tasks.filter(t => !t.done && !seen.has(t.id));
  const removed = missing;
  const tasks = validatePlannerTasks_(completed.concat(incoming), goals, true);
  const unscheduled = [];
  const next = Object.assign({}, day, { tasks, request: plannerText_(doc.request || '', 2000, false), unscheduled: unscheduled.map(t => plannerText_(t, 300, true)) });
  return { day: next, completedCount: completed.length, edits, missing, removed, warnings, conflicts: plannerConflicts_(tasks) };
}
function plannerDispatch_(ss, operation, p) {
  p = p || {};
  if (operation === 'upgradeHistory') {
    const offset = Number.isInteger(p.offset) && p.offset >= 0 ? p.offset : 0;
    const filterDate = p.historyDate ? plannerDate_(p.historyDate) : '';
    const records = upgradeHistory_(ss, {date:filterDate});
    return { records: records.slice(offset, offset + 50), nextOffset: offset + 50 < records.length ? offset + 50 : null };
  }
  if (operation === 'upgradeCalendar') return upgradeCalendar_(ss, p.month);
  if (operation === 'createUpgradeRule') return createUpgradeRule_(ss, p);
  if (operation === 'renameUpgradeRule') return manageUpgradeRule_(ss,p,false);
  if (operation === 'deleteUpgradeRule') return manageUpgradeRule_(ss,p,true);
  if (operation === 'createReward') return createReward_(ss, p);
  if (operation === 'updateReward') return manageReward_(ss,p,false);
  if (operation === 'deleteReward') return manageReward_(ss,p,true);
  const date = plannerDate_(p.date || Utilities.formatDate(new Date(), PLANNER_TZ, 'yyyy-MM-dd'));
  const day = readPlannerDay_(ss, date);
  if (operation === 'upgradeAction') return saveUpgradeAction_(ss, day, p, reconcileUpgradeScores_(ss));
  const goals = readPlannerGoals_(ss);
  const upgradeProgress = ['context','settleDay'].includes(operation) ? reconcileUpgradeScores_(ss) : null;
  if (operation === 'context') return { today: Utilities.formatDate(new Date(), PLANNER_TZ, 'yyyy-MM-dd'), now: Utilities.formatDate(new Date(), PLANNER_TZ, 'HH:mm'), timezone: PLANNER_TZ, day, goals, upgradeProgress, upgradeRules: readUpgradeRules_(ss), recentUpgradeRecords: recentUpgradeRecords_(ss), rewards: readRewards_(ss), activeGoals: goals.filter(g => g.start <= date && g.end >= date) };
  if (operation === 'settleDay') return settlePlannerDay_(ss, day, goals, p, upgradeProgress);
  if (operation === 'previewImport' || operation === 'import') {
    const preview = buildPlannerImport_(day, goals, p);
    if (operation === 'previewImport') return preview;
    if (preview.conflicts.length) throw new Error('仍有時間重疊，尚未儲存：' + preview.conflicts.join('；'));
    const missingScores = applyCompletionScores_(day, preview.day, goals, readUpgradeRules_(ss));
    preview.day.revision++;
    writePlannerDay_(ss, preview.day);
    const scoreResult = completionScoreResult_(ss, day, preview.day);
    return Object.assign({ day: preview.day, message: missingScores.length ? '已儲存；部分任務缺少時長或計分規則：' + missingScores.join('、') : '已匯入並儲存到 Google Sheets；已完成紀錄保留。' }, scoreResult);
  }
  if (operation === 'goal') {
    const previous = goals.find(g => g.id === p.id);
    if (p.id && !previous) throw new Error('目標不存在');
    if (previous && p.revision !== previous.revision) throw new Error('目標已變更，請重新讀取');
    const goal = { id: previous ? previous.id : Utilities.getUuid(), start: plannerDate_(p.start), end: plannerDate_(p.end), title: plannerText_(p.title, 300, true), dailyMinutes: p.dailyMinutes, revision: (previous ? previous.revision : 0) + 1 };
    const category = Object.prototype.hasOwnProperty.call(p, 'upgradeCategory') ? p.upgradeCategory : (previous && previous.upgradeCategory) || '';
    if (typeof category !== 'string' || category.length > 60) throw new Error('任務分類格式錯誤');
    if (category && !readUpgradeRules_(ss).some(r => r.category === category && ['hour','count'].includes(r.unit))) throw new Error('找不到可計分的任務分類');
    goal.upgradeCategory = category;
    if (goal.end < goal.start || !Number.isInteger(goal.dailyMinutes) || goal.dailyMinutes < 1 || goal.dailyMinutes > 1440) throw new Error('目標日期或每日時長無效');
    const sheet = plannerSheet_(ss, 'PlannerGoals', ['ID', '目標 JSON']);
    const index = sheet.getDataRange().getValues().findIndex((r, i) => i > 0 && r[0] === goal.id);
    sheet.getRange(index < 0 ? sheet.getLastRow() + 1 : index + 1, 1, 1, 2).setValues([[goal.id, JSON.stringify(goal)]]);
    invalidatePlannerRows_('PlannerGoals');
    return { goal, message: '目標已儲存，請重新複製目前進度給 GPT。' };
  }
  if(operation==='reorderTasks'&&day.reorderReceipt&&day.reorderReceipt.id===p.requestId){
    if(day.reorderReceipt.signature!==JSON.stringify(p.moves))throw new Error('調整內容已變更，請重新送出');
    return {day,message:'順序已儲存，不會重複調整。'};
  }
  if (p.revision !== day.revision) throw new Error('時間表已更新，請重新整理後再操作。');
  const beforeChanges = JSON.parse(JSON.stringify(day));
  if (operation === 'reorderTasks') {
    if(typeof p.requestId!=='string'||!/^[a-zA-Z0-9-]{8,100}$/.test(p.requestId))throw new Error('調整識別碼無效');
    if(!Array.isArray(p.moves)||!p.moves.length||p.moves.length>500)throw new Error('調整清單無效');
    p.moves.forEach(move=>{day.tasks=reorderPlannerTasks_(day.tasks,move)});
    day.reorderReceipt={id:p.requestId,signature:JSON.stringify(p.moves)};
  } else if (operation === 'completeTasks') {
    if (!Array.isArray(p.changes) || !p.changes.length || p.changes.length > 100) throw new Error('完成狀態清單無效');
    const seen = new Set();
    p.changes.forEach(change => {
      if (!change || typeof change.done !== 'boolean' || seen.has(change.id)) throw new Error('完成狀態格式錯誤');
      const task = day.tasks.find(t => t.id === change.id);
      if (!task) throw new Error('任務不存在，請重新整理');
      seen.add(change.id); task.done = change.done;
    });
  } else if (operation === 'createTask') {
    const task = validatePlannerTasks_([Object.assign({}, p.task, { id: Utilities.getUuid(), done: false })], goals)[0];
    day.tasks.push(task);
  } else if (operation === 'task') {
    const index = day.tasks.findIndex(t => t.id === p.id);
    if (index < 0) throw new Error('任務不存在');
    if (p.remove === true) day.tasks.splice(index, 1);
    else {
      const old = day.tasks[index], patch = p.task || {};
      if (patch.done !== undefined && typeof patch.done !== 'boolean') throw new Error('完成狀態格式錯誤');
      const next = Object.assign({}, old);
      ['title', 'start', 'duration', 'slot', 'note', 'goalId', 'done'].forEach(key => { if (Object.prototype.hasOwnProperty.call(patch, key)) next[key] = patch[key]; });
      day.tasks[index] = next;
    }
  } else throw new Error('不支援的操作');
  day.tasks = validatePlannerTasks_(day.tasks, goals);
  const missingScores = applyCompletionScores_(beforeChanges, day, goals, readUpgradeRules_(ss));
  day.revision++;
  writePlannerDay_(ss, day);
  const scoreResult = completionScoreResult_(ss, beforeChanges, day);
  return Object.assign({ day, message: missingScores.length ? '已儲存；部分任務缺少時長或計分規則：' + missingScores.join('、') : '已儲存到 Google Sheets' }, scoreResult);
}
function plannerWeb(operation, payload) {
  const ss = ownerSpreadsheet_(), lock = LockService.getScriptLock();
  lock.waitLock(10000);
  plannerRowCache_ = new Map();
  try { return plannerDispatch_(ss, operation, payload); } finally { plannerRowCache_ = null; lock.releaseLock(); }
}
// 舊外部接口停用；複製貼上不需要金鑰或其他服務。
function doPost() { return ContentService.createTextOutput(JSON.stringify({ ok: false, error: '外部串接已停用，請登入計劃表網頁貼上匯入。' })).setMimeType(ContentService.MimeType.JSON); }
