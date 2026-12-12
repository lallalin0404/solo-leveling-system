const SPREADSHEET_ID = "INSERT_YOUR_GOOGLE_SHEET_ID_HERE";

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('我的時間小助理')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function getData() {
  try {
    const ss = ownerSpreadsheet_();
    const taskSheet = ss.getSheetByName("Tasks");
    const goalSheet = ss.getSheetByName("Goals");
    const taskRows = taskSheet.getDataRange().getDisplayValues();
    const goalRows = goalSheet.getDataRange().getValues();

    const now = new Date();
    const todayStr = Utilities.formatDate(now, "GMT+8", "yyyy/M/d");
    const tomorrow = new Date();
    tomorrow.setDate(tomorrow.getDate() + 1);
    const tomorrowStr = Utilities.formatDate(tomorrow, "GMT+8", "yyyy/M/d");

    let todayTasks = { rowIdx: -1, morning: "無", afternoon: "無", evening: "無", isDone: [false, false, false] };
    let tomorrowPreview = { morning: "", afternoon: "", evening: "" };

    if (taskRows.length > 1) {
      for (let i = 1; i < taskRows.length; i++) {
        if (taskRows[i][0] === todayStr) {
          let doneStatus = [false, false, false];
          let rawF = taskRows[i][5];
          if (rawF) {
            try {
              if (rawF.indexOf('[') !== -1) {
                doneStatus = JSON.parse(rawF);
              } else {
                doneStatus = rawF.split(',').map(v => v.trim() === 'true');
              }
            } catch (err) {
              doneStatus = [false, false, false];
            }
          }
          todayTasks = {
            rowIdx: i + 1,
            morning: taskRows[i][1],
            afternoon: taskRows[i][2],
            evening: taskRows[i][3],
            isDone: doneStatus
          };
        }
        if (taskRows[i][0] === tomorrowStr) {
          tomorrowPreview = { morning: taskRows[i][1], afternoon: taskRows[i][2], evening: taskRows[i][3] };
        }
      }
    }

    let currentGoal = { range: "尚未設定", text: "點擊目標分頁設定" };
    for (let j = goalRows.length - 1; j >= 1; j--) {
      if (!goalRows[j][0]) continue;
      let start = new Date(goalRows[j][0]), end = new Date(goalRows[j][1]);
      if (now >= start && now <= end) {
        currentGoal = {
          range: (start.getMonth() + 1) + "/" + start.getDate() + " - " + (end.getMonth() + 1) + "/" + end.getDate(),
          text: goalRows[j][2]
        };
        break;
      }
    }

    return {
      todayTasks,
      tomorrowPreview,
      currentGoal,
      todayStr,
      historyTasks: taskRows.slice(1),
      historyGoals: goalSheet.getDataRange().getDisplayValues().slice(1)
    };
  } catch (e) {
    return { error: e.toString() };
  }
}

function toggleTaskDone(row, slotIdx, statusArr) {
  try {
    const rowNum = parseInt(row);
    if (isNaN(rowNum) || rowNum <= 0) return "列號錯誤";
    const ss = ownerSpreadsheet_();
    const sheet = ss.getSheetByName("Tasks");
    const val = JSON.stringify(statusArr);
    sheet.getRange(rowNum, 6).setValue(val);
    SpreadsheetApp.flush();
    return "已同步至F欄";
  } catch (e) {
    return "後端錯誤：" + e.toString();
  }
}

function saveTomorrowPlan(p) {
  const ss = ownerSpreadsheet_();
  const sheet = ss.getSheetByName("Tasks");
  const tomorrow = new Date();
  tomorrow.setDate(tomorrow.getDate() + 1);
  const tomorrowStr = Utilities.formatDate(tomorrow, "GMT+8", "yyyy/M/d");

  const rows = sheet.getDataRange().getDisplayValues();
  let foundIdx = -1;
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === tomorrowStr) { foundIdx = i + 1; break; }
  }

  if (foundIdx !== -1) {
    if (p.m) sheet.getRange(foundIdx, 2).setValue(p.m);
    if (p.a) sheet.getRange(foundIdx, 3).setValue(p.a);
    if (p.e) sheet.getRange(foundIdx, 4).setValue(p.e);
    sheet.getRange(foundIdx, 5).setValue(new Date());
    return "已更新明天的預約任務，交接成功！";
  } else {
    sheet.appendRow([tomorrowStr, p.m, p.a, p.e, new Date(), "[false,false,false]", false, ""]);
    return "交接成功！明天也要加油！";
  }
}

function relocateTask(p) {
  const ss = ownerSpreadsheet_();
  const sheet = ss.getSheetByName("Tasks");

  let cleanTask = p.task.replace(/^(早|午|晚|早上|下午|晚上|早：|午：|晚：)/, "").trim();

  // 1. 原地標記：使用 p.originSlot
  if (p.currentRowIdx && p.currentRowIdx !== -1) {
    let originCol = p.originSlot === "morning" ? 2 : p.originSlot === "afternoon" ? 3 : 4;
    let leaveText = "🌿 已請假 (" + (p.reason || "休息") + ")";
    sheet.getRange(p.currentRowIdx, originCol).setValue(leaveText);
  }

  // 2. 尋找目標日期
  let targetDate = Utilities.formatDate(new Date(p.date.replace(/-/g, '/')), "GMT+8", "yyyy/M/d");
  let rows = sheet.getDataRange().getDisplayValues();
  let foundRow = -1;

  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === targetDate) { foundRow = i + 1; break; }
  }

  // 3. 目標寫入：使用 p.slot (選單選的目標時段)
  let targetCol = p.slot === "morning" ? 2 : p.slot === "afternoon" ? 3 : 4;

  if (foundRow !== -1) {
    let oldVal = sheet.getRange(foundRow, targetCol).getValue();
    if (oldVal && oldVal !== "無" && oldVal !== "無計畫") {
      sheet.getRange(foundRow, targetCol).setValue(oldVal + " & " + cleanTask);
    } else {
      sheet.getRange(foundRow, targetCol).setValue(cleanTask);
    }
  } else {
    sheet.appendRow([targetDate, "", "", "", "", "[false,false,false]", false, ""]);
    let newFoundRow = sheet.getLastRow();
    sheet.getRange(newFoundRow, targetCol).setValue(cleanTask);
  }

  return "任務已從 " + p.originSlot + " 搬移至 " + p.date + " 的 " + p.slot;
}

function saveNewGoal(s, e, g) {
  try {
    const ss = ownerSpreadsheet_();
    const sheet = ss.getSheetByName("Goals");

    const startDate = Utilities.formatDate(new Date(s), "GMT+8", "yyyy/M/d");
    const endDate = Utilities.formatDate(new Date(e), "GMT+8", "yyyy/M/d");

    sheet.appendRow([startDate, endDate, g]);

    return "目標儲存成功！";
  } catch (err) {
    return "目標儲存失敗：" + err.toString();
  }
}
