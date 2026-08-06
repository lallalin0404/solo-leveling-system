// 1. 設定試算表 ID (已填入您提供的 ID)
const SPREADSHEET_ID = "insert googlesheet ID";

// 輔助函式：取得試算表物件
function getAppSheet() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

// 2. 啟動網頁介面
function doGet() {
  // 我們跳過後端設定 Favicon，直接由前端 HTML 處理
  var html = HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('XX獨自升級')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
  return html;
}

// 3. 取得儀表板數據
function getDashboardData() {
  const ss = getAppSheet();
  const configSheet = ss.getSheetByName('Config');
  const config = configSheet.getRange("A2:C2").getValues()[0];
  
  const rules = ss.getSheetByName('Rules').getDataRange().getValues().slice(1);
  const rewards = ss.getSheetByName('Rewards').getDataRange().getValues().slice(1);
  
  return {
    lifetimeScore: config[0] || 0,
    balance: config[1] || 0,
    level: config[2] || "E",
    rules: rules,
    rewards: rewards
  };
}

// 4. 紀錄活動並更新分數
function addActivity(activityName, points) {
  const ss = getAppSheet();
  const sheet = ss.getSheetByName('Activities');
  
  // 新增紀錄 (日期, 活動名稱, 來源, 得分)
  sheet.appendRow([new Date(), activityName, "App輸入", points]);
  
  // 觸發重新計算
  updateScores();
  return "紀錄成功！";
}

// 5. 兌換獎勵
function redeem(rewardName, cost) {
  const ss = getAppSheet();
  const sheet = ss.getSheetByName('Rewards');
  const data = sheet.getDataRange().getValues();
  
  // 尋找對應的獎勵並增加已兌換次數
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === rewardName) {
      const currentCount = Number(data[i][2]) || 0;
      sheet.getRange(i + 1, 3).setValue(currentCount + 1);
      break;
    }
  }
  
  // 觸發重新計算
  updateScores();
  return "兌換成功，好好享受！";
}

function updateScores() {
  const ss = getAppSheet();
  
  // 1. 計算總累積得分 (Lifetime Score) - 永遠不變
  const actData = ss.getSheetByName('Activities').getDataRange().getValues().slice(1);
  let lifetimeScore = 0;
  actData.forEach(row => { if(row[3]) lifetimeScore += Number(row[3]) });
  
  // 2. 計算總消耗得分
  const rewardData = ss.getSheetByName('Rewards').getDataRange().getValues().slice(1);
  let spentScore = 0;
  rewardData.forEach(row => { if(row[1] && row[2]) spentScore += (Number(row[1]) * Number(row[2])) });
  
  // 3. 計算當前可用餘額 (依然是用總分減去消耗)
  let balance = lifetimeScore - spentScore;
  
  // --- 轉生邏輯核心 ---
  const MAX_SCORE = 10000; // S級滿分門檻
  let rebirthCount = Math.floor(lifetimeScore / MAX_SCORE); // 計算轉生了幾次
  let currentCycleScore = lifetimeScore % MAX_SCORE; // 計算本輪轉生後的分數 (餘數)

  // 4. 等級邏輯 (改用本輪分數計算)
  let level = "E";
  if (currentCycleScore >= 8000) level = "A";
  else if (currentCycleScore >= 5000) level = "B";
  else if (currentCycleScore >= 3000) level = "C";
  else if (currentCycleScore >= 1000) level = "D";
  // 註：如果剛好是 10000 的倍數，會顯示 E 但轉生次數會增加
  
  // 5. 將結果存回 Config (A2:D2)
  ss.getSheetByName('Config').getRange("A2:D2").setValues([[lifetimeScore, balance, level, rebirthCount]]);
}

function getDashboardData() {
  const ss = getAppSheet();
  const config = ss.getSheetByName('Config').getRange("A2:D2").getValues()[0];
  const rules = ss.getSheetByName('Rules').getDataRange().getValues().slice(1);
  
  // --- 排序獎勵邏輯 ---
  // 1. 取得原始獎勵清單
  let rewards = ss.getSheetByName('Rewards').getDataRange().getValues().slice(1);
  
  // 2. 進行排序：依照第二欄 (索引為 1 的分數欄位) 從小到大排列
  rewards.sort((a, b) => {
    return Number(a[1]) - Number(b[1]);
  });
  
  return {
    lifetimeScore: Number(config[0]) || 0,
    balance: Number(config[1]) || 0,
    level: config[2] || "E",
    rebirth: config[3] || 0,
    rules: rules,
    rewards: rewards // 這裡傳回的就是排序過後的清單了
  };
}

// 當試算表內容被手動更動時（例如刪除紀錄），自動更新分數
function onEdit(e) {
  updateScores();
}
