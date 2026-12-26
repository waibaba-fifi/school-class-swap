/**
 * 📅 全校課表與調代課管理系統 - 後端核心 (流程自動化更新版)
 */
const CONFIG = {
  // ... (保留原本所有的 sheetDB, sheetTeacher 等 CONFIG 內容)
  sheetDB: "排課資料庫",
  sheetTeacher: "教師課表",
  elasticTeacherSheets: ["彈性師表", "彈性師表1"],
  sheetEmail: "Email對照表",
  sheetWeeks: "週次對照表",
  sheetSub: "代課紀錄表",
  sheetSwap: "調課紀錄表",
  DAYS: ["一", "二", "三", "四", "五"],
  // 非第八節、但仍須依單雙週輪替的課程。
  singleDoubleRules: [],
  // 🎯 新增流程控制常量
  STATUS_PENDING: "待受邀人確認",
  STATUS_DONE: "教師皆確認可出單",
  STATUS_FAIL: "不成立",
  STATUS_ADMIN: "可出單"
};

/**
 * 🎯 整理後的後端確認流程 (僅保留必要部分)
 */

// 1. 網頁入口
// 排程執行 getUrl() 可能回傳另一個部署；對外連結固定使用已發布網址。
function confirmationWebAppUrl_() {
  return PropertiesService.getScriptProperties().getProperty('WEB_APP_URL') || ScriptApp.getService().getUrl();
}
function doGet(e) {
  if (e && e.parameter && e.parameter.printTicket) return redeemPrintTicket_(e.parameter.printTicket);
  if (e && e.parameter && e.parameter.autoPrintKey) return HtmlService.createHtmlOutput('舊列印連結已停用，請使用辦公室自動列印程式。');

  if (e && e.parameter.action && e.parameter.serial) {
    const serial = e.parameter.serial;
    const action = e.parameter.action;
    const token = e.parameter.token;
    if (!['accept','decline'].includes(action) || !/^(SUB|SWP)\d+$/.test(serial)) return HtmlService.createHtmlOutput('無效的確認連結');

    const checkRes = getDocumentStatus_(serial);
    if (checkRes.error || !isValidConfirmationToken_(checkRes, token)) {
      return HtmlService.createHtmlOutput("⚠️ 安全性驗證失敗");
    }

    // 🎯 新增：嚴格驗證登入者是否為「受邀教師」
    const currentUserEmail = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
    const row = checkRes.rowData; // 👈 這裡宣告一次就好
    const invitedTeacherName = row[3]; // 代課(subTeacher)或調課(teacherB)的受邀人都在索引 3 (D欄)
    const invitedTeacherEmails = confirmationEmails_(row);
    
    if (!isInvitedTeacherEmail_(invitedTeacherEmails, currentUserEmail)) {
      // 🎯 組合當下的完整網址 (包含 action, serial, token)，讓老師切換帳號後能自動跳回來
      const currentUrl = confirmationWebAppUrl_() + "?action=" + action + "&serial=" + encodeURIComponent(serial) + "&token=" + encodeURIComponent(token);
      const switchUrl = "https://accounts.google.com/AccountChooser?continue=" + encodeURIComponent(currentUrl);
      const missingAccount = !currentUserEmail;
      const title = missingAccount ? '尚未讀到 Google 帳號' : '目前帳號不是受邀教師';
      const explanation = missingAccount
        ? '目前無法取得您的登入帳號，因此還不能確認身分；這不代表您沒有受邀。'
        : '目前登入帳號：<strong style="overflow-wrap:anywhere;">' + htmlEscape_(currentUserEmail) + '</strong><br>這個帳號不是本單的受邀帳號，請切換到收到確認信的學校帳號。';
      
      const deniedHtml = `
        <!DOCTYPE html>
        <html>
          <head>
            <base target="_top">
            <meta name="viewport" content="width=device-width, initial-scale=1">
          </head>
          <body style="margin:0; background:#f8fafc;">
            <div style="display:flex; flex-direction:column; align-items:center; justify-content:center; min-height:100vh; box-sizing:border-box; font-family:sans-serif; text-align:center; padding:16px;">
              <div style="background:white; padding:24px; border-radius:15px; box-shadow:0 10px 25px rgba(0,0,0,0.1); max-width:500px; width:100%; box-sizing:border-box;">
                <h2 style="color:#1e293b; margin-bottom:10px;">${title}</h2>
                <p style="color:#64748b; font-size:16px; line-height:1.6;">
                  ${explanation}
                </p>
                <ol style="text-align:left; padding-left:22px; line-height:1.8; color:#334155;">
                  <li>按下方「選擇／切換 Google 帳號」。</li>
                  <li>選擇收到確認信的學校帳號。若未列出，請選「使用其他帳戶」登入。</li>
                  <li>切換後會嘗試返回這筆確認單；若沒有返回，請重新開啟原信的確認連結。</li>
                </ol>
                <a href="${htmlEscape_(switchUrl)}" style="background:#2563eb; color:white; text-decoration:none; padding:15px 30px; border-radius:8px; font-weight:bold; display:inline-block; transition:background 0.2s;">
                  選擇／切換 Google 帳號
                </a>
                <p style="text-align:left; color:#64748b; font-size:14px; line-height:1.7;">若仍無法確認：請複製原信的確認連結，在 Safari 或 Chrome 開啟，並確認瀏覽器已登入學校帳號。若問題持續，請將此畫面截圖與單號 ${htmlEscape_(serial)} 提供給教學組。</p>
              </div>
            </div>
          </body>
        </html>
      `;
      return HtmlService.createHtmlOutput(deniedHtml).setTitle(title).addMetaTag('viewport', 'width=device-width, initial-scale=1');
    }

    // 若已處理，顯示完結畫面
    if (checkRes.status !== CONFIG.STATUS_PENDING) {
      return HtmlService.createHtmlOutput(`
        <div style="font-family:sans-serif; text-align:center; padding:50px; color:#475569;">
          <h2>單據 ${serial} 已處理</h2>
          <p>目前的狀態為：<b>${htmlEscape_(checkRes.status)}</b></p>
          <p>您可以直接關閉此視窗。</p>
        </div>
      `);
    }

    // 解析顯示資訊... (⚠️ 原本重複的 const row 已經刪除)
    const isSwap = serial.startsWith("SWP");
    let infoHtml = ""; 
    
    if (!isSwap) {
      infoHtml = `<div style="background:#f0fdf4; border:1px solid #bbf7d0; padding:15px; border-radius:8px; text-align:left;">
          <div><b>🗓️ 日期：</b> ${htmlEscape_(row[7])}</div>
          <div><b>⏰ 節次：</b> ${formatTimeDisplay_(row[8])}</div>
          <div><b>🏫 班級：</b> ${htmlEscape_(row[5])} ${htmlEscape_(row[6])}</div>
          <div><b>👤 申請老師：</b> ${htmlEscape_(row[2])}</div>
        </div>`;
    } else {
      infoHtml = `<div style="background:#eff6ff; border:1px solid #bfdbfe; padding:15px; border-radius:8px; text-align:left;">
          <div style="margin-bottom:8px; border-bottom:1px dashed #3b82f6; padding-bottom:8px;"><b>🏫 班級：</b> ${htmlEscape_(row[5])}</div>
          <div><span style="color:#3b82f6; font-weight:bold;">[您的課節]</span><br>${htmlEscape_(row[9])} (${formatTimeDisplay_(row[10])}) - ${htmlEscape_(row[11])}</div>
          <div style="text-align:center; color:#64748b; margin:5px 0;"> ⬇️ 互調 ⬇️ </div>
          <div><span style="color:#1e40af; font-weight:bold;">[對方的課節]</span><br>${htmlEscape_(row[6])} (${formatTimeDisplay_(row[7])}) - ${htmlEscape_(row[8])}</div>
        </div>`;
    }

    if (typeof triangleMeta_ === 'function' && triangleMeta_(row)) infoHtml = trianglePlanHtml_(triangleMeta_(row), row[5]);
    const actionText = (action === "accept") ? "同意並確認" : "拒絕此申請";
    const btnColor = (action === "accept") ? "#22c55e" : "#ef4444";

    // 回傳包含精確 ID 控制的 HTML
    const html = `
      <!DOCTYPE html>
      <html>
        <head>
          <base target="_top">
          <meta name="viewport" content="width=device-width, initial-scale=1">
          <style>
            body { font-family: sans-serif; background-color: #f1f5f9; margin: 0; display: flex; justify-content: center; align-items: center; min-height: 100vh; }
            .card { background: white; padding: 30px; border-radius: 15px; max-width: 400px; width: 90%; box-shadow: 0 10px 15px rgba(0,0,0,0.1); text-align: center; }
            .btn { background: ${btnColor}; color: white; padding: 16px; border: none; border-radius: 8px; font-size: 18px; cursor: pointer; width: 100%; font-weight: bold; }
            .spinner { border: 3px solid #f3f3f3; border-top: 3px solid #3498db; border-radius: 50%; width: 20px; height: 20px; animation: spin 1s linear infinite; display: inline-block; vertical-align: middle; margin-right: 8px; }
            @keyframes spin { 0% { transform: rotate(0deg); } 100% { transform: rotate(360deg); } }
          </style>
        </head>
        <body>
          <div class="card">
            <div id="contentBlock">
              <h2 style="margin-top:0; color:#1e293b;">調代課確認</h2>
              <p>單號：<b>${serial}</b></p>
              <div style="font-size: 20px; font-weight: bold; color: ${btnColor}; margin-bottom:20px;">${actionText}</div>
              <div style="margin-bottom:20px;">${infoHtml}</div>
              <button class="btn" id="mainBtn" onclick="runServer()">確定執行</button>
            </div>
            <div id="statusMsg" style="display:none; padding:20px 0;">
              <h2 id="finalTitle"></h2>
              <p id="finalText" style="color:#475569;"></p>
              <br>
              <p style="color:#94a3b8; font-size:12px;" id="closeHint"></p>
              
            </div>
          </div>
          <script>
            function runServer() {
              const btn = document.getElementById('mainBtn');
              btn.disabled = true;
              btn.innerHTML = '<span class="spinner"></span> 處理中...';
              
              google.script.run
                .withSuccessHandler(function(res) {
                  document.getElementById('contentBlock').style.display = 'none';
                  document.getElementById('statusMsg').style.display = 'block';
                  if (res.success) {
                    document.getElementById('finalTitle').innerHTML = '✅ 操作成功';
                    document.getElementById('finalTitle').style.color = '#22c55e';
                    document.getElementById('finalText').textContent = res.message || '回覆已記錄，並已發信通知相關人員。可直接關閉視窗';
                  } else {
                    document.getElementById('finalTitle').innerHTML = '❌ 處理失敗';
                    document.getElementById('finalTitle').style.color = '#ef4444';
                    document.getElementById('finalText').textContent = res.error;
                  }
                })
                .handleTeacherAdjustment(${scriptValue_(action)}, ${scriptValue_(serial)}, ${scriptValue_(token)});
            }
          </script>
        </body>
      </html>
    `;
    return HtmlService.createHtmlOutput(html).setTitle("調代課確認系統");
  }

  // 進入主程式網頁
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('調代課系統')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// 2. 核心邏輯處理 (原 handleTeacherResponse_v2)
function isInvitedTeacherEmail_(invitedEmails, email) {
  const normalized = String(email || "").trim().toLowerCase();
  return Boolean(normalized) && String(invitedEmails || "").split(",").some(value => value.trim().toLowerCase() === normalized);
}

function handleTeacherAdjustment(action, serial, token) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    if (!["accept", "decline"].includes(action)) throw new Error("不支援的確認操作");
    const check = getDocumentStatus_(serial);
    if (check.error || !isValidConfirmationToken_(check, token)) throw new Error("驗證失敗");
    if (check.status !== CONFIG.STATUS_PENDING) throw new Error("單據已處理");

    // 🎯 新增：後端再次驗證執行者身分 (雙重防護)
    const currentUserEmail = Session.getActiveUser().getEmail().toLowerCase();
    const invitedTeacherName = check.rowData[3];
    const invitedTeacherEmails = confirmationEmails_(check.rowData);
    if (!isInvitedTeacherEmail_(invitedTeacherEmails, currentUserEmail)) {
      throw new Error("權限不足：您不是此單據的受邀教師，無法執行操作。");
    }
    if (typeof triangleMeta_ === 'function' && triangleMeta_(check.rowData)) return confirmTriangle_(action, check, currentUserEmail);

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const isSwap = serial.startsWith("SWP");
    const sheet = ss.getSheetByName(isSwap ? CONFIG.sheetSwap : CONFIG.sheetSub);
    const data = sheet.getDataRange().getDisplayValues();
    
    let rowIndex = -1;
    for (let i = 1; i < data.length; i++) {
      if (data[i][1] === serial) { rowIndex = i + 1; break; }
    }

    const groupMeta = adjustmentGroupMeta_(check.rowData);
    const subMeta = !isSwap && check.rowData[17] ? JSON.parse(check.rowData[17]) : null;
    const teacherAEmail = groupMeta ? groupMeta.people.map(p => p.email).join(',')
      : subMeta && 'applicantEmail' in subMeta ? subMeta.applicantEmail : getEmailByName_(check.rowData[2]);

    if (action === "accept") {
      // 在同一把寫入鎖內重建課表，避免先後接受的待確認申請互相衝突。
      const authResult = getSystemInitData_();
      if (authResult.error || !authResult.user) throw new Error(authResult.msg || "無法確認登入身分");
      const row = check.rowData;
      const adjustment = isSwap
        ? { teacherA: row[2], teacherB: row[3], cls: row[5], dateA: row[6], timeA: row[7], subA: row[8], dateB: row[9], timeB: row[10], subB: row[11], sourceSerial: getAdjustmentSourceSerial_(row) }
        : { leaveTeacher: row[2], subTeacher: row[3], cls: row[5], subject: row[6], date: row[7], timeKey: row[8], sourceSerial: getAdjustmentSourceSerial_(row) };
      adjustment.groupMeta = groupMeta;
      validateAdjustmentSchedule_(ss, authResult, adjustment, isSwap, serial);
      if (groupMeta) {
        const person = groupMeta.people.find(p => p.email === currentUserEmail);
        if (!person) throw new Error('您不是本次調課的確認人');
        person.accepted = true;
        sheet.getRange(rowIndex, 18).setValue(JSON.stringify(groupMeta));
        if (!groupMeta.people.every(p => p.accepted)) {
          SpreadsheetApp.flush();
          return {success:true, message:'您的同意已記錄，仍待其他授課教師確認；課表尚未異動。'};
        }
      }
      sheet.getRange(rowIndex, isSwap ? 13 : 11).setValue(CONFIG.STATUS_DONE);
      SpreadsheetApp.flush();
      if (teacherAEmail) sendResultEmail_(true, serial, teacherAEmail, data[rowIndex-1]);
      sendGoogleChatNotification_(
        buildGoogleChatAdjustmentSummary_(data[rowIndex - 1], CONFIG.STATUS_DONE)
      );
      return { success: true };
    } else {
      sheet.getRange(rowIndex, isSwap ? 13 : 11).setValue(CONFIG.STATUS_FAIL);
      sheet.getRange(rowIndex, isSwap ? 14 : 12).setValue("受邀教師已拒絕");
      SpreadsheetApp.flush();
      if (teacherAEmail) sendResultEmail_(false, serial, teacherAEmail, data[rowIndex-1]);
      return { success: true };
    }
  } catch (e) {
    return { success: false, error: e.message };
  } finally {
    lock.releaseLock();
  }
}



/**
 * 🎯 輔助函式：快速查詢單據目前狀態
 */
function getDocumentStatus_(serial) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const isSwap = serial.startsWith("SWP");
    const sheet = ss.getSheetByName(isSwap ? CONFIG.sheetSwap : CONFIG.sheetSub);
    if (!sheet) return { error: "找不到紀錄表" };

    const data = sheet.getDataRange().getDisplayValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][1] === serial) {
        return { 
          status: data[i][isSwap ? 12 : 10].trim(), // 🎯 加入 trim() 避免空格干擾
          rowData: data[i],
          confirmationToken: String(data[i][isSwap ? 14 : 12] || "").trim()
        };
      }
    }
    return { error: "找不到單號" };
  } catch (e) {
    return { error: e.message };
  }
}

function isValidConfirmationToken_(documentStatus, providedToken) {
  const storedToken = String(documentStatus.confirmationToken || "").trim();
  const provided = String(providedToken || "").trim();
  if (storedToken) return provided === storedToken;
  return Boolean(provided) && provided === PropertiesService.getScriptProperties().getProperty('APP_TOKEN');
}



/**
 * 🎯 修改後的 getSystemInitData_：除了 baseData，也回傳該老師的全量異動
 */
/**
 * 🎯 強化版身分驗證：限定網域與名單校核
 */
function getSystemInitData_() {
  const email = Session.getActiveUser().getEmail();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // 1. 網域檢查
  if (!schoolAccountAllowed_(email)) {
    return { 
      error: "DOMAIN_WRONG", 
      email: email, 
      msg: "請切換至學校提供的 Google 帳號" 
    };
  }

  // 2. 名單校核 (Email對照表)
  const emailData = ss.getSheetByName(CONFIG.sheetEmail).getDataRange().getDisplayValues();
  let user = null;
  for (let i = 1; i < emailData.length; i++) {
    if (emailData[i][1].toLowerCase() === email.toLowerCase()) {
      user = { 
        email: email, 
        name: emailData[i][0], 
        role: emailData[i][2], 
        isAdmin: (emailData[i][2] === "管理員"), 
        isStaff: (emailData[i][2] === "行政") 
      };
      break;
    }
  }

  // 3. 如果 Email 正確但不在名單內
  if (!user) {
    return { 
      error: "NOT_IN_LIST", 
      email: email, 
      msg: "您的帳號不在授權名單內，請聯繫教學組確認權限。" 
    };
  }

  // --- 原有的週次與資料抓取邏輯 (保持不變) ---
  const timezone = ss.getSpreadsheetTimeZone();
let checkDate = new Date();
let day = checkDate.getDay(); // 0是週日，6是週六
if (day === 6) checkDate.setDate(checkDate.getDate() + 2); // 遇週六跳至下週一
if (day === 0) checkDate.setDate(checkDate.getDate() + 1); // 遇週日跳至下週一
const todayStr = Utilities.formatDate(checkDate, timezone, "yyyy/MM/dd");
  const weekData = ss.getSheetByName(CONFIG.sheetWeeks).getDataRange().getDisplayValues();
  let initialWeekIndex = 0;
  const weeks = weekData.slice(1).map((r, i) => {
    let weekDates = r.slice(1);
    let validDates = weekDates.filter(d => d.trim() !== "");
    let dateRange = validDates.length > 0 ? `${validDates[0]} - ${validDates[validDates.length-1]}` : "";
    if (weekDates.includes(todayStr)) initialWeekIndex = i;
    return { index: i, label: `第 ${r[0]} 週`, range: dateRange, dates: weekDates };
  });

  const baseData = getAllInitData_();
  return {
    user, 
    weeks, 
    teacherList: Object.keys(baseData.teacherSchedules),
    initialWeekIndex,
    baseData,
    todayStr 
  };
}

/**
 * 🎯 修改後的 getWeeklyDynamicData：回傳本週紀錄(供課表覆蓋) + 全量紀錄(供右側摘要)
 */
function getWeeklyDynamicData(weekIdx) {
  const user = requireSchoolUser_();
  if (!Number.isInteger(weekIdx) || weekIdx < 0) throw new Error('無效週次');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const weekNum = weekIdx + 1;
  const weekRow = ss.getSheetByName(CONFIG.sheetWeeks).getDataRange().getDisplayValues()[weekNum];
  if (!weekRow) throw new Error('無效週次');
  const weekDates = weekRow.slice(1); 

  // 1. 全量讀取異動資料 (不篩選週次，給右側清單用)
  const allSubData = publicAdjustmentRows_(ss.getSheetByName(CONFIG.sheetSub).getDataRange().getDisplayValues().slice(1), false, user);
  const allSwapData = publicAdjustmentRows_(ss.getSheetByName(CONFIG.sheetSwap).getDataRange().getDisplayValues().slice(1), true, user);

  // 2. 篩選出本週資料 (給左側課表覆蓋用)
  const weeklySub = allSubData.filter(r => weekDates.includes(r[7]));
  const weeklySwap = allSwapData.filter(r => weekDates.includes(r[6]) || weekDates.includes(r[9]));

  return { 
    weekDates, 
    weeklyChanges: { allSub: weeklySub, allSwap: weeklySwap }, // 給課表用的本週紀錄
    fullChanges: { allSub: allSubData, allSwap: allSwapData } // 🎯 給右側摘要用的全量紀錄
  };
}

const ADJUSTMENT_SOURCE_INDEX = 15; // P 欄：來源單號
const ADJUSTMENT_CREATED_INDEX = 16; // Q 欄：建立時間

function getAdjustmentSourceSerial_(row) {
  return String((row || [])[ADJUSTMENT_SOURCE_INDEX] || "").trim();
}

function buildAdjustmentDepthMap_(allSubRows, allSwapRows) {
  const parentBySerial = {};
  [].concat(allSubRows || [], allSwapRows || []).forEach(row => {
    const serial = String((row || [])[1] || "").trim();
    if (serial) { const m=row[17]?JSON.parse(row[17]):null; parentBySerial[serial] = m?.kind==='triangle' && serial===m.serials[0] && m.sourceSerials?.length ? m.sourceSerials : [getAdjustmentSourceSerial_(row)].filter(Boolean); }
  });

  const cache = {};
  const resolveDepth = (serial, visiting) => {
    if (Object.prototype.hasOwnProperty.call(cache, serial)) return cache[serial];
    const parent = parentBySerial[serial];
    if (!parent?.length) return (cache[serial] = 0);
    if (visiting[serial]) return (cache[serial] = 1); // 防止異常循環資料卡死
    visiting[serial] = true;
    const parentDepth = Math.max(...parent.map(p=>Object.prototype.hasOwnProperty.call(parentBySerial,p)?resolveDepth(p,visiting):0));
    delete visiting[serial];
    return (cache[serial] = parentDepth + 1);
  };

  Object.keys(parentBySerial).forEach(serial => resolveDepth(serial, {}));
  return cache;
}

function getOrderedWeeklyAdjustments_(allSubRows, allSwapRows, weekDates) {
  if (typeof triangleRowsVisible_ === 'function') allSwapRows = triangleRowsVisible_(allSwapRows);
  const depthMap = buildAdjustmentDepthMap_(allSubRows, allSwapRows);
  const validStatus = status => String(status || "").includes("出單");
  // 待確認或已拒絕的子單不能覆蓋現行課表，否則轉派被拒後會無法重新送件。
  const weeklySub = (allSubRows || []).filter(row => weekDates.includes(row[7]) && validStatus(row[10]));
  const weeklySwap = (allSwapRows || []).filter(row => {
    const m=typeof triangleMeta_==='function'?triangleMeta_(row):null;
    return validStatus(row[12]) && (m?m.lessons.some(l=>weekDates.includes(l.date)):(weekDates.includes(row[6]) || weekDates.includes(row[9])));
  });
  const toEntry = (kind, row, index) => {
    const serial = String(row[1] || "").trim();
    return {
      kind,
      row,
      index,
      serial,
      sourceSerial: getAdjustmentSourceSerial_(row),
      createdAt: String(row[ADJUSTMENT_CREATED_INDEX] || "").trim(),
      depth: depthMap[serial] || 0
    };
  };

  const swapEntries = weeklySwap.map((row, index) => toEntry("swap", row, index));
  const subEntries = weeklySub.map((row, index) => toEntry("sub", row, index));
  const rootSwaps = swapEntries.filter(entry => !entry.sourceSerial);
  const rootSubs = subEntries.filter(entry => !entry.sourceSerial);
  const chained = swapEntries.concat(subEntries).filter(entry => entry.sourceSerial);
  chained.sort((a, b) =>
    a.depth - b.depth ||
    a.createdAt.localeCompare(b.createdAt) ||
    a.serial.localeCompare(b.serial) ||
    a.index - b.index
  );
  return { weeklySub, weeklySwap, rootSwaps, rootSubs, chained };
}

function getIntegratedWeeklySchedule_(tName, weekIdx, initDataOverride, allSubOverride, allSwapOverride, weekDatesOverride) {
  const initData = initDataOverride || getAllInitData_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const weekNum = weekIdx + 1;
  const weekDates = weekDatesOverride || ss.getSheetByName(CONFIG.sheetWeeks).getDataRange().getDisplayValues()[weekNum].slice(1);
  const isEvenWeek = (weekNum % 2 === 0);

  const allSubRows = allSubOverride || ss.getSheetByName(CONFIG.sheetSub).getDataRange().getDisplayValues().slice(1);
  const allSwapRows = allSwapOverride || ss.getSheetByName(CONFIG.sheetSwap).getDataRange().getDisplayValues().slice(1);
  const orderedAdjustments = getOrderedWeeklyAdjustments_(allSubRows, allSwapRows, weekDates);
  const allSub = orderedAdjustments.weeklySub;
  const allSwap = orderedAdjustments.weeklySwap;

  let schedule = JSON.parse(JSON.stringify(initData.teacherSchedules[tName] || {}));
  // 🎓 1. 空白日期隱藏 與 2. 高三畢業動態隱藏
  const GRAD_DATE = new Date("2027-06-01").getTime();
  const days = ["一", "二", "三", "四", "五"];
  days.forEach((d, i) => {
    // 🎯 如果該天沒有日期，直接清空整天課表
    if (!weekDates[i] || weekDates[i].trim() === "") {
      for (let p = 1; p <= 8; p++) delete schedule[d + p];
      return;
    }
    
    let curDate = new Date(weekDates[i].replace(/\//g, "-")).getTime();
    if (curDate >= GRAD_DATE) {
      for (let p = 1; p <= 8; p++) {
        let k = d + p;
        if (schedule[k] && schedule[k].cls) {
          let clsStr = String(schedule[k].cls).trim();
          if (clsStr.startsWith("3") || (d === "四" && p <= 4 && clsStr.length > 3)) {
            delete schedule[k];
          }
        }
      }
    }
  });
  for (let key in schedule) {
    let item = schedule[key];
    const isEighthPeriod = String(key).endsWith("8");
    const specialAssignment = getTeacherSingleDoubleAssignment_(tName, key, isEvenWeek);
    const specialRule = specialAssignment ? specialAssignment.rule : null;

    if (isEighthPeriod) {
       item.tag = '<span class="attr-tag tag-blue">輔導</span>';
       item.rawAttr = "輔導"; // 🎯 修正：傳遞純文字
    }

    if (specialAssignment) {
      if (!specialRule) {
        delete schedule[key];
        continue;
      }
      item.sub = getSingleDoubleValue_(specialRule.subject, isEvenWeek);
      item.cls = specialRule.cls;
    }

    if (isEighthPeriod && (item.sub.includes("單") || item.sub.includes("雙"))) {
      let parsed = parseSingleDouble_(item.sub, item.cls, isEvenWeek);
      if (parsed) {
        item.sub = parsed.sub;
        item.cls = parsed.cls;
      } else {
        delete schedule[key];
      }
    }
  }

  for (let sName in initData.elasticData.teacher) {
    let list = initData.elasticData.teacher[sName][tName] || [];
    list.forEach(item => {
      if (String(item.w).replace(/[^\d]/g,'') === String(weekNum)) {
        let val = item.val ? String(item.val).trim() : "";
        if (val !== "" && val !== "0") {
          schedule[item.d + item.p] = { sub: "彈性學習", cls: val, tag: '<span class="attr-tag tag-green">實支</span>', rawAttr: "實支", isElastic: true, rawP: item.rawP };
        } else {
          if (schedule[item.d + item.p] && (schedule[item.d + item.p].sub.includes("彈性") || schedule[item.d + item.p].sub.includes("輪流"))) {
            delete schedule[item.d + item.p];
          }
        }
      }
    });
  }

// 🎯 取得目前查詢老師的拆解陣列
  let tNameList = String(tName).split(/[&/]/).map(n => n.trim());
  const applyScheduleChange = (timeKey, change, depth, forceSameDepth) => {
    const current = schedule[timeKey];
    const currentDepth = current && Number.isFinite(current.adjustmentDepth) ? current.adjustmentDepth : -1;
    if (depth < currentDepth) return;
    // 同一層的大量調課以調入優先；更深一層的轉派／再調課則可覆蓋父層調入。
    if (!forceSameDepth && depth === currentDepth && change.type === 'swap_out' && current && current.type === 'in') return;
    schedule[timeKey] = Object.assign({}, change, { adjustmentDepth: depth });
  };

  const applySwapRow = entry => {
    const row = entry.row;
    const triangle=typeof triangleMeta_==='function'?triangleMeta_(row):null;
    if(triangle){
      if(row[1]!==triangle.serials[0])return;
      triangle.lessons.forEach((l,i)=>{if(!tNameList.some(n=>(l.members||String(l.teacher).split(/[&/]/).map(x=>x.trim())).includes(n)))return;const to=triangle.lessons[(i+1)%3],meta={sourceSerial:triangle.serials[1],sourceKind:'swap'};
        if(weekDates.includes(l.date))applyScheduleChange(l.time,{...meta,sub:l.sub,cls:row[5],type:'swap_out',rawAttr:'調出',tag:'<span class="attr-tag tag-gray">調出</span>'},entry.depth+1,false);
        if(weekDates.includes(to.date))applyScheduleChange(to.time,{...meta,sub:l.sub,cls:row[5],type:'in',rawAttr:l.attrs?.[tName] ?? l.rawAttr ?? '',tag:'<span class="attr-tag tag-green">調入</span>'},entry.depth+1,false);
      });return;
    }
    let tA = row[2], tB = row[3], cls = row[5], dateA = row[6], perA = row[7], subA = row[8], dateB = row[9], perB = row[10], subB = row[11];
    let tAList = String(tA).split(/[&/]/).map(n => n.trim());
    let tBList = String(tB).split(/[&/]/).map(n => n.trim());
    const meta = { sourceSerial: entry.serial, sourceKind: "swap" };
    const group = adjustmentGroupMeta_(row);

    if (tNameList.some(n => tAList.includes(n))) {
      if (weekDates.includes(dateA)) applyScheduleChange(perA, Object.assign({ sub: subA, cls, tag: '<span class="attr-tag tag-gray">調出</span>', rawAttr: "調出", type: 'swap_out' }, meta), entry.depth, false);
      if (weekDates.includes(dateB)) applyScheduleChange(perB, Object.assign({ sub: subA, cls, tag: '<span class="attr-tag tag-green">調入</span>', rawAttr: group?.attrsA?.[tName] ?? "調入", type: 'in' }, meta), entry.depth, false);
    }
    if (tNameList.some(n => tBList.includes(n))) {
      if (weekDates.includes(dateB)) applyScheduleChange(perB, Object.assign({ sub: subB, cls, tag: '<span class="attr-tag tag-gray">調出</span>', rawAttr: "調出", type: 'swap_out' }, meta), entry.depth, false);
      if (weekDates.includes(dateA)) applyScheduleChange(perA, Object.assign({ sub: subB, cls, tag: '<span class="attr-tag tag-green">調入</span>', rawAttr: group?.attrsB?.[tName] ?? "調入", type: 'in' }, meta), entry.depth, false);
    }
  };

  const applySubRow = entry => {
    const row = entry.row;
    let leaveT = row[2], subT = row[3], cls = row[5], subName = row[6], date = row[7], timeKey = row[8];
    let leaveTList = String(leaveT).split(/[&/]/).map(n => n.trim());
    let subTList = String(subT).split(/[&/]/).map(n => n.trim());
    const saved = row[17] ? JSON.parse(row[17]) : null;
    const originalAttr = saved?.kind === 'subAttributes' && saved.version === 1 && typeof saved.originalAttr === 'string' ? saved.originalAttr : '代課';
    const meta = { sourceSerial: entry.serial, sourceKind: "sub", subFee: row[9] || '' };

    if (tNameList.some(n => leaveTList.includes(n))) {
      applyScheduleChange(timeKey, Object.assign({ sub: subName, cls, tag: '<span class="attr-tag tag-red">請假</span>', rawAttr: "請假", type: 'sub_out' }, meta), entry.depth, true);
    }
    if (tNameList.some(n => subTList.includes(n))) {
      applyScheduleChange(timeKey, Object.assign({ sub: subName, cls, tag: '<span class="attr-tag tag-green">代課</span>', rawAttr: originalAttr, type: 'in' }, meta), entry.depth, true);
    }
  };

  // 相容既有資料：根層維持「先調課、再代課」；有來源單號者依鏈結深度與時間套用。
  orderedAdjustments.rootSwaps.forEach(applySwapRow);
  orderedAdjustments.rootSubs.forEach(applySubRow);
  orderedAdjustments.chained.forEach(entry => entry.kind === "swap" ? applySwapRow(entry) : applySubRow(entry));

  return { schedule, weekDates, baseData: initData, weeklyChanges: { allSub, allSwap } };
}

function getSingleDoubleRule_(cls, timeKey) {
  const normalizedClass = String(cls || "").trim();
  return CONFIG.singleDoubleRules.find(rule => rule.cls === normalizedClass && rule.timeKey === String(timeKey)) || null;
}

function getTeacherSingleDoubleAssignment_(tName, timeKey, isEven) {
  const teacherNames = String(tName || "").split(/[&/]/).map(name => name.trim()).filter(Boolean);
  const participatingRules = CONFIG.singleDoubleRules.filter(rule =>
    rule.timeKey === String(timeKey) &&
    (teacherNames.includes(rule.oddTeacher) || teacherNames.includes(rule.evenTeacher))
  );
  if (!participatingRules.length) return null;

  const activeRule = participatingRules.find(rule =>
    teacherNames.includes(isEven ? rule.evenTeacher : rule.oddTeacher)
  ) || null;
  return { rule: activeRule };
}

function getSingleDoubleValue_(rawValue, isEven) {
  const value = String(rawValue || "").trim();
  if (!value) return null;

  if (value.includes("/")) {
    const parts = value.split("/").map(part => part.trim());
    const selected = isEven ? parts[1] : parts[0];
    if (!selected) return null;

    // 例如「彈性學習-單化/雙生」的雙週仍保留共同前綴「彈性學習-」。
    const sharedPrefixMatch = parts[0].match(/^(.*?)單/);
    const sharedPrefix = sharedPrefixMatch ? sharedPrefixMatch[1] : "";
    const selectedWithPrefix = isEven && sharedPrefix && selected.startsWith("雙")
      ? sharedPrefix + selected
      : selected;
    return selectedWithPrefix.replace(/[單雙]/g, "").trim();
  }

  const regex = isEven ? /雙([^單雙\s/]+)/ : /單([^單雙\s/]+)/;
  const match = value.match(regex);
  return match ? match[1].trim() : null;
}

function parseSingleDouble_(rawSub, rawCls, isEven) {
  let tSub = getSingleDoubleValue_(rawSub, isEven);
  let tCls = getSingleDoubleValue_(rawCls, isEven);
  if (!tSub && !tCls) return null;
  if (!tSub) tSub = String(rawSub || "").replace(/[單雙]/g, "");
  if (!tCls) tCls = String(rawCls || "").replace(/[單雙]/g, "");
  return { sub: tSub, cls: tCls };
}

function getAllInitData_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const getSafe = (n, isT = false) => {
    let s = ss.getSheetByName(n); if (!s) return [];
    return isT ? s.getDataRange().getDisplayValues() : s.getDataRange().getDisplayValues().slice(1);
  };
  const dbData = getSafe(CONFIG.sheetDB), tData = getSafe(CONFIG.sheetTeacher, true), emailData = getSafe(CONFIG.sheetEmail, true);
  let elasticData = { class: {}, teacher: {} };
  CONFIG.elasticTeacherSheets.forEach(s => { let m = fetchElasticSheet_(ss.getSheetByName(s)); if(m) elasticData.teacher[s] = m; });
  let teacherSchedules = {};
  let teacherSubjectMap = {}; // 🎯 新增：儲存老師所屬科目 (A欄)
  // 以 Email 對照表的有效信箱判斷「可媒合教師」。
  // 教室可保留在教師課表供查詢，但不會被誤列為代／調課對象。
  let matchableTeacherNames = {};
  let emailTeacherDirectory = buildTeacherEmailDirectory_(emailData);
  for (let i = 2; i < tData.length; i++) {
    let tSubject = String(tData[i][0]).trim(); // 🎯 抓取 A 欄 (科目)
    let tName = String(tData[i][1]).trim(); if (!tName) continue;
    teacherSubjectMap[tName] = tSubject;
    teacherSchedules[tName] = {};
    for (let d = 0; d < 5; d++) {
      for (let p = 1; p <= 8; p++) {
        let sub = String(tData[i][2+(d*16)+((p-1)*2)]).trim();
        let cls = String(tData[i][2+(d*16)+((p-1)*2)+1]).trim();
        let attr = String(tData[i][82+(d*8)+(p-1)] || "").trim();
        if (sub && !["N", "n", "0", "", "(會議)"].includes(sub)) {
           // 🎯 修正：基礎課表同時存 HTML 標籤與純文字屬性
           teacherSchedules[tName][CONFIG.DAYS[d]+p] = { sub, cls, tag: createAttrTag_(attr), rawAttr: attr };
        }
      }
    }
  }
  // 原本有教師課表者維持可媒合；沒有課務者只要在 Email 對照表勾選「可協助代課」亦可加入。
  Object.keys(emailTeacherDirectory).forEach(name => {
    const entry = emailTeacherDirectory[name];
    if (teacherSchedules[name] || entry.canSubstitute) matchableTeacherNames[name] = true;
    if (entry.canSubstitute && !teacherSchedules[name]) {
      teacherSchedules[name] = {};
      teacherSubjectMap[name] = entry.role === "實習教師" ? "實習教師" : "可協助代課";
    }
  });
  let classData = {};
  dbData.forEach(r => {
    let c = r[0].trim(), d = r[1], p = r[2], s = r[3];
    if (!classData[c]) classData[c] = { schedule: {} };
    classData[c].schedule[d+p] = `${s}<br><small>${r[4]}</small>`;
  });
  return {
    classData,
    teacherSchedules,
    elasticData,
    teacherSubjectMap,
    matchableTeacherNames,
    emailTeacherDirectory,
    singleDoubleRules: CONFIG.singleDoubleRules
  };
}

function fetchElasticSheet_(sheet) {
  if (!sheet) return null;
  const data = sheet.getDataRange().getDisplayValues();
  const headers = data[0].map(h => h.trim());
  let sheetMap = {};
  for (let col = 3; col < data[0].length; col++) {
    let name = headers[col]; if (!name) continue;
    let list = [], curW = "", curD = "";
    for (let row = 1; row < data.length; row++) {
      if (data[row][0] !== "") curW = data[row][0];
      if (data[row][1] !== "") curD = data[row][1];
      let dayKey = curD.slice(-1), periodKey = data[row][2].replace(/[^\d]/g, ""); 
      list.push({ w: curW, d: dayKey, p: periodKey, rawP: data[row][2], val: data[row][col].trim() });
    }
    // 同一教師可能分別列在高一、高二欄；空白表示該欄沒課，不能蓋掉另一欄的課。
    const merged = new Map((sheetMap[name] || []).map(item => [[item.w, item.d, item.p].join('|'), item]));
    list.forEach(item => {
      const key = [item.w, item.d, item.p].join('|');
      if (!merged.has(key) || (item.val !== '' && item.val !== '0')) merged.set(key, item);
    });
    sheetMap[name] = Array.from(merged.values());
  }
  return sheetMap;
}

function createAttrTag_(attr) {
  if (!attr) return "";
  let c = attr.includes("實支") ? "tag-green" : (attr.includes("輔導") ? "tag-blue" : "tag-red");
  return `<span class="attr-tag ${c}">${htmlEscape_(attr)}</span>`;
}

/**
 * 🎯 修改後的 processAdjustment：提交後自動發信
 */
function processAdjustment(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    for (const field of ['reason','note','subFee']) {
      if (data[field] != null && (typeof data[field] !== 'string' || data[field].length > 1000 || /^[=+@]/.test(data[field].trim()))) throw new Error('申請欄位格式不正確');
    }
    const authResult = getSystemInitData_();
    if (authResult.error || !authResult.user) {
      throw new Error(authResult.msg || "無法確認登入身分，請重新登入後再試。");
    }
    const userAuth = authResult.user;
    const isSwap = (data.mode === 'swap');
    validateAdjustmentSubmitter_(userAuth, data, isSwap);
    const sheetName = isSwap ? CONFIG.sheetSwap : CONFIG.sheetSub;
    const sheet = ss.getSheetByName(sheetName);
    const lock = LockService.getScriptLock();
    let lockAcquired = false;
    let serial;
    let rowData;
    let confirmationToken;

    // 找空白列、產生單號與寫入必須是同一個不可分割操作。
    try {
      lock.waitLock(30000);
      lockAcquired = true;

      if (isSwap) prepareGroupSwap_(ss, authResult, data);
      else {
        const base = authResult.baseData;
        const invitee = base.emailTeacherDirectory[data.subTeacher];
        if (data.leaveTeacher === data.subTeacher || base.matchableTeacherNames[data.subTeacher] !== true
            || !invitee || invitee.ambiguous || !(invitee.canSubstitute || ['教師','實習教師','管理員'].includes(invitee.role))
            || !invitee.email.toLowerCase().endsWith('@' + userAuth.email.split('@')[1].toLowerCase())) {
          throw new Error('請選擇有有效學校帳號的可代課教師');
        }
        data.inviteeEmail = invitee.email.toLowerCase();
        const applicant = base.emailTeacherDirectory[data.leaveTeacher];
        data.applicantEmail = userAuth.isAdmin ? (applicant && !applicant.ambiguous ? applicant.email : '') : userAuth.email;
      }
      validateAdjustmentSchedule_(ss, authResult, data, isSwap);
      if (!isSwap) {
        const alternateFee = /兼課|輔導|實支/.test(data.originalAttr) ? '學校移撥' : '公費代課';
        if (!['自費代課', alternateFee].includes(data.subFee)) throw new Error('鐘點費類別與原課屬性不符');
      }
      if (data.sourceSerial && !/^(SUB|SWP)\d+$/.test(data.sourceSerial)) throw new Error('來源單號格式不正確');

      const bValues = sheet.getRange("B:B").getValues();
      let nextRow = bValues.length + 1;
      for (let i = 1; i < bValues.length; i++) {
        if (bValues[i][0] === "") {
          nextRow = i + 1;
          break;
        }
      }
      if (nextRow > bValues.length) sheet.insertRowsAfter(bValues.length, 1);

      serial = getNextSerial_(isSwap ? '調課' : '代課');
      if (isSwap && userAuth.isAdmin) data.groupMeta.adminApprovedBy = userAuth.name;
      const status = userAuth.isAdmin ? CONFIG.STATUS_ADMIN
        : (isSwap && data.groupMeta.people.every(p => p.accepted) ? CONFIG.STATUS_DONE : CONFIG.STATUS_PENDING);
      confirmationToken = Utilities.getUuid().replace(/-/g, "");
      const sourceSerial = String(data.sourceSerial || "").trim();
      const createdAt = new Date().toISOString();

      rowData = !isSwap
        ? ["FALSE", serial, data.leaveTeacher, data.subTeacher, data.reason, data.cls, data.subject, data.date, data.timeKey, data.subFee, status, data.note, confirmationToken, "", "", sourceSerial, createdAt]
        : ["FALSE", serial, data.teacherA, data.teacherB, data.reason, data.cls, data.dateA, data.timeA, data.subA, data.dateB, data.timeB, data.subB, status, data.note, confirmationToken, sourceSerial, createdAt];

      if (isSwap) rowData.push(JSON.stringify(data.groupMeta));
      else rowData.push(JSON.stringify({kind:'subAttributes',version:1,originalAttr:data.originalAttr,
        applicantEmail:data.applicantEmail,inviteeEmail:data.inviteeEmail}));
      if (sheet.getMaxColumns() < rowData.length) sheet.insertColumnsAfter(sheet.getMaxColumns(), rowData.length - sheet.getMaxColumns());
      sheet.getRange(nextRow, 1, 1, rowData.length).setValues([rowData]);
      SpreadsheetApp.flush();
    } finally {
      if (lockAcquired) lock.releaseLock();
    }

    // 寄信與通知在鎖定區之外執行，避免阻塞其他教師送件。
    if (userAuth.isAdmin) {
      sendAdminDirectEmail_(data, serial);
      sendGoogleChatNotification_(buildGoogleChatAdjustmentSummary_(rowData, CONFIG.STATUS_ADMIN));
    } else if (isSwap) {
      data.groupMeta.people.filter(p => !p.accepted).forEach(p => sendInviteEmail_(data, serial, p.email, p.name, confirmationToken));
      if (rowData[12] === CONFIG.STATUS_DONE) {
        sendResultEmail_(true, serial, data.groupMeta.people.map(p => p.email).join(','), rowData);
        sendGoogleChatNotification_(buildGoogleChatAdjustmentSummary_(rowData, CONFIG.STATUS_DONE));
      }
    } else {
      // 一般教師提交：寄邀請信給 B
      const teacherBName = isSwap ? data.teacherB : data.subTeacher;
      const teacherBEmail = data.inviteeEmail;
      if (teacherBEmail) {
         sendInviteEmail_(data, serial, teacherBEmail, teacherBName, confirmationToken);
      }
    }

    try { processPendingReminders_(serial); } catch (e) { console.error('待確認提醒檢查失敗：'+e.message); }
    return { success: true, serial: serial };
  } catch (e) { return { success: false, error: e.message }; }
}

/**
 * 後端送件授權：教師限本人、行政禁止送件、管理員可代辦。
 */
function validateAdjustmentSubmitter_(user, data, isSwap) {
  if (user.isAdmin || user.role === "管理員") return true;

  if (user.role === "行政") {
    throw new Error("行政人員無法提出調代課申請。");
  }
  if (!["教師", "實習教師"].includes(user.role)) {
    throw new Error("目前身分沒有提出調代課申請的權限。");
  }

  const applicantName = String(isSwap ? data.teacherA : data.leaveTeacher).trim();
  const loginName = String(user.name || "").trim();
  if (!loginName || applicantName !== loginName) {
    throw new Error("身分驗證失敗：一般教師只能替自己提出調代課申請。");
  }
  return true;
}

/**
 * 寫入前重新核對日期、節次、原課程與受邀教師空堂狀態。
 */
function validateAdjustmentSchedule_(ss, authResult, data, isSwap, ignoreSerial) {
  if (isSwap && data.groupMeta) return validateGroupSwap_(ss, authResult, data, ignoreSerial);
  const allSub = ss.getSheetByName(CONFIG.sheetSub).getDataRange().getDisplayValues().slice(1);
  const allSwap = ss.getSheetByName(CONFIG.sheetSwap).getDataRange().getDisplayValues().slice(1);
  const initData = authResult.baseData;

  if (!isSwap) {
    const weekIdx = validateDateAndPeriod_(authResult.weeks, data.date, data.timeKey);
    const weekDates = authResult.weeks[weekIdx].dates;
    const leaveSchedule = getIntegratedWeeklySchedule_(data.leaveTeacher, weekIdx, initData, allSub, allSwap, weekDates).schedule;
    const subSchedule = getIntegratedWeeklySchedule_(data.subTeacher, weekIdx, initData, allSub, allSwap, weekDates).schedule;
    const original = leaveSchedule[data.timeKey];
    // 新申請保留教師時段，避免併班拆送或重複申請；舊有重疊邀請仍可先確認一筆，
    // 其餘邀請由下方實際課表檢查擋下，避免舊單彼此鎖死。
    const pendingSubs = ignoreSerial ? [] : allSub;
    assertNoPendingReservation_(pendingSubs, allSwap, data.leaveTeacher, data.date, data.timeKey, ignoreSerial);
    assertNoPendingReservation_(pendingSubs, allSwap, data.subTeacher, data.date, data.timeKey, ignoreSerial);

    validateOriginalLesson_(original, data.cls, data.subject, "請假教師", data.sourceSerial);
    data.sourceSerial = original.type === 'in' ? original.sourceSerial : '';
    // 從後端重建的原課取得屬性，不信任前端傳入值；空字串也是有效屬性。
    data.originalAttr = original.rawAttr ?? '';
    if (!isScheduleSlotAvailable_(subSchedule[data.timeKey])) {
      throw new Error("受邀教師在該日期節次已有課務或其他異動，請重新選擇。");
    }
    return true;
  }

  const weekIdxA = validateDateAndPeriod_(authResult.weeks, data.dateA, data.timeA);
  const weekIdxB = validateDateAndPeriod_(authResult.weeks, data.dateB, data.timeB);
  const weekDatesA = authResult.weeks[weekIdxA].dates;
  const weekDatesB = authResult.weeks[weekIdxB].dates;
  const scheduleAWeekA = getIntegratedWeeklySchedule_(data.teacherA, weekIdxA, initData, allSub, allSwap, weekDatesA).schedule;
  const scheduleAWeekB = weekIdxA === weekIdxB
    ? scheduleAWeekA
    : getIntegratedWeeklySchedule_(data.teacherA, weekIdxB, initData, allSub, allSwap, weekDatesB).schedule;
  const scheduleBWeekB = getIntegratedWeeklySchedule_(data.teacherB, weekIdxB, initData, allSub, allSwap, weekDatesB).schedule;
  const scheduleBWeekA = weekIdxA === weekIdxB
    ? scheduleBWeekB
    : getIntegratedWeeklySchedule_(data.teacherB, weekIdxA, initData, allSub, allSwap, weekDatesA).schedule;

  validateOriginalLesson_(scheduleAWeekA[data.timeA], data.cls, data.subA, "申請教師", data.sourceSerial);
  validateOriginalLesson_(scheduleBWeekB[data.timeB], data.cls, data.subB, "受邀教師");

  if (!isScheduleSlotAvailable_(scheduleAWeekB[data.timeB])) {
    throw new Error("申請教師在調入節次已有課務或其他異動，請重新選擇。");
  }
  if (!isScheduleSlotAvailable_(scheduleBWeekA[data.timeA])) {
    throw new Error("受邀教師在調入節次已有課務或其他異動，請重新選擇。");
  }
  return true;
}

function validateDateAndPeriod_(weeks, dateValue, periodValue) {
  const date = String(dateValue || "").trim();
  const period = String(periodValue || "").trim();
  if (!/^[一二三四五][1-8]$/.test(period)) {
    throw new Error("節次格式不正確，請重新選擇日期與節次。");
  }

  const weekIdx = weeks.findIndex(week => (week.dates || []).includes(date));
  if (weekIdx < 0) {
    throw new Error("日期不在目前週次對照表中，請重新選擇。");
  }

  const dayIndex = weeks[weekIdx].dates.indexOf(date);
  if (CONFIG.DAYS[dayIndex] !== period.charAt(0)) {
    throw new Error("日期與星期節次不一致，請重新選擇。");
  }
  return weekIdx;
}

function validateOriginalLesson_(lesson, className, subject, label, sourceSerial) {
  const expectedSource = String(sourceSerial || "").trim();
  const isMatchingIncoming = lesson && lesson.type === "in" && expectedSource && String(lesson.sourceSerial || "").trim() === expectedSource;
  if (!lesson || (lesson.type && !isMatchingIncoming)) {
    throw new Error(label + "在該日期節次沒有可供調代課的原課程。");
  }
  if (String(lesson.cls || "").trim() !== String(className || "").trim()) {
    throw new Error(label + "的班級資料已變更，請重新載入課表。");
  }
  if (subject && String(lesson.sub || "").trim() !== String(subject).trim()) {
    throw new Error(label + "的科目資料已變更，請重新載入課表。");
  }
}

function isScheduleSlotAvailable_(lesson) {
  return !lesson || lesson.type === "swap_out";
}

function getNextSerial_(type) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const prefix = (type === '代課') ? "SUB" : "SWP";
  const sheet = ss.getSheetByName(type === '代課' ? CONFIG.sheetSub : CONFIG.sheetSwap);
  const bValues = sheet.getRange("B:B").getValues();
  
  let maxNum = 1000; // 🎯 預設從 1000 開始，第一筆會是 1001
  
  // 掃描整欄，找出目前最大的序號
  for (let i = 1; i < bValues.length; i++) {
    let val = String(bValues[i][0]).trim();
    if (val.startsWith(prefix)) {
      let num = parseInt(val.replace(prefix, ""), 10);
      if (!isNaN(num) && num > maxNum) {
        maxNum = num;
      }
    }
  }
  
  return prefix + (maxNum + 1);
}



/**
 * 🎯 輔助函式：將 timeKey (例如 "五4") 轉換為更易讀的格式 (例如 "週五 第4節")
 */
function formatTimeDisplay_(timeKey) {
  if (!timeKey || timeKey.length < 2) return timeKey;
  const day = timeKey[0];
  const period = timeKey.slice(1);
  return `週${day} 第${period}節`;
}

/**
 * 🎯 輔助函式：發送初始邀請信
 */
function sendInviteEmail_(data, serial, email, name, confirmationToken) {
  data = escapedFields_(data);
  const isSwap = (data.mode === 'swap');
  const webUrl = confirmationWebAppUrl_();
  const acceptUrl = `${webUrl}?action=accept&serial=${serial}&token=${encodeURIComponent(confirmationToken)}`;
  const declineUrl = `${webUrl}?action=decline&serial=${serial}&token=${encodeURIComponent(confirmationToken)}`;

  let body = "";
  if (!isSwap) {
    // --- 代課信件模板 ---
    body = `
      <div style="font-family: 'Microsoft JhengHei', sans-serif; line-height: 1.6; color: #333;">
        <h3 style="color: #2c3e50;">【代課申請確認通知】</h3>
        您好，<b>${data.leaveTeacher}</b> 教師向您提出一項 [代課] 申請：<br><br>
        <b>日期：</b> ${data.date}<br>
        <b>節次：</b> ${formatTimeDisplay_(data.timeKey)}<br>
        <b>班級科目：</b> ${data.cls} ${data.subject}<br><br>
        ✅ 系統初步核對：您該時段為 [空堂]。<br><br>
        <p><b>[ 您是否同意此項代課？ ]</b></p>
        <a href="${acceptUrl}" style="background:#22c55e; color:white; padding:12px 25px; text-decoration:none; border-radius:5px; display: inline-block; font-weight: bold; margin-bottom: 10px;">Ｏ 我同意並送交確認至教學組</a><br>
        <a href="${declineUrl}" style="background:#ef4444; color:white; padding:12px 25px; text-decoration:none; border-radius:5px; display: inline-block; font-weight: bold;">Ｘ 我不同意/有困難</a>
        <p style="color: #888; font-size: 13px; margin-top: 25px;">(此為系統自動發送，請勿直接回覆，若有代課疑問請洽申請教師)</p>
      </div>
    `;
  } else {
    // --- 調課信件模板 ---
    body = `
      <div style="font-family: 'Microsoft JhengHei', sans-serif; line-height: 1.6; color: #333;">
        <h3 style="color: #2c3e50;">【調課申請確認通知】</h3>
        您好，<b>${data.teacherA}</b> 教師向您提出一項 [調課] 申請：<br><br>
        <div style="background-color: #f8f9fa; padding: 15px; border-left: 5px solid #3b82f6;">
          <div><b>${data.teacherA}</b>：${data.cls} ${data.subA}<br>${data.dateA} ${formatTimeDisplay_(data.timeA)} → ${data.dateB} ${formatTimeDisplay_(data.timeB)}</div>
          <div><b>${data.teacherB}</b>：${data.cls} ${data.subB}<br>${data.dateB} ${formatTimeDisplay_(data.timeB)} → ${data.dateA} ${formatTimeDisplay_(data.timeA)}</div>
        </div>
        <br>
        <b>整組互調：</b>${data.teacherA}（${data.dateA} ${formatTimeDisplay_(data.timeA)}） ↔ ${data.teacherB}（${data.dateB} ${formatTimeDisplay_(data.timeB)}）<br>所有授課教師確認後才成立；鐘點費屬性不變。<br><br>
        <p><b>[ 您是否同意此項調課？ ]</b></p>
        <a href="${acceptUrl}" style="background:#3b82f6; color:white; padding:12px 25px; text-decoration:none; border-radius:5px; display: inline-block; font-weight: bold; margin-bottom: 10px;">Ｏ 我同意並送交確認至教學組</a><br>
        <a href="${declineUrl}" style="background:#6b7280; color:white; padding:12px 25px; text-decoration:none; border-radius:5px; display: inline-block; font-weight: bold;">Ｘ 我不同意/有困難</a>
        <p style="color: #888; font-size: 13px; margin-top: 25px;">(此為系統自動發送，請勿直接回覆，若有調課疑問請洽申請教師)</p>
      </div>
    `;
  }

  MailApp.sendEmail({
    to: email,
    subject: `【調代課申請】${name} 教師請確認一項調課／代課申請 (${serial})`,
    htmlBody: body
  });
}

/**
 * 🎯 輔助函式：發送結果通知信給老師 A (申請人)
 */
/**
 * 🎯 修正版：發送結果通知信給老師 A (請假教師)
 * 根據代課或調課類型產出詳盡的對照內容
 */
function sendResultEmail_(isAccepted, serial, email, rowData) {
  rowData = rowData.map(htmlEscape_);
  const isSwap = serial.startsWith("SWP");
  let detailsHtml = "";
  let subjectStr = "";

  // --- 1. 根據類型解析資料與產出主旨資訊 ---
  if (!isSwap) {
    // 代課(Sub)索引: [2]請假人A, [3]代課人B, [5]班級, [6]科目, [7]日期, [8]節次
    const nameA = rowData[2];
    const nameB = rowData[3];
    const date = rowData[7];
    const time = formatTimeDisplay_(rowData[8]);
    const cls = rowData[5];
    const sub = rowData[6];

    subjectStr = `${date} ${time} ${cls}${sub} 代課`;
    detailsHtml = `
      <b>日期：</b> ${date}<br>
      <b>節次：</b> ${time}<br>
      <b>班級科目：</b> ${cls} ${sub}<br>
      <b>代課教師：</b> ${nameB} (原授課：${nameA})
    `;
  } else {
    // 調課(Swap)索引: [2]師A, [3]師B, [5]班級, [6]日A, [7]時A, [8]科A, [9]日B, [10]時B, [11]科B
    const nameA = rowData[2];
    const nameB = rowData[3];
    const cls = rowData[5];
    const dateA = rowData[6], timeA = formatTimeDisplay_(rowData[7]), subA = rowData[8];
    const dateB = rowData[9], timeB = formatTimeDisplay_(rowData[10]), subB = rowData[11];

    subjectStr = `${dateA} ${timeA} 與 ${dateB} ${timeB} 調課`;
    detailsHtml = `
      <b>原節次：</b> ${nameA} 老師 ${dateA} ${timeA} <br>
      <b>與</b> ${nameB} 老師 ${dateB} ${timeB} <b>互調</b><br>
      <b>班級科目：</b> ${cls} ${subA} ←→ ${cls} ${subB}
    `;
  }

  // --- 2. 根據是否成立設定樣式與文字 ---
  const statusTitle = isAccepted ? "【調代課已確認】" : "【調代課不成立】";
  const themeColor = isAccepted ? "#15803d" : "#b91c1c";
  const bgColor = isAccepted ? "#f0fdf4" : "#fff1f2";
  const borderColor = isAccepted ? "#22c55e" : "#f43f5e";

  const htmlBody = `
    <div style="font-family: 'Microsoft JhengHei', sans-serif; line-height: 1.6; color: #333;">
      <h3 style="color: ${themeColor};">${isAccepted ? "✅ 您的調代課申請已獲對方同意" : "❌ 您的調代課申請已被拒絕"}</h3>
      您好，關於您發起的申請結果如下：<br><br>
      <div style="background-color: ${bgColor}; padding: 15px; border-left: 5px solid ${borderColor};">
        <b>單號：</b> ${serial}<br>
        ${detailsHtml}<br>
        <b>結果：</b> <span style="color: ${themeColor}; font-weight: bold;">${isAccepted ? "教師皆已確認" : "申請不成立"}</span>
      </div>
      
      ${isAccepted 
        ? `<p style="margin-top: 15px;">本申請已送交教學組，將由教學組<b>直接出單</b>，請依照異動後的時間準時上課。</p>` 
        : `<p style="margin-top: 15px; color: #b91c1c; font-weight: bold;">💡 提醒：受邀教師回報有困難，請您另尋其他教師調代課並重新提交申請。</p>`
      }
      
      <p style="color: #888; font-size: 13px; margin-top: 20px;">(此為系統自動發送，請勿直接回覆)</p>
    </div>
  `;

  // --- 3. 發送郵件 ---
  MailApp.sendEmail({
    to: email,
    subject: `${statusTitle} ${subjectStr} (${serial})`,
    htmlBody: htmlBody
  });
}

/**
 * 🎯 輔助函式：根據人名找 Email (支援協同教學與過濾教室名稱)
 */
function buildTeacherEmailDirectory_(rows) {
  const directory = {};
  const priority = role => ({'教師':3,'實習教師':2,'管理員':1}[role] || 0);
  rows.slice(1).forEach(r => {
    const name = String(r[0] || '').trim();
    const email = String(r[1] || '').trim();
    const role = String(r[2] || '').trim();
    if (!name || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return;
    const existing = directory[name];
    // 同名時以授課身分優先，不能讓後面的行政帳號覆蓋教師。
    if (!existing || priority(role) > priority(existing.role)) {
      directory[name] = {email,role,canSubstitute:['TRUE','是','Y','YES','1'].includes(String(r[3] || '').trim().toUpperCase())};
    } else if (priority(role) === priority(existing.role) && email.toLowerCase() !== existing.email.toLowerCase()) {
      existing.ambiguous = true;
    }
  });
  return directory;
}
function getEmailByName_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const data = ss.getSheetByName(CONFIG.sheetEmail).getDataRange().getDisplayValues();
  
  // 將 "簡正育 & 音樂教室1" 拆解成 ["簡正育", "音樂教室1"]
  let names = String(name).split(/[&/]/).map(n => n.trim());
  let emails = [];
  
  const directory = buildTeacherEmailDirectory_(data);
  for (let n of names) {
    const person = directory[n];
    if (person && ['教師','實習教師','管理員'].includes(person.role)) emails.push(person.email);
  }
  // 如果有找到信箱，用逗號串接回傳 (支援同時寄給多位老師)
  return emails.length > 0 ? [...new Set(emails)].join(",") : null;
}

/**
 * 🎯 新增：管理員直接提交時的通知信 (免確認)
 */
function sendAdminDirectEmail_(data, serial) {
  const isSwap = (data.mode === 'swap');
  
  // 找出 A 與 B 的 Email
  const nameA = isSwap ? data.teacherA : data.leaveTeacher;
  const nameB = isSwap ? data.teacherB : data.subTeacher;
  const emailA = isSwap ? getEmailByName_(nameA) : data.applicantEmail;
  const emailB = isSwap ? getEmailByName_(nameB) : data.inviteeEmail;
  data = escapedFields_(data);
  
  const subjectStr = isSwap 
    ? `${data.dateA} ${formatTimeDisplay_(data.timeA)} 與 ${data.dateB} ${formatTimeDisplay_(data.timeB)} 調課`
    : `${data.date} ${formatTimeDisplay_(data.timeKey)} ${data.cls} 代課`;

  let detailsHtml = "";
  if (!isSwap) {
    detailsHtml = `
      <b>日期：</b> ${data.date}<br>
      <b>節次：</b> ${formatTimeDisplay_(data.timeKey)}<br>
      <b>班級科目：</b> ${data.cls} ${data.subject}<br>
      <b>代課教師：</b> ${data.subTeacher} (原授課：${data.leaveTeacher})
    `;
  } else {
    detailsHtml = `
      <b>原節次：</b> ${data.teacherA} 老師${data.dateA} ${formatTimeDisplay_(data.timeA)} <br>
      <b>與</b> ${data.teacherB} 老師${data.dateB} ${formatTimeDisplay_(data.timeB)} <b>互調</b><br>
      <b>班級科目：</b> ${data.cls} ${data.subA} ←→ ${data.cls} ${data.subB} 
    `;
  }

  const htmlBody = `
    <div style="font-family: 'Microsoft JhengHei', sans-serif; line-height: 1.6; color: #333;">
      <h3 style="color: #15803d;">【調課確認通知】</h3>
      教師們好，教學組已為您們確認以下調代課：<br><br>
      <div style="background-color: #f0fdf4; padding: 15px; border-left: 5px solid #22c55e;">
        <b>單號：</b> ${serial}<br>
        ${detailsHtml}<br>
        <b>狀態：</b> <span style="color: #15803d; font-weight: bold;">教學組可出單</span>
      </div>
      <p style="color: #d97706; font-weight: bold; margin-top: 15px;">※ 本信件由教學組直接確認，僅供通知使用，無需另行點選同意。</p>
      <p style="color: #888; font-size: 13px;">(此為系統自動發送，請勿直接回覆)</p>
    </div>
  `;

  // 同時寄給 A 與 B
  const recipients = [emailA, emailB].filter(e => e).join(",");
  if (recipients) {
    MailApp.sendEmail({
      to: recipients,
      subject: `【調代課已確認】 ${subjectStr} 已確認 (${serial})`,
      htmlBody: htmlBody
    });
  }
}

/**
 * Google Chat Incoming Webhook 通知模組。
 * 通知失敗只寫入記錄，不影響調代課主要流程。
 */
function sendGoogleChatNotification_(message) {
  const properties = PropertiesService.getScriptProperties();
  const webhookUrl = properties.getProperty("GOOGLE_CHAT_WEBHOOK_URL");

  if (!webhookUrl) {
    console.warn("Google Chat 通知未設定：缺少 GOOGLE_CHAT_WEBHOOK_URL");
    return false;
  }

  const options = {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify({ text: message }),
    muteHttpExceptions: true
  };
  
  try {
    const response = UrlFetchApp.fetch(webhookUrl, options);
    const statusCode = response.getResponseCode();
    if (statusCode < 200 || statusCode >= 300) {
      console.error("Google Chat 通知失敗，HTTP 狀態碼：" + statusCode);
    }
    return statusCode >= 200 && statusCode < 300;
  } catch (e) {
    console.error("Google Chat 通知失敗：" + e.message);
    return false;
  }
}

/**
 * 產生與網頁「調代課異動摘要」一致的 Google Chat 通知。
 */
function buildGoogleChatAdjustmentSummary_(rowData, status) {
  const serial = String(rowData[1] || "").trim();
  const isSwap = serial.startsWith("SWP");
  const teacherA = String(rowData[2] || "").trim();
  const teacherB = String(rowData[3] || "").trim();
  const reason = String(rowData[4] || "").trim();
  const className = String(rowData[5] || "").trim();

  if (!isSwap) {
    const subject = String(rowData[6] || "").trim();
    const date = formatChatDate_(rowData[7]);
    const period = String(rowData[8] || "").trim();
    const fee = String(rowData[9] || "").trim();

    return [
      "🔔 *調代課異動摘要*",
      `${date} (${period})`,
      `${teacherA}→${teacherB}代課 (${className})`,
      `科目：${subject}`,
      `假別：${reason}`,
      `鐘點：${fee}`,
      `單號：${serial}`,
      `狀態：${status}`
    ].join("\n");
  }

  const dateA = formatChatDate_(rowData[6]);
  const periodA = String(rowData[7] || "").trim();
  const subjectA = String(rowData[8] || "").trim();
  const dateB = formatChatDate_(rowData[9]);
  const periodB = String(rowData[10] || "").trim();
  const subjectB = String(rowData[11] || "").trim();

  return [
    "🔔 *調代課異動摘要*",
    `${dateA} (${periodA}) ↔ ${dateB} (${periodB})`,
    `${teacherA}↔${teacherB}調課 (${className})`,
    `科目：${subjectA} ↔ ${subjectB}`,
    `假別：${reason}`,
    `單號：${serial}`,
    `狀態：${status}`
  ].join("\n");
}

function formatChatDate_(dateValue) {
  const parts = String(dateValue || "").trim().split("/");
  return parts.length === 3 ? `${parts[1]}/${parts[2]}` : String(dateValue || "");
}

function schoolAccountAllowed_(email) {
  const parts = String(email || '').trim().toLowerCase().split('@');
  if (parts.length !== 2 || !parts[0] || !parts[1]) return false;
  const domain = String(PropertiesService.getScriptProperties().getProperty('ALLOWED_DOMAIN') || '').trim().toLowerCase().replace(/^@/, '');
  return !domain || parts[1] === domain;
}
function printSchoolName_() {
  return htmlEscape_(PropertiesService.getScriptProperties().getProperty('SCHOOL_NAME') || '示範學校');
}
