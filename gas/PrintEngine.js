/**
 * 🖨️ 調代課通知單自動化產出模組 - 合併列印版
 * 功能：自動合併同一天、同一對教師、相同原因的連續節次至同一張單據
 */

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('📅 系統出單功能')
      .addSubMenu(ui.createMenu('1. 代課通知單')
          .addItem('1-1. 生成「教師聯」', 'printSubTeacher')
          .addItem('1-2. 生成「班級聯」', 'printSubClass')
          .addItem('1-3. 生成「留存聯」', 'printSubArchive'))
      .addSeparator()
      .addSubMenu(ui.createMenu('2. 調課通知單')
          .addItem('2-1. 生成「教師聯」', 'printSwapTeacher')
          .addItem('2-2. 生成「班級聯」', 'printSwapClass')
          .addItem('2-3. 生成「留存聯」', 'printSwapArchive'))
      .addSeparator()
      .addItem('🌐 開啟管理網頁', 'openWebDialog')
      .addToUi();
}

function openWebDialog() {
  const html = HtmlService.createTemplateFromFile('Index').evaluate().setWidth(1400).setHeight(900);
  SpreadsheetApp.getUi().showModalDialog(html, '全校調代課管理系統');
}

// --- 入口函數 ---
function printSubTeacher() { processForms_('sub', 'Teacher', '代課單-教師聯'); }
function printSubClass() { processForms_('sub', 'Class', '代課單-班級聯'); }
function printSubArchive() { processForms_('sub', 'Archive', '代課單-留存聯'); }

function printSwapTeacher() { processForms_('swap', 'Teacher', '調課單-教師聯'); }
function printSwapClass() { processForms_('swap', 'Class', '調課單-班級聯'); }
function printSwapArchive() { processForms_('swap', 'Archive', '調課單-留存聯'); }

function processForms_(mode, formType, documentTitle) {
  reminderAdmin_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = (mode === 'sub') ? CONFIG.sheetSub : CONFIG.sheetSwap;
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return SpreadsheetApp.getUi().alert(`找不到工作表: ${sheetName}`);
  
  const allData = sheet.getDataRange().getDisplayValues();
  const rows = typeof triangleRowsVisible_ === 'function' ? triangleRowsVisible_(allData.slice(1)) : allData.slice(1);
  // 🎯 嚴格過濾：未出單 + 有單號 + 狀態包含「出單」
  let dataToProcess = rows.filter(row => {
    const isNotPrinted = (row[0] !== 'TRUE' && row[0] !== 'true'); // A欄未打勾
    const hasSerial = row[1].trim() !== ''; // B欄有單號
    
    // 根據模式判斷狀態欄位 (代課是 K 欄 row[10]，調課是 M 欄 row[12])
    const statusStr = (mode === 'sub') ? (row[10] || "") : (row[12] || "");
    const isApproved = statusStr.includes("出單"); // 只要包含「出單」兩個字就放行
    
    return isNotPrinted && hasSerial && isApproved && (formType !== 'Class' || shouldPrintClassNotice_(row[5]));
  });

  if (dataToProcess.length === 0) return SpreadsheetApp.getUi().alert(`沒有未出單的紀錄。`);
  const trianglePrint = mode==='swap' && typeof trianglePrintBatch_==='function' ? trianglePrintBatch_(dataToProcess,formType) : {html:'',serials:[]};
  if(mode==='swap' && typeof triangleMeta_==='function')dataToProcess=dataToProcess.filter(r=>!triangleMeta_(r));

  // ============================================================
  // 🌟 新增：讀取「週次對照表」，建立快速查詢字典 (Date -> Week)
  // ============================================================
  const weekSheet = ss.getSheetByName(CONFIG.sheetWeeks);
  let dateToWeekMap = {};
  if (weekSheet) {
    const weekData = weekSheet.getDataRange().getDisplayValues();
    for (let i = 1; i < weekData.length; i++) {
      let weekNum = weekData[i][0]; // 週次 (例如 15)
      for (let j = 1; j <= 5; j++) {
        let dateStr = weekData[i][j]; // 該週的日期
        if (dateStr) dateToWeekMap[dateStr] = "W" + weekNum; // 建立對應，例如 "2026/05/18": "W15"
      }
    }
  }

  let groupedRecords =[];

  // ============================================================
  // 🎯 核心邏輯：資料分組 (Grouping)
  // ============================================================
  if (mode === 'sub') {
    let subGroups = {};
    dataToProcess.forEach(row => {
      // 🎯 改用對照表查週次！如果表裡找不到，才退回用原日期當 Key
      let weekKey = dateToWeekMap[row[7]] || row[7]; 
      
      let key = row[2] + "_" + row[3] + "_" + weekKey + "_" + row[4] + "_" + row[5];
      
      // 組合「節次 + 鐘點費」，例如 "一5" + "自費代課" => "一5自費代課"
      let periodKey = row[8] || "";
      let feeType = row[9] ? row[9].trim() : "";
      let feeDetail = periodKey + feeType;

      if (!subGroups[key]) {
        subGroups[key] = {
          serial: [row[1]], 
          leaveT: row[2], subT: row[3], reason: row[4], cls: row[5], 
          feeDetails: [feeDetail], 
          periods: {} 
        };
      } else {
        subGroups[key].serial.push(row[1]);
        subGroups[key].feeDetails.push(feeDetail);
      }
      subGroups[key].periods[row[8]] = { sub: row[6], date: row[7] }; 
    });
    
    groupedRecords = Object.values(subGroups).map(g => {
      // 過濾重複紀錄，並確保按照「星期與節次」排序
      const dayMap = {'一':1, '二':2, '三':3, '四':4, '五':5};
      let uniqueFees = Array.from(new Set(g.feeDetails)).filter(f => f);
      uniqueFees.sort((a, b) => {
        let dayA = dayMap[a.charAt(0)] || 0;
        let dayB = dayMap[b.charAt(0)] || 0;
        if (dayA !== dayB) return dayA - dayB;
        return (parseInt(a.charAt(1)) || 0) - (parseInt(b.charAt(1)) || 0);
      });
      
      g.feeStr = uniqueFees.join('、'); // 組合為 "一5自費代課、三1公費代課"
      return g;
    });
  } else {
    // 🎯 調課單分組：教師A + 教師B + 週次 + 原因 + 班級 為同一組
    let swapGroups = {};
    dataToProcess.forEach(row => {
      // 🎯 取得 A 老師原課程的日期 (row[6]) 來查對照表，決定週次
      let weekKey = dateToWeekMap[row[6]] || row[6]; 
      
      // 🎯 分組條件加入 weekKey
      let key = row[2] + "_" + row[3] + "_" + weekKey + "_" + row[4] + "_" + row[5];
      
      if (!swapGroups[key]) {
        swapGroups[key] = {
          serial:[row[1]],
          tA: row[2], tB: row[3], reason: row[4], cls: row[5],
          swapData:[] 
        };
      } else {
        swapGroups[key].serial.push(row[1]);
      }
      swapGroups[key].swapData.push({ dateA: row[6], timeA: row[7], subA: row[8], dateB: row[9], timeB: row[10], subB: row[11] });
    });
    groupedRecords = Object.values(swapGroups);
  }

  // ============================================================
  // 渲染 HTML
  // ============================================================
  let allFormsHtml = trianglePrint.html;
  groupedRecords.forEach(r => {
    if (mode === 'sub') {
      if (formType === 'Teacher') {
        allFormsHtml += generateFormHtml_(r, `教師聯 (給 ${r.leaveT} 老師)`, mode, 'Teacher');
        allFormsHtml += generateFormHtml_(r, `教師聯 (給 ${r.subT} 老師)`, mode, 'Teacher');
      } else if (formType === 'Class') {
        allFormsHtml += generateFormHtml_(r, '班級聯', mode, 'Class');
      } else {
        allFormsHtml += generateFormHtml_(r, '教學組留存聯', mode, 'Archive');
      }
    } else {
      if (formType === 'Teacher') {
        printGroupTeachers_(r.tA, r.tB).forEach(name => { allFormsHtml += generateFormHtml_(r, `教師聯 (給 ${name} 老師)`, mode, 'Teacher'); });
      } else if (formType === 'Class') {
        allFormsHtml += generateFormHtml_(r, '班級聯', mode, 'Class');
      } else {
        allFormsHtml += generateFormHtml_(r, '教學組留存聯', mode, 'Archive');
      }
    }
  });

  displayPrintableWebpage_(allFormsHtml, documentTitle);
}

function shouldPrintClassNotice_(className) {
  // 本校普通班級以三位數班號表示；併班與專科教室／跑班名稱不發班級聯。
  return /^\d{3}$/.test(String(className || '').trim());
}

function generateFormHtml_(r, linkTag, mode, formType) {
  if (formType === 'Class' && !shouldPrintClassNotice_(r.cls)) return '';
  // 併班仍是一筆、一節；僅將同一儲存格內的班級改為易讀標示。
  r = escapedFields_(Object.assign({}, r, { cls: lessonClasses_(r.cls).join('、') }));
  linkTag = htmlEscape_(linkTag);
  const isSwap = (mode === 'swap');
  const titleText = isSwap ? "調課通知單" : "代課通知單";
  const cleanReason = r.reason.split('(')[0].trim();
  const serialText = r.serial.join(', '); // 合併單號

  let tableData = {};
  if (!isSwap) {
    // 🎯 代課：讀取每節課專屬的日期與科目
    for (let timeKey in r.periods) {
      let pData = r.periods[timeKey];
      addFormTableEntry_(
        tableData,
        timeKey,
        pData.date,
        `${formatDateShort_(pData.date)}<br>${htmlEscape_(pData.sub)}<br>${r.cls}<br>${r.subT}`
      );
    }
  } else {
    // 跨週調課可能兩端都是相同的星期與節次；同一格必須累積，不能後寫覆蓋前寫。
    r.swapData.forEach(item => {
      addFormTableEntry_(
        tableData,
        item.timeA,
        item.dateA,
        `${formatDateShort_(item.dateA)}<br>${htmlEscape_(item.subB)}<br>${r.cls}<br>${r.tB}`
      );
      addFormTableEntry_(
        tableData,
        item.timeB,
        item.dateB,
        `${formatDateShort_(item.dateB)}<br>${htmlEscape_(item.subA)}<br>${r.cls}<br>${r.tA}`
      );
    });
  }
  const tableHtml = createFormTable_(tableData);

  let desc = "";
  let remarks = "";
  let infoHtml = "";

  if (isSwap) {
    infoHtml = `<span class="info-item">班級：${r.cls}</span><span class="info-item">教師：${r.tA} ↔ ${r.tB}</span>`;
    
    // 🎯 針對不同聯單，決定是否顯示真實假別
    if (formType === 'Class') {
      desc = `${r.tA}老師因請假或其他原因，與 ${r.tB}老師調課。`; // 班級聯隱藏真實原因
      remarks = `<li>請實際上課老師於教室日誌簽名。</li><li>若為調課請注意日期是否跨週。</li>`;
    } else {
      desc = `${r.tA}老師因 ${cleanReason} ，與 ${r.tB}老師調課。`; // 教師聯與留存聯保持原樣
      if (formType === 'Teacher') {
        remarks = `<li>若因請假，請請假教師完成線上請假程序。</li><li>請實際上課老師於教室日誌簽名。</li>`;
      }
    }
  } else {
    if (formType === 'Class') {
       desc = `${r.leaveT}老師因請假由 ${r.subT}老師代課。`;
    } else {
       // 🎯 顯示合併後的鐘點費 (例如：自費代課、公費代課)
       desc = `${r.leaveT}老師因 ${cleanReason}，由 ${r.subT}老師代課。鐘點費：${r.feeStr}。`;
    }
    infoHtml = `<span class="info-item">班級：${r.cls}</span><span class="info-item">教師：${r.leaveT} → ${r.subT}</span>`;
    if (formType === 'Teacher') {
      remarks = `<li>請請假教師完成線上請假程序。</li><li>請實際上課老師於教室日誌簽名。</li><li>協請請假教師確實向代課教師轉達班級情況，<br>以利代課教師了解學生特質、掌握課程調整及情緒行為處理策略。</li>`;
    } else if (formType === 'Class') {
      remarks = `<li>請實際上課老師於教室日誌簽名。</li><li>若為調課請注意日期是否跨週。</li>`;
    }
  }

  return `
  <div class="substitute-form">
    <div class="form-tag">${linkTag}</div>
    <div class="header-block">
      <h1 class="title">${printSchoolName_()}${titleText}</h1>
      <span class="lesson-code">單號：${htmlEscape_(serialText)}</span>
    </div>
    <div class="info-row">${infoHtml}</div>
    ${tableHtml}
    <div class="footer-block">
      <p class="desc">${desc}</p>
      <div class="remark-area">
        <span class="fw-bold">※ 備註：</span>
        <ol class="remark-list">${remarks}</ol>
      </div>
    </div>
    ${GLOBAL_STAMP_DATA ? '<img src="data:image/png;base64,' + GLOBAL_STAMP_DATA + '" class="stamp-img" />' : ''}
  </div>
  <div class="page-break"></div>`;
}

function formatDateShort_(dateStr) {
  if (!dateStr) return "";
  let parts = dateStr.split('/');
  return parts.length < 3 ? dateStr : parts[1] + '/' + parts[2];
}

function addFormTableEntry_(dataMap, timeKey, date, text) {
  if (!timeKey) return;
  if (!dataMap[timeKey]) dataMap[timeKey] = { entries: [] };
  const cell = dataMap[timeKey];
  const entry = { date: String(date || ""), text: String(text || "") };
  const isDuplicate = cell.entries.some(item => item.date === entry.date && item.text === entry.text);
  if (!isDuplicate) cell.entries.push(entry);
  cell.entries.sort((a, b) => a.date.localeCompare(b.date) || a.text.localeCompare(b.text));
  cell.date = cell.entries[0] ? cell.entries[0].date : "";
  cell.text = cell.entries.map(item => `<div class="schedule-entry">${item.text}</div>`).join('<div class="same-slot-separator"></div>');
}

function createFormTable_(dataMap) {
  const days = ['一', '二', '三', '四', '五'];
  let html = '<table class="schedule-table"><thead><tr><th style="width:12%">節</th>';
  days.forEach(d => {
    let dayDates = [];
    for (let key in dataMap) {
      if (!key.startsWith(d)) continue;
      const cell = dataMap[key];
      const dates = cell.entries ? cell.entries.map(item => item.date) : [cell.date];
      dates.forEach(date => { if (date && dayDates.indexOf(date) === -1) dayDates.push(date); });
    }
    dayDates.sort();
    const shortDates = dayDates.map(formatDateShort_).join('、');
    html += `<th>${shortDates}<br>${d}</th>`;
  });
  html += '</tr></thead><tbody>';
  for (let p = 1; p <= 8; p++) {
    let rowStyle = (p === 4) ? 'border-bottom: 2.5pt solid black !important;' : '';
    html += `<tr><td style="background:#f8f9fa; font-weight:bold; ${rowStyle}">${p}</td>`;
    days.forEach(d => {
      const cell = dataMap[d + p];
      let content = cell ? cell.text : "";
      let cellStyle = content ? 'background:#fff3cd; font-weight:bold;' : '';
      if (cell && cell.entries && cell.entries.length > 1) cellStyle += 'font-size:8.5pt; line-height:1.05; padding:2px;';
      html += `<td style="${cellStyle} ${rowStyle}">${content}</td>`;
    });
    html += '</tr>';
  }
  return html + '</tbody></table>';
}

function displayPrintableWebpage_(content, documentType) {
  const css = `
    @page { size: A5; margin: 3mm; }
    body { font-family: "Microsoft JhengHei", sans-serif; margin: 0; padding: 0; background: #555; }
    .substitute-form { width: 148mm; height: 210mm; padding: 5mm 8mm; margin: 5px auto; background: white; position: relative; box-sizing: border-box; border: none; }
    .header-block { margin-top: 18px; margin-bottom: 8px; text-align: center; }
    .title { font-size: 18pt; text-align: center; font-weight: bold; margin: 5px 0; border-bottom: 2px solid #000; padding-bottom: 5px; }
    .lesson-code { position: absolute; top: 5mm; right: 8mm; font-size: 10pt; }
    .info-row { display: flex; justify-content: space-between; margin: 8px 0; font-size: 13.5pt; font-weight: bold; }
    .info-item { flex: 1; }
    .schedule-table { width: 100%; border-collapse: collapse; table-layout: fixed; margin-bottom: 8px; border: 1.5pt solid black; }
    .schedule-table th, .schedule-table td { border: 1px solid #000; text-align: center; font-size: 9.5pt; height: 52px; vertical-align: middle; line-height: 1.1; }
    .schedule-table th { background: #eee; font-size: 10.5pt; height: 32px; border-bottom: 1.5pt solid black; }
    .schedule-entry { break-inside: avoid; }
    .same-slot-separator { border-top: 1px dashed #666; margin: 3px 1px; }
    .footer-block { font-size: 11.5pt; line-height: 1.3; }
    .desc { font-weight: bold; margin-bottom: 3px; }
    .remark-list { margin: 0; padding-left: 22px; }
    .remark-list li { margin-bottom: 1px; font-size: 10pt; }
    .form-tag { position: absolute; top: 3mm; left: 3mm; font-size: 9pt; border: 1px solid #000; padding: 1px 3px; background: #fff; }
    .stamp-img { position: absolute; bottom: 5mm; right: 10mm; width: 145px; opacity: 0.85; z-index: 10; }
    .page-break { page-break-after: always; }
    @media print { body { background: none; } .substitute-form { margin: 0; } }
  `;
  const html = `<html><head><style>${css}${typeof trianglePrintCss_ === 'function' ? trianglePrintCss_() : ''}</style></head><body>${content}<script>window.onload=function(){setTimeout(function(){window.print();},500);}</script></body></html>`;
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(900).setHeight(600), `列印 ${documentType}`);
}

/**
 * 辦公室電腦自動列印：只允許持有 ScriptProperties 密鑰的本機排程存取。
 * 成功列印後才會由 autoPrintComplete_ 勾選出單並寫入出單日期。
 */
function configureAutoPrintSecret(secret) {
  const auth = getSystemInitData_();
  if (auth.error || !auth.user || !auth.user.isAdmin) throw new Error("只有管理員可以設定自動列印密鑰");
  if (!secret || String(secret).length < 32) throw new Error('自動列印密鑰長度不足');
  storePrintSecret_(secret);
  return '自動列印密鑰已設定';
}

function isAutoPrintAuthorized_(secret) {
  const expected = PropertiesService.getScriptProperties().getProperty('AUTO_PRINT_SECRET_HASH');
  return Boolean(expected && typeof secret === 'string' && secret.length >= 32 && expected === printSecretHash_(secret));
}

function createAutoPrintPage_(secret, isTest, batchId) {
  if (!isAutoPrintAuthorized_(secret)) return '<h2>未授權的自動列印請求</h2>';

  if (isTest) {
    return `<html><head><style>
      @page { size: A5; margin: 3mm; }
      body { font-family: "Microsoft JhengHei", sans-serif; margin: 0; }
      .page { width: 148mm; height: 210mm; box-sizing: border-box; padding: 22mm 15mm; border: 2px solid #000; }
      h1 { font-size: 24pt; text-align: center; margin: 20mm 0 12mm; }
      p { font-size: 15pt; line-height: 1.8; }
      .ok { margin-top: 20mm; font-size: 18pt; font-weight: bold; text-align: center; }
    </style></head><body><div class="page">
      <h1>調代課系統自動列印測試</h1>
      <p>此頁用於驗證排程、A5 紙張與手動送紙列印流程。</p>
      <p>列印時間：${Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy/MM/dd HH:mm:ss')}</p>
      <p class="ok">測試成功</p>
    </div><script>window.onload=function(){setTimeout(function(){window.print();},800);};</script></body></html>`;
  }

  const sections = [
    { mode: 'sub', formType: 'Teacher' },
    { mode: 'swap', formType: 'Teacher' },
    { mode: 'sub', formType: 'Class' },
    { mode: 'swap', formType: 'Class' }
  ];
  const serials = [];
  const content = sections.map(section => {
    const batch = buildAutoPrintBatch_(section.mode, section.formType);
    batch.serials.forEach(serial => { if (serials.indexOf(serial) === -1) serials.push(serial); });
    return batch.html;
  }).join('');

  // 將本次實際列印的單號綁定到唯一工作名稱，僅接受本機列印成功回報。
  if (!/^CHSHS-[a-f0-9]{32}$/.test(batchId || '')) return '<h2>請由辦公室自動列印排程啟動。</h2>';
  // 保留最後一批，讓隔夜、週末或快取失效後仍可回寫；本機未解決前不建立新批次。
  PropertiesService.getScriptProperties().setProperty('AUTO_PRINT_LAST_BATCH', JSON.stringify({batchId, serials}));
  CacheService.getScriptCache().put('print-batch:' + batchId, JSON.stringify(serials), 21600);
  if (!content) return '<h2 style="font-family:sans-serif;padding:2rem">目前沒有待列印的調代課單。</h2>';
  const css = `
    @page { size: A5; margin: 3mm; }
    body { font-family: "Microsoft JhengHei", sans-serif; margin: 0; padding: 0; }
    .substitute-form { width: 148mm; height: 210mm; padding: 5mm 8mm; margin: 0 auto; background: white; position: relative; box-sizing: border-box; }
    .header-block { margin-top: 18px; margin-bottom: 8px; text-align: center; }
    .title { font-size: 18pt; text-align: center; font-weight: bold; margin: 5px 0; border-bottom: 2px solid #000; padding-bottom: 5px; }
    .lesson-code { position: absolute; top: 5mm; right: 8mm; font-size: 10pt; }
    .info-row { display: flex; justify-content: space-between; margin: 8px 0; font-size: 13.5pt; font-weight: bold; }
    .info-item { flex: 1; }
    .schedule-table { width: 100%; border-collapse: collapse; table-layout: fixed; margin-bottom: 8px; border: 1.5pt solid black; }
    .schedule-table th, .schedule-table td { border: 1px solid #000; text-align: center; font-size: 9.5pt; height: 52px; vertical-align: middle; line-height: 1.1; }
    .schedule-table th { background: #eee; font-size: 10.5pt; height: 32px; border-bottom: 1.5pt solid black; }
    .schedule-entry { break-inside: avoid; }
    .same-slot-separator { border-top: 1px dashed #666; margin: 3px 1px; }
    .footer-block { font-size: 11.5pt; line-height: 1.3; }
    .desc { font-weight: bold; margin-bottom: 3px; }
    .remark-list { margin: 0; padding-left: 22px; }
    .remark-list li { margin-bottom: 1px; font-size: 10pt; }
    .form-tag { position: absolute; top: 3mm; left: 3mm; font-size: 9pt; border: 1px solid #000; padding: 1px 3px; background: #fff; }
    .stamp-img { position: absolute; bottom: 5mm; right: 10mm; width: 145px; opacity: 0.85; z-index: 10; }
    .page-break { page-break-after: always; }
  `;
  return `<html><head><title>${batchId}</title><style>${css}${typeof trianglePrintCss_ === 'function' ? trianglePrintCss_() : ''}</style></head><body>${content}<script>
    window.onload = function () { setTimeout(function () { window.print(); }, 800); };
  </script></body></html>`;
}

function isPrintableStatus_(status) {
  return /^(可出單|教師皆確認可出單|(?:\d{1,2}\/\d{1,2})?已出單)$/.test(String(status || '').trim());
}
function isPrintedFlag_(flag) { return flag === true || String(flag).toUpperCase() === 'TRUE'; }
function readAutoPrintBatch_(batchId) {
  const cached = CacheService.getScriptCache().get('print-batch:' + batchId);
  if (cached) return cached;
  const last = JSON.parse(PropertiesService.getScriptProperties().getProperty('AUTO_PRINT_LAST_BATCH') || 'null');
  return last && last.batchId === batchId ? JSON.stringify(last.serials) : null;
}
function autoPrintComplete_(secret, batchId) {
  if (!isAutoPrintAuthorized_(secret)) return '<h2>未授權</h2>';
  if (!/^CHSHS-[a-f0-9]{32}$/.test(batchId || '')) return '<h2>無效的列印批次</h2>';
  const cached = readAutoPrintBatch_(batchId);
  if (!cached) return '<h2>列印批次已失效，尚未標記出單。</h2>';
  const serials = JSON.parse(cached);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const printedStatus = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'M/d') + '已出單';
    [CONFIG.sheetSub, CONFIG.sheetSwap].forEach(sheetName => {
      const sheet = ss.getSheetByName(sheetName);
      if (!sheet) return;
      const values = sheet.getDataRange().getValues();
      for (let row = 1; row < values.length; row++) {
        const triangle = sheetName===CONFIG.sheetSwap && typeof triangleMeta_==='function' ? triangleMeta_(values[row]) : null;
        if(triangle){
          if(values[row][1]!==triangle.serials[0])continue;
          const pair=triangle.serials.map(id=>values.findIndex(r=>r[1]===id));
          if(pair[0]!==row || pair[1]!==row+1 || !triangle.serials.every(id=>serials.includes(id)))continue;
          if(!pair.every(i=>isPrintableStatus_(values[i][12]) && triangleMeta_(values[i])?.groupId===triangle.groupId && JSON.stringify(triangleMeta_(values[i]).serials)===JSON.stringify(triangle.serials)))continue;
          if(pair.every(i=>isPrintedFlag_(values[i][0])))continue;
          const updates=pair.map(i=>{const r=values[i].slice(0,18);r[0]=true;if(!String(r[12]).includes('已出單'))r[12]=printedStatus;return r;});
          sheet.getRange(row+1,1,2,18).setValues(updates);continue;
        }
        if (serials.indexOf(String(values[row][1]).trim()) !== -1 && !isPrintedFlag_(values[row][0])
            && isPrintableStatus_(values[row][sheetName === CONFIG.sheetSub ? 10 : 12])) {
          sheet.getRange(row + 1, 1).setValue(true);
          const statusIndex=sheetName === CONFIG.sheetSub ? 10 : 12;
          if(!String(values[row][statusIndex]).includes('已出單'))sheet.getRange(row + 1, statusIndex+1).setValue(printedStatus);
        }
      }
    });
    SpreadsheetApp.flush();
    const actual={};
    [CONFIG.sheetSub,CONFIG.sheetSwap].forEach(name=>{
      const sheet=ss.getSheetByName(name);if(!sheet)return;
      sheet.getDataRange().getValues().slice(1).forEach(r=>{const id=String(r[1]||'').trim();if(serials.includes(id)){if(!actual[id])actual[id]=[];actual[id].push(isPrintedFlag_(r[0])&&isPrintableStatus_(r[name===CONFIG.sheetSub?10:12]));}});
    });
    const missing=serials.filter(id=>!actual[id]||actual[id].length!==1||actual[id][0]!==true);
    console.log(JSON.stringify({event:'autoPrintAcknowledgement',batchId,serials,missing}));
    if(missing.length)return '<h2>出單標記未完成，請檢查：'+missing.map(htmlEscape_).join('、')+'</h2>';
    return '<h2>已完成出單標記，可關閉視窗。單號：'+serials.map(htmlEscape_).join('、')+'</h2>';
  } finally {
    lock.releaseLock();
  }
}

function buildAutoPrintBatch_(mode, formType) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(mode === 'sub' ? CONFIG.sheetSub : CONFIG.sheetSwap);
  if (!sheet) return { html: '', serials: [] };
  const rawRows = sheet.getDataRange().getDisplayValues().slice(1);
  const visibleRows = mode==='swap' && typeof triangleRowsVisible_==='function' ? triangleRowsVisible_(rawRows) : rawRows;
  let rows = visibleRows.filter(row => {
    const status = mode === 'sub' ? (row[10] || '') : (row[12] || '');
    return !isPrintedFlag_(row[0]) && String(row[1]).trim() && isPrintableStatus_(status)
      && (formType !== 'Class' || shouldPrintClassNotice_(row[5]));
  });
  if (!rows.length) return { html: '', serials: [] };
  const trianglePrint = mode==='swap' && typeof trianglePrintBatch_==='function' ? trianglePrintBatch_(rows,formType) : {html:'',serials:[]};
  if(mode==='swap' && typeof triangleMeta_==='function')rows=rows.filter(r=>!triangleMeta_(r));

  const weekSheet = ss.getSheetByName(CONFIG.sheetWeeks);
  const dateToWeek = {};
  if (weekSheet) weekSheet.getDataRange().getDisplayValues().slice(1).forEach(row => {
    for (let day = 1; day <= 5; day++) if (row[day]) dateToWeek[row[day]] = 'W' + row[0];
  });
  const groups = {};
  rows.forEach(row => {
    const dateIndex = mode === 'sub' ? 7 : 6;
    const weekKey = dateToWeek[row[dateIndex]] || row[dateIndex];
    const key = [row[2], row[3], weekKey, row[4], row[5]].join('_');
    if (!groups[key]) {
      groups[key] = mode === 'sub'
        ? { serial: [], leaveT: row[2], subT: row[3], reason: row[4], cls: row[5], feeDetails: [], periods: {} }
        : { serial: [], tA: row[2], tB: row[3], reason: row[4], cls: row[5], swapData: [] };
    }
    const group = groups[key];
    group.serial.push(row[1]);
    if (mode === 'sub') {
      group.feeDetails.push((row[8] || '') + (row[9] || '').trim());
      group.periods[row[8]] = { sub: row[6], date: row[7] };
    } else {
      group.swapData.push({ dateA: row[6], timeA: row[7], subA: row[8], dateB: row[9], timeB: row[10], subB: row[11] });
    }
  });
  const serials = [];
  const html = Object.keys(groups).map(key => {
    const record = groups[key];
    record.serial.forEach(serial => { if (serials.indexOf(serial) === -1) serials.push(serial); });
    if (mode === 'sub') record.feeStr = Array.from(new Set(record.feeDetails)).filter(Boolean).join('、');
    if (formType === 'Teacher') {
      const teacherA = mode === 'sub' ? record.leaveT : record.tA;
      const teacherB = mode === 'sub' ? record.subT : record.tB;
      if (mode === 'swap') return printGroupTeachers_(teacherA, teacherB).map(name => generateFormHtml_(record, `教師聯（${name} 教師）`, mode, 'Teacher')).join('');
      return generateFormHtml_(record, `教師聯（${teacherA} 教師）`, mode, 'Teacher')
        + generateFormHtml_(record, `教師聯（${teacherB} 教師）`, mode, 'Teacher');
    }
    return generateFormHtml_(record, '班級聯', mode, 'Class');
  }).join('');
  return { html: trianglePrint.html + html, serials: trianglePrint.serials.concat(serials) };
}

function printGroupTeachers_(a, b) {
  return splitMembers_(a + ' & ' + b).filter(name => Boolean(getEmailByName_(name)));
}
