/** 待確認提醒：S 欄為發送紀錄，不更動申請成立規則。 */
const REMINDER_LEDGER_COLUMN = 19;
const REMINDER_DEFAULT_TIMES = ['08:10','09:10','10:10','11:10','13:00','14:10','15:10','16:10'];
function reminderAdmin_() {
  const email = String(Session.getActiveUser().getEmail() || '').toLowerCase();
  const rows = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheetEmail).getDataRange().getDisplayValues();
  if (!email || !rows.slice(1).some(r => String(r[1]).toLowerCase() === email && r[2] === '管理員')) throw new Error('僅管理員可使用');
}
function reminderTimes_() {
  const times = JSON.parse(PropertiesService.getScriptProperties().getProperty('REMINDER_PERIOD_STARTS') || '[]');
  if (times.length !== 8 || !times.every(t => /^([01]\d|2[0-3]):[0-5]\d$/.test(t))) throw new Error('尚未設定第 1～8 節開始時間');
  return times;
}
function reminderStart_(date, period, times) {
  const d = String(date).match(/^(\d{4})[/-](\d{1,2})[/-](\d{1,2})$/);
  const p = String(period).match(/([1-8])$/);
  if (!d || !p) throw new Error('日期或節次格式錯誤');
  const iso = `${d[1]}-${d[2].padStart(2,'0')}-${d[3].padStart(2,'0')}T${times[Number(p[1])-1]}:00+08:00`;
  const ms = Date.parse(iso);
  if (!Number.isFinite(ms)) throw new Error('無效上課時間');
  return ms;
}
function reminderItem_(row, isSwap, times, now) {
  if (row[isSwap ? 12 : 10] !== CONFIG.STATUS_PENDING) return null;
  const triangle = isSwap && typeof triangleMeta_ === 'function' ? triangleMeta_(row) : null;
  if(triangle && row[1]!==triangle.serials[0])return null;
  const slots = triangle ? triangle.lessons.map(l=>[l.date,l.time]) : isSwap ? [[row[6],row[7]],[row[9],row[10]]] : [[row[7],row[8]]];
  const sorted = slots.map(([date,period])=>({date,period,start:reminderStart_(date,period,times)})).sort((a,b)=>a.start-b.start);
  const meta = isSwap ? adjustmentGroupMeta_(row) : null;
  const candidates = meta ? meta.people.filter(p=>!p.accepted) : [{name:row[3],email:confirmationEmails_(row)}];
  const seen = new Set();
  const people = candidates.filter(p=>{const key=String(p.email || p.name).toLowerCase();if(seen.has(key))return false;seen.add(key);return true;});
  if (!people.length) return null;
  const start = sorted[0].start;
  const created = Date.parse(row[16] || '');
  return {serial:row[1],cls:row[5],teacherA:row[2],teacherB:row[3],date:sorted[0].date,period:sorted[0].period,start,
    people,urgent:start-now<86400000,overdue:start<=now,remind: Number.isFinite(created) && now-created>=86400000 && start>now};
}
function reminderRows_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return [[CONFIG.sheetSub,false],[CONFIG.sheetSwap,true]].flatMap(([name,isSwap])=>{
    const sheet=ss.getSheetByName(name);
    return sheet.getDataRange().getDisplayValues().slice(1).map((row,i)=>({sheet,row,index:i+2,isSwap}));
  });
}
function getAdminUrgentTasks() {
  reminderAdmin_();
  const props=PropertiesService.getScriptProperties();
  let times;
  try { times=reminderTimes_(); } catch(e) { return {items:[],configured:false,error:e.message,times:REMINDER_DEFAULT_TIMES}; }
  const now=Date.now(), items=[], errors=[];
  reminderRows_().forEach(entry=>{try {
    const item=reminderItem_(entry.row,entry.isSwap,times,now);
    if(item && item.urgent) items.push({...item,people:item.people.map(p=>({name:p.name})),remind:undefined});
  } catch(e){errors.push(String(entry.row[1])+': '+e.message);} });
  items.sort((a,b)=>a.start-b.start || a.serial.localeCompare(b.serial));
  return {items,configured:true,enabled:props.getProperty('REMINDER_ENABLED')==='true',lastRun:props.getProperty('REMINDER_LAST_RUN') || '',errors:errors.concat(JSON.parse(props.getProperty('REMINDER_LAST_ERRORS') || '[]')),times};
}
function configurePendingReminders(times) {
  reminderAdmin_();
  if (!Array.isArray(times) || times.length!==8 || !times.every(t=>typeof t==='string' && /^([01]\d|2[0-3]):[0-5]\d$/.test(t)) || times.some((t,i)=>i && t<=times[i-1])) throw new Error('請依序填寫第 1～8 節開始時間');
  const props=PropertiesService.getScriptProperties();
  if (!props.getProperty('GOOGLE_CHAT_WEBHOOK_URL')) throw new Error('尚未設定 Google Chat 通知網址');
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try {
    props.setProperty('REMINDER_PERIOD_STARTS',JSON.stringify(times));
    const existing=ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='checkPendingReminders_');
    if (!existing.length) ScriptApp.newTrigger('checkPendingReminders_').timeBased().everyMinutes(15).create();
    existing.slice(1).forEach(t=>ScriptApp.deleteTrigger(t));
    props.setProperty('REMINDER_ENABLED','true');
  } finally {lock.releaseLock();}
  return {success:true};
}
function installPendingReminderSchedule() {
  return configurePendingReminders(REMINDER_DEFAULT_TIMES);
}
function reminderEscape_(s) {return String(s || '').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));}
function sendPendingReminder_(item,row,isSwap,person) {
  if (isSwap && typeof triangleMeta_==='function' && triangleMeta_(row)) {
    const meta=triangleMeta_(row),link=action=>reminderEscape_(confirmationWebAppUrl_()+'?action='+action+'&serial='+encodeURIComponent(meta.serials[0])+'&token='+encodeURIComponent(row[14]));
    MailApp.sendEmail({to:person.email,subject:'【三角調課待確認提醒】'+meta.serials.join('、'),htmlBody:trianglePlanHtml_(meta,row[5])+'<p><a href="'+link('accept')+'">查看並同意整組</a>　<a href="'+link('decline')+'">拒絕整組</a></p>'});return;
  }
  const token=String(row[isSwap?14:12] || '').trim() || CONFIG.LEGACY_CONFIRMATION_TOKEN;
  const root=confirmationWebAppUrl_();
  const link=action=>reminderEscape_(root+'?action='+action+'&serial='+encodeURIComponent(item.serial)+'&token='+encodeURIComponent(token));
  MailApp.sendEmail({to:person.email,subject:`【待確認提醒】申請已滿 24 小時，請回覆 (${item.serial})`,htmlBody:
    `<p>${reminderEscape_(person.name)} 老師您好：</p><p>此${isSwap?'調課':'代課'}申請已送出滿 24 小時，尚未收到您的回覆。</p><p>單號：${reminderEscape_(item.serial)}<br>班級：${reminderEscape_(item.cls)}<br>教師：${reminderEscape_(item.teacherA)} → ${reminderEscape_(item.teacherB)}<br>最早上課：${reminderEscape_(item.date)} ${reminderEscape_(item.period)}</p><p><a href="${link('accept')}">查看並同意</a>　<a href="${link('decline')}">查看並拒絕</a></p><p>請登入收到本信的學校帳號。${isSwap?'所有受影響教師同意後才成立。':''}</p>`});
}
function checkPendingReminders_() { return processPendingReminders_(); }
function processPendingReminders_(onlySerial) {
  const props=PropertiesService.getScriptProperties();
  if(props.getProperty('REMINDER_ENABLED')!=='true') return;
  const times=reminderTimes_(), now=Date.now(), lock=LockService.getScriptLock();
  if(!lock.tryLock(1000)) return;
  const errors=[];
  try {
    reminderRows_().forEach(({sheet,row,index,isSwap})=>{
      if(onlySerial && row[1]!==onlySerial) return;
      try {
        const item=reminderItem_(row,isSwap,times,now);if(!item) return;
        const ledger=row[18]?JSON.parse(row[18]):{mail:{}};ledger.mail = ledger.mail || {};
        if(Object.values(ledger.mail).some(v=>v.state!=='sent') || (ledger.chat && ledger.chat.state!=='sent')) errors.push(item.serial+': 有通知結果不明，請管理員確認；系統不自動重送');
        const save=()=>{if(sheet.getMaxColumns()<19)sheet.insertColumnsAfter(sheet.getMaxColumns(),19-sheet.getMaxColumns());sheet.getRange(index,19).setValue(JSON.stringify(ledger));SpreadsheetApp.flush();};
        if(item.remind) item.people.forEach(person=>{
          const email=String(person.email || '').trim().toLowerCase();
          if(!email || !schoolAccountAllowed_(email))return;
          const previous=ledger.mail[email];
          // 相容既有提醒紀錄：距上次成功寄送滿 24 小時才再提醒。
          // 發送結果不明時保留管理員警示，不自動重送。
          if(previous && (previous.state!=='sent' || !Number.isFinite(Date.parse(previous.at)) || now-Date.parse(previous.at)<86400000))return;
          // 先留發送中記錄；不自動重送結果不明的郵件，避免重複催信。
          ledger.mail[email]={state:'sending',at:new Date(now).toISOString()};save();
          try {sendPendingReminder_(item,row,isSwap,{...person,email});ledger.mail[email].state='sent';save();}
          catch(e){ledger.mail[email].state='uncertain';save();errors.push(item.serial+': 提醒信結果不明，請查執行紀錄');console.error(e);}
        });
        if(item.urgent && !item.overdue && !ledger.chat){
          ledger.chat={state:'sending',at:new Date(now).toISOString()};save();
          const root=confirmationWebAppUrl_();
          const token=String(row[isSwap?14:12] || '').trim() || CONFIG.LEGACY_CONFIRMATION_TOKEN;
          const link=action=>root+'?action='+action+'&serial='+encodeURIComponent(item.serial)+'&token='+encodeURIComponent(token);
          const forwards=item.people.map(p=>`${p.name} 老師（可轉傳）：\n同意確認：${link('accept')}\n拒絕確認：${link('decline')}`).join('\n\n');
          const message=`⚠️ 調代課即將上課，尚未完成確認\n單號：${item.serial}\n最早上課：${item.date} ${item.period}\n班級：${item.cls}\n尚待確認：${item.people.map(p=>p.name).join('、')}\n\n${forwards}\n\n請老師登入自己的學校帳號，開啟連結後再按「確定執行」。轉傳連結不會直接同意，也不會授權他人代為確認。\n管理員工作區：${root}`;
          ledger.chat.state=sendGoogleChatNotification_(message)===true?'sent':'uncertain';save();
          if(ledger.chat.state!=='sent')errors.push(item.serial+': Chat 通知未確認送達');
        }
      }catch(e){errors.push(String(row[1])+': '+e.message);console.error(e);}
    });
    props.setProperty('REMINDER_LAST_RUN',new Date(now).toISOString());
    props.setProperty('REMINDER_LAST_ERRORS',JSON.stringify(errors).slice(0,8000));
  }finally{lock.releaseLock();}
  return {errors};
}
