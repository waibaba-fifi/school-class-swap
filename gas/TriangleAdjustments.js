/** 三角調課 v1：三個課程組、同一普通班（包含協同／彈性／第八節／已異動課程），可跨週。
 * 兩筆相鄰 SWP 紀錄共用 triangle metadata，第二筆來源指向第一筆。
 * 不經由兩次 processAdjustment；在同一鎖內一次寫入，避免半組成立。
 */
function triangleMeta_(row) {
  if (!row || !row[17]) return null;
  const meta = JSON.parse(row[17]);
  return meta.kind === 'triangle' ? meta : null;
}
function triangleRowsVisible_(rows) {
  const byId = Object.fromEntries(rows.map(r => [r[1],r]));
  return rows.filter(row => {
    const meta = triangleMeta_(row);
    return !meta || (meta.serials.length === 2 && meta.serials.every(id => {
      const other = byId[id], m = other && triangleMeta_(other);
      return m && m.groupId === meta.groupId && other[12] === row[12]
        && JSON.stringify(m.serials) === JSON.stringify(meta.serials);
    }));
  });
}

function triangleContext_(auth, excludedSerials) {
  const ss=SpreadsheetApp.getActiveSpreadsheet(),excluded=excludedSerials||[];
  const subs=ss.getSheetByName(CONFIG.sheetSub).getDataRange().getDisplayValues().slice(1);
  const swaps=ss.getSheetByName(CONFIG.sheetSwap).getDataRange().getDisplayValues().slice(1).filter(r=>!excluded.includes(r[1]));
  const cache={},lessonCache={};
  const schedule=(name,week)=>cache[name+'|'+week]||(cache[name+'|'+week]=getIntegratedWeeklySchedule_(name,week,auth.baseData,subs,swaps,auth.weeks[week].dates).schedule);
  const read=(cls,slot)=>{
    const week=validateDateAndPeriod_(auth.weeks,slot.date,slot.time),key=cls+'|'+slot.date+'|'+slot.time;
    if(!lessonCache[key]){
      const actual=classLessonAt_(auth.baseData,subs,swaps,auth.weeks[week].dates,cls,slot.date,slot.time,week);
      const members=splitMembers_(actual.teacher),teachers=[],rooms=[],attrs={},sources={};
      if(!members.length||!actual.sub)throw new Error('該日期節次沒有可調課的課程');
      members.forEach(name=>{
        const directory=auth.baseData.emailTeacherDirectory[name];
        if(directory&&['教師','實習教師','管理員'].includes(directory.role)){
          if(!directory.email)throw new Error(name+' 缺少有效信箱');teachers.push(name);
        }else if(/教室|實驗室|場地|球場|體育館/.test(name))rooms.push(name);
        else throw new Error(name+' 缺少有效教師資料或無法識別為教室');
        if(!Object.prototype.hasOwnProperty.call(auth.baseData.teacherSchedules,name))throw new Error(name+' 缺少課表，無法確認時段');
        const lesson=schedule(name,week)[slot.time];
        const source=lesson?.type==='in'?lesson.sourceSerial||'':'';
        validateOriginalLesson_(lesson,cls,actual.sub,name,source);
        attrs[name]=lesson.rawAttr??'';sources[name]=source;
      });
      if(!teachers.length)throw new Error('找不到本堂課的授課教師');
      lessonCache[key]={teacher:members.join(' & '),members,teachers,rooms,sub:actual.sub,date:slot.date,time:slot.time,week,attrs,sources,rawAttr:attrs[teachers[0]]};
    }
    const actual=lessonCache[key];
    // A selection carries the complete roster; final acceptance additionally pins sources and attributes.
    if(slot.members && [...slot.members].sort().join('|')!==[...actual.members].sort().join('|'))throw new Error('授課成員已變更，請重新選課');
    if(slot.teacher && slot.teacher!==actual.teacher && !actual.teachers.includes(slot.teacher))throw new Error('授課教師已變更，請重新選課');
    if(slot.sub && slot.sub!==actual.sub)throw new Error('授課科目已變更，請重新選課');
    for(const field of ['attrs','sources'])if(slot[field] && Object.keys(actual[field]).some(name=>slot[field][name]!==actual[field][name]))throw new Error('課程屬性或來源已變更，請重新選課');
    return actual;
  };
  return {auth,subs,swaps,schedule,read};
}
function validateTriangleLessons_(context,lessons){
  if(lessons.length!==3 || new Set(lessons.map(l=>l.date+'|'+l.time)).size!==3)throw new Error('請選三個不同日期節次的課程');
  // Remove all three original lessons before checking their final destinations.
  // Shared co-teachers and rooms may legitimately leave a slot another group enters.
  lessons.forEach((lesson,i)=>{
    const target=lessons[(i+1)%3];
    lesson.members.forEach(name=>{
      const occupying=context.schedule(name,target.week)[target.time];
      const released=lessons.some(l=>l.date===target.date&&l.time===target.time&&l.members.includes(name));
      if(!released&&!isScheduleSlotAvailable_(occupying))throw new Error(name+' 在 '+target.date+' '+target.time+' 已有課務或教室使用紀錄');
      assertNoPendingReservation_(context.subs,context.swaps,name,lesson.date,lesson.time);
      assertNoPendingReservation_(context.subs,context.swaps,name,target.date,target.time);
    });
  });
}
function triangleSnapshot_(auth,input,excludedSerials){
  if(!input||!/^\d{3}$/.test(String(input.cls))||!Array.isArray(input.slots)||input.slots.length!==3)throw new Error('三角調課請選同一班的三堂課');
  const context=triangleContext_(auth,excludedSerials),lessons=input.slots.map(slot=>context.read(input.cls,slot));
  validateTriangleLessons_(context,lessons);return lessons;
}
function trianglePublicLessons_(lessons){
  return lessons.map(({teacher,members,teachers,rooms,sub,date,time,week,attrs,sources,rawAttr})=>({teacher,members,teachers,rooms,sub,date,time,week,attrs,sources,rawAttr}));
}
function getTriangleSuggestions(input){
  const auth=getSystemInitData_();if(auth.error||!auth.user)throw new Error(auth.msg||'請重新登入');
  if(!input||!/^\d{3}$/.test(String(input.cls))||!auth.weeks[input.targetWeek]||!auth.weeks[input.thirdWeek])throw new Error('請選同一班及兩個目標週次');
  validateAdjustmentSubmitter_(auth.user,{teacherA:input.teacher},true);
  const context=triangleContext_(auth),original=context.read(input.cls,{teacher:input.teacher,date:input.date,time:input.time});
  const candidates=week=>auth.weeks[week].dates.flatMap((date,d)=>date?[1,2,3,4,5,6,7,8].flatMap(p=>{
    try{return [context.read(input.cls,{date,time:CONFIG.DAYS[d]+p})];}catch(e){return [];}
  }):[]);
  const otherTeachers=lesson=>!lesson.teachers.includes(input.teacher);
  const bs=candidates(input.targetWeek).filter(otherTeachers),cs=candidates(input.thirdWeek).filter(otherTeachers),plans=[];
  for(const b of bs)for(const c of cs){const lessons=[original,b,c];try{validateTriangleLessons_(context,lessons);plans.push({cls:input.cls,slots:trianglePublicLessons_(lessons)});}catch(e){}}
  return plans;
}
function trianglePlanHtml_(meta, cls) {
  return '<h3>三角調課・'+htmlEscape_(cls)+' 班</h3><p>整組單號：'+meta.serials.map(htmlEscape_).join('、')+'</p><table border="1" cellpadding="8" style="border-collapse:collapse"><tr><th>教師／科目</th><th>原授課</th><th>最終授課</th></tr>'+meta.lessons.map((l,i)=>{
    const t=meta.lessons[(i+1)%3];return '<tr><td>'+htmlEscape_(l.teacher+'／'+l.sub)+'</td><td>'+htmlEscape_(l.date+' '+l.time)+'</td><td>'+htmlEscape_(t.date+' '+t.time)+'</td></tr>';
  }).join('')+'</table><p>確認進度：'+meta.people.filter(p=>p.accepted).length+'/'+meta.people.length+'；尚待：'+htmlEscape_(meta.people.filter(p=>!p.accepted).map(p=>p.name).join('、') || '無')+'</p>';
}
function trianglePrintBatch_(rows, formType) {
  const groups=new Map();
  rows.forEach(r=>{const m=triangleMeta_(r);if(m&&!groups.has(m.groupId))groups.set(m.groupId,r);});
  let html='';const serials=[];
  groups.forEach(row=>{
    const meta=triangleMeta_(row);
    serials.push(...meta.serials);
    const copies=formType==='Teacher'?meta.people.map(p=>'教師聯（'+p.name+'）'):[formType==='Archive'?'教學組留存聯':'班級聯'];
    copies.forEach(label=>{html+=triangleFormHtml_(row,label,formType);});
  });
  return {html,serials};
}
function trianglePrintCss_(){return `
 .substitute-form.triangle-form {width:142mm;height:204mm;padding:8mm 6mm 24mm;break-inside:avoid;break-after:page;overflow-wrap:anywhere;background:white;}
 .triangle-form:last-child {break-after:auto;}
 .triangle-form .title {font-size:17pt;}
 .triangle-form .info-row {font-size:11pt;display:block;line-height:1.5;}
 .triangle-form .schedule-table td {height:30px;font-size:9pt;line-height:1.15;}
 .triangle-form .schedule-table th {font-size:9pt;height:28px;}
 .triangle-form .footer-block {font-size:10pt;}
 .triangle-form .remark-list li {font-size:9pt;}
 .triangle-form .lesson-code {position:static;display:block;text-align:right;font-size:9pt;}
 .triangle-form .header-block {margin-top:8px;}
 .triangle-form .stamp-img {width:120px;bottom:5mm;}
 `;}
function triangleFormHtml_(row,label,formType){
 const meta=triangleMeta_(row),table={};
 meta.lessons.forEach((l,i)=>{const to=meta.lessons[(i+1)%3];addFormTableEntry_(table,to.time,to.date,htmlEscape_(to.date)+'<br>'+htmlEscape_(l.sub)+'<br>'+htmlEscape_(row[5])+'<br>'+htmlEscape_(l.teacher));});
 const reason=formType==='Class'?'': '<p class="desc">原因：'+htmlEscape_(row[4])+'</p>';
 const stamp=typeof GLOBAL_STAMP_DATA==='undefined'?'':GLOBAL_STAMP_DATA;
 return '<div class="substitute-form triangle-form"><div class="form-tag">'+htmlEscape_(label)+'</div><div class="header-block"><h1 class="title">' + printSchoolName_() + '調課通知單</h1><span class="lesson-code">整組單號：'+meta.serials.map(htmlEscape_).join('、')+'</span></div><div class="info-row">班級：'+htmlEscape_(row[5])+'　　三角調課・最終授課安排<br>教師：'+meta.people.map(p=>htmlEscape_(p.name)).join('、')+'</div>'+createFormTable_(table)+'<div class="footer-block">'+reason+'<p class="desc">上表為調整後課表，請依標示日期與節次授課。</p><ol class="remark-list"><li>兩筆單號為同一組三角調課，請勿視為兩次獨立互調。</li><li>跨週請核對格內完整日期；協同教師及教室隨課程一同調整。</li><li>請實際上課老師於教室日誌簽名。</li></ol></div>'+(stamp?'<img src="data:image/png;base64,'+stamp+'" class="stamp-img" />':'')+'</div>';
}
function triangleEmail_(row, person, invite, accepted) {
  const m=triangleMeta_(row),esc=htmlEscape_,admin=!invite&&accepted&&row[12]===CONFIG.STATUS_ADMIN;
  const stale=!accepted&&String(row[13]||'').startsWith('課務資料已變更');
  const title=invite?'【三角調課申請確認通知】':accepted?'【三角調課已確認】':'【三角調課不成立】';
  const color=invite?'#2c3e50':accepted?'#15803d':'#b91c1c';
  const bg=invite?'#f8f9fa':accepted?'#f0fdf4':'#fff1f2',border=invite?'#3b82f6':accepted?'#22c55e':'#f43f5e';
  const details=m.lessons.map((l,i)=>{const to=m.lessons[(i+1)%3];return '<div style="margin-bottom:12px"><b>'+esc(l.teacher)+'</b>：'+esc(row[5]+' '+l.sub)+'<br>'+esc(l.date+' '+formatTimeDisplay_(l.time))+' → <b>'+esc(to.date+' '+formatTimeDisplay_(to.time))+'</b></div>';}).join('');
  const intro=invite?'<b>'+esc(m.applicant)+'</b> 教師向您提出一項 [三角調課] 申請：':admin?'教學組已為各位教師確認以下三角調課：':accepted?'本組三角調課已獲所有授課教師同意：':'本組三角調課不成立，課表不作異動：';
  const link=action=>esc(confirmationWebAppUrl_()+'?action='+action+'&serial='+encodeURIComponent(m.serials[0])+'&token='+encodeURIComponent(row[14]));
  let footer;
  if(invite)footer='<p><b>整組調課：</b>所有授課教師確認後才成立；鐘點費屬性不變。協同教師與教室隨課程一同調整。</p><p><b>[ 您是否同意此項三角調課？ ]</b></p><a href="'+link('accept')+'" style="background:#3b82f6;color:white;padding:12px 25px;text-decoration:none;border-radius:5px;display:inline-block;font-weight:bold;margin-bottom:10px">Ｏ 我同意整組並送交確認至教學組</a><br><a href="'+link('decline')+'" style="background:#6b7280;color:white;padding:12px 25px;text-decoration:none;border-radius:5px;display:inline-block;font-weight:bold">Ｘ 我不同意／有困難</a>';
  else if(admin)footer='<p style="color:#d97706;font-weight:bold">※ 本信件由教學組直接確認，僅供通知使用，無需另行點選同意。</p><p>將由教學組直接出單，請依照異動後的時間準時上課。</p>';
  else if(accepted)footer='<p>本申請已送交教學組，將由教學組<b>直接出單</b>，請依照異動後的時間準時上課。</p>';
  else footer='<p style="color:#b91c1c;font-weight:bold">'+(stale?'最後檢查發現課務資料已變更，本組無法成立。請重新查看課表並選課申請。':'受邀教師回報有困難，請申請教師另行協調並重新提交申請。')+'</p>';
  const progress=invite?'<p>確認進度：'+m.people.filter(p=>p.accepted).length+'/'+m.people.length+'；尚待：'+esc(m.people.filter(p=>!p.accepted).map(p=>p.name).join('、'))+'</p>':'';
  return {to:person.email,subject:(invite?'【調代課申請】'+person.name+' 教師請確認':title)+' '+row[5]+' 班三角調課 ('+m.serials.join('、')+')',htmlBody:'<div style="font-family:\'Microsoft JhengHei\',sans-serif;line-height:1.6;color:#333;max-width:720px"><h3 style="color:'+color+'">'+title+'</h3><p>'+esc(person.name)+' 教師您好，'+intro+'</p><div style="background-color:'+bg+';padding:15px;border-left:5px solid '+border+'"><b>整組單號：</b>'+m.serials.map(esc).join('、')+'<br><br>'+details+'<b>狀態：</b>'+(invite?'等待所有授課教師確認':admin?'教學組可出單':accepted?'教師皆已確認':'申請不成立')+'</div>'+progress+footer+'<p style="color:#888;font-size:13px;margin-top:25px">（此為系統自動發送，請勿直接回覆，若有調課疑問請洽申請教師）</p></div>'};
}
function sendTriangleNotifications_(row, invite, accepted) {
  const meta=triangleMeta_(row),errors=[];
  const recipients=invite ? meta.people.filter(p=>!p.accepted) : meta.people;
  recipients.forEach(p=>{try {
    MailApp.sendEmail(triangleEmail_(row,p,invite,accepted));
  }catch(e){errors.push(p.name+'：通知結果未確認');}});
  return errors;
}
function buildTriangleChatSummary_(row) {
  const meta=triangleMeta_(row);
  return ['🔔 *調代課異動摘要・三角調課*','班級：'+row[5],
    ...meta.lessons.map((lesson,i)=>{const target=meta.lessons[(i+1)%3];return lesson.teacher+'｜'+lesson.sub+'\n'+lesson.date+' '+formatTimeDisplay_(lesson.time)+' → '+target.date+' '+formatTimeDisplay_(target.time);}),
    '假別：'+row[4],'整組單號：'+meta.serials.join('、'),'狀態：'+row[12],
    '三堂課為同一組，請依上述最終日期與節次授課。'].join('\n');
}
function notifyTriangleChat_(row) {
  if(![CONFIG.STATUS_DONE,CONFIG.STATUS_ADMIN].includes(row[12]))return;
  // A notification failure must never undo an established group or interrupt email delivery.
  try { sendGoogleChatNotification_(buildTriangleChatSummary_(row)); }
  catch(e) { console.error('三角調課 Chat 通知失敗：'+e.message); }
}
function triangleNextRecordRow_(sheet) {
  const rows=sheet.getDataRange().getDisplayValues();
  // Pre-filled FALSE checkboxes do not represent records. Keep the pair adjacent,
  // but never overwrite a row containing notes, metadata or any other stored data.
  const empty=row=>!row||row.every((value,index)=>index===0||String(value||'').trim()==='');
  for(let i=1;i<=rows.length;i++)if(empty(rows[i])&&empty(rows[i+1]))return i+1;
  return rows.length+1;
}
function processTriangleAdjustment(input) {
  const lock=LockService.getScriptLock();let acquired=false,stored;
  try {
    for(const k of ['reason','note'])if(typeof input[k]!=='string'||input[k].length>1000||/^[=+@]/.test(input[k].trim()))throw new Error('原因／備註格式不正確');
    if(!input.reason.trim())throw new Error('請填寫原因');
    lock.waitLock(30000);acquired=true;
    const auth=getSystemInitData_();if(auth.error||!auth.user)throw new Error('請重新登入');
    const lessons=triangleSnapshot_(auth,input);
    if(!auth.user.isAdmin&&!lessons[0].teachers.includes(auth.user.name))throw new Error('一般教師只能以自己的課提出三角調課');
    validateAdjustmentSubmitter_(auth.user,{teacherA:auth.user.name},true);
    const sheet=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheetSwap);
    const serial1=getNextSerial_('調課'), serial2='SWP'+(Number(serial1.slice(3))+1);
    const serials=[serial1,serial2],token=Utilities.getUuid().replace(/-/g,''),created=new Date().toISOString();
    const names=[...new Set(lessons.flatMap(l=>l.teachers))];
    const people=names.map(name=>{
      const entry=auth.baseData.emailTeacherDirectory[name];
      if(entry.ambiguous)throw new Error(name+' 對應多個授課帳號，請先確認教師名單');
      const email=entry.email.toLowerCase();
      return {name,email,accepted:auth.user.isAdmin||email===auth.user.email.toLowerCase()};
    });
    if(new Set(people.map(p=>p.email)).size!==people.length)throw new Error('授課教師信箱重複，請先確認教師資料');
    const sourceSerials=[...new Set(lessons.flatMap(l=>Object.values(l.sources)).filter(Boolean))];
    const allSubs=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheetSub).getDataRange().getDisplayValues().slice(1);
    const depth=buildAdjustmentDepthMap_(allSubs,sheet.getDataRange().getDisplayValues().slice(1));
    sourceSerials.sort((a,b)=>(depth[b]||0)-(depth[a]||0));
    const meta={kind:'triangle',version:1,groupId:serial1,serials,lessons,people,sourceSerials,applicant:auth.user.name,rooms:[...new Set(lessons.flatMap(l=>l.rooms))]};
    const status=auth.user.isAdmin?CONFIG.STATUS_ADMIN:people.every(p=>p.accepted)?CONFIG.STATUS_DONE:CONFIG.STATUS_PENDING;
    const [a,b,c]=lessons;
    const row=(x,y,source,attrs,serial)=>['FALSE',serial,x.teacher,y.teacher,input.reason,input.cls,x.date,x.time,x.sub,y.date,y.time,y.sub,status,'三角調課 '+serials.join('／')+(input.note?'；'+input.note:''),token,source,created,JSON.stringify({...meta,...attrs})];
    const rows=[row(a,c,sourceSerials[0]||'',{attrsA:a.attrs,attrsB:c.attrs},serial1),row({...a,date:c.date,time:c.time},b,serial1,{attrsA:a.attrs,attrsB:b.attrs},serial2)];
    const next=triangleNextRecordRow_(sheet);
    if(sheet.getMaxRows()<next+1)sheet.insertRowsAfter(sheet.getMaxRows(),next+1-sheet.getMaxRows());
    if(sheet.getMaxColumns()<19)sheet.insertColumnsAfter(sheet.getMaxColumns(),19-sheet.getMaxColumns());
    sheet.getRange(next,1,2,18).setValues(rows);SpreadsheetApp.flush();stored=rows[0];
  }catch(e){return {success:false,error:e.message};}finally{if(acquired)lock.releaseLock();}
  const warnings=sendTriangleNotifications_(stored,stored[12]===CONFIG.STATUS_PENDING,true);
  notifyTriangleChat_(stored);
  return {success:true,serial:stored[1],serials:triangleMeta_(stored).serials,warnings};
}
/** 呼叫者已持有整個 script lock 且完成 token/身分驗證。 */
function confirmTriangle_(action, check, email) {
  const initial=triangleMeta_(check.rowData),ss=SpreadsheetApp.getActiveSpreadsheet(),sheet=ss.getSheetByName(CONFIG.sheetSwap);
  const all=sheet.getDataRange().getDisplayValues(),indices=initial.serials.map(id=>all.findIndex(r=>r[1]===id));
  if(indices.some(i=>i<1)||indices[1]!==indices[0]+1)throw new Error('整組紀錄不完整或已移位，請聯絡管理員');
  const rows=indices.map(i=>all[i].slice(0,18));
  if(rows.some(r=>r[12]!==CONFIG.STATUS_PENDING||triangleMeta_(r)?.groupId!==initial.groupId))throw new Error('整組狀態不一致或已處理，請重新載入');
  const meta=triangleMeta_(rows[0]);
  const person=meta.people.find(p=>p.email===email);if(!person)throw new Error('您不是本組確認人');
  let status=CONFIG.STATUS_PENDING,invalid='';
  if(action==='decline')status=CONFIG.STATUS_FAIL;
  else {
    person.accepted=true;
    if(meta.people.every(p=>p.accepted)){
      const auth=getSystemInitData_();if(auth.error||!auth.user)throw new Error('請重新登入');
      try{triangleSnapshot_(auth,{cls:rows[0][5],slots:meta.lessons},meta.serials);status=CONFIG.STATUS_DONE;}
      catch(e){status=CONFIG.STATUS_FAIL;invalid='課務資料已變更，本組無法成立，請重新選課申請：'+e.message;}
    }
  }
  rows.forEach(r=>{const m=triangleMeta_(r);m.people=meta.people;r[17]=JSON.stringify(m);r[12]=status;if(status===CONFIG.STATUS_FAIL)r[13]=invalid||'三角調課整組不成立：受邀教師拒絕';});
  sheet.getRange(indices[0]+1,1,2,18).setValues(rows);SpreadsheetApp.flush();
  let warnings=[];
  if(status!==CONFIG.STATUS_PENDING)warnings=sendTriangleNotifications_(rows[0],false,status===CONFIG.STATUS_DONE);
  if(status===CONFIG.STATUS_DONE)notifyTriangleChat_(rows[0]);
  return {success:true,message:invalid || (status===CONFIG.STATUS_PENDING?'您的同意已記錄，仍待其他教師；整組尚未成立。':status===CONFIG.STATUS_DONE?'三角調課整組已成立。':'三角調課整組不成立。')+(warnings.length?' 通知結果未確認，請洽管理員。':'')};
}
