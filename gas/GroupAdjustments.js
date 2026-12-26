/** 整組調課：R 欄儲存成員確認資料；舊紀錄保留既有流程。 */
function splitMembers_(value) {
  return [...new Set(String(value || '').split(/[&/]/).map(s => s.trim()).filter(Boolean))];
}
function lessonClasses_(value) {
  return [...new Set(String(value || '').split(/[\r\n、,，]+/).map(s => s.trim()).filter(Boolean))];
}
function adjustmentGroupMeta_(row) {
  if (!row || !row[17]) return null;
  const meta = JSON.parse(row[17]);
  if (meta.kind === 'subAttributes' && String(row[1]).startsWith('SUB')) return null;
  if (meta.version !== 1 || !Array.isArray(meta.people)) throw new Error('調課確認資料格式不正確，請聯繫管理員');
  return meta;
}
function confirmationEmails_(row) {
  if (String(row[1]).startsWith('SUB') && row[17]) {
    const sub = JSON.parse(row[17]);
    if (sub.kind === 'subAttributes' && sub.inviteeEmail) return sub.inviteeEmail;
  }
  const meta = adjustmentGroupMeta_(row);
  return meta ? meta.people.map(p => p.email).join(',') : getEmailByName_(row[3]);
}
function replaceLessonMember_(members, outgoing, incoming) {
  const removed = splitMembers_(outgoing);
  return [...new Set(splitMembers_(members).filter(n => !removed.includes(n)).concat(splitMembers_(incoming)))].join(' & ');
}
function classLessonAt_(init, allSub, allSwap, dates, cls, date, time, knownWeekIndex) {
  const raw = ((init.classData[cls] || {}).schedule || {})[time] || '';
  const parts = raw.split('<br><small>');
  let lesson = { sub: parts[0], teacher: (parts[1] || '').replace('</small>', '').trim() };
  const rule = (init.singleDoubleRules || []).find(r => r.cls === cls && r.timeKey === time);
  const weekIndex = knownWeekIndex ?? SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheetWeeks).getDataRange().getDisplayValues().slice(1).findIndex(r => r.slice(1).includes(date));
  const even = (weekIndex + 1) % 2 === 0;
  if (rule) lesson = {sub:getSingleDoubleValue_(rule.subject, even), teacher:even ? rule.evenTeacher : rule.oddTeacher};
  else if (time.endsWith('8')) {
    if (lesson.teacher.includes('/')) lesson.teacher = getSingleDoubleValue_(lesson.teacher, even);
    if (/[單雙/]/.test(lesson.sub)) lesson.sub = getSingleDoubleValue_(lesson.sub, even);
  }
  // 彈性課以該週實際授課名單為準，不以姓名長度判斷教師。
  const elasticNames = [];
  Object.values(init.elasticData.teacher || {}).forEach(map => Object.keys(map).forEach(name => {
    if ((map[name] || []).some(it => String(it.w).replace(/[^\d]/g,'') === String(weekIndex + 1) && String(it.val).trim() === cls && it.d + it.p === time)) elasticNames.push(name);
  }));
  if (elasticNames.length) lesson = {sub:'彈性學習',teacher:[...new Set(elasticNames)].join(' & ')};
  const ordered = getOrderedWeeklyAdjustments_(allSub, allSwap, dates);
  const apply = entry => {
    const r = entry.row;
    const triangle=entry.kind==='swap' && typeof triangleMeta_==='function'?triangleMeta_(r):null;
    if(triangle){if(r[1]===triangle.serials[0]&&String(r[5])===cls)triangle.lessons.forEach((l,i)=>{const to=triangle.lessons[(i+1)%3];if(to.date===date&&to.time===time)lesson={sub:l.sub,teacher:l.teacher};});return;}
    if (entry.kind === 'sub' ? !lessonClasses_(r[5]).includes(cls) : String(r[5]).trim() !== cls) return;
    if (entry.kind === 'sub' && r[7] === date && r[8] === time) lesson = {sub:lesson.sub || r[6],teacher:replaceLessonMember_(lesson.teacher,r[2],r[3])};
    if (entry.kind === 'swap') {
      if (r[6] === date && r[7] === time) lesson = {sub:r[11],teacher:r[3]};
      if (r[9] === date && r[10] === time) lesson = {sub:r[8],teacher:r[2]};
    }
  };
  ordered.rootSwaps.concat(ordered.rootSubs,ordered.chained).forEach(apply);
  return lesson;
}
function prepareGroupSwap_(ss, auth, data) {
  const allSub = ss.getSheetByName(CONFIG.sheetSub).getDataRange().getDisplayValues().slice(1);
  const allSwap = ss.getSheetByName(CONFIG.sheetSwap).getDataRange().getDisplayValues().slice(1);
  const a = validateDateAndPeriod_(auth.weeks,data.dateA,data.timeA), b = validateDateAndPeriod_(auth.weeks,data.dateB,data.timeB);
  const lessonA = classLessonAt_(auth.baseData,allSub,allSwap,auth.weeks[a].dates,data.cls,data.dateA,data.timeA);
  const lessonB = classLessonAt_(auth.baseData,allSub,allSwap,auth.weeks[b].dates,data.cls,data.dateB,data.timeB);
  const groupA = splitMembers_(lessonA.teacher), groupB = splitMembers_(lessonB.teacher);
  if (!groupA.includes(data.teacherA) || !groupB.includes(data.teacherB)) throw new Error('授課成員已變更，請重新載入課表');
  const selectedA = data.teacherA, selectedB = data.teacherB;
  const directory = auth.baseData.emailTeacherDirectory;
  if (!directory[selectedA] || !directory[selectedB]) throw new Error('請選擇真正的授課教師，不能以教室提出調課');
  const people = [], rooms = [];
  [...new Set(groupA.concat(groupB))].forEach(name => {
    const entry = directory[name];
    if (entry?.ambiguous) throw new Error(name + ' 對應多個授課帳號，請先確認教師名單');
    if (entry && ['教師','實習教師','管理員'].includes(entry.role)) {
      people.push({name,email:entry.email.toLowerCase(),accepted:entry.email.toLowerCase() === auth.user.email.toLowerCase()});
    } else if (/教室|實驗室|場地|球場|體育館/.test(name)) {
      rooms.push(name);
    } else throw new Error(name + ' 缺少有效教師信箱或無法識別為教室，請先補齊資料');
  });
  if (!people.length) throw new Error('找不到授課教師');
  data.teacherA = groupA.join(' & '); data.teacherB = groupB.join(' & ');
  const attrsA = {}, attrsB = {}, sources = [];
  [[groupA,a,data.timeA,attrsA],[groupB,b,data.timeB,attrsB]].forEach(([group,week,time,attrs]) => group.forEach(name => {
    const lesson = getIntegratedWeeklySchedule_(name,week,auth.baseData,allSub,allSwap,auth.weeks[week].dates).schedule[time];
    attrs[name] = lesson ? lesson.rawAttr || '' : '';
    if (lesson && lesson.sourceSerial) sources.push(lesson.sourceSerial);
  }));
  const depth = buildAdjustmentDepthMap_(allSub,allSwap);
  sources.sort((x,y) => (depth[y] || 0) - (depth[x] || 0));
  data.sourceSerial = sources[0] || '';
  data.groupMeta = {version:1,people,rooms,attrsA,attrsB,applicant:auth.user.name};
}
function validateGroupSwap_(ss, auth, data, ignoreSerial) {
  if (data.dateA === data.dateB && data.timeA === data.timeB) throw new Error('不能與同一節課互調');
  const subs = ss.getSheetByName(CONFIG.sheetSub).getDataRange().getDisplayValues().slice(1);
  const swaps = ss.getSheetByName(CONFIG.sheetSwap).getDataRange().getDisplayValues().slice(1);
  const ai = validateDateAndPeriod_(auth.weeks,data.dateA,data.timeA), bi = validateDateAndPeriod_(auth.weeks,data.dateB,data.timeB);
  const a = splitMembers_(data.teacherA), b = splitMembers_(data.teacherB);
  [[a,b,ai,bi,data.dateA,data.timeA,data.dateB,data.timeB,data.subA],[b,a,bi,ai,data.dateB,data.timeB,data.dateA,data.timeA,data.subB]].forEach(([group,other,fromWeek,toWeek,fromDate,fromTime,toDate,toTime,subject]) => {
    const actual = classLessonAt_(auth.baseData,subs,swaps,auth.weeks[fromWeek].dates,data.cls,fromDate,fromTime);
    if (splitMembers_(actual.teacher).sort().join('|') !== group.slice().sort().join('|')) throw new Error('授課成員已變更，請重新申請調課');
    group.forEach(name => {
      if (!Object.prototype.hasOwnProperty.call(auth.baseData.teacherSchedules,name)) throw new Error(name + ' 缺少課表，無法確認時段');
      const from = getIntegratedWeeklySchedule_(name,fromWeek,auth.baseData,subs,swaps,auth.weeks[fromWeek].dates).schedule[fromTime];
      const to = getIntegratedWeeklySchedule_(name,toWeek,auth.baseData,subs,swaps,auth.weeks[toWeek].dates).schedule[toTime];
      const source = from && from.type === 'in' ? from.sourceSerial : '';
      validateOriginalLesson_(from,data.cls,subject,name,source);
      if (!other.includes(name) && !isScheduleSlotAvailable_(to)) throw new Error(name + ' 在調入節次已有課務或教室使用紀錄');
      assertNoPendingReservation_(subs,swaps,name,fromDate,fromTime,ignoreSerial);
      assertNoPendingReservation_(subs,swaps,name,toDate,toTime,ignoreSerial);
    });
  });
}
function assertNoPendingReservation_(subs,swaps,name,date,time,ignoreSerial) {
  if (typeof triangleMeta_ === 'function') {
    const triangleConflict = swaps.some(r => {
      const m=triangleMeta_(r);
      return m && r[1]!==ignoreSerial && r[12]===CONFIG.STATUS_PENDING && m.lessons.some((l,i)=>splitMembers_(l.teacher).includes(name) && ((l.date===date && l.time===time)||(m.lessons[(i+1)%3].date===date && m.lessons[(i+1)%3].time===time)));
    });
    if(triangleConflict)throw new Error(name+' 的時段已有待確認三角調課');
    swaps=swaps.filter(r=>!triangleMeta_(r));
  }
  const conflict = subs.some(r => r[1] !== ignoreSerial && r[10] === CONFIG.STATUS_PENDING && r[7] === date && r[8] === time && splitMembers_(r[2]+' & '+r[3]).includes(name)) ||
    swaps.some(r => r[1] !== ignoreSerial && r[12] === CONFIG.STATUS_PENDING && ((r[6] === date && r[7] === time)||(r[9] === date && r[10] === time)) && splitMembers_(r[2]+' & '+r[3]).includes(name));
  if (conflict) throw new Error(name + ' 的時段已有待確認申請，請待該申請結案');
}
