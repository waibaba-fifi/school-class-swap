/** Browser-facing interfaces return only data needed by the UI. */
function requireSchoolUser_() {
  const email=String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  if(!schoolAccountAllowed_(email)) throw new Error('請使用學校帳號登入');
  const rows=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.sheetEmail).getDataRange().getDisplayValues();
  const row=rows.slice(1).find(r=>String(r[1]).trim().toLowerCase()===email);
  if(!row) throw new Error('帳號不在授權名單內');
  const name = String(row[0]).trim();
  const accounts = new Set(rows.slice(1).filter(r => String(r[0]).trim() === name)
    .map(r => String(r[1]).trim().toLowerCase()));
  return {name,email,role:row[2],isAdmin:row[2]==='管理員',uniqueLegacyName:accounts.size===1};
}
function getSystemInitData() {
  const result=getSystemInitData_();
  if(result.error) return result;
  const safe=JSON.parse(JSON.stringify(result));
  delete safe.baseData.emailTeacherDirectory;
  return safe;
}
function publicAdjustmentRows_(rows,isSwap,user) {
  return rows.map(raw=>{
    const row=raw.slice(0,18);
    const group=raw[17]?JSON.parse(raw[17]):null;
    let participant;
    if (Array.isArray(group?.people)) {
      participant = group.people.some(p => user.email && String(p.email).trim().toLowerCase() === user.email);
    } else if (group && 'inviteeEmail' in group) {
      participant = [group.applicantEmail,group.inviteeEmail].some(email => user.email && String(email).trim().toLowerCase() === user.email);
    } else {
      participant = user.uniqueLegacyName && splitMembers_(String(raw[2])+' & '+String(raw[3])).includes(user.name);
    }
    row[isSwap?14:12]='';
    if(!user.isAdmin&&!participant) {row[4]='';row[isSwap?13:11]='';if(!isSwap)row[9]='';}
    if(row[17]) {
      const meta=JSON.parse(row[17]);
      row[17]=JSON.stringify(meta.kind==='triangle'
        ? {kind:meta.kind,version:meta.version,groupId:meta.groupId,serials:meta.serials,
          sourceSerials:meta.sourceSerials,lessons:trianglePublicLessons_(meta.lessons),attrsA:meta.attrsA,attrsB:meta.attrsB,
          people:meta.people.map(p=>({name:p.name,accepted:p.accepted}))}
        : meta.kind==='subAttributes'
        ? {kind:meta.kind,version:meta.version,originalAttr:meta.originalAttr}
        : {version:meta.version,attrsA:meta.attrsA,attrsB:meta.attrsB,rooms:meta.rooms,
          people:(meta.people||[]).map(p=>({name:p.name,accepted:p.accepted}))});
    }
    return row;
  });
}
function htmlEscape_(value) {
  return String(value==null?'':value).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
}
function scriptValue_(value) {return JSON.stringify(value).replace(/</g,'\\u003c').replace(/\u2028/g,'\\u2028').replace(/\u2029/g,'\\u2029');}
function escapedFields_(obj) {return Object.fromEntries(Object.entries(obj).map(([k,v])=>[k,typeof v==='string'?htmlEscape_(v):v]));}

function printSecretHash_(secret) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, secret, Utilities.Charset.UTF_8).map(b=>(b&255).toString(16).padStart(2,'0')).join('');
}
function storePrintSecret_(secret) {
  const props=PropertiesService.getScriptProperties();
  props.setProperty('AUTO_PRINT_SECRET_HASH',printSecretHash_(secret));
  props.deleteProperty('AUTO_PRINT_SECRET');
}
function doPost(e) {
  let response;
  try {
    const body=JSON.parse(e.postData.contents);
    if(!isAutoPrintAuthorized_(body.secret)) throw new Error('未授權');
    if(!/^CHSHS-[a-f0-9]{32}$/.test(body.batchId || '')) throw new Error('無效列印批次');
    if(body.operation==='ticket') {
      const ticket=Utilities.getUuid().replace(/-/g,'')+Utilities.getUuid().replace(/-/g,'');
      CacheService.getScriptCache().put('print-ticket:'+ticket,JSON.stringify({secret:body.secret,batchId:body.batchId,isTest:body.isTest===true}),180);
      response={success:true,url:confirmationWebAppUrl_()+'?printTicket='+ticket};
    } else if(body.operation==='status') {
      const batch=readAutoPrintBatch_(body.batchId);
      response={success:true,known:batch!==null,empty:batch!==null && JSON.parse(batch).length===0};
    } else if(body.operation==='complete') {
      const result=autoPrintComplete_(body.secret,body.batchId);
      response={success:result.includes('已完成出單標記'),message:result.replace(/<[^>]*>/g,'')};
    } else throw new Error('不支援的操作');
  } catch(err) {response={success:false,error:'列印請求未授權、已失效或格式不正確'};}
  return ContentService.createTextOutput(JSON.stringify(response)).setMimeType(ContentService.MimeType.JSON);
}
function redeemPrintTicket_(ticket) {
  if(!/^[a-f0-9]{64}$/.test(ticket)) return HtmlService.createHtmlOutput('列印連結無效');
  const lock=LockService.getScriptLock();lock.waitLock(15000);
  try {
    const cache=CacheService.getScriptCache(),raw=cache.get('print-ticket:'+ticket);
    if(!raw) return HtmlService.createHtmlOutput('列印連結已使用或已過期');
    cache.remove('print-ticket:'+ticket);
    const item=JSON.parse(raw);
    return HtmlService.createHtmlOutput(createAutoPrintPage_(item.secret,item.isTest,item.batchId)).setTitle(item.batchId);
  } finally {lock.releaseLock();}
}
