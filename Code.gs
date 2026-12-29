// TONY LAB backend v3. Enable the Advanced Google Sheets service (Sheets v4).
// Existing columns are preserved: Bookings A:H, Chemicals A:G, ChemLogs A:F.
var LABS = ['RE126','RE132','RE220-1','RE306','RE308','AR303'];
var SUBMITTED_HEADER = '提交時間（台灣時間）';
var BOOKING_ADMIN_HEADERS = ['預約狀態','管理員取消原因','管理員取消時間（台灣時間）'];
var ADMIN_CANCELLED = '管理員取消';

function getContentResult(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function doGet(e) {
  try {
    var action = e && e.parameter && e.parameter.action;
    if (action === 'getSystemInfo') {
      return getContentResult({status:'success',version:3,ready:typeof Sheets !== 'undefined',rangedBookings:true,cancellation:"studentId",adminCancellation:true,adminPinSupported:true,submissionTimestamp:true,chemicalHistory:true,chemicalCatalog:true,announcements:true});
    }
    if (action === 'getAnnouncements') return getContentResult(getAnnouncementsData());
    if (action === 'getChemLogs') return getContentResult(getChemLogsData(e.parameter));
    if (action === 'getChemicals') return getContentResult(getChemicalsData());
    if (action === 'getBookings') return getContentResult(getBookingsData(e.parameter));
    return getContentResult({status:'error',message:'未知讀取動作'});
  } catch(err) { return getContentResult({status:'error',message:err.message}); }
}
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) throw Error('沒有收到資料');
    var p = JSON.parse(e.postData.contents);
    if (!p.data || typeof p.data !== 'object') throw Error('資料格式不正確');
    var result;
    if (p.action === 'addLabBooking') result = addLabBooking(p.data);
    else if (p.action === 'addChemLog') result = addChemLogAndDeduct(p.data);
    else if (p.action === 'deleteLabBooking') result = deleteLabBooking(p.data);
    else throw Error('未知寫入動作');
    return getContentResult(result);
  } catch(err) { return getContentResult({status:'error',message:err.message}); }
}
function sheet_(name) {
  var s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!s) throw Error('找不到工作表：'+name);
  return s;
}
function text_(v) { return v == null ? '' : String(v).trim(); }
function required_(v,label) { var t=text_(v); if(!t)throw Error('請填寫'+label); return t; }
function identity_(d) {
  required_(d.studentId,'學號'); required_(d.name,'姓名');
  if(LABS.indexOf(d.lab)===-1)throw Error('請選擇有效的實驗室');
}
function locked_(fn) {
  var lock=LockService.getScriptLock();
  if(!lock.tryLock(15000))throw Error('系統忙碌中，請稍後再試');
  try { return fn(); } finally { lock.releaseLock(); }
}
function cell_(v) {
  return {userEnteredValue:typeof v==='number'?{numberValue:v}:{stringValue:String(v)}};
}
function append_(s,rows) {
  return {appendCells:{sheetId:s.getSheetId(),rows:rows.map(function(r){return {values:r.map(cell_)};}),fields:'userEnteredValue'}};
}
function batch_(requests) {
  if(typeof Sheets==='undefined')throw Error('管理員請先啟用 Google Sheets API 進階服務');
  // Stock changes and logs are committed in ONE atomic Sheets request.
  Sheets.Spreadsheets.batchUpdate({requests:requests},SpreadsheetApp.getActiveSpreadsheet().getId());
}
function metadata_(s) {
  var data=s.getDataRange().getValues(),h=data[0]||[],req=[];
  if(h[8]===SUBMITTED_HEADER)return;
  if(h[8]==='Booking ID' && h[9]==='Cancel Hash') {
    if(h[10]!==SUBMITTED_HEADER) {
      for(var i=0;i<data.length;i++)if(text_(data[i][10]))throw Error('K 欄已有其他內容，未刪除任何欄位，請管理員確認');
    }
    if(s.getMaxColumns()<11)req.push({appendDimension:{sheetId:s.getSheetId(),dimension:'COLUMNS',length:11-s.getMaxColumns()}});
    req.push({deleteDimension:{range:{sheetId:s.getSheetId(),dimension:'COLUMNS',startIndex:8,endIndex:10}}});
  } else {
    for(var i=0;i<data.length;i++)if(text_(data[i][8]))throw Error('I 欄已有其他內容，請管理員確認');
    if(s.getMaxColumns()<9)req.push({appendDimension:{sheetId:s.getSheetId(),dimension:'COLUMNS',length:9-s.getMaxColumns()}});
  }
  req.push({updateCells:{start:{sheetId:s.getSheetId(),rowIndex:0,columnIndex:8},rows:[{values:[cell_(SUBMITTED_HEADER)]}],fields:'userEnteredValue'}});
  batch_(req);
}
// Append only missing management columns, preserving all existing booking data.
function bookingAdminColumns_(headers) {
  return BOOKING_ADMIN_HEADERS.map(function(h){return headers.indexOf(h);});
}
function bookingAdminMetadata_(s) {
  var headers=s.getDataRange().getValues()[0]||[],cols=bookingAdminColumns_(headers);
  var next=Math.max(9,headers.length),req=[];
  cols.forEach(function(col,i){
    if(col===-1){
      cols[i]=next++;
      req.push({updateCells:{start:{sheetId:s.getSheetId(),rowIndex:0,columnIndex:cols[i]},rows:[{values:[cell_(BOOKING_ADMIN_HEADERS[i])]}],fields:'userEnteredValue'}});
    }
  });
  if(!req.length)return cols;
  if(next>s.getMaxColumns())req.unshift({appendDimension:{sheetId:s.getSheetId(),dimension:'COLUMNS',length:next-s.getMaxColumns()}});
  batch_(req);
  return cols;
}
function adminCancelled_(row,headers) {
  var col=headers.indexOf(BOOKING_ADMIN_HEADERS[0]);
  return col>=0&&text_(row[col])===ADMIN_CANCELLED;
}
// Removes only the recognized old I:J columns; the timestamp column shifts to I.
function setupSystem() {
  return locked_(function(){
    chemicalMetadata_(sheet_('Chemicals'));chemicalLogMetadata_(sheet_('ChemLogs'));
    var bookings=sheet_('Bookings');metadata_(bookings);bookingAdminMetadata_(bookings);
    return {status:'success',message:'設定完成：已保留原有資料並新增管理員取消欄位'};
  });
}
function chemicalLogMetadata_(s) {
  var rows=s.getDataRange().getValues();
  if(rows[0] && rows[0][6]===SUBMITTED_HEADER)return;
  for(var i=0;i<rows.length;i++)if(text_(rows[i][6]))throw Error('ChemLogs 的 G 欄已有其他內容，請管理員確認');
  var requests=[];
  if(s.getMaxColumns()<7)requests.push({appendDimension:{sheetId:s.getSheetId(),dimension:'COLUMNS',length:7-s.getMaxColumns()}});
  requests.push({updateCells:{start:{sheetId:s.getSheetId(),rowIndex:0,columnIndex:6},rows:[{values:[cell_(SUBMITTED_HEADER)]}],fields:'userEnteredValue'}});
  batch_(requests);
}
function getChemLogsData(p) {
  p=p||{};
  var s=sheet_('ChemLogs'),last=s.getLastRow();
  var before=p.before==null||p.before===''?last+1:Number(p.before);
  if(!isFinite(before)||before%1!==0||before<2)throw Error('紀錄頁碼無效');
  var end=Math.min(last,before-1),start=Math.max(2,end-49);
  if(end<2)return {records:[],nextBefore:null};
  var rows=s.getRange(start,1,end-start+1,Math.min(7,s.getMaxColumns())).getValues();
  return {records:rows.reverse().map(function(r){return {
    name:text_(r[1]),lab:text_(r[2]),chemical:text_(r[3]),amount:text_(r[4]),
    submittedAt:r[6] instanceof Date?Utilities.formatDate(r[6],'Asia/Taipei','yyyy-MM-dd HH:mm:ss.SSS'):text_(r[6])
  };}),nextBefore:start>2?start:null};
}
var CHEM_HEADERS=['藥劑分類','管理分類','濃度與規格','用途必填'];
function chemicalMetadata_(s){
  var rows=s.getDataRange().getValues(),headers=(rows[0]||[]).slice(),start=Math.max(7,headers.length),missing=CHEM_HEADERS.filter(function(h){return headers.indexOf(h)===-1;});
  if(!missing.length)return;
  var req=[],end=start+missing.length;
  if(s.getMaxColumns()<end)req.push({appendDimension:{sheetId:s.getSheetId(),dimension:'COLUMNS',length:end-s.getMaxColumns()}});
  req.push({updateCells:{start:{sheetId:s.getSheetId(),rowIndex:0,columnIndex:start},rows:[{values:missing.map(cell_)}],fields:'userEnteredValue'}});batch_(req);
}
function chemicalConfig_(row,headers){
  function value(h){var i=headers.indexOf(h);return i<0?'':text_(row[i]);}
  function tags(h){return value(h).split(/[,，、;；|\n]+/).map(text_).filter(function(t){return t;});}
  // Blank / unrecognized rules default to required. No legal classification is inferred.
  var optional=['否','選填','false','0','no'].indexOf(value('用途必填').toLowerCase())!==-1;
  return {categories:tags('藥劑分類'),controlCategories:tags('管理分類'),spec:value('濃度與規格'),purposeRequired:!optional};
}
function getChemicalsData() {
  var rows=sheet_('Chemicals').getDataRange().getValues(),headers=rows[0]||[];
  return rows.slice(1).filter(function(r){return text_(r[0]);}).map(function(r){
    var config=chemicalConfig_(r,headers);
    return {name:String(r[0]),english:r[1],formula:r[2],cas:text_(r[3])||'無',
      stockState:text_(r[4])===''?'unset':(!isFinite(Number(r[4]))||Number(r[4])<0?'invalid':'set'),
      safeConfigured:text_(r[5])!==''&&isFinite(Number(r[5]))&&Number(r[5])>=0,
      stock:r[4]===''||!isFinite(Number(r[4]))?0:Number(r[4]),safe:r[5]===''||!isFinite(Number(r[5]))?0:Number(r[5]),unit:text_(r[6]),
      categories:config.categories,controlCategories:config.controlCategories,spec:config.spec,purposeRequired:config.purposeRequired};
  });
}
function dateValue_(v) {
  if(v instanceof Date)return Utilities.formatDate(v,SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(),"yyyy-MM-dd'T'HH:mm");
  return String(v||'');
}
function rangeDay_(value) {
  var s=String(value||''),m=/^(\d{4})-(\d{2})-(\d{2})$/.exec(s);
  if(!m)throw Error('查詢範圍須為 YYYY-MM-DD 日期');
  var d=new Date(Date.UTC(+m[1],+m[2]-1,+m[3]));
  if(d.toISOString().slice(0,10)!==s)throw Error('查詢日期無效');
  return s+'T00:00';
}
function bookingKey_(r,headers) {
  if(headers && headers[8]==='Booking ID' && text_(r[8]))return text_(r[8]);
  var fields=r.slice(0,8).map(function(v,i){return i===3||i===4?dateValue_(v):text_(v);});
  var submitted=headers && headers[8]===SUBMITTED_HEADER?r[8]:r[10];
  fields.push(submitted instanceof Date?submitted.toISOString():text_(submitted));
  return 'booking-'+hash_(JSON.stringify(fields));
}
function getBookingsData(params) {
  params=params||{};
  var first=Utilities.formatDate(new Date(),SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(),'yyyy-MM')+'-01';
  var next=new Date(first+'T00:00:00Z');next.setUTCMonth(next.getUTCMonth()+1);
  var from=rangeDay_(params.start||first),to=rangeDay_(params.end||next.toISOString().slice(0,10));
  if(to<=from||Date.parse(to+'Z')-Date.parse(from+'Z')>93*86400000)throw Error('查詢範圍須大於零且不超過 93 天');
  // Filter before building public event objects. The spreadsheet is still scanned;
  // this bounds browser transfer/rendering, not the cost of the source-table scan.
  var all=sheet_('Bookings').getDataRange().getValues(),headers=all[0]||[],rows=all.slice(1);
  var events=rows.filter(function(r){
    if(!text_(r[0]))return false;
    var start=dateValue_(r[3]),end=dateValue_(r[4]);
    return start<to && (end?end>from:start>=from);
  }).map(function(r){
    var id=bookingKey_(r,headers),cancelled=adminCancelled_(r,headers),cols=bookingAdminColumns_(headers);
    return {id:id,title:r[2]+' - '+r[1],start:dateValue_(r[3]),end:dateValue_(r[4]),
      extendedProps:{user:r[1],lab:r[2],device:r[5]||'無',purpose:r[6]||'無',note:r[7]||'無',
        bookingId:id,bookingEnd:dateValue_(r[4]),canCancel:!cancelled,adminCancelled:cancelled,
        cancelReason:cancelled?text_(r[cols[1]]):''}};
  }); // Never publish the student ID, cancel hash, or mutable spreadsheet row number.
  return {events:events,rangeStart:from.slice(0,10),rangeEnd:to.slice(0,10)};
}
function validTime_(v) {
  var m=/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})$/.exec(String(v||''));
  if(!m)throw Error('請填寫完整日期與時間');
  var y=+m[1],mo=+m[2],day=+m[3],h=+m[4],min=+m[5];
  var t=new Date(Date.UTC(y,mo-1,day,h,min));
  if(y<1900||mo<1||mo>12||day<1||h>23||min>59||min%5!==0||t.getUTCDate()!==day||t.getUTCMonth()!==mo-1)throw Error('日期無效，或分鐘不是五分鐘單位');
  return t.getTime();
}
function hash_(v) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,v,Utilities.Charset.UTF_8).map(function(b){return ('0'+((b+256)%256).toString(16)).slice(-2);}).join('');
}
function addLabBooking(d) {
  // Server receipt time, captured before waiting for the write lock. Never trust client time.
  var submittedAt=Utilities.formatDate(new Date(),'Asia/Taipei','yyyy-MM-dd HH:mm:ss.SSS');
  identity_(d);required_(d.device,'使用儀器');required_(d.purpose,'使用用途');
  if(validTime_(d.end)<=validTime_(d.start))throw Error('結束時間必須晚於開始時間');
  return locked_(function(){
    var s=sheet_('Bookings');metadata_(s);
    var row=[text_(d.studentId),text_(d.name),d.lab,d.start,d.end,text_(d.device),text_(d.purpose),text_(d.note)||'無',submittedAt];
    batch_([append_(s,[row])]);
    var id=bookingKey_(row,[null,null,null,null,null,null,null,null,SUBMITTED_HEADER]);
    return {status:'success',message:'預約已完成。進入實驗室後請於群組報到；使用藥劑後請另行登記。',bookingId:id};
  });
}
function addChemLogAndDeduct(d) {
  var submittedAt=Utilities.formatDate(new Date(),'Asia/Taipei','yyyy-MM-dd HH:mm:ss.SSS');
  identity_(d);
  if(!Array.isArray(d.chemList)||!d.chemList.length)throw Error('至少需登記一項藥劑');
  var totals=Object.create(null);
  d.chemList.forEach(function(c){
    if(!c)throw Error('藥劑內容不完整');
    var name=required_(c.name,'藥劑名稱'),amount=Number(c.amount);
    if(!isFinite(amount)||amount<=0)throw Error('藥劑用量必須是大於 0 的數字');
    totals[name]=(totals[name]||0)+amount;
    if(!isFinite(totals[name]))throw Error('用量超出有效範圍');
  });
  return locked_(function(){
    var chem=sheet_('Chemicals'),log=sheet_('ChemLogs'),rows=chem.getDataRange().getValues(),req=[],logs=[];
    chemicalLogMetadata_(log);
    Object.keys(totals).forEach(function(name){
      var matches=[];for(var i=1;i<rows.length;i++)if(String(rows[i][0])===name)matches.push(i);
      if(matches.length!==1)throw Error(matches.length?'藥劑名称重複，請管理員處理：'+name:'找不到藥劑：'+name);
      var i=matches[0],stock=Number(rows[i][4]),amount=totals[name];
      var config=chemicalConfig_(rows[i],rows[0]||[]),purposes=[];
      d.chemList.filter(function(c){return text_(c.name)===name;}).forEach(function(c){
        var purpose=text_(c.purpose);if(config.purposeRequired&&!purpose)throw Error('請填寫 '+name+' 的使用用途');
        if(purpose.length>500)throw Error('使用用途請勿超過 500 字');
        if(purpose&&purposes.indexOf(purpose)===-1)purposes.push(purpose);
      });
      var note=(purposes.length?'用途：'+purposes.join('；'):'')+(text_(d.note)?(purposes.length?'；':'')+'備註：'+text_(d.note):'');
      if(rows[i][4]===''||!isFinite(stock)||stock<0)throw Error('庫存未正確設定：'+name);
      var remainder=stock-amount,tolerance=Number.EPSILON*Math.max(1,Math.abs(stock),Math.abs(amount))*8;
      if(remainder < -tolerance)throw Error('庫存不足：'+name+'（目前 '+stock+' '+text_(rows[i][6])+'）');
      req.push({updateCells:{start:{sheetId:chem.getSheetId(),rowIndex:i,columnIndex:4},rows:[{values:[cell_(Math.max(0,Number(remainder.toPrecision(15))))]}],fields:'userEnteredValue'}});
      logs.push([text_(d.studentId),text_(d.name),d.lab,name,amount+' '+text_(rows[i][6]),note||'無',submittedAt]);
    });
    req.push(append_(log,logs));batch_(req);
    return {status:'success',message:'藥劑登記成功，庫存已更新。'};
  });
}
// Administrator credentials remain in private Script Properties, never in client code.
// All checks occur inside the existing script lock. The global failure counter
// prevents spraying a short PIN across multiple bookings or browser sessions.
function adminCredentialMatches_(credential,ordinaryMatch,adminPhase) {
  var props=PropertiesService.getScriptProperties();
  var secret=props.getProperty('ADMIN_CANCEL_CODE');
  var validFormat=function(v){return /^[0-9]{7}$/.test(v)||(v.length>=16&&v.length<=512);};
  if(!secret||!validFormat(secret)||!validFormat(credential))return false;
  var a=hash_(secret),b=hash_(credential),diff=0;
  for(var i=0;i<a.length;i++)diff|=a.charCodeAt(i)^b.charCodeAt(i);
  // Correct ordinary student IDs remain usable even during admin throttling.
  if(ordinaryMatch&&!adminPhase&&diff!==0)return false;
  var now=Date.now(),stateKey='ADMIN_CANCEL_ATTEMPT_LIMIT',state={failures:0,until:0};
  try { state=JSON.parse(props.getProperty(stateKey)||'{}')||{}; } catch(e) {}
  if(!(state.until>now))state={failures:0,until:now+15*60*1000};
  if(state.failures>=10)throw Error('取消未完成，請聯繫管理員。');
  if(diff===0){props.deleteProperty(stateKey);return true;}
  state.failures=(Number(state.failures)||0)+1;
  props.setProperty(stateKey,JSON.stringify(state));
  return false;
}
function deleteLabBooking(d) {
  var id=required_(d.bookingId,'預約編號'),credential=required_(d.credential==null?d.studentId:d.credential,'學號');
  var adminPhase=d.adminCancel===true,reason=text_(d.reason);
  return locked_(function(){
    var s=sheet_('Bookings'),rows=s.getDataRange().getValues(),headers=rows[0]||[],index=-1;
    for(var i=1;i<rows.length;i++)if(bookingKey_(rows[i],headers)===id){if(index!==-1)throw Error('取消未完成，請聯繫管理員。');index=i;}
    if(index===-1||adminCancelled_(rows[index],headers))throw Error('取消未完成，請聯繫管理員。');
    var ordinaryMatch=text_(rows[index][0]).toUpperCase()===credential.toUpperCase();
    var admin=adminCredentialMatches_(credential,ordinaryMatch,adminPhase||!!reason);
    // A reason or administrator confirmation can never fall back to student deletion.
    if((adminPhase||reason)&&!admin)throw Error('取消未完成，請聯繫管理員。');
    if(admin){
      // First step is read-only; the reason confirmation verifies the code again.
      if(!adminPhase)return {status:'reason_required'};
      if(!reason||reason.length>500)throw Error('取消未完成，請聯繫管理員。');
      var cols=bookingAdminMetadata_(s);
      var values=[ADMIN_CANCELLED,reason,Utilities.formatDate(new Date(),'Asia/Taipei','yyyy-MM-dd HH:mm:ss.SSS')];
      batch_(cols.map(function(col,i){return {updateCells:{start:{sheetId:s.getSheetId(),rowIndex:index,columnIndex:col},rows:[{values:[cell_(values[i])]}],fields:'userEnteredValue'}};}));
      return {status:'success',adminCancelled:true};
    }
    if(!ordinaryMatch)throw Error('取消未完成，請聯繫管理員。');
    batch_([{deleteDimension:{range:{sheetId:s.getSheetId(),dimension:'ROWS',startIndex:index,endIndex:index+1}}}]);
    return {status:'success',message:'此筆預約已取消'};
  });
}

// Announcements: publish and unpublish from the Announcements sheet.
var ANNOUNCEMENT_HEADERS=['顯示','公告分類','公告標題','公告內容','發布日期','有效期限','置頂','英文標題','英文內容'];
var ANNOUNCEMENT_CATEGORIES=['重要通知','儀器維護','系統公告','實驗室管理','一般公告'];

function setupAnnouncements(){
  return locked_(function(){
    var ss=SpreadsheetApp.getActiveSpreadsheet();
    var s=ss.getSheetByName('Announcements');
    if(s&&s.getLastRow()>0){
      announcementHeaders_(s);
      if(s.getMaxRows()<2)s.insertRowsAfter(1,1);
      s.getRange(2,2,s.getMaxRows()-1,1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(ANNOUNCEMENT_CATEGORIES,true).setAllowInvalid(false).build());
      return {status:'success',message:'已更新公告分類，原資料保留。'};
    }
    if(!s)s=ss.insertSheet('Announcements');
    if(s.getMaxColumns()<9)s.insertColumnsAfter(s.getMaxColumns(),9-s.getMaxColumns());
    if(s.getMaxRows()<2)s.insertRowsAfter(s.getMaxRows(),2-s.getMaxRows());
    var n=s.getMaxRows()-1;
    s.getRange(1,1,1,9).setValues([ANNOUNCEMENT_HEADERS]).setBackground('#0d3b2e').setFontColor('#ffffff').setFontWeight('bold');
    s.setFrozenRows(1);
    s.getRange(2,1,n,1).insertCheckboxes();
    s.getRange(2,7,n,1).insertCheckboxes();
    s.getRange(2,2,n,1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(ANNOUNCEMENT_CATEGORIES,true).setAllowInvalid(false).build());
    s.getRange(2,5,n,2).setNumberFormat('yyyy-mm-dd');
    s.getRange(2,4,n,1).setWrap(true);
    s.getRange(2,9,n,1).setWrap(true);
    [70,130,280,440,120,120,70,280,440].forEach(function(w,i){s.setColumnWidth(i+1,w);});
    return {status:'success',message:'Announcements 設定完成，可新增公告。'};
  });
}
function announcementHeaders_(s){
  var headers=s.getMaxColumns()>=9?s.getRange(1,1,1,9).getValues()[0]:[];
  if(!ANNOUNCEMENT_HEADERS.every(function(h,i){return text_(headers[i])===h;}))
    throw Error('Announcements 欄位不符，請聯繫管理員');
}
function announcementDate_(value){
  if(value instanceof Date && !isNaN(value.getTime()))return Utilities.formatDate(value,'Asia/Taipei','yyyy-MM-dd');
  var m=text_(value).match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})$/);
  if(!m)return '';
  var y=Number(m[1]),mo=Number(m[2]),d=Number(m[3]),date=new Date(Date.UTC(y,mo-1,d));
  if(date.getUTCFullYear()!==y||date.getUTCMonth()!==mo-1||date.getUTCDate()!==d)return '';
  return m[1]+'-'+('0'+mo).slice(-2)+'-'+('0'+d).slice(-2);
}
function announcementChecked_(v){return v===true||/^(true|是|顯示|1)$/i.test(text_(v));}
function getAnnouncementsData(){
  var s=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Announcements');
  if(!s||s.getLastRow()===0)return {status:'success',announcements:[]};
  announcementHeaders_(s);
  var last=s.getLastRow();
  if(last<2)return {status:'success',announcements:[]};
  var today=Utilities.formatDate(new Date(),'Asia/Taipei','yyyy-MM-dd');
  var rows=s.getRange(2,1,last-1,9).getValues(), result=[];
  rows.forEach(function(r,i){
    var title=text_(r[2]),body=text_(r[3]),date=announcementDate_(r[4]),expires=announcementDate_(r[5]);
    if(!announcementChecked_(r[0])||!title||!body||!date||date>today)return;
    if(text_(r[5])&&(!expires||expires<date))return;
    var category=ANNOUNCEMENT_CATEGORIES.indexOf(text_(r[1]))>=0?text_(r[1]):'一般公告';
    result.push({category:category,title:title,body:body,date:date,expires:expires,pinned:announcementChecked_(r[6]),titleEn:text_(r[7]),bodyEn:text_(r[8]),active:!expires||expires>=today,order:i});
  });
  result.sort(function(a,b){return b.date.localeCompare(a.date)||b.order-a.order;});
  return {status:'success',announcements:result.map(function(a){delete a.order;return a;})};
}
