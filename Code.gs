// TONY LAB backend v3. Enable the Advanced Google Sheets service (Sheets v4).
// Existing columns are preserved: Bookings A:H, Chemicals A:G, ChemLogs A:F.
var LABS = ['RE126','RE132','RE220-1','RE306','RE308','AR303'];
var SUBMITTED_HEADER = '提交時間（台灣時間）';
var BOOKING_ADMIN_HEADERS = ['預約狀態','管理員取消原因','管理員取消時間（台灣時間）','取消人姓名','取消人學號','取消身分','使用者取消原因','使用者取消時間（台灣時間）'];
var ADMIN_CANCELLED = '管理員取消';

function getContentResult(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function doGet(e) {
  try {
    var action = e && e.parameter && e.parameter.action;
    if (action === 'getSystemInfo') {
      return getContentResult({status:'success',version:3,ready:typeof Sheets !== 'undefined',rangedBookings:true,cancellation:"studentId",adminCancellation:true,adminPinSupported:true,submissionTimestamp:true,chemicalHistory:true,chemicalCatalog:true,announcements:true,staffPortal:true,dashboard:90});
    }
    if(action==='pauseStatus')return getContentResult(pause78_(settings_()));
    if(action==='labStatus')return getContentResult(publicLab_());
    if (action === 'getAnnouncements') return getContentResult(getAnnouncementsData());
    if (action === 'getChemLogs') return getContentResult(getChemLogsData(e.parameter));
    if (action === 'getChemicals') return getContentResult(chem31_(e.parameter));
    if (action === 'getBookings') return getContentResult(getBookingsData(e.parameter));
    return getContentResult({status:'error',message:'未知讀取動作'});
  } catch(err) { return getContentResult({status:'error',message:err.message}); }
}
function doPost(e) {
 pending80_=[];
 var response=post80_(e);
 try{drain80_(pending80_)}catch(e){}
 return response;
}
function post80_(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) throw Error('沒有收到資料');
    var p = JSON.parse(e.postData.contents);
    if (!p.data || typeof p.data !== 'object') throw Error('資料格式不正確');
    var result;
    if (p.action === 'staff') return getContentResult(staff_(p.data));
    else if(p.action==='editBooking'||p.action==='readBooking')result=locked_(function(){return revise77_(p.data,false,p.action==='readBooking');});
    else if (p.action === 'addLabBooking') result = addLabBooking(p.data);
    else if (p.action === 'addChemLog') result = addChemLogAndDeduct(p.data);
    else if(p.action==='previewCancel87')result=cancelBooking_(Object.assign({},p.data,{preview:true}),false);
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
  d.studentId=sid73(noSpace80_(d.studentId));d.name=noSpace80_(d.name);required_(d.studentId,'學號'); required_(d.name,'姓名');
  if(!labOK80_(d.lab))throw Error('請選擇有效的實驗室');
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
  try{props80_().setProperty('GEN31',Utilities.getUuid())}catch(ignore){}
  // Stock changes and logs are committed in ONE atomic Sheets request.
  Sheets.Spreadsheets.batchUpdate({requests:requests},SpreadsheetApp.getActiveSpreadsheet().getId());
  try{props80_().setProperty('GEN31',Utilities.getUuid())}catch(ignore){}
}
function metadata_(s) {
  if(head31_(s)[8]===SUBMITTED_HEADER)return;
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
  var headers=head31_(s)||[],cols=bookingAdminColumns_(headers);
  var next=Math.max(9,headers.length),req=[];
  cols.forEach(function(col,i){
    if(col!==headers.lastIndexOf(BOOKING_ADMIN_HEADERS[i])||col>=0&&col<9)throw Error();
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
  return col>=0&&[ADMIN_CANCELLED,'預約人取消','組員取消'].includes(text_(row[col]));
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
  if(head31_(s)[6]===SUBMITTED_HEADER)return;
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
  const all=[sheet_('ChemLogs'),...vault31_('ChemLogs')]
  const parts=String(p.before||'').split(':')
  const k=parts.length===2?Number(parts[0]):0
  if(!Number.isInteger(k)||!all[k])throw Error('請更新紀錄')
  const s=all[k],last=s.getLastRow(),more=k+1<all.length?(k+1)+':':null
  p={before:parts.pop()}
  var before=p.before==null||p.before===''?last+1:Number(p.before);
  if(!isFinite(before)||before%1!==0||before<2)throw Error('紀錄頁碼無效');
  var end=Math.min(last,before-1),start=Math.max(2,end-49);
  if(end<2&&more)return getChemLogsData({before:more});if(end<2)return {records:[],nextBefore:null};
  var rows=s.getRange(start,1,end-start+1,Math.min(7,s.getMaxColumns())).getValues();
  return {records:rows.reverse().map(function(r){return {
    name:text_(r[1]),lab:text_(r[2]),chemical:text_(r[3]),amount:text_(r[4]),
    submittedAt:r[6] instanceof Date?Utilities.formatDate(r[6],'Asia/Taipei','yyyy-MM-dd HH:mm:ss.SSS'):text_(r[6])
  };}),nextBefore:start>2?(k?k+':'+start:start):more};
}
var CHEM_HEADERS=['藥劑分類','管理分類','濃度與規格','用途必填','存放位置','有效期限'];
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
  return {location:value('存放位置'),expiry:date80_(row[headers.indexOf('有效期限')]),categories:tags('藥劑分類'),controlCategories:tags('管理分類'),spec:value('濃度與規格'),purposeRequired:!optional};
}
function getChemicalsData() {
  var rows=sheet_('Chemicals').getDataRange().getValues(),headers=rows[0]||[];
  return rows.slice(1).filter(function(r){return text_(r[0]);}).map(function(r){
    var config=chemicalConfig_(r,headers);
    return {name:String(r[0]),english:r[1],formula:r[2],cas:text_(r[3])||'無',
      stockState:text_(r[4])===''?'unset':(!isFinite(Number(r[4]))||Number(r[4])<0?'invalid':'set'),
      safeConfigured:text_(r[5])!==''&&isFinite(Number(r[5]))&&Number(r[5])>=0,
      stock:r[4]===''||!isFinite(Number(r[4]))?0:Number(r[4]),safe:r[5]===''||!isFinite(Number(r[5]))?0:Number(r[5]),unit:text_(r[6]),
      location:config.location,expiry:config.expiry,categories:config.categories,controlCategories:config.controlCategories,spec:config.spec,purposeRequired:config.purposeRequired};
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
  const run=()=>{
   const tabs=[sheet_('Bookings')]
   if(+from.slice(0,4)<+clock_().slice(0,4)&&typeof SpreadsheetApp.getActiveSpreadsheet().getSheets==='function')tabs.push(...vault31_('Bookings').filter(sh=>+sh.getName().split('_')[2]>=+from.slice(0,4)))
   return {events:tabs.flatMap(s=>events31_(s,from,to)),rangeStart:from.slice(0,10),rangeEnd:to.slice(0,10)}
  }
  return +from.slice(0,4)<+clock_().slice(0,4)&&typeof LockService!=='undefined'&&LockService.getScriptLock?read31_(run):run()
}
function events31_(s,from,to){
  const all=dated31_(s,from,to),headers=all[0]||[],rows=all.slice(1)
  var events=rows.filter(function(r){
    if(adminCancelled_(r,headers)&&text_(r[headers.indexOf('預約狀態')])!==ADMIN_CANCELLED)return false;
    if(!text_(r[0]))return false;
    var start=dateValue_(r[3]),end=dateValue_(r[4]);
    return start<to && (end?end>from:start>=from);
  }).map(function(r){
    var id=bookingKey_(r,headers),cancelled=adminCancelled_(r,headers),cols=bookingAdminColumns_(headers);
    return {id:id,title:r[2]+' - '+r[1],start:dateValue_(r[3]),end:dateValue_(r[4]),
      extendedProps:{user:r[1],lab:r[2],device:r[5]||'無',purpose:r[6]||'無',note:r[7]||'無',
        bookingId:id,people:1+(team77_(r,headers)||[]).length,bookingEnd:dateValue_(r[4]),canCancel:!cancelled,adminCancelled:cancelled,
        cancelReason:cancelled?text_(r[cols[1]]):''}};
  }); // Never publish the student ID, cancel hash, or mutable spreadsheet row number.
  return events;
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
var TEAM77_='共同實驗人員',EDIT77_='最後修改時間';
function team77_(r,h){
 var raw=text_(r[h.indexOf(TEAM77_)]);
 if(!raw)return [];
 try{var a=JSON.parse(raw);if(Array.isArray(a)&&a.every(function(x){return x&&typeof x.name==='string'&&typeof x.student==='string'}))return a;}catch(e){}
 return null;
}
function teamInput77_(d,before){
 var a=d.team===undefined?[]:d.team,seen=new Set([sid73(d.studentId)]);
 if(!Array.isArray(a)||a.length>30||!before)throw Error();
 return a.map(function(x){
  var member=Number.isInteger(x.keep)?before[x.keep]:x;
  if(!member)throw Error();
  var id=sid73(member.student),name=noSpace80_(member.name);
  if(!id||/^0+$/.test(id)||id.length>40||!name||name.length>80||seen.has(id))throw Error();
  seen.add(id);return {name:name,student:id};
 });
}
function columns77_(s,h,req){
 var next=h.length;
 var cols=[TEAM77_,EDIT77_].map(function(k){
  var i=h.indexOf(k);
  if(i!==h.lastIndexOf(k)||i>=0&&i<9)throw Error();
  if(i<0){i=next++;req.push(staffCell_(s,1,i+1,k));}
  return i;
 });
 if(next>s.getMaxColumns())req.unshift({appendDimension:{sheetId:s.getSheetId(),dimension:'COLUMNS',length:next-s.getMaxColumns()}});
 return cols;
}
function rev77_(r,h){return hash_(JSON.stringify([r.slice(0,9),team77_(r,h),r[h.indexOf(EDIT77_)]||'',bookingAdminColumns_(h).map(function(i){return r[i]||''})]));}
function actor87_(r,h,id,allow){
 const sid=sid73(id);
 if(!sid)return null;
 if(sid===sid73(r[0]))return {name:text_(r[1]),student:sid,role:'預約人'};
 if(!allow||/^0+$/.test(sid))return null;
 const found=(team77_(r,h)||[]).filter(x=>sid73(x.student)===sid);
 return found.length===1?{name:found[0].name,student:sid,role:'共同實驗人員'}:null;
}
function cancelMeta87_(r,h){
 const k=bookingAdminColumns_(h),admin=r[k[0]]===ADMIN_CANCELLED;
 return {cancelRole:text_(r[k[5]])||(admin?'管理員':''),cancelName:text_(r[k[3]])||(admin?'管理員':''),cancelStudent:text_(r[k[4]]),cancelTime:dateValue_(r[k[admin?2:7]]),reason:adminCancelled_(r,h)?text_(r[k[admin?1:6]])||'未填寫':''};
}
function revise77_(d,staff,readOnly){
 var c=settings_(),now=clock_(),changed={status:'changed'};
 if(!staff&&c.maintenance)return {status:'maintenance'};
 var s=sheet_('Bookings'),a=s.getDataRange().getValues(),h=a[0],matches=[];
 for(var i=1;i<a.length;i++)if(bookingKey_(a[i],h)===d.id)matches.push(i);
 if(matches.length!==1)return changed;
 var idx=matches[0],r=a[idx],restore=staff&&d.op==='restore',team=team77_(r,h),rev=rev77_(r,h);
 const actor=staff?null:actor87_(r,h,d.studentId,c.teamEdit);
 if(!team||!staff&&!actor||restore&&c.canRestore===false||adminCancelled_(r,h)!==restore||dateValue_(r[4])<=now||!restore&&dateValue_(r[3])<=now)return changed;
 if(readOnly)return {status:'success',booking:{id:d.id,rev:rev,lab:r[2],start:dateValue_(r[3]),end:dateValue_(r[4]),use:text_(r[6]),note:text_(r[7]),device:text_(r[5]),team:team.map(function(x,i){return {name:x.name,keep:i}})}};
 if(d.rev!==rev||keys_().some(function(x){return x.id===d.id&&!x.back}))return changed;
 var q={studentId:text_(r[0]),name:text_(r[1]),lab:restore?r[2]:d.lab,start:restore?dateValue_(r[3]):d.start,end:restore?dateValue_(r[4]):d.end,device:text_(restore?r[5]:d.device),purpose:text_(restore?r[6]:d.purpose),note:text_(restore?r[7]:d.note)||'無',confirmOverlap:d.confirmOverlap===true,acceptConflict:d.acceptConflict};
 identity_(q);required_(q.purpose,'用途');required_(q.device,'儀器');
 if(!restore&&(validTime_(q.end)<=validTime_(q.start)||q.start<=now))return {status:'past'};
 q.team=teamInput77_({studentId:q.studentId,team:restore?team:d.team},team);
 var check=check77_(q,d.id,restore);
 if(check)return check;
 var req=[],cols=columns77_(s,h,req);
 if(restore){
  bookingAdminColumns_(h).forEach(function(k,i){
   if(k<0&&i>=3)return;
   if(k<0||k<9||h.lastIndexOf(h[k])!==k)throw Error();
   var item=staffCell_(s,idx+1,k+1,'');item.updateCells.rows[0].values=[{}];req.push(item);
  });
 }else{
  [q.lab,q.start,q.end,q.device,q.purpose,q.note].forEach(function(v,j){req.push(staffCell_(s,idx+1,j+3,v));});
  req.push(staffCell_(s,idx+1,cols[0]+1,JSON.stringify(q.team)));
 }
 req.push(staffCell_(s,idx+1,cols[1]+1,Utilities.formatDate(new Date(),'Asia/Taipei','yyyy-MM-dd HH:mm:ss.SSS')));
 var after=r.slice();
 if(!restore)[q.lab,q.start,q.end,q.device,q.purpose,q.note].forEach(function(v,j){after[j+2]=v});
 var newId=bookingKey_(after,h);
 var snap=original80_(r,h),next={lab:q.lab,name:q.name,start:q.start,end:q.end,device:q.device,purpose:q.purpose,note:q.note,team:q.team};
 if(restore)Object.assign(snap,cancelMeta87_(r,h));
 if(actor)next.editor=actor.name+' · '+actor.student;
 req.push(append_(extra_('BookingChanges',EDIT80_,true),[[d.id,newId,clock_(),restore?'恢復':staff?'管理員修改':actor.role+'修改',JSON.stringify(snap),JSON.stringify(next)]]));
 batch_(req);q.restored81=restore;
 if(!restore&&(snap.start.slice(0,16)!==q.start||snap.end.slice(0,16)!==q.end))q.oldTime32=snap.start.replace('T',' ')+' – '+snap.end.replace('T',' ');
 notify80_('edit',q,q.overlap80||q.gear32);return {status:'success'};
}
function addLabBooking(d) {
  // Server receipt time, captured before waiting for the write lock. Never trust client time.
  var submittedAt=Utilities.formatDate(new Date(),'Asia/Taipei','yyyy-MM-dd HH:mm:ss.SSS');
  identity_(d);required_(d.device,'使用儀器');required_(d.purpose,'使用用途');
  if(validTime_(d.end)<=validTime_(d.start))throw Error('結束時間必須晚於開始時間');
  return locked_(function(){
    if(settings_().maintenance)return {status:'maintenance'};
    d.team=teamInput77_(d,[]);
    var check=check77_(d,'',false);if(check)return check;
    var s=sheet_('Bookings');metadata_(s);
    var row=[text_(d.studentId),text_(d.name),d.lab,d.start,d.end,text_(d.device),text_(d.purpose),text_(d.note)||'無',submittedAt];
    var req=[];
    if(d.team.length){
     var cols=columns77_(s,head31_(s),req);
     while(row.length<cols[0])row.push('');
     row.push(JSON.stringify(d.team));
    }
    req.push(append_(s,[row]));batch_(req);
    notify80_('new',d,d.overlap80||d.gear32,submittedAt);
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
    if(settings_().maintenance)return {status:'maintenance'};
    var chem=sheet_('Chemicals'),log=sheet_('ChemLogs'),rows=chem.getDataRange().getValues(),req=[],logs=[];
    chemicalLogMetadata_(log);
    var warnings=[],prefs=settings_(),threshold=prefs.ratio||50,alerts=[];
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
      if(prefs.advanced&&prefs.bulk81&&amount>=stock*threshold/100)warnings.push([name,amount,stock,text_(rows[i][6])]);
      alerts.push([rows[i],remainder]);
      logs.push([text_(d.studentId),text_(d.name),d.lab,name,amount+' '+text_(rows[i][6]),note||'無',submittedAt]);
    });
    var marker=hash_(JSON.stringify(warnings));
    if(warnings.length&&d.large!==marker)return {status:'large',warnings:warnings,marker:marker};
    req.push(append_(log,logs));batch_(req);alerts.forEach(function(x){low80_(x[0],x[1])});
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
function deleteLabBooking(d) { return cancelBooking_(d,false); }
function cancelBooking_(d,verified) {
  var id=required_(d.bookingId,'預約編號'),credential=verified?'':required_(d.credential==null?d.studentId:d.credential,'學號');
  var adminPhase=d.adminCancel===true,reason=text_(d.reason);
  return locked_(function(){
    const c=settings_();
    if(!verified&&c.maintenance)return {status:'maintenance'};
    const s=sheet_('Bookings'),rows=s.getDataRange().getValues(),h=rows[0]||[];
    const matches=rows.slice(1).map((r,i)=>bookingKey_(r,h)===id?i+1:-1).filter(i=>i>0);
    if(matches.length!==1)return {status:'changed'};
    const index=matches[0],r=rows[index],rev=rev77_(r,h);
    if(dateValue_(r[4])<=clock_()||adminCancelled_(r,h))return {status:'changed'};
    let actor=verified?null:actor87_(r,h,credential,c.teamCancel);
    const admin=verified||adminCredentialMatches_(credential,!!actor,adminPhase);
    if(admin)actor={role:'管理員',name:'管理員',student:''};
    if(!actor||adminPhase&&!admin)return {status:'invalidActor'};
    const b=original80_(r,h);
    if(!verified&&d.preview===true)return {status:'confirm',admin:admin,needReason:admin||c.needReason,rev:rev,actor:actor.name,lab:b.lab,start:b.start,end:b.end,name:b.name,team:b.team.map(x=>x.name)};
    if(!verified&&(d.confirm!==true||d.rev!==rev||admin!==adminPhase)||verified&&d.rev&&d.rev!==rev)return {status:'changed'};
    if(reason.length>500||!reason&&(admin||c.needReason))return {status:'reason_required'};
    if(verified&&d.mode&&(!c.limits||!sid73(r[0])||/^0+$/.test(sid73(r[0]))))return {status:'changed'};
    const at=Utilities.formatDate(new Date(),'Asia/Taipei','yyyy-MM-dd HH:mm:ss.SSS'),byTeam=actor.role==='共同實驗人員';
    const values=[admin?ADMIN_CANCELLED:byTeam?'組員取消':'預約人取消',admin?reason:'',admin?at:'',actor.name,actor.student,actor.role,admin?'':reason,admin?'':at];
    const cols=bookingAdminMetadata_(s);
    const ops=cols.map((col,i)=>staffCell_(s,index+1,col+1,values[i]));
    const snapshot=Object.assign({},b,{cancelName:actor.name,cancelStudent:actor.student,cancelRole:actor.role,cancelTime:at,reason:reason});
    ops.push(append_(extra_('BookingChanges',EDIT80_,true),[[id,id,at,values[0],JSON.stringify(b),JSON.stringify(snapshot)]]));
    if(verified&&d.mode)ops.push(restriction73_(d,r[0],r[1],id,reason));
    batch_(ops);
    b.byTeam=byTeam;b.cancelActor=actor.name;b.cancelRole=actor.role;b.cancelAt=at;
    notify80_('cancel',b);
    return {status:'success',adminCancelled:admin};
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
  var links=s.getMaxColumns()>=11&&s.getRange(1,11).getValue()==='停用編號';
  var rows=s.getRange(2,1,last-1,links?11:9).getValues(), result=[];
  var current=clock_(),liveIds=links?closures_().filter(function(b){return !b.end||b.end>current;}).map(function(b){return b.id;}):[];
  rows.forEach(function(r,i){
    var title=text_(r[2]),body=text_(r[3]),date=announcementDate_(r[4]),expires=announcementDate_(r[5]);
    if(!announcementChecked_(r[0])||!title||!body||!date||date>today)return;
    if(text_(r[5])&&(!expires||expires<date))return;
    var category=ANNOUNCEMENT_CATEGORIES.indexOf(text_(r[1]))>=0?text_(r[1]):'一般公告';
    result.push({category:category,title:title,body:body,date:date,expires:expires,pinned:announcementChecked_(r[6]),titleEn:text_(r[7]),bodyEn:text_(r[8]),active:(!expires||expires>=today)&&(!links||!r[10]||liveIds.indexOf(text_(r[10]))>=0),order:i});
  });
  result.sort(function(a,b){return b.date.localeCompare(a.date)||b.order-a.order;});
  return {status:'success',announcements:result.map(function(a){delete a.order;return a;})};
}

function onEdit(e){
  if(!e||!e.range)return;
  var r=e.range,s=r.getSheet(),first=Math.max(2,r.getRow()),last=r.getLastRow();
  if(['Bookings','ChemLogs','Chemicals'].includes(s.getName()))props80_().setProperty('GEN31',Utilities.getUuid());
  if(s.getName()!=='Announcements'||r.getColumn()!==1||last<first)return;
  announcementHeaders_(s);
  var rows=s.getRange(first,1,last-first+1,5).getValues(),dates=[];
  var formulas=s.getRange(first,5,rows.length,1).getFormulas();
  rows.forEach(function(row,i){
    if(announcementChecked_(row[0])&&row[4]===''&&!formulas[i][0])dates.push('E'+(first+i));
  });
  if(dates.length)s.getRangeList(dates).setValue(announcementDate_(new Date()));
}

function staff_(d){
  var denied={status:'denied'},cache=CacheService.getScriptCache(),props=PropertiesService.getScriptProperties();
  try{
    var password=props.getProperty('ADMIN_PASSWORD')||'';
    if(!/^[0-9]{7}$/.test(password))return denied;
    if(d.op==='login')return locked_(function(){
      var now=Date.now(),attempts=JSON.parse(props.getProperty('STAFF_FAILS')||'{"n":0,"until":0}');
      if(attempts.until>now)return denied;
      if(attempts.until)attempts.n=0;
      if(typeof d.password!=='string'||hash_(d.password)!==hash_(password)){
        if(++attempts.n>=5)attempts.until=now+300000;
        props.setProperty('STAFF_FAILS',JSON.stringify(attempts));return denied;
      }
      props.deleteProperty('STAFF_FAILS');
      var token=Utilities.getUuid()+Utilities.getUuid();
      var ttl=settings_().ttl*60;cache.put('staff:'+hash_(token),JSON.stringify({end:now+ttl*1000,proof:hash_(token+password)}),ttl);
      return {status:'success',token:token,ttl:ttl};
    });
    if(typeof d.token!=='string'||d.token.length!==72)return denied;
    var key='staff:'+hash_(d.token),session=JSON.parse(cache.get(key)||'null');
    if(!session||session.end<=Date.now()||session.proof!==hash_(d.token+password))return denied;
    if(d.op==='logout')cache.remove(key);
    else if(d.op==='cancel')return cancelBooking_({bookingId:d.id,adminCancel:true,rev:d.rev,reason:d.reason,mode:d.mode,until:d.until},true);
    else if(d.op==='renew'){
      var lifetime=settings_().ttl*60;
      session.end=Date.now()+lifetime*1000;
      cache.put(key,JSON.stringify(session),lifetime);
      return {status:'success',ttl:lifetime};
    }
    else if(d.op==='calendar86')return d.sync===true?syncTonyLab86():calStatus86_();
    else if(d.op==='data31')return data31_(d);
    else if(d.op==='health')return health80_();
    else if(d.op==='preview81')return preview81_();
    else if(d.op==='testMail')return test80_(d.email);
    else if(d.op==='fixHistory'||d.op==='bookingHistory')return history80_(d);
    else if(d.op==='reviewList'){
      if(!d.countOnly)return review78_(null,false);
      const k='count31_'+(props.getProperty('GEN31')||'0')
      const hit=cache.get(k)
      if(hit)return JSON.parse(hit)
      const reply=review78_(null,true)
      try{cache.put(k,JSON.stringify(reply),45)}catch(ignore){}
      return reply
    }
    else if(d.op==='counts')return countHistory76_();
    else if(d.op==='dashboard')return dashboard_(d.scope);
    else if(d.op==='personal')return {status:'success',books:books_().concat(...vault31_('Bookings').map(sh=>bookRows31_(sh,'',true))).filter(function(b){return b.student&&b.student.toUpperCase()===text_(d.student).toUpperCase();})};
    else return locked_(function(){return mutate_(d);});
    return {status:'success'};
  }catch(err){return {status:'error'};}
}
function staffCell_(s,row,col,v){
  var c=typeof v==='boolean'?{userEnteredValue:{boolValue:v}}:cell_(v);
  return {updateCells:{start:{sheetId:s.getSheetId(),rowIndex:row-1,columnIndex:col-1},rows:[{values:[c]}],fields:'userEnteredValue'}};
}

function settings_(){
 var c=Object.assign({teamCancel:true,teamEdit:false,needReason:false,canRestore:true,calOn:false,calId:"",calSince:"",calMin:15,calNames:false,calTeam:false,calDetails:false,calExisting:false,calLink:false,advanced:false,place81:false,date81:false,warn81:false,count81:false,shop81:false,bulk81:false,contact:'',ratio:50,expDays:30,rooms:defaults80_(),mail:{on:false,to:[],time:'17:00',events:['new','edit','cancel','conflict']},maintenanceEnd:'',autoEnd:false,cycle:'',maintenance:false,maintenanceNoteEn:'',maintenanceNote:'',open:'09:00',close:'18:00',due:'21:00',late:30,days:3,ttl:15,limitDays:7,limits:true,equipment:false,keys:false,low:true,remind:true,news:true,blocks:true},JSON.parse(PropertiesService.getScriptProperties().getProperty('LAB_SETTINGS')||'{}'));
 if(c.maintenance&&c.autoEnd&&c.maintenanceEnd&&clock_()>=c.maintenanceEnd)c.maintenance=false;
 return c;
}
function clock_(){return Utilities.formatDate(new Date(),'Asia/Taipei',"yyyy-MM-dd'T'HH:mm");}
var BLOCKS_=['編號','實驗室','開始','結束','停用原因'],KEYS_=['預約編號','實驗室','借用人','借出','歸還'];
function extra_(name,h,create){
 var ss=SpreadsheetApp.getActiveSpreadsheet(),s=ss.getSheetByName(name);
 if(!s&&!create)return null;
 if(!s){s=ss.insertSheet(name);s.appendRow(h);s.setFrozenRows(1);SpreadsheetApp.flush();}
 if(JSON.stringify(s.getRange(1,1,1,h.length).getValues()[0])!==JSON.stringify(h))throw Error();
 return s;
}
function closures_(){
 var s=extra_('LabClosures',BLOCKS_,false);
 if(!s)return [];
 var data=s.getDataRange().getValues(),en=data[0].indexOf('停用原因（英文）');
 return data.slice(1).map(function(r,i){
  return {reasonEn:en>=5?text_(r[en]):'',id:text_(r[0]),row:i+2,lab:text_(r[1]),start:dateValue_(r[2]),end:dateValue_(r[3]),reason:text_(r[4]),rev:hash_(JSON.stringify(r))};
 }).filter(function(b){return b.id;});
}
function overlap_(a,b){return a.lab===b.lab&&(!b.end||a.start<b.end)&&(!a.end||b.start<a.end);}
function publicLab_(){
 var c=settings_(),now=clock_();
 return {status:'success',config:{contact:c.contact,rooms:c.rooms,...pause78_(c),open:c.open,close:c.close,due:c.due,late:c.late,equipment:c.equipment},equipment:c.equipment?equipment73_():[],blocks:closures_().filter(function(b){return !b.end||b.end>now;}).map(function(b){return {lab:b.lab,start:b.start,end:b.end,reason:b.reason,reasonEn:b.reasonEn};})};
}
function books_(since){
 return bookRows31_(sheet_('Bookings'),since,false);
}
function bookRows31_(s,since,archived){
 var rows=since?dated31_(s,since,'9999-12-31'):s.getDataRange().getValues(),h=rows[0],cols=bookingAdminColumns_(h);
 return rows.slice(1).map(function(r,i){
  if(since&&dateValue_(r[4])<=since)return null;
  var stamp=r[h.indexOf(SUBMITTED_HEADER)],team=team77_(r,h);
  return {archived,team:team||[],invalidTeam:!team,rev:rev77_(r,h),modified:dateValue_(r[h.indexOf(EDIT77_)]),student:text_(r[0]),submitted:stamp instanceof Date?Utilities.formatDate(stamp,'Asia/Taipei','yyyy-MM-dd HH:mm:ss.SSS'):text_(stamp),id:bookingKey_(r,h),row:i+2,lab:text_(r[2]),name:text_(r[1]),start:dateValue_(r[3]),end:dateValue_(r[4]),use:text_(r[6]),device:text_(r[5]),note:text_(r[7]),...cancelMeta87_(r,h)};
 }).filter(function(b){return b&&b.lab&&b.start;});
}
function keys_(){
 var s=extra_('KeyLoans',KEYS_,false);
 return !s?[]:s.getDataRange().getValues().slice(1).map(function(r,i){return {id:text_(r[0]),lab:text_(r[1]),name:text_(r[2]),out:dateValue_(r[3]),back:dateValue_(r[4]),row:i+2};}).filter(function(k){return k.id;});
}
var APPROVALS_=['停用編號','停用版本','預約編號'];
function approved_(){
 var s=extra_('LabExceptions',APPROVALS_,false);
 return s?s.getDataRange().getValues().slice(1).map(function(r){return r.slice(0,3).join('|');}):[];
}
function approvalKey_(b,v){return [b.id,b.rev,v.id].join('|');}
function noticeMeta_(s){
 var cols=['公告狀態','停用編號'];
 if(s.getMaxColumns()<11)s.insertColumnsAfter(s.getMaxColumns(),11-s.getMaxColumns());
 var range=s.getRange(1,10,1,2),head=range.getValues()[0];
 if(head.every(function(v){return !v;})){
  if(s.getLastColumn()>9&&s.getRange(1,10,s.getLastRow(),2).getValues().some(function(r){return r.some(function(v){return v!=='';});}))throw Error();
  range.setValues([cols]);SpreadsheetApp.flush();
 }else if(head.join('|')!==cols.join('|'))throw Error();
}
function chemLayout_(s,headers){
 var names=headers.slice(),extra=[],missing=[],formulas=s.getDataRange().getFormulas();
 while(names.length<7)names.push('');
 CHEM_HEADERS.forEach(function(k){
  if(names.indexOf(k)<0){names.push(k);missing.push(k);}
 });
 var calculated=names.map(function(k,i){return formulas.some(function(r){return !!r[i];});});
 names.forEach(function(k,i){
  if(i>=7&&text_(k)&&CHEM_HEADERS.indexOf(k)<0&&!calculated[i])extra.push({i:i,label:text_(k)});
 });
 return {names:names,extra:extra,missing:missing,calculated:calculated,key:hash_(JSON.stringify([headers,calculated]))};
}
function saveChemical_(s,d,req){
 var data=s.getDataRange().getValues(),layout=chemLayout_(s,data[0]),names=layout.names;
 if(d.schema!==layout.key)return false;
 var updating=!!d.row,row=updating?data[d.row-1]:null;
 if(updating&&(!Number.isInteger(d.row)||d.row<2||!row||hash_(JSON.stringify(row))!==d.rev))return false;
 function num(x){if(x===''||x===null)return '';if(!Number.isFinite(x)||x<0)throw Error();return x;}
 function clean(x){var v=text_(x);if(v.length>2000)throw Error();return v;}
 var values={},qty=num(d.qty);
 if(d.refill){
  if(!row||text_(row[4])===''||!isFinite(+row[4])||+row[4]<0||!(qty>+row[4]))throw Error();
  values[4]=qty;
 }else{
  var name=updating?text_(row[0]):required_(d.name,'名稱');
  if(!updating&&data.slice(1).some(function(x){return text_(x[0])===name;}))throw Error();
  if(!updating){values[0]=name;values[6]=required_(d.unit,'單位');}
  values[1]=clean(d.english);values[2]=clean(d.formula);values[3]=required_(d.cas,'CAS');
  values[4]=qty;values[5]=num(d.safe);
  if(['是','否'].indexOf(d.purposeFlag)<0)throw Error();
  var options81=settings_();
  if(options81.advanced&&options81.date81&&d.expiry)validTime_(d.expiry+'T00:00');
  [d.categories,d.controlCategories,d.spec,d.purposeFlag,d.location,d.expiry].forEach(function(v,j){
   if(j>=4&&(!options81.advanced||!(j===4?options81.place81:options81.date81)||v===undefined))return;
   var k=CHEM_HEADERS[j],i=names.indexOf(k);
   if(i<7||names.lastIndexOf(k)!==i)throw Error();
   values[i]=clean(v);
  });
  layout.extra.forEach(function(f){
   var k='custom_'+f.i;
   if(!updating&&text_(d[k]))values[f.i]=clean(d[k]);
  });
  if(layout.missing.length){
   if(names.length>s.getMaxColumns())req.push({appendDimension:{sheetId:s.getSheetId(),dimension:'COLUMNS',length:names.length-s.getMaxColumns()}});
   layout.missing.forEach(function(k){req.push(staffCell_(s,1,names.indexOf(k)+1,k));});
  }
 }
 var cells=[];
 Object.keys(values).forEach(function(k){
  var i=+k,v=values[k];
  if(updating&&text_(row[i])===text_(v))return;
  if(layout.calculated[i]&&(!updating||s.getRange(d.row,i+1).getFormula()))throw Error();
  if(updating){
   var change=staffCell_(s,d.row,i+1,v);
   if(v==='')change.updateCells.rows[0].values=[{}];
   req.push(change);
  }else if(v!=='')cells[i]=cell_(v);
 });
 if(!updating)req.push({appendCells:{sheetId:s.getSheetId(),rows:[{values:Array.from({length:cells.length},function(_,i){return cells[i]||{};})}],fields:'userEnteredValue'}});
 return true;
}
var AUDIT_HEADERS_=['藥劑名稱','類型','時間','異動後庫存','單位'];
function dashboard_(scope){
 if(scope!==8&&scope!==31)return active31_(scope)
 return read31_(()=>{
 const r=active31_(8)
 for(const sh of vault31_('Bookings'))r.books=r.books.concat(bookRows31_(sh,'',true))
 for(const sh of vault31_('ChemLogs'))r.logs=r.logs.concat(logs31_(sh,true))
 r.history31=true
 return r
 })
}
function active31_(scope){
 var full=scope===1||scope===8||scope==null,needLogs=scope===7||scope===8||scope===3||scope==null;
 var dates=Object.create(null),audit=scope===3?extra_('StockChecks',AUDIT_HEADERS_,false):null;
 if(audit)audit.getDataRange().getValues().slice(1).forEach(function(x){
  var a=dates[text_(x[0])]||(dates[text_(x[0])]={});
  a[x[1]==='補充'?'refill':'count']=dateValue_(x[2]);
 });
 var c=settings_(),a=sheet_('Announcements'),ar=a.getDataRange().getValues();
 if(!ANNOUNCEMENT_HEADERS.every(function(k,i){return text_(ar[0][i])===k}))throw Error('公告欄位不符');
 var cs=sheet_('Chemicals'),rows=cs.getDataRange().getValues(),layout=chemLayout_(cs,rows[0]);
 var stock=rows.slice(1).map(function(r,i){
  var cc=chemicalConfig_(r,rows[0]);return {checks:dates[text_(r[0])]||{},english:text_(r[1]),formula:text_(r[2]),location:cc.location,expiry:cc.expiry,spec:cc.spec,categories:cc.categories,controlCategories:cc.controlCategories,purposeRequired:cc.purposeRequired,tags:cc.categories.concat(cc.controlCategories),row:i+2,rev:hash_(JSON.stringify(r)),name:text_(r[0]),cas:text_(r[3]),qty:text_(r[4]),safe:text_(r[5]),unit:text_(r[6])};
 }).filter(function(s){return s.name;});
 var meta=ar[0][9]==='公告狀態'&&ar[0][10]==='停用編號';var news=ar.slice(1).map(function(r,i){return {row:i+2,rev:hash_(JSON.stringify(r)),draft:meta&&r[9]==='草稿'&&!announcementChecked_(r[0]),link:meta?text_(r[10]):'',show:announcementChecked_(r[0]),category:text_(r[1]),title:text_(r[2]),body:text_(r[3]),start:announcementDate_(r[4]),end:announcementDate_(r[5]),pin:announcementChecked_(r[6]),titleEn:text_(r[7]),bodyEn:text_(r[8])};}).filter(function(n){return n.title||n.body;});
 return {status:'success',config:c,full:full,hasLogs:needLogs,books:books_(full?'':clock_().slice(0,10)+'T00:00'),blocks:closures_(),news:news,stock:stock,loans:c.keys?keys_():[],revision:90,guide78:hidden78_(),restrictions:rules73_().filter(function(v){return !v.released&&v.mode!=='record'&&(!v.until||v.until>=clock_().slice(0,10))}).map(function(v){delete v.memo;return v}),equipment:equipment73_().map(function(v){v.rev=hash_(JSON.stringify(v));return v}),chemSchema:{key:layout.key,extra:layout.extra},approved:approved_(),logs:!needLogs?[]:logs31_(sheet_('ChemLogs'),false),now:clock_()};
}
function mutate_(d){
 var c=settings_(),now=clock_(),req=[],s,r,row=d.row;
 if(d.op==='restore'||d.op==='editBooking')return revise77_(d,true,false);
 function put(j,v){req.push(staffCell_(s,row,j,v));}
 function original(){
  if(!Number.isInteger(row)||row<2)throw Error();
  r=s.getRange(row,1,1,s.getLastColumn()).getValues()[0];
  if(hash_(JSON.stringify(r))!==d.rev)throw Error();
 }
 function str(x){var v=required_(x,'內容');if(v.length>500)throw Error();return v;}
 if(d.op==='fixUsage')return fix80_(d);
 if(d.op==='reviewSave')return review78_(d,false);
 if(d.op==='batchCount')return batch76_(d,now);
 if(d.op==='limitPeople'||d.op==='limitEdit')return setLimits75_(d,c,now)
 if(['release','instrument','maintenance','restart'].indexOf(d.op)>=0)return manage73_(d,c);
 if(d.op==='settings'){
  var x=d.config;
  var prior=JSON.parse(d.before);if(Object.keys(c).some(function(k){return JSON.stringify(c[k])!==JSON.stringify(prior[k]);}))throw Error();
  ['open','close','due'].forEach(function(k){if(typeof x[k]!=='string'||!/^([01]\d|2[0-3]):[0-5]\d$/.test(x[k]))throw Error();c[k]=x[k];});
  if(!(c.open<c.close&&c.close<=c.due))throw Error();
  [['limitDays',1,365],['late',1,180],['ttl',5,60],['days',1,30]].forEach(function(a){var v=x[a[0]];if(!Number.isInteger(v)||v<a[1]||v>a[2])throw Error();c[a[0]]=v;});
  ['teamCancel','teamEdit','needReason','canRestore','limits','equipment','keys','low','remind','news','blocks'].forEach(function(k){c[k]=x[k]===true;});
  try{calPrefs86_(x,c)}catch(e){return {status:'badCalendar'}}
  try{prefs80_(x,c)}catch(e){return {status:'invalidPrefs'}}
  var end=text_(x.maintenanceEnd);
  if(end)validTime_(end);
  if(x.maintenance&&((end&&end<=now)||(!end&&x.autoEnd)))return {status:'badEnd'};
  if(x.maintenance&&!c.maintenance)c.cycle=Utilities.getUuid();
  c.maintenanceEnd=x.maintenance?end:'';c.autoEnd=!!(x.maintenance&&x.autoEnd);
  c.maintenanceNoteEn=text_(x.maintenanceNoteEn).slice(0,300);c.maintenance=x.maintenance===true;c.maintenanceNote=text_(x.maintenanceNote).slice(0,300);
  if(!c.keys&&keys_().some(function(l){return !l.back;}))return {status:'loans'};
  PropertiesService.getScriptProperties().setProperty('LAB_SETTINGS',JSON.stringify(c));
  return {status:'success',config:c};
 }
 if(d.op==='retain'){
  var v=books_().find(function(x){return x.id===d.id;});
  if(!v||v.reason||v.end<=now)throw Error();
  var matches=closures_().filter(function(x){return overlap_(x,v)&&(!x.end||x.end>now);});
  if(!matches.length||JSON.stringify(matches.map(function(x){return x.rev;}))!==JSON.stringify(d.revs))return {status:'changed'};
  var known=approved_(),exceptions=extra_('LabExceptions',APPROVALS_,true);
  var add=matches.filter(function(x){return known.indexOf(approvalKey_(x,v))<0;}).map(function(x){return [x.id,x.rev,v.id];});
  if(add.length)batch_([append_(exceptions,add)]);
  return {status:'success'};
 }
 if(d.op==='block'||d.op==='resume'){
  if(d.batch)throw Error();
  if(!c.blocks)throw Error();
  var list=closures_(),old=list.find(function(b){return b.id===d.id;});
  if(d.id&&(!old||old.rev!==d.rev))throw Error();
  s=extra_('LabClosures',BLOCKS_,true);
  if(d.op==='resume'){
   if(!old)throw Error();
   req.push({deleteDimension:{range:{sheetId:s.getSheetId(),dimension:'ROWS',startIndex:old.row-1,endIndex:old.row}}});
  }else{
   var b={lab:d.lab,start:str(d.start),end:text_(d.end),reason:str(d.reason)};
   validTime_(b.start);
   if(!labOK80_(b.lab)||b.end&&(validTime_(b.end)<=validTime_(b.start)||b.end<=now))throw Error();
   if(list.some(function(v){return v!==old&&overlap_(b,v);}))return {status:'overlap'};
   var hits=books_().filter(function(v){return !v.reason&&v.end>now&&overlap_(v,b);});
   var ids=hits.map(function(v){return v.id;}).sort();
   if(JSON.stringify(ids)!==JSON.stringify(d.ids))return {status:'changed'};
   var values=[old?old.id:Utilities.getUuid(),b.lab,b.start,b.end,b.reason];
   var data85=s.getDataRange().getValues(),col=data85[0].indexOf('停用原因（英文）');
   b.reasonEn=d.reasonEn==null&&old?old.reasonEn:text_(d.reasonEn);
   if(b.reasonEn.length>1000)throw Error();
   if(col<5&&b.reasonEn){
    col=Math.max(5,s.getLastColumn());
    if(s.getMaxColumns()<=col){s.insertColumnsAfter(s.getMaxColumns(),col+1-s.getMaxColumns());SpreadsheetApp.flush()}
    req.push(staffCell_(s,1,col+1,'停用原因（英文）'));
   }
   if(old){
    row=old.row;values.forEach(function(v,i){put(i+1,v);});
    if(col>=5)put(col+1,b.reasonEn);
   }else{
    if(col>=5){while(values.length<col)values.push('');values.push(b.reasonEn)}
    req.push(append_(s,[values]));
   }
  }
  var ns=sheet_('Announcements'),nr=ns.getDataRange().getValues();
  var linked=old&&nr[0][9]==='公告狀態'&&nr[0][10]==='停用編號'?nr.findIndex(function(x){return x[10]===old.id;}):-1;
  if(linked>0&&d.op==='resume'){
   req.push(staffCell_(ns,linked+1,1,false));
  }else if(d.op==='block'&&(linked>0||d.publish)){
   if(linked<0&&!c.news)throw Error();
   noticeMeta_(ns);
   var ix=linked>0?linked+1:nr.length+1;
   if(linked<0){
    var formulas=ns.getDataRange().getFormulas();
    for(var j=1;j<nr.length;j++)if(nr[j].every(function(x){return x===''||x===false;})&&!formulas[j].some(Boolean)){ix=j+1;break;}
   }
   if(ix>ns.getMaxRows()){ns.insertRowAfter(ns.getMaxRows());SpreadsheetApp.flush();}
   var desc=b.start.replace('T',' ')+(b.end?' – '+b.end.replace('T',' '):' 起，直至另行通知')+'｜'+b.reason;
   [true,'重要通知',b.lab+' 暫停使用',desc,now.slice(0,10),b.end.slice(0,10),true,b.lab+' temporarily unavailable',b.start.replace('T',' ')+(b.end?' – '+b.end.replace('T',' '):' until further notice')+' | '+(b.reasonEn||'Reason (Chinese): '+b.reason),'',values[0]].forEach(function(x,j){req.push(staffCell_(ns,ix,j+1,x));});
  }
 }else if(d.op==='loan'){
  if(!c.keys)throw Error();
  s=extra_('KeyLoans',KEYS_,true);
  var loans=keys_(),loan=loans.find(function(k){return k.id===d.id;});
  if(d.back===true){if(!loan||loan.back)throw Error();row=loan.row;put(5,now);}
  else{
   var bk=books_().find(function(v){return v.id===d.id;});
   if(!bk||rules73_().some(function(r){return limited73_(r,{studentId:bk.student,start:now,end:bk.end},now)})||bk.reason||loan||bk.end<=now||closures_().some(function(v){return (!v.end||v.end>now)&&overlap_(v,bk)&&approved_().indexOf(approvalKey_(v,bk))<0;}))throw Error();
   req.push(append_(s,[[bk.id,bk.lab,bk.name,now,'']]));
  }


 }else if(d.op==='notice'){
  if(!c.news)throw Error();
  s=sheet_('Announcements');announcementHeaders_(s);
  if(row)original();
  else{
   var rows=s.getDataRange().getValues(),fm=s.getDataRange().getFormulas();
   row=rows.length+1;
   for(var i=1;i<rows.length;i++)if(rows[i].every(function(v,j){return v===''||((j===0||j===6)&&v===false);})&&!fm[i].some(Boolean)){row=i+1;break;}
   if(row>s.getMaxRows()){s.insertRowAfter(s.getMaxRows());SpreadsheetApp.flush();}
  }
  var start=announcementDate_(d.start||now.slice(0,10)),end=announcementDate_(d.end);
  if(!start||d.end&&(!end||end<start)||ANNOUNCEMENT_CATEGORIES.indexOf(d.category)<0||text_(d.body).length>10000||text_(d.titleEn).length>500||text_(d.bodyEn).length>10000)throw Error();
  noticeMeta_(s);
  put(10,d.draft?'草稿':'');
  [!d.draft&&d.show===true,d.category,str(d.title),required_(d.body,'內容'),start,end,d.pin===true,text_(d.titleEn),text_(d.bodyEn)].forEach(function(v,j){put(j+1,v);});
 }else if(d.op==='chem'){
  s=sheet_('Chemicals');
  if(!saveChemical_(s,d,req))return {status:'changed'};
  if(d.refill||d.counted){
   if(d.qty===''||!Number.isFinite(d.qty))throw Error();
   var originalRow=d.row?s.getRange(d.row,1,1,7).getValues()[0]:null;
   req.push(append_(extra_('StockChecks',AUDIT_HEADERS_,true),[[originalRow?text_(originalRow[0]):text_(d.name),d.refill?'補充':'盤點',now,d.qty,originalRow?text_(originalRow[6]):text_(d.unit)]]));
  }
  if(!req.length)return {status:'success'};
 }else throw Error();
 batch_(req);return {status:'success'};
}

function sid73(x){return String(x||'').normalize('NFKC').trim().replace(/\s/g,'').toUpperCase()}
function norm73(x){return sid73(x).replace(/恒/g,'恆').replace(/天秤/g,'天平').replace(/电子/g,'電子')}
function parts73(raw){return String(raw||'').split(/[、,，;；\n]/).map(function(x){
 var m=x.trim().match(/^(.+?)(?:\s*×\s*(\d+)\s*台?)?$/)
 return m?{name:m[1].trim(),n:m[2]?Number(m[2]):1}:null
}).filter(Boolean)}
function matches73(x,n){return [x.name,x.en].concat(x.aliases).some(function(a){return a&&norm73(a)===norm73(n)})}
function units73(x,raw){return parts73(raw).reduce(function(n,p){return n+(matches73(x,p.name)?p.n:0)},0)}
function capacity73(x,b,others){
 var a=b.start,z=b.end,stops=x.stops.filter(function(v){return v.start<z&&(!v.end||v.end>a)})
 if(x.unlimited)return {physical:stops.length?0:Infinity,free:stops.length?0:Infinity,stops:stops}
 var periods=others.filter(function(v){return !v.reason&&v.lab===b.lab&&v.start<z&&v.end>a&&(!b.id||v.id!==b.id)}).map(function(v){
 return {start:v.start,end:v.end,n:units73(x,v.device)}
 }).filter(function(v){return v.n>0})
 var free=x.qty,physical=x.qty
 ;[a].concat(stops.concat(periods).map(function(v){return v.start})).forEach(function(t){
  if(t<a||t>=z)return
  function sum(list){return list.reduce(function(n,v){return n+(v.start<=t&&(!v.end||v.end>t)?v.n:0)},0)}
  var left=x.qty-sum(stops)
  physical=Math.min(physical,left)
  free=Math.min(free,left-(x.shared?0:sum(periods)))
 })
 return {free:Math.max(0,free),physical:Math.max(0,physical),stops:stops}
}

var R73_=['編號','學號','姓名','建立時間','截止日','事由','內部備註','預約','解除時間','類型']
var I73_=['編號','實驗室','名稱','英文','別名','總台數','可共用']
var M73_=['編號','儀器編號','開始','結束','停用台數','原因','解除時間']
function rows73_(name,h){
 var s=extra_(name,h,false)
 return !s?[]:s.getDataRange().getValues().slice(1).map(function(r,i){return {row:i+2,r:r}}).filter(function(v){return v.r[0]})
}
function rules73_(){
 return rows73_('Restrictions',R73_).map(function(v){
  var r=v.r
  return {id:r[0],student:text_(r[1]),name:text_(r[2]),start:dateValue_(r[3]),until:dateValue_(r[4]).slice(0,10),reason:text_(r[5]),memo:text_(r[6]),booking:r[7],released:dateValue_(r[8]),mode:r[9]}
 }).reverse()
}
function limited73_(r,d,now){
 return !r.released&&r.mode!=='record'&&sid73(r.student)===sid73(d.studentId)&&(!r.until||r.until>=now.slice(0,10)&&d.start.slice(0,10)<=r.until)&&d.end>r.start
}
function until75_(d,now){
 if(d.mode==='day')return now.slice(0,10)
 if(d.mode==='forever')return ''
 if(d.mode!=='date')throw Error()
 var until=text_(d.until)
 validTime_(until+'T00:00')
 if(until<now.slice(0,10))throw Error()
 return until
}
function ruleRow75_(d,student,name,booking,reason,now){
 if(!sid73(student)||!text_(name)||!text_(reason)||text_(reason).length>500)throw Error()
 return [Utilities.getUuid(),text_(student),text_(name),now,until75_(d,now),reason,'',booking,'',d.mode]
}
function restriction73_(d,student,name,booking,reason){
 return append_(extra_('Restrictions',R73_,true),[ruleRow75_(d,student,name,booking,reason,clock_())])
}
function equipment73_(){
 var now=clock_(),stops=rows73_('InstrumentClosures',M73_).map(function(v){
  var r=v.r
  return {id:r[0],parent:r[1],start:dateValue_(r[2]),end:dateValue_(r[3]),n:+r[4],reason:text_(r[5]),closed:r[6]}
 }).filter(function(v){return !v.closed&&(!v.end||v.end>now)})
 return rows73_('Instruments',I73_).map(function(v){
  var r=v.r
  return {id:r[0],lab:r[1],name:r[2],en:text_(r[3]),aliases:text_(r[4]).split('、').filter(Boolean),qty:r[5]==='不限量'?null:+r[5],unlimited:r[5]==='不限量',shared:r[6]==='是',stops:stops.filter(function(a){return a.parent===r[0]})}
 })
}
function manage73_(d,c){
 var ops=[],op=d.op,now=clock_()
 if(op==='release'||op==='restart'){
  var release=op==='release',key=release?'Restrictions':'InstrumentClosures',h=release?R73_:M73_

  var found=rows73_(key,h).find(function(v){return v.r[0]===d.id})
  if(!found||found.r[release?8:6])throw Error()
  ops.push(staffCell_(extra_(key,h,false),found.row,release?9:7,now))
 }else{

  var list=equipment73_(),x=d.id&&list.find(function(y){return y.id===d.id}),n=Number(d.qty)
  var unlimited=op==='instrument'?d.unlimited===true:x&&x.unlimited
  if(unlimited)n=1
  if(!Number.isInteger(n)||n<1||n>999)throw Error()
  if(d.id&&(!x||hash_(JSON.stringify(x))!==d.before))return {status:'changed'}
  if(op==='instrument'){
   var name=required_(d.name,'名稱'),en=text_(d.en),alias=text_(d.alias).split(/[、,，;；\n]/).map(text_).filter(Boolean)
   if(!labOK80_(d.lab)||x&&(x.lab!==d.lab||name!==x.name))throw Error()
   if([name,en].concat(alias).some(function(k){return k&&(/[、,，;；\n×]/.test(k)||k.length>80||list.some(function(y){return y.lab===d.lab&&y!==x&&matches73(y,k)}))}))return {status:'duplicate'}
   if(x&&x.stops.length&&!!x.unlimited!==unlimited)return {status:'modeLocked'}
   if(x&&!unlimited&&x.stops.length&&n<x.qty-capacity73(x,{start:now,end:'9999-12-31T23:59'},[]).physical)return {status:'overlap'}
   var row=[x?x.id:Utilities.getUuid(),d.lab,name,en,alias.join('、'),unlimited?'不限量':n,unlimited||d.shared?'是':'否'],s=extra_('Instruments',I73_,true)
   if(!x)ops.push(append_(s,[row]))
   else{
    var prev=rows73_('Instruments',I73_).find(function(v){return v.r[0]===x.id})
    row.forEach(function(k,i){ops.push(staffCell_(s,prev.row,i+1,k))})
   }
  }else if(op==='maintenance'){
   if(!x||(!unlimited&&n>x.qty)||!text_(d.reason)||d.reason.length>500)throw Error()
   validTime_(d.start)
   if(d.end&&(validTime_(d.end)<=validTime_(d.start)||d.end<=now))throw Error()
   if(capacity73(x,{start:d.start,end:d.end||'9999-12-31T23:59'},[]).physical<n)return {status:'overlap'}
   ops.push(append_(extra_('InstrumentClosures',M73_,true),[[Utilities.getUuid(),x.id,d.start,d.end||'',n,d.reason,'']]))
  }else throw Error()
 }
 batch_(ops);return {status:'success'}
}

function setLimits75_(d,c,now){
 if(!c.limits||d.today!==now.slice(0,10))return {status:'changed'}
 var current=rules73_().filter(function(r){return !r.released&&r.mode!=='record'&&(!r.until||r.until>=now.slice(0,10))})
 var changes=[]
 if(d.op==='limitEdit'){
  var r=current.find(function(x){return x.id===d.id})
  if(!r||r.until!==d.before)return {status:'changed'}
  var row=rows73_('Restrictions',R73_).find(function(v){return v.r[0]===r.id})
  var sh=extra_('Restrictions',R73_,false)
  var until=until75_(d,now)
  changes.push(staffCell_(sh,row.row,5,until),staffCell_(sh,row.row,10,d.mode))
 }else{
  if(!Array.isArray(d.people)||!d.people.length||d.people.length>50)throw Error()
  var seen=new Set(current.map(function(r){return sid73(r.student)}))
  var values=[]
  for(var i=0;i<d.people.length;i++){
   var member=d.people[i],student=sid73(member.student),name=noSpace80_(member.name)
   if(!student||/^0+$/.test(student)||student.length>40||!name||name.length>80)throw Error()
   if(seen.has(student))return {status:'alreadyLimited'}
   seen.add(student)
   values.push(ruleRow75_(d,student,name,'',text_(d.reason),now))
  }
  changes.push(append_(extra_('Restrictions',R73_,true),values))
 }
 batch_(changes)
 return {status:'success'}
}

var COUNT76_=['批號','時間','藥劑名稱','CAS','單位','原庫存','實盤','差異','原因'];
function countHistory76_(){
 var s=extra_('InventoryCounts',COUNT76_,false);
 return {status:'success',rows:s?s.getDataRange().getValues().slice(1).reverse():[]};
}
function batch76_(d,now){
 var s=sheet_('Chemicals'),data=s.getDataRange().getValues(),req=[],seen=new Set(),audit=[],history=[],id=Utilities.getUuid();
 if(!Array.isArray(d.items)||!d.items.length||d.items.length>data.length-1)throw Error();
 var formulas=s.getDataRange().getFormulas();
 for(var x of d.items){
  var i=x.row-1,r=data[i],v=x.qty,note=text_(x.note);
  if(!Number.isInteger(x.row)||i<1||!r||seen.has(i)||!text_(r[0])||!text_(r[6])||formulas[i][4]||hash_(JSON.stringify(r))!==x.rev)return {status:'changed'};
  if(!Number.isFinite(v)||v<0||note.length>500)throw Error();
  seen.add(i);
  var old=text_(r[4]),diff=old===''||!isFinite(+old)?'':Number((v-Number(old)).toPrecision(12));
  if(diff!==0&&!note)throw Error();
  if(diff!==0)req.push(staffCell_(s,x.row,5,v));
  audit.push([text_(r[0]),'盤點',now,v,text_(r[6])]);
  history.push([id,now,text_(r[0]),text_(r[3]),text_(r[6]),old,v,diff,note]);
 }
 req.push(append_(extra_('StockChecks',AUDIT_HEADERS_,true),audit));
 req.push(append_(extra_('InventoryCounts',COUNT76_,true),history));
 batch_(req);return {status:'success',batch:id};
}

function check77_(d,exclude,restore){
    if(typeof d.start!=='string'||typeof d.end!=='string')throw Error();
    if(!restore&&d.start<clock_())return {status:'past'};
    if(rules73_().some(function(r){return [d.studentId].concat(d.team.map(function(x){return x.student})).some(function(id){return limited73_(r,{studentId:id,start:d.start,end:d.end},clock_())})}))return {status:'restricted'}
    d.gear32=false;
    if(settings_().equipment){
      var relevant=equipment73_().filter(function(x){return x.lab===d.lab&&units73(x,d.device)>0})
      var existing=relevant.length?books_(d.start).filter(function(x){return x.id!==exclude}):[],warnings=[]
      for(var j=0;j<relevant.length;j++){
       var eq=relevant[j],cnt=units73(eq,d.device),cap=capacity73(eq,{start:d.start,end:d.end,lab:d.lab},existing)
       if(cnt>cap.physical)return {status:'unavailable',item:eq.name,n:cap.physical}
       if(cnt>cap.free)warnings.push(eq.name)
      }
      d.gear32=warnings.length>0;
      if(warnings.length&&d.acceptConflict!==true)return {status:'equipmentConflict',items:warnings}
    }
    var blocked=closures_().find(function(b){return overlap_(b,d);});
    if(blocked)return {status:'closed',reason:blocked.reason,reasonEn:blocked.reasonEn};

 var same=books_(d.start).filter(function(b){return !b.reason&&b.id!==exclude&&overlap_(b,d)});
 d.overlap80=!!same.length;
 if(!d.confirmOverlap&&same.some(function(b){return sid73(b.student)===sid73(d.studentId)}))return {status:'duplicateBooking'};
 if(exclude&&!d.confirmOverlap&&same.length)return {status:'roomConflict'};
}

function pause78_(c){
 return {equipment:!!c.equipment,bulkHelp:!!(c.advanced&&c.bulk81),calLink:!!c.calLink,teamCancel:!!c.teamCancel,teamEdit:!!c.teamEdit,needReason:!!c.needReason,maintenance:!!c.maintenance,maintenanceNoteEn:c.maintenance?c.maintenanceNoteEn:'',cycle:c.maintenance?c.cycle:'',maintenanceNote:c.maintenance?c.maintenanceNote:'',maintenanceEnd:c.maintenance?c.maintenanceEnd:'',autoEnd:!!(c.maintenance&&c.autoEnd)};
}

function hidden78_(){return ["隱藏功能｜登入、切換與登出", "在一般頁面左上角的 T 標誌快速連按 5 下，輸入管理員密碼。點擊間隔過長會重新計數。維護期間入口仍有效。請透過私下交接取得密碼。", "看到 ADMIN 表示仍有管理權限。按「返回前台」可從月曆開啟管理員詳情；按「回工作台」或再連按 T 5 下可切回。離開共用電腦前一定要登出。", "看不到鑰匙或儀器管理？先到系統設定檢查功能開關。點預約姓名可查個人紀錄；已取消的預約只有符合條件時才會出現「恢復預約」。"];}

var REVIEW78_=['判定鍵','狀態','註記','範圍','類別','辨識內容'];
function reviewSource81_(){
 var stock=sheet_('Chemicals').getDataRange().getValues(),logs=sheet_('ChemLogs').getDataRange().getValues();
 return {books:books_(),stock:stock.slice(1).map(function(r,i){return {row:i+2,rev:hash_(JSON.stringify(r)),name:text_(r[0]),english:text_(r[1]),cas:text_(r[3]),spec:chemicalConfig_(r,stock[0]).spec,qty:text_(r[4]),safe:text_(r[5]),unit:text_(r[6])}}).filter(function(x){return x.name}),
 logs:logs.slice(1).map(function(r){return {student:text_(r[0]),note:text_(r[5]),name:text_(r[1]),lab:text_(r[2]),chemical:text_(r[3]),amount:text_(r[4]),submittedAt:dateValue_(r[6]).replace('T',' ')}}).filter(function(x){return x.chemical}).reverse()};
}
function review78_(d,countOnly){
 var src=reviewSource81_(),groups=new Map(),ids=new Map(),cas=new Map(),variants=new Map(),duplicate=new Map();
 var rows=rows73_('AuditReviews',REVIEW78_),choices=new Map(),revision=hash_(JSON.stringify(rows));
 rows.forEach(function(z){choices.set(z.r[0],{state:z.r[1],note:text_(z.r[2]),row:z.row})});
 function warn(title,label,condition,detail,id){
  var key=hash_(JSON.stringify([title,condition]));
  if(!groups.has(key))groups.set(key,{title:title,label:label,key:key,items:[]});
  var group=groups.get(key),item=hash_(JSON.stringify([key,id])),own=choices.get(item),decision=own&&own.state?own:choices.get(key)||{};
  group.items.push({key:item,detail:detail,state:decision.state||'待確認',note:decision.note||'',rule:!(own&&own.state)&&choices.has(key)&&choices.get(key).state==='確認正常'});
 }
 function inspect(x,detail,id){
  var sid=sid73(x.student),name=sid73(x.name),label=(x.name||'姓名空白')+' · '+(sid||'學號空白');
  if(!sid||/^0+$/.test(sid)||!name)return warn('姓名或學號待核對',label,[name,sid],detail,id);
  if(!ids.has(sid))ids.set(sid,new Map());
  var names=ids.get(sid);if(!names.has(name))names.set(name,[]);
  names.get(name).push([detail,id]);
 }
 src.books.forEach(function(b){
  var info='預約 #'+b.row+' · '+b.lab+' · '+b.start+' – '+b.end+' · '+b.name+' · '+b.use+' · '+b.device+' · '+b.note;
  var people=[b].concat(b.team),id=[b.id,b.rev];
  people.forEach(function(x,i){inspect(x,info+(i?' · 同行 '+x.name:''),[id,i])});
  if(b.invalidTeam||new Set(people.map(function(p){return sid73(p.student)})).size!==people.length)warn('同行名單待核對',b.name+' · '+b.start,id,info,id);
  if(!(Date.parse(b.end+'Z')>Date.parse(b.start+'Z')))warn('預約時間異常',b.name+' · '+b.start,[b.lab,b.start,b.end,b.student],info,id);
  parts73(b.device).forEach(function(p){
   var k=b.lab+' · '+norm73(p.name);
   if(!variants.has(k))variants.set(k,new Map());
   variants.get(k).set(p.name,info);
  });
 });
 variants.forEach(function(names,k){
  var a=Array.from(names.keys()).sort();
  if(a.length>1)warn('儀器名稱待統一',k+' · '+a.join('／'),[k,a],Array.from(names.values()).join('\n'),[k,a]);
 });
 src.logs.forEach(function(l){
  var info='藥劑使用 · '+l.submittedAt+' · '+l.name+' · '+l.lab+' · '+l.chemical+' · '+l.amount;
  var base=JSON.stringify({student:l.student,note:l.note,name:l.name,lab:l.lab,chemical:l.chemical,amount:l.amount,submittedAt:l.submittedAt}),n=(duplicate.get(base)||0)+1;duplicate.set(base,n);
  inspect(l,info,[base,n]);
  if(!(parseFloat(l.amount)>=0))warn('藥劑用量異常',l.chemical+' · '+l.amount,[l.chemical,l.amount],info,[base,n]);
 });
 ids.forEach(function(names,k){
  if(names.size<2)return;
  var a=Array.from(names.keys()).sort();
  names.forEach(function(list,name){list.forEach(function(pair){warn('同一學號有不同姓名',k+' · '+a.join('／'),[k,a],name+' · '+pair[0],pair[1])})});
 });
 src.stock.forEach(function(x){
  var info='藥劑庫存 #'+x.row+' · '+[x.name,x.english,x.cas,x.spec,'庫存 '+(x.qty||'未設定')+' '+x.unit,'安全量 '+x.safe].join(' · ');
  var identity=[x.name,x.english,x.cas,x.spec,x.unit];
  if(x.qty==='')warn('未設定庫存',x.name,identity,info,[x.row,x.rev]);
  if(!x.unit||[x.qty,x.safe].some(function(v){return v!==''&&(!Number.isFinite(+v)||+v<0)}))warn('數量或單位異常',x.name,[identity,x.qty,x.safe],info,[x.row,x.rev]);
  var keys=['名稱 '+sid73(x.name)];if(/^\d+-\d{2}-\d$/.test(x.cas))keys.push('CAS '+x.cas);
  keys.forEach(function(k){if(!cas.has(k))cas.set(k,[]);cas.get(k).push([identity,info,x.row])});
 });
 cas.forEach(function(a,k){if(a.length>1){
  var ids=a.map(function(x){return x[0]}).sort();
  warn('疑似重複藥劑',k,k+' '+JSON.stringify(ids),a.map(function(x){return x[1]}).join('\n'),[ids,a.map(function(x){return x[2]})]);
 }});
 var list=Array.from(groups.values());
 if(d){
  var group=groups.get(d.key),state=d.state,note=text_(d.note).slice(0,240);
  if(!group||revision!==d.before||['待確認','待處理','確認正常'].indexOf(state)<0)return {status:'changed'};
  var rule=d.scope==='rule',keys=rule?[group.key]:d.items;
  if(!Array.isArray(keys)||!keys.length||keys.length>1000||new Set(keys).size!==keys.length||rule&&state==='待處理')return {status:'changed'};
  if(!rule&&keys.some(function(key){return !group.items.some(function(x){return x.key===key})}))return {status:'changed'};
  var s=extra_('AuditReviews',REVIEW78_,true),req=[],adds=[];
  function set(key,value,remark,scope){
   var old=choices.get(key);
   if(old){req.push(staffCell_(s,old.row,2,value),staffCell_(s,old.row,3,remark))}
   else adds.push([key,value,remark,scope,group.title,group.label]);
  }
  if(rule&&d.snapshot!==hash_(JSON.stringify(group.items.map(function(x){return x.key}))))return {status:'changed'};
  if(rule){group.items.forEach(function(x){if(choices.has(x.key))set(x.key,'','', '單筆')})}
  keys.forEach(function(k){set(k,state,note,rule?'相同條件':'單筆')});
  if(adds.length)req.push(append_(s,adds));batch_(req);
  return {status:'success'};
 }
 var count=0;
 list.forEach(function(g){if(!countOnly)g.snapshot=hash_(JSON.stringify(g.items.map(function(x){return x.key})));g.activeRule=!!choices.get(g.key)&&choices.get(g.key).state==='確認正常';g.items.forEach(function(x){if(x.state!=='確認正常')count++})});
 return {status:'success',count:count,groups:countOnly?[]:list,revision:revision};
}


// r80: settings and private delivery
function defaults80_(){
 return LABS.map(function(id,i){return {id:id,code:id,name:'',color:['#527AA3','#E69F00','#7C3AED','#00873E','#DC2626','#52525B'][i]}});
}
function labOK80_(id){return (settings_().rooms||defaults80_()).some(function(x){return x.id===id})}
function prefs80_(x,c){
 ['advanced','place81','date81','warn81','count81','shop81','bulk81'].forEach(function(k){if(typeof x[k]==="boolean")c[k]=x[k]});
 var rooms=x.rooms||c.rooms,seen=new Set(),old=c.rooms||defaults80_();
 if(!Array.isArray(rooms)||rooms.length<old.length||rooms.length>35)throw Error();
 c.rooms=rooms.map(function(v,i){
  var code=text_(v.code).toUpperCase(),name=text_(v.name),color=text_(v.color);
  if(!/^[A-Z0-9][A-Z0-9-]{0,15}$/.test(code)||seen.has(code)||old.some(function(a,j){return a.id===code&&j!==i})||name.length>40||!/^#[0-9a-f]{6}$/i.test(color))throw Error();
  seen.add(code);
  return {id:old[i]?old[i].id:code,code:code,name:name,color:color};
 });
 c.contact=text_(x.contact);if(c.contact.length>160)throw Error();
 c.ratio=Number(x.ratio||c.ratio);c.expDays=Number(x.expDays||c.expDays);
 if(!Number.isInteger(c.ratio)||c.ratio<1||c.ratio>100||!Number.isInteger(c.expDays)||c.expDays<1||c.expDays>365)throw Error();
 var mail=x.mail||c.mail,addresses=new Set();
 if(!Array.isArray(mail.to)||mail.to.length>15)throw Error();
 const lead=mail.lead||[1,1,1,1]
 if(!Array.isArray(lead)||lead.length!==4||lead.some((v,i)=>!Number.isInteger(v)||v<1||v>(i===3?72:30)))throw Error()
 c.mail={smart:mail.smart!==false,lead,on:mail.on===true,to:mail.to.map(function(v){
 var address=text_(v.email).toLowerCase();
 if(!/^[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}$/i.test(address)||address.length>150||addresses.has(address))throw Error();
 const rules=rules32_(v,mail)
 if(!/^[nd-]{7}([nd-]{4})?$/.test(rules))throw Error()
 addresses.add(address);return {email:address,rules,backup:v.backup===true};
 }),time:text_(mail.time)};
 if(!/^([01]\d|2[0-3]):[0-5]\d$/.test(c.mail.time)||c.mail.on&&!addresses.size)throw Error();
 if(Utilities.newBlob(JSON.stringify(c)).getBytes().length>8500)throw Error();
}
function props80_(){return PropertiesService.getScriptProperties()}
function mailTrace85_(label,state){
 try{var store=props80_(),slot=(Number(store.getProperty('TL_SLOT')||0)+1)%32;store.setProperty('TL_SLOT',String(slot));store.setProperty('TL_EVT_'+slot,clock_()+' · '+String(label).replace(/[\r\n]/g,' ').slice(0,100)+' · '+state)}catch(ignore){}
}
function mailInfo85_(){
 var p=props80_(),keys=p.getKeys().filter(function(k){return k.indexOf('TL_EVT_')===0});
 var slot=Number(p.getProperty('TL_SLOT')||0);keys.sort(function(a,b){return (slot-Number(a.slice(7))+32)%32-(slot-Number(b.slice(7))+32)%32});
 var rows=keys.map(function(k){return [k,p.getProperty(k)||'']}).sort(function(a,b){return b[1].slice(0,16).localeCompare(a[1].slice(0,16))});
 rows.slice(32).forEach(function(x){p.deleteProperty(x[0])});
 return rows.slice(0,32).map(function(x){return x[1]});
}
function mailFail85_(e,where){
 try{
 var msg=String(e),why=/quota|limit|too many/i.test(msg)?'額度或頻率限制':/authori|permission|scope|權限|授權/i.test(msg)?'請重新執行 setupNotifications80 授權':/address|recipient/i.test(msg)?'請核對收件地址':'請查 Apps Script 執行紀錄';
 props80_().setProperty('TL_ERROR',clock_()+' '+where+'：'+why);
 mailTrace85_(where,why)
 }catch(ignore){}
}
function queueStatus90_(p){
 const all=p.getProperties()
 let queued=0,backupPending=0
 for(const key in all)if(key.startsWith('TL_Q_')){
  try{const j=JSON.parse(all[key]);if(j.done)continue;if(j.kind==='backup')backupPending++}catch(e){}
  queued++
 }
 return {queued,backupPending}
}
function health80_(){
 var c=settings_(),p=props80_(),checks=[];
 ['Bookings','ChemLogs','Chemicals','Announcements'].forEach(function(k,i){
 try{var s=sheet_(k);checks.push([k,s.getLastColumn()>=[9,7,7,9][i]&&s.getLastRow()>0])}catch(e){checks.push([k,false])}
 });
 var ready=false,budget=null,trigger=false;
 try{Sheets.Spreadsheets.get(SpreadsheetApp.getActiveSpreadsheet().getId(),{fields:'spreadsheetId'});ready=true}catch(e){}
 try{budget=MailApp.getRemainingDailyQuota();trigger=ScriptApp.getProjectTriggers().some(function(t){return t.getHandlerFunction()==='deliverTonyLab80'})}catch(e){}
 return {status:'success',checks:checks,data31:status31_(),ready:ready,budget:budget,trigger:trigger,now:clock_(),revision:90,mailHistory:mailInfo85_(),tick:p.getProperty('TL_TICK')||'',on:c.mail.on,last:p.getProperty('TL_LAST')||'',err:p.getProperty('TL_ERROR')||'',smart:c.mail.smart!==false,needsMail:c.mail.on||c.mail.to.some(x=>x.backup),...queueStatus90_(p)};
}
function setupNotifications80(){
 MailApp.getRemainingDailyQuota();
 if(!ScriptApp.getProjectTriggers().some(function(t){return t.getHandlerFunction()==='deliverTonyLab80'}))ScriptApp.newTrigger('deliverTonyLab80').timeBased().everyMinutes(5).create();
}
function body81_(b,submitted){
 var start=String(b.start||''),end=String(b.end||''),m=Math.round((Date.parse(end+'Z')-Date.parse(start+'Z'))/60000);
 var when=start.replace('T',' ')+' – '+(start.slice(0,10)===end.slice(0,10)?end.slice(11):end.replace('T',' '));
 var team=b.team||[],dur=[m>=60?Math.floor(m/60)+' hr':'',m%60?m%60+' min':''].filter(Boolean).join(' ');
 return [['預約人',b.name],['使用時間',when],['預約時長',dur],['登記人數',(team.length+1)+' 人'],['共同實驗人員',team.map(function(x){return x.name}).join('、')],['使用用途',b.purpose],['使用儀器',b.device],['預約備註',b.note],[submitted?'提交時間':'異動時間',submitted?submitted.split('.')[0]:clock_().replace('T',' ')]].map(function(p){return p[0]+'：'+String(p[1]||'無').replace(/[\r\n]+/g,' ')}).join('\n');
}
function template81_(title,body){
 var url='https://tonylab-npust.github.io/lab-chemical-registration-system/';
 function safe(v){return String(v).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/\n/g,'<br>')}
 var color=/重疊/.test(title)?'#a65b08':/取消/.test(title)?'#b83730':/修改|恢復/.test(title)?'#2565a1':/低庫存/.test(title)?'#714294':'#146749';
 var html='<div lang="zh-Hant" style="max-width:600px;margin:auto;font:15px/1.65 Arial,sans-serif;color:#193e35;background:#fff;border:1px solid #dce5df;border-radius:16px;overflow:hidden"><div style="background:#103e30;color:white;padding:18px 22px;letter-spacing:1px"><b style="font-size:22px">T<span style="color:#acd379">.</span>　TONY LAB</b>　實驗室管理系統</div><div style="padding:18px"><h3 style="color:'+color+';border-left:4px solid;padding-left:12px;margin:6px 0 16px">'+safe(title)+'</h3>';
 if(/^(預約人|藥劑)：/.test(body)){
 html+='<table style="width:100%;border-collapse:collapse;font-size:15px;color:#183e34">'+body.split('\n').map(function(s){
 var i=s.indexOf('：');return '<tr style="border-bottom:1px solid #e6ede9"><th align="left" valign="top" style="color:#586f64;width:100px;padding:8px 0">'+safe(i<0?'':s.slice(0,i))+'</th><td style="padding:8px 0;word-break:break-word">'+safe(s.slice(i+1))+'</td></tr>'
 }).join('')+'</table>';
 }else html+=safe(body);
 html+='<p><a style="display:inline-block;color:white;background:#104536;text-decoration:none;padding:10px 16px;border-radius:10px" href="'+url+'">前往實驗室管理系統 →</a></p><small style="color:#62736e">台灣時間 · 系統自動通知，請勿直接回覆。</small></div></div>';
 // Use only the first booking field, including for queued notifications.
 var person=/^預約人：([^\r\n]+)/.exec(body);
 var who=person?person[1].replace(/[\x00-\x1f\x7f\u2028\u2029]/g,'').trim():'';
 var delegate=/^取消人：([^\r\n]+)/m.exec(body);
 if(title.startsWith('代為取消預約｜')&&delegate)who=delegate[1].replace(/[\x00-\x1f\x7f\u2028\u2029]/g,'').trim();
 var prefix=who&&who!=='無'?who.slice(0,50)+' ':'';
 return {name:'TONY LAB',subject:'【TONY LAB】'+prefix+title.replace(/[\r\n]/g,' ').slice(0,130),body:body+'\n'+url,htmlBody:html};
}
function preview81_(){
 var s=body81_({name:'王小明',start:'2027-01-05T09:00',end:'2027-01-05T17:00',team:[{name:'陳小華'}],purpose:'紙張物性測試',device:'天平、烘箱',note:'需使用樣品架'},'2026-12-31 09:00:00');
 return {status:'success',items:['新增預約','修改預約','恢復預約','取消預約','同室或儀器重疊 · 新增預約','藥劑低庫存','每日彙整','代為取消預約','變更預約時間',...expiry90_].map(function(x,i){
 if(i>8)return template81_(expiry90_[i-9]+'提醒｜'+['安全講習','王小明','RE306','系統維護'][i-9],'預計時間（台灣）：2027-01-05 09:00')
 if(i===8)return template81_('變更預約時間｜RE306 2027-01-05 09:00',s.replace('使用時間：','原時段：2027-01-04 09:00 – 2027-01-04 17:00\n新時段：').replace('提交時間','異動時間'))
 if(i===7)return template81_('代為取消預約｜RE306 2027-01-05 09:00',s.replace('使用時間：','取消人：陳小華\n取消身分：共同實驗人員\n使用時間：').replace('提交時間','取消時間'));
 var t=x+'｜'+(i===5?'':'RE306 2027-01-05 09:00');
 return template81_(i===6?'每日彙整 · 1 筆':t,i===5?'藥劑：範例品項 · 剩餘 25 g，安全存量 30 g':i===6?'新增預約｜RE306 2027-01-05 09:00\n'+s:i>0&&i<4?s.replace('提交時間','異動時間'):s);
 })};
}
function send80_(to,title,body,link){
 var message=template81_(title,body);if(link&&link.startsWith('https://calendar.google.com/calendar/render?')&&settings_().calLink){
 message.body+='\n加入個人 Google 月曆（副本不會自動更新）：'+link;
 message.htmlBody=message.htmlBody.replace('<p><a style=', '<p><a style="color:#104536;font-weight:bold" href="'+link.replace(/&/g,'&amp;')+'">＋ 加入個人 Google 月曆</a><br><small>這是個人副本，改期或取消後請手動更新。</small></p><p><a style=');
 }
 message.to=to;MailApp.sendEmail(message);
 try{props80_().setProperty('TL_LAST',clock_())}catch(ignore){}
}

// Rule order: new, reschedule, other edit, restore, cancel, conflict, low.
function rules32_(v,m){
 if(typeof v.rules==='string')return v.rules
 return ['new','edit','edit','edit','cancel','conflict','low'].map((k,i)=>
 (m.events||[]).includes(k)&&(v.mode!=='alert'||i>=5)?v.mode==='daily'?'d':'n':'-').join('')
}
function routes32_(v,m,j){
 const r=rules32_(v,m),i=['new','time','edit','restore','cancel','conflict','low','due0','due1','due2','due3'].indexOf(j.kind)
 const out=new Set()
 if(i>=0)out.add(r[i])
 if(j.alert&&j.kind!=='low')out.add(r[5])
 return ['n','d'].filter(k=>out.has(k))
}
function test80_(email){
 const x=settings_().mail.to.find(v=>v.email===email)
 if(!x)return {status:'noMail'}
 try{send80_(x.email,'通知測試','這是測試信，沒有新增預約。');return {status:'success',sent:1,total:1}}
 catch(e){mailFail85_(e,'測試信失敗');return {status:'error'}}
}
var pending80_=[];
function notify80_(kind,b,conflict,submitted){
 try{
 const c=settings_(),m=c.mail
 if(kind==='edit')kind=b.restored81?'restore':b.oldTime32?'time':'edit'
 const label={new:'新增預約',time:'變更預約時間',edit:'修改預約',restore:'恢復預約',cancel:b.byTeam?'代為取消預約':'取消預約',low:'藥劑低庫存'}[kind]
 const room=c.rooms.find(x=>x.id===b.lab)||{}
 const title=(conflict?'同室或儀器重疊 · ':'')+label+'｜'+(room.code||b.lab||'')+' '+(b.start||'').replace('T',' ')
 if(!m||!m.on){mailTrace85_(title,'通知未開啟');return}
 const j={kind,alert:!!conflict,title,at:clock_(),channels:true,to:[]}
 for(const x of m.to)for(const k of routes32_(x,m,j))j.to.push(k+hash_(x.email))
 if(!j.to.length){mailTrace85_(title,'沒有訂閱此事件的收件人');return}
 let body=kind==='low'?'藥劑：'+b.body:body81_(b,submitted)
 if(kind==='time')body=body.replace('\n使用時間：','\n原時段：'+b.oldTime32+'\n新時段：')
 if(kind==='cancel'&&b.cancelActor)body='預約人：'+String(b.name).replace(/[\r\n]/g,' ')+'\n取消人：'+b.cancelActor.replace(/[\r\n]/g,' ')+'\n取消身分：'+b.cancelRole+'\n取消時間：'+b.cancelAt+'\n'+body.slice(body.indexOf('\n')+1)
 j.body=Array.from(body).slice(0,1200).join('')
 j.link=c.calLink&&['new','edit','time','restore'].includes(kind)?calLink86_(b):''
 const key='TL_Q_'+Utilities.getUuid()
 props80_().setProperty(key,JSON.stringify(j))
 pending80_.push(key)
 if(j.to.some(v=>v[0]==='d'))mailTrace85_(title,'等待每日彙整 '+m.time)
 }catch(e){mailFail85_(e,'通知排隊失敗')}
}
function deliverTonyLab80(){
 props80_().setProperty('TL_TICK',clock_());
 drain80_(null);
}
const expiry90_=['公告到期','借用限制解除','實驗室停用結束','系統維護到期']
function ms90_(v){return Date.parse(v+'Z')}
function expiryJobs90_(c,now){
 const m=c.mail, result=new Map()
 if(!m.on)return result
 const lead=m.lead||[1,1,1,1]
 function add(i,id,end,what){
  const remaining=ms90_(end)-ms90_(now)
  if(!(remaining>0&&remaining<=lead[i]*(i===3?1:24)*3600000)||end.startsWith('2999'))return
  const key='TL_Q_E'+hash_(JSON.stringify([i,id,end]))
  const title=expiry90_[i]+'提醒｜'+String(what).replace(/[\r\n]/g,' ').slice(0,95)
  const body='預計時間（台灣）：'+end.replace('T',' ')+'\n'+['請確認是否要延長公告。','請核對停借期限。','請確認能否重新開放。',c.autoEnd?'到時將自動解除維護。':'請手動解除維護或更新預計時間。'][i]
  result.set(key,{kind:'due'+i,title,body,at:now,channels:true,end,to:[]})
 }
 for(let i=0;i<4;i++){
  if(!m.to.some(x=>/[nd]/.test(rules32_(x,m)[7+i]||'')))continue
  const midnight=d=>announcementDate_(d)&&!d.startsWith('2999')?new Date(Date.parse(d+'T00:00Z')+86400000).toISOString().slice(0,16):''
  if(i===0)for(const a of getAnnouncementsData().announcements){
   if(a.active&&a.expires)add(i,[a.date,a.title],midnight(a.expires),a.title)
  }
  if(i===1)for(const r of rules73_()){
   if(!r.released&&r.mode!=='record'&&r.until&&/^\d{4}-\d\d-\d\d$/.test(r.until))add(i,r.id,midnight(r.until),r.name||'請至借用限制查詢')
  }
  if(i===2)for(const b of closures_())if(b.end)add(i,b.id,b.end.replace(' ','T').slice(0,16),((c.rooms||[]).find(x=>x.id===b.lab)||{}).code||b.lab)
  if(i===3&&c.maintenance&&c.maintenanceEnd)add(i,c.cycle,c.maintenanceEnd,'系統維護')
 }
 return result
}
function quota90_(){
 try{return MailApp.getRemainingDailyQuota()}catch(e){return null}
}
function backupAlert90_(s){
 const to=settings_().mail.to.filter(x=>x.backup===true&&x.email).map(x=>'n'+hash_(x.email))
 if(!to.length)return '尚未指定備份失敗收件人'
 const p=props80_(),key='TL_Q_B'+Utilities.getUuid()
 p.setProperty(key,JSON.stringify({kind:'backup',at:clock_(),title:'資料備份失敗',body:s.error+' 請至後台「資料管理」確認。',channels:true,to}))
 drain80_([key])
 return p.getProperty(key)?'備份警示待補寄，請檢查寄信排程與額度。':'備份警示已交寄。'
}
function drain80_(only){
 if(only&&!only.length)return
 let lock
 try{
  lock=LockService.getUserLock()
  if(!lock.tryLock(3000))return
  const p=props80_(),c=settings_(),m=c.mail,now=clock_(),jobs=[]
  let failed=false,budget=quota90_(),scan
  if(!only){
   try{
    scan=expiryJobs90_(c,now)
    for(const [key,j] of scan){
     if(p.getProperty(key))continue
     for(const x of m.to)for(const ch of routes32_(x,m,j))j.to.push(ch+hash_(x.email))
     if(j.to.length)p.setProperty(key,JSON.stringify(j))
    }
   }catch(e){failed=true;mailFail85_(e,'到期提醒檢查失敗')}
  }
  const keys=only||p.getKeys().filter(k=>k.startsWith('TL_Q_'))
  function save(j){
   if(j.to.length)p.setProperty(j.k,JSON.stringify(j))
   else if(j.end&&j.end>now)p.setProperty(j.k,JSON.stringify({done:true,end:j.end}))
   else p.deleteProperty(j.k)
  }
  const people=m.to.map(x=>[x,hash_(x.email)])
  for(const k of keys){
   try{
    const raw=p.getProperty(k)
    if(!raw)continue
    const j=JSON.parse(raw)
    if(j.end&&j.end<=now){p.deleteProperty(k);continue}
    if(j.done)continue
    if(j.end){
     if(!scan)continue
     if(!scan.has(k)){p.deleteProperty(k);continue}
     j.body=scan.get(k).body;j.title=scan.get(k).title
    }
    if(!Array.isArray(j.to)||!j.at)throw Error()
    j.k=k
    if(!j.channels&&j.kind==='edit'&&/恢復預約/.test(j.title))j.kind='restore'
    const next=[]
    for(const [x,id] of people){
     const old=j.channels?['n','d'].filter(ch=>j.to.includes(ch+id)):j.to.includes(id)?['legacy']:[]
     if(!old.length)continue
     const routes=j.kind==='backup'?(x.backup?['n']:[]):m.on?routes32_(x,m,j):[]
     const matched=routes.filter(ch=>old.includes(ch))
     // Only migrate existing subscriptions; never add a new recipient or re-send a completed channel.
     for(const ch of (matched.length?matched:routes.slice(0,1)))if(!(j.sent||[]).includes(ch+id))next.push(ch+id)
    }
    const dirty=!j.channels||next.join()!==j.to.join()
    j.to=next;j.channels=true
    if(dirty||!next.length)save(j)
    if(next.length)jobs.push(j)
   }catch(e){failed=true;mailFail85_(e,'讀取待寄通知失敗')}
  }
  let cut=now.slice(0,10)+'T'+(m.time||'17:00')
  if(now<cut)cut=new Date(ms90_(cut)-86400000).toISOString().slice(0,16)
  const critical=j=>j.kind==='backup'||j.alert||j.kind==='due3'||j.kind==='low'
  const deliveries=[]
  for(const [x,id] of people){
   for(const channel of ['n','d']){
    if(only&&channel==='d')continue
    const slot=channel+id
    const items=jobs.filter(j=>j.to.includes(slot)&&(channel==='n'||j.at<=cut||j.end&&ms90_(j.end)<=ms90_(cut)+86400000))
    .sort((a,b)=>a.at.localeCompare(b.at))
    if(!items.length)continue
    const priority=items.some(j=>j.kind==='backup')?0:items.some(critical)?1:channel==='d'?2:3
    if(channel==='d')deliveries.push({x,slot,items,priority,daily:true})
    else for(const j of items)deliveries.push({x,slot,items:[j],priority:j.kind==='backup'?0:critical(j)?1:3})
   }
  }
  const smart=m.smart!==false
  for(const entry of deliveries.sort((a,b)=>a.priority-b.priority)){
   if(entry.merged)continue
   const {x,slot,items,daily,priority}=entry
   if(budget===0||smart&&budget!=null&&budget<=10&&priority>1)continue
   if(smart&&budget!=null&&budget<=30&&priority===3){
    if(only)continue
    for(const e of deliveries)if(e!==entry&&!e.merged&&e.slot===slot&&e.priority===3){items.push(...e.items);e.merged=true}
   }
   const first=items[0],group=daily||items.length>1
   const title=group?(daily?'每日彙整':'合併通知')+' · '+items.length+' 筆':first.title
   let body=first.body
   if(group){
    const parts=items.slice().sort((a,b)=>Number(critical(b))-Number(critical(a)))
    const summary=parts.length>12
    body=parts.slice(0,80).map(j=>j.title+'\n'+(summary?j.body.split('\n')[0].slice(0,90):j.body)).join('\n\n')
    if(summary)body+='\n\n'+(parts.length>80?'另有 '+(parts.length-80)+' 筆。':'')+'請登入管理員工作台，依類別查詢完整紀錄。'
   }
   try{
    send80_(x.email,title,body,group?'':first.link)
    if(budget!=null)budget--
   }catch(e){failed=true;mailFail85_(e,title+' 待重試');continue}
   for(const j of items){
    j.to=j.to.filter(v=>v!==slot)
    if(j.to.some(v=>v.slice(1)===slot.slice(1)))j.sent=(j.sent||[]).concat(slot)
    save(j)
   }
   mailTrace85_(title,'已交寄（'+(m.to.indexOf(x)+1)+' 號收件人）')
  }
  if(!only&&!failed&&deliveries.length&&!jobs.some(j=>j.to.some(v=>v[0]==='n')))p.deleteProperty('TL_ERROR')
 }catch(e){mailFail85_(e,'通知處理失敗')}finally{if(lock&&lock.hasLock())lock.releaseLock()}
}

var EDIT80_=['原預約鍵','新預約鍵','異動時間','類型','原內容','新內容'],FIX80_=['原紀錄','新紀錄','時間','品項','原用量','新用量','原庫存','新庫存','原因','原始內容'];
function history80_(d){
 const fix=d.op==='fixHistory',s=extra_(fix?'UsageCorrections':'BookingChanges',fix?FIX80_:EDIT80_,false),items=[]
 let key=d.id,end=s?Math.min(s.getLastRow(),Number(d.before)||s.getLastRow()):1
 if(!Number.isInteger(end)||!key)throw Error()
 while(end>1&&items.length<25){
 const start=Math.max(2,end-199),rows=s.getRange(start,1,end-start+1,fix?9:6).getValues()
 for(const row of rows.reverse()){
 end--
 if(row[1]===key){items.push(row.slice(2));key=row[0];if(items.length===25)break}
 }
 }
 return {status:'success',items,next:end>1?{id:key,before:end}:null}
}
function original80_(r,h){
 return {lab:r[2],name:r[1],start:dateValue_(r[3]),end:dateValue_(r[4]),device:r[5],purpose:r[6],note:r[7],team:team77_(r,h)||[]}
}
function logKey80_(r,row){return hash_(JSON.stringify([row,r.slice(0,7)]))}
function fix80_(d){
 var logs=sheet_('ChemLogs'),a=logs.getDataRange().getValues(),i=d.row-1,r=a[i],qty=d.amount,why=text_(d.reason);
 if(!Number.isInteger(i)||i<1||!r||logKey80_(r,a[0][7]===origin31_&&r[7]||i+1)!==d.id||!Number.isFinite(qty)||qty<0||!why||why.length>400||logs.getRange(i+1,5).getFormula())return {status:'changed'};
 var s=sheet_('Chemicals'),b=s.getDataRange().getValues(),rows=b.map(function(x,j){return j&&text_(x[0])===text_(r[3])?j:0}).filter(Boolean),j=rows[0],x=b[j];
 if(rows.length!==1||hash_(JSON.stringify(x))!==d.rev||!text_(x[4])||!text_(x[6])||s.getRange(j+1,5).getFormula())return {status:'changed'};
 var m=text_(r[4]).match(/^([\d.]+(?:e[+-]?\d+)?)\s*(.*)$/i);
 if(!m||m[2]!==text_(x[6])||!(+m[1]>=0)||qty===+m[1]||!(+x[4]>=0))return {status:'unit'};
 var result=Number((+x[4]+Number(m[1])-qty).toPrecision(15));
 if(!Number.isFinite(result)||result<0)return {status:'negative'};
 var next=r.slice();next[4]=qty+' '+m[2];
 var rec=[d.id,logKey80_(next,a[0][7]===origin31_&&r[7]||i+1),clock_(),r[3],r[4],next[4],x[4],result,why,JSON.stringify(r.slice(0,7))];
 batch_([staffCell_(logs,i+1,5,next[4]),staffCell_(s,j+1,5,result),append_(extra_('UsageCorrections',FIX80_,true),[rec])]);
 low80_(x,result);return {status:'success'};
}
function low80_(r,v){
 if(text_(r[5])!==''&&+r[4]>+r[5]&&v<=+r[5])notify80_('low',{body:r[0]+' · 剩餘 '+v+' '+r[6]+'，安全存量 '+r[5]+' '+r[6]})
}
function noSpace80_(v){return text_(v).replace(/[\s\u200b]+/g,'')}
function date80_(v){return v instanceof Date?Utilities.formatDate(v,'Asia/Taipei','yyyy-MM-dd'):text_(v)}


// Run once in the spreadsheet-bound editor, as the deployment owner.
function setupCalendar86(){
 Calendar.CalendarList.list({maxResults:1});
 if(!ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='syncTonyLab86'))
   ScriptApp.newTrigger('syncTonyLab86').timeBased().everyMinutes(5).create();
}
function calStatus86_(){
 const p=props80_(),c=settings_();
 let trigger=false;
 try{trigger=ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='syncTonyLab86')}catch(ignore){}
 return {status:'success',trigger:trigger,on:c.calOn,last:p.getProperty('CAL86_LAST')||'',info:p.getProperty('CAL86_INFO')||'尚未同步'};
}
function calPrefs86_(x,c){
 const on=x.calOn===true,id=text_(x.calId),min=Number(x.calMin);
 if(id&&!/^[a-z0-9._-]+@group\.calendar\.google\.com$/i.test(id))throw Error();
 if(on&&!id||!Number.isInteger(min)||min<0||min>40320)throw Error();
 if(on&&(!c.calOn||id!==c.calId)){
   const target=Calendar.CalendarList.get(id);
   if(target.primary||!['owner','writer'].includes(target.accessRole))throw Error();
   if(!c.calSince||id!==c.calId)c.calSince=Utilities.formatDate(new Date(),'Asia/Taipei','yyyy-MM-dd HH:mm:ss.SSS');
 }
 if(c.calId!==id)c.calSince=on?c.calSince:'';
 Object.assign(c,{calOn:on,calId:id,calMin:min,calNames:x.calNames===true,calTeam:x.calTeam===true,calDetails:x.calDetails===true,calLink:x.calLink===true,calExisting:x.calExisting===true});
}
function calLink86_(b){
 if(!b.start||!b.end||b.end>='2999'||b.start>=b.end)return '';
 const stamp=s=>new Date(s+'+08:00').toISOString().replace(/[-:]/g,'').replace('.000','');
 try{return 'https://calendar.google.com/calendar/render?action=TEMPLATE&text='+encodeURIComponent('TONY LAB｜'+b.lab)+'&dates='+stamp(b.start)+'/'+stamp(b.end)+'&ctz=Asia%2FTaipei&location='+encodeURIComponent(b.lab)}catch(e){return ''}
}
function calEvent86_(b,c,owner,key){
 const room=c.rooms.find(r=>r.id===b.lab)||{code:b.lab,color:'#527AA3'};
 const palette=['7986cb','33b679','8e24aa','e67c73','f6bf26','f4511e','039be5','616161','3f51b5','0b8043','d50000'];
 const rgb=s=>s.match(/../g).map(v=>parseInt(v,16)),col=rgb(room.color.slice(1));
 const diff=palette.map(s=>rgb(s).reduce((d,v,i)=>d+(v-col[i])**2,0));
 const lines=['登記人數：'+(b.team.length+1)+' 人'];
 if(c.calTeam&&b.team.length)lines.push('共同實驗人員：'+b.team.map(t=>t.name).join('、'));
 if(c.calDetails)lines.push('使用用途：'+b.use,'使用儀器：'+b.device,'備註：'+(b.note||'無'));
 lines.push('https://tonylab-npust.github.io/lab-chemical-registration-system/');
 const time=s=>({dateTime:s+':00+08:00',timeZone:'Asia/Taipei'});
 const e={summary:room.code+'｜'+(c.calNames?b.name:'實驗室預約')+'（'+(b.team.length+1)+' 人）',location:room.code,
 description:lines.join('\n').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;'),
 start:time(b.start),end:time(b.end),colorId:String(1+diff.indexOf(Math.min.apply(null,diff))),
 reminders:{useDefault:false,overrides:c.calMin?[{method:'popup',minutes:c.calMin}]:[]}};
 e.extendedProperties={private:{tlOwner:owner,tlKey:key,tlRev:hash_(JSON.stringify(e))}};
 return e;
}
function syncTonyLab86(){
 const lock=LockService.getUserLock();
 if(!lock||!lock.tryLock(500))return {status:'busy'};
 try{return reconcile86_()}finally{lock.releaseLock()}
}
function reconcile86_(){
 const c=settings_(),p=props80_(),id=c.calId;
 if(!c.calOn)return {status:'off'};
 let stage='請檢查 Bookings 欄位與提交時間';
 try{
 const now=clock_(),owner=hash_('TONYLAB86:'+SpreadsheetApp.getActiveSpreadsheet().getId());
 const head=head31_(sheet_('Bookings'));
 if(!head||head.indexOf(SUBMITTED_HEADER)<0)throw Error();
 const wanted=new Map(),existing=new Map();
 for(const b of books_(now)){
   if(b.reason||b.end>='2999'||b.start>='2999')continue;
   if(!b.end||b.start>=b.end||b.invalidTeam)throw Error();
   const key=hash_(owner+'|'+(b.submitted?b.submitted+'|'+b.student:b.id));
   if(wanted.has(key))throw Error();
   wanted.set(key,{event:calEvent86_(b,c,owner,key),include:c.calExisting||!!b.submitted&&b.submitted>=c.calSince});
 }
 stage='請確認 Calendar 服務、月曆 ID 與編輯權限';
 let token;
 do{
 const args={privateExtendedProperty:['tlOwner='+owner],timeMin:now+':00+08:00',maxResults:250,showDeleted:false};
 if(token)args.pageToken=token;
 const res=Calendar.Events.list(id,args);
 for(const item of res.items||[]){
 const meta=item.extendedProperties&&item.extendedProperties.private;
 if(!meta||meta.tlOwner!==owner||!meta.tlKey||item.status==='cancelled')continue;
 if(existing.has(meta.tlKey))throw Error();
 existing.set(meta.tlKey,item);
 }
 token=res.nextPageToken;
 }while(token);
 let jobs=[];
 for(const [key,w] of wanted){
 const old=existing.get(key),e=w.event;
 if(old){
 if(old.extendedProperties.private.tlRev!==e.extendedProperties.private.tlRev||old.summary!==e.summary||Date.parse(old.start.dateTime)!==Date.parse(e.start.dateTime)||Date.parse(old.end.dateTime)!==Date.parse(e.end.dateTime))
 jobs.push(()=>Calendar.Events.patch(e,id,old.id,{sendUpdates:'none'}));
 }else if(w.include)jobs.push(()=>Calendar.Events.insert(e,id,{sendUpdates:'none'}));
 }
 for(const [key,old] of existing)if(!wanted.has(key))jobs.push(()=>Calendar.Events.remove(id,old.id,{sendUpdates:'none'}));
 stage='寫入未完成，請檢查權限與配額。下次排程會重試';
 let done=0,failed=0;
 for(const job of jobs.slice(0,25)){
 if(JSON.stringify(settings_())!==JSON.stringify(c))return {status:'changed'};
 try{job();done++}catch(err){failed++}
 }
 const info='完成 '+done+' 筆異動'+(failed?'，失敗 '+failed+' 筆。'+stage:'')+(jobs.length>25?'，其餘分批繼續':'');
 p.setProperty('CAL86_INFO',info);
 if(!failed&&jobs.length<=25)p.setProperty('CAL86_LAST',now);
 return calStatus86_();
 }catch(err){p.setProperty('CAL86_INFO',stage);return calStatus86_()}
}

// v3.1 · Google Drive snapshots. Only server-issued file IDs are accepted.
function state31_(){return JSON.parse(props80_().getProperty('TL_DATA31')||'{}')}
function save31_(s){props80_().setProperty('TL_DATA31',JSON.stringify(s))}
function db31_(){return SpreadsheetApp.getActiveSpreadsheet()}
function need31_(ok,msg){if(!ok)throw Error('TL31:'+msg)}
function dir31_(s){
 need31_(s.db===db31_().getId()&&s.folder,'請先從原始試算表執行 setupData31。')
 const f=DriveApp.getFolderById(s.folder)
 need31_(!f.isTrashed(),'備份資料夾在垃圾桶，請先復原。')
 return f
}
function setupData31(){
 return locked_(()=>{
 const s=state31_(),db=db31_()
 need31_(!s.db||s.db===db.getId(),'請回原始試算表執行。')
 ;['Bookings','ChemLogs','Chemicals','Announcements'].forEach(sheet_)
 if(!s.folder){
 s.db=db.getId();s.folder=DriveApp.createFolder('TONY LAB · 私人備份 '+s.db.slice(-6)).getId()
 s.auto=true;s.since=clock_();save31_(s)
 }
 dir31_(s)
 if(!trigger31_())ScriptApp.newTrigger('dailyTonyLab31').timeBased().atHour(3).everyDays(1).inTimezone('Asia/Taipei').create()
 return '完成，請回到資料管理執行第一次備份'
 })
}
function trigger31_(){return ScriptApp.getProjectTriggers().some(t=>t.getHandlerFunction()==='dailyTonyLab31')}
function digest31_(db){
 return hash_(JSON.stringify(db.getSheets().map(sh=>{
 const rg=sh.getDataRange(),a=rg.getValues(),f=rg.getFormulas()
 return [sh.getName(),hash_(JSON.stringify(a.map((row,i)=>row.map((v,j)=>f[i][j]?['formula',f[i][j]]:v))))]
 }).sort((a,b)=>a[0].localeCompare(b[0]))))
}
function list31_(){
 const p=props80_().getProperties()
 return Object.keys(p).filter(k=>k.startsWith('SNAP31_')).map(k=>JSON.parse(p[k])).sort((a,b)=>b.ms-a.ms)
}
function due32_(s,date){
 const freq=s.freq||'day',d=new Date(date+'T00:00Z')
 return freq==='day'||(freq==='week'&&d.getUTCDay()===s.when)||(freq==='month'&&d.getUTCDate()===s.when)
}
function next32_(s){
 if(!s.auto)return ''
 const now=clock_(),d=new Date(now.slice(0,10)+'T00:00Z')
 for(let i=0;i<33;i++,d.setUTCDate(d.getUTCDate()+1)){
 const day=d.toISOString().slice(0,10)
 if(day!==s.day&&(i||now.slice(11)<"04:00")&&due32_(s,day))return day
 }
 return ''
}
function tiers31_(date,s={}){
 if(s.freq==='week'||s.freq==='month'){
 const tags=[s.freq==='week'?'週':'月']
 if(s.freq==='week'&&+date.slice(8)<=7)tags.push('月')
 if(tags.includes('月')&&date.slice(5,7)==='01')tags.push('年')
 return tags
 }
 const t=['日']
 if(new Date(date+'T00:00Z').getUTCDay()===0)t.push('週')
 if(date.endsWith('-01'))t.push('月')
 if(date.endsWith('-01-01'))t.push('年')
 return t
}
function prune31_(folder){
 const limits={'日':14,'週':8,'月':12},counts={'日':0,'週':0,'月':0}
 for(const x of list31_()){
 if(!x.auto)continue
 const keep=x.tags.map(k=>k==='年'||++counts[k]<=limits[k]).some(Boolean)
 if(keep)continue
 const f=DriveApp.getFileById(x.id)
 if(!f.isTrashed()){
 if(f.getName()!==x.name||!f.getParents().hasNext()||f.getParents().next().getId()!==folder.getId())continue
 f.setTrashed(true)
 }
 props80_().deleteProperty('SNAP31_'+x.id)
 }
}
function snapshot31_(s,kind){
 let copy
 try{
 const folder=dir31_(s),at=clock_(),auto=kind==='排程',tags=auto?tiers31_(at.slice(0,10),s):[kind]
 const name='TONY LAB · '+at.replace('T',' ')+' · '+tags.join('/')+' · '+Utilities.getUuid().slice(0,6)
 SpreadsheetApp.flush()
 const digest=digest31_(db31_())
 copy=DriveApp.getFileById(s.db).makeCopy(name,folder)
 need31_(digest31_(SpreadsheetApp.openById(copy.getId()))===digest,'副本未通過核對')
 const x={id:copy.getId(),at,ms:Date.now(),name,tags,auto,digest}
 props80_().setProperty('SNAP31_'+x.id,JSON.stringify(x))
 s.last=at;s.error='';s.notice='';if(auto){s.day=at.slice(0,10);s.scheduled=at;s.scheduleError=''}else if(kind==='手動')s.manual=at
 save31_(s)
 return x
 }catch(e){
 s.error=clock_()+' 備份失敗，請查 Drive 容量、權限與試算表。'
 if(kind==='排程')s.scheduleError=s.error
 try{if(copy)copy.setName('未驗證 · '+copy.getName())}catch(ignore){}
 try{
 s.notice=backupAlert90_(s)
 }catch(ignore){s.notice='未能完整通知，請查 Email 收件人及授權'}
 save31_(s);throw e
 }
}
function dailyTonyLab31(){
 locked_(()=>{
 const s=state31_(),day=clock_().slice(0,10)
 if(!s.auto||!due32_(s,day)||s.day===day||s.db!==db31_().getId())return
 snapshot31_(s,'排程')
 try{prune31_(dir31_(s));s.cleanup=''}catch(e){s.cleanup='保留期限清理未完成，請查 Drive 權限。'}
 save31_(s)
 if(s.plan){
 const plan=s.plan
 delete s.plan;s.job='預定歸檔未完成，請重新預覽。';save31_(s)
 try{archive31_(s,plan)}catch(e){console.error(String(e))}
 }
 })
}
function status31_(){
 const s=state31_(),ready=!!s.folder&&s.db===db31_().getId()
 let trigger=false
 try{trigger=trigger31_()}catch(ignore){}
 let folderOK=false
 if(ready)try{dir31_(s);folderOK=true}catch(e){}
 const now=clock_()
 let scheduled=s.scheduled||'',manual=s.manual||'',missed=''
 if(ready&&(!scheduled||!manual)){
  const history=list31_()
  scheduled=scheduled||history.find(x=>x.auto)?.at||''
  manual=manual||history.find(x=>x.tags.includes('手動'))?.at||''
 }
 if(s.auto){
  for(let i=0;i<=32;i++){
   const day=new Date(ms90_(now)-i*86400000).toISOString().slice(0,10)
   if(day+'T04:00'>now||!due32_(s,day))continue
   if(day+'T03:00'>=(s.since||'')&&day>(s.day||scheduled.slice(0,10)))missed=day
   break
  }
 }
 const error=s.error||(s.auto?s.scheduleError:'')||''
 return {ready,folderOK,manual,scheduled,missed,trigger,freq:s.freq||'day',when:s.when||0,next:next32_(s),auto:!!s.auto,last:s.last||'',ok:folderOK&&!!s.last&&!error&&(!s.auto||trigger&&!missed),error,notice:s.notice?.startsWith('備份警示待補寄')&&!queueStatus90_(props80_()).backupPending?'上次警示已離開佇列，請核對通知處理紀錄。':s.notice||'',cleanup:s.cleanup||'',job:s.job||'',plan:s.plan?.year||'',archive:s.archive||''}
}
function restore31_(s,id){
 const x=list31_().find(v=>v.id===id)
 need31_(x,'請重新選擇備份。')
 const file=DriveApp.getFileById(x.id)
 need31_(!file.isTrashed()&&digest31_(SpreadsheetApp.openById(x.id))===x.digest,'原備份已變更或不存在，請另選。')
 const result=file.makeCopy('還原待核對 · '+x.name,dir31_(s))
 need31_(digest31_(SpreadsheetApp.openById(result.getId()))===x.digest,'還原副本未通過核對。')
 return {url:result.getUrl(),message:'已還原為獨立試算表。請核對後再人工合併，正式資料未覆寫。'}
}
// Archive tabs use the same spreadsheet, so copy and removal commit together.
const origin31_='TL31 原始列號'
function vault31_(type){
 return db31_().getSheets().filter(sh=>new RegExp('^TL31_'+type+'_\\d{4}_[a-f0-9]{8}$').test(sh.getName())).sort((a,b)=>b.getName().localeCompare(a.getName()))
}
function stamp31_(v){
 const x=dateValue_(v).replace(' ','T')
 if(!/^\d{4}-\d\d-\d\dT([01]\d|2[0-3]):[0-5]\d(:[0-5]\d(\.\d{1,3})?)?$/.test(x))return ''
 try{rangeDay_(x.slice(0,10));return x}catch(e){return ''}
}
function plan31_(year){
 need31_(Number.isInteger(year)&&year>=1900&&year<+clock_().slice(0,4),'請選擇已結束的年份。')
 const now31=clock_()
 const parts=['Bookings','ChemLogs'].map((type,n)=>{
 const sh=sheet_(type),rg=sh.getDataRange(),rows=rg.getValues(),h=rows[0],picked=[],idx=[]
 need31_(h[n?6:8]===SUBMITTED_HEADER,'請先核對提交時間欄位。')
 need31_(!n||h.length===7||h.length===8&&h[7]===origin31_,'ChemLogs 的 H 欄或後續欄位另有用途，暫停歸檔。')
 need31_(!rg.getFormulas().some(r=>r.some(Boolean)),'來源含公式，請由維護人員確認後再歸檔。')
 let skipped=0
 rows.slice(1).forEach((r,i)=>{
 const a=stamp31_(r[n?6:3]),b=n?a:stamp31_(r[4])
 if(!a||!b||!n&&a>=b||!text_(r[0])||!text_(r[n?3:2])){skipped++;return}
 if(+b.slice(0,4)!==year||b>=now31||[a,b].some(v=>v.startsWith('2999')))return
 idx.push(i+1);picked.push([i+2,r])
 })
 return {sh,type,n,rows,idx,skipped,checksum:hash_(JSON.stringify([type,h,picked]))}
 })
 const token=hash_(JSON.stringify([year,...parts.map(p=>p.checksum)]))
 return {parts,summary:{year,token,counts:parts.map(p=>p.idx.length),skipped:parts.map(p=>p.skipped),examples:parts.map(p=>p.idx.slice(0,3).map(i=>[p.rows[i][2],dateValue_(p.rows[i][p.n?6:4])].join(' · ')))}}
}
function cuts31_(id,indices){
 const groups=[]
 for(const i of indices){
 const last=groups[groups.length-1]
 if(last&&last.endIndex===i)last.endIndex++
 else groups.push({sheetId:id,dimension:'ROWS',startIndex:i,endIndex:i+1})
 }
 return groups.reverse().map(range=>({deleteDimension:{range}}))
}
function archive31_(s,d){
 const startDigest=digest31_(db31_()),plan=plan31_(d.year),a=plan.summary
 need31_(a.token===d.token&&a.counts.some(Boolean),'資料已變更或沒有可歸檔資料，請重新預覽。')
 const req=[],suffix=Utilities.getUuid().slice(0,8),used=new Set(db31_().getSheets().map(x=>x.getSheetId()))
 for(const p of plan.parts){
 if(!p.idx.length)continue
 const src=p.sh.getSheetId(),set=new Set(p.idx)
 let id;do{id=1+Math.floor(Math.random()*2000000000)}while(used.has(id));used.add(id)
 if(p.n){
 if(p.sh.getMaxColumns()<8)req.push({appendDimension:{sheetId:src,dimension:'COLUMNS',length:1}})
 req.push({updateCells:{start:{sheetId:src,rowIndex:0,columnIndex:7},fields:'userEnteredValue',rows:p.rows.map((r,i)=>({values:[i===0?cell_(origin31_):r.slice(0,7).some(v=>v!=='')?cell_(r[7]||i+1):{}]}))}})
 }
 req.push({duplicateSheet:{sourceSheetId:src,newSheetId:id,newSheetName:'TL31_'+p.type+'_'+d.year+'_'+suffix}})
 req.push(...cuts31_(id,p.rows.map((_,i)=>i).filter(i=>i&&!set.has(i))),...cuts31_(src,p.idx))
 }
 need31_(req.length<900&&JSON.stringify(req).length<1500000,'資料太分散，請由維護人員分批處理。')
 const copy=snapshot31_(s,'歸檔前')
 need31_(startDigest===copy.digest&&digest31_(db31_())===copy.digest&&plan31_(d.year).summary.token===d.token,'備份後資料有變動，請重新預覽。')
 batch_(req)
 s.archive=clock_()+' · '+d.year+' 年 · 預約 '+a.counts[0]+' / 藥劑 '+a.counts[1]
 delete s.plan;s.job='';save31_(s)
 return {message:'歸檔完成：'+s.archive}
}
function data31_(d){
 try{
 const task=d.task
 if(task==='status'){
 const info=status31_(),list=list31_(),offset=Math.max(0,parseInt(d.offset,10)||0)
 return {status:'success',info,year:+clock_().slice(0,4)-1,offset,total:list.length,folder:info.ready?state31_().folder:'',
 list:list.slice(offset,offset+8).map(({id,at,tags})=>({id,at,tags})),
 counts:['Bookings','ChemLogs'].map(type=>[Math.max(0,sheet_(type).getLastRow()-1),vault31_(type).reduce((v,x)=>v+x.getLastRow()-1,0)])}
 }
 if(task==='preview')return {status:'success',preview:plan31_(d.year).summary}
 return locked_(()=>{
 const s=state31_()
 need31_(s.folder&&s.db===db31_().getId()&&d.confirm===true,'請先執行 setupData31 並確認操作。')
 let result={}
 if(task==='backup'){snapshot31_(s,'手動');result.message='已備份並核對完整試算表。'}
 else if(task==='restore')result=restore31_(s,d.id)
 else if(task==='cadence'){
 need31_(['day','week','month'].includes(d.freq)&&Number.isInteger(d.when)&&(d.freq==='day'?d.when===0:d.freq==='week'?d.when>=0&&d.when<=6:d.when>=1&&d.when<=28),'請核對頻率與日期。')
 if(s.freq!==d.freq||s.when!==d.when)s.since=clock_();s.freq=d.freq;s.when=d.when;save31_(s)
 result.message='已更新備份頻率。'
 }
 else if(task==='auto'){if(!s.auto&&d.on===true)s.since=clock_();s.auto=d.on===true;if(!s.auto)delete s.plan;save31_(s)}
 else if(task==='stop'){delete s.plan;save31_(s)}
 else if(task==='schedule'){
 const a=plan31_(d.year).summary
 need31_(s.auto&&trigger31_()&&a.token===d.token31&&a.counts.some(Boolean),'請開啟定期備份並重新預覽。')
 s.plan={year:d.year,token:a.token};s.job='';save31_(s)
 }else if(task==='archive')result=archive31_(s,{year:d.year,token:d.token31})
 else throw Error()
 return {status:'success',...result}
 })
 }catch(e){console.error(String(e));return {status:'error',message:String(e.message).startsWith('TL31:')?e.message.slice(5):'操作未確認，請重新整理並檢查雲端硬碟權限與執行紀錄。'}}
}
function head31_(s){return s.getLastColumn?s.getRange(1,1,1,Math.max(1,s.getLastColumn())).getValues()[0]:s.getDataRange().getValues()[0]}
function dated31_(s,from,to){
 if(!s.getLastRow)return s.getDataRange().getValues()
 const n=s.getLastRow()-1
 if(n<80)return s.getDataRange().getValues()
 const ranges=[]
 s.getRange(2,4,n,2).getValues().forEach(([a,b],i)=>{
 const start=dateValue_(a),end=dateValue_(b)
 if(start<to&&(end?end>from:start>=from)){
 const last=ranges[ranges.length-1]
 if(last&&i-last[1]<5)last[1]=i;else ranges.push([i,i])
 }
 })
 if(ranges.length>5)return s.getDataRange().getValues()
 const data=[head31_(s)]
 for(const [i,j] of ranges)data.push(...s.getRange(i+2,1,j-i+1,data[0].length).getValues())
 return data
}
function read31_(fn){
 const lock=LockService.getScriptLock()
 if(!lock.tryLock(10000))throw Error('資料整理中，請稍後重試')
 try{return fn()}finally{lock.releaseLock()}
}
function chem31_(params){
 let key,cache
 try{
 cache=CacheService.getScriptCache()
 key='chem31_'+(props80_().getProperty('GEN31')||'0')
 const hit=cache.get(key)
 if(hit&&params.fresh!=='1')return JSON.parse(hit)
 }catch(ignore){}
 const result=getChemicalsData()
 try{cache.put(key,JSON.stringify(result),30)}catch(ignore){}
 return result
}
function logs31_(s,archived){
 const rows=s.getDataRange().getValues()
 return rows.slice(1).map((r,i)=>({archived,row:archived?0:i+2,id:logKey80_(r,rows[0][7]===origin31_&&r[7]||i+2),student:text_(r[0]),note:text_(r[5]),name:text_(r[1]),lab:text_(r[2]),chemical:text_(r[3]),amount:text_(r[4]),submittedAt:dateValue_(r[6]).replace('T',' ')})).filter(r=>r.chemical).reverse()
}
