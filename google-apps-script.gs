const SHEET_NAME='Guest Enquiries';
const FOLDER_NAME='Mountain Trail Manali - Guest Confirmation Vouchers';
const HEADERS=['Created At','Lead ID','Guest Name','Mobile','Check-in','Check-out','Adults','Children','Room Preference','Meal Plan','Guest Request','Source','Lead Status','Assigned To','Quoted Amount (INR)','Advance Received (INR)','Follow-up Date','Booking Ref','Team Notes','Voucher ID','Voucher PDF URL','Voucher Generated At'];
function doGet(){return HtmlService.createHtmlOutputFromFile('Staff').setTitle('Mountain Trail Manali | Staff Voucher Desk').addMetaTag('viewport','width=device-width, initial-scale=1');}
function doPost(e){
 const lock=LockService.getScriptLock();
 try{lock.waitLock(10000);const d=JSON.parse((e&&e.postData&&e.postData.contents)||'{}');if(d.website)return jsonOutput({ok:true});if(!d.name||!d.mobile||!d.checkin||!d.checkout)return jsonOutput({ok:false,error:'Missing required fields'});
 const ss=SpreadsheetApp.getActiveSpreadsheet();let sh=ss.getSheetByName(SHEET_NAME);if(!sh)sh=ss.insertSheet(SHEET_NAME);ensureHeaders(sh);
 const id='MTM-'+Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyMMdd-HHmmss')+'-'+Math.floor(Math.random()*900+100);
 sh.appendRow([new Date(),id,safeCell(d.name),safeCell(d.mobile),safeCell(d.checkin),safeCell(d.checkout),safeCell(d.adults),safeCell(d.children),safeCell(d.room),safeCell(d.meal),safeCell(d.message),safeCell(d.source),'New Lead','','','','','','','','','']);return jsonOutput({ok:true,leadId:id});
 }catch(err){return jsonOutput({ok:false,error:String(err)});}finally{try{lock.releaseLock();}catch(x){}}
}
function setStaffPassphrase(){
 const ui=SpreadsheetApp.getUi(),r=ui.prompt('Set staff portal passphrase','Create a strong passphrase of at least 12 characters. Share only with authorised hotel staff.',ui.ButtonSet.OK_CANCEL);
 if(r.getSelectedButton()!==ui.Button.OK)return;const p=r.getResponseText();if(!p||p.length<12){ui.alert('Use at least 12 characters, then run this function again.');return;}
 PropertiesService.getScriptProperties().setProperty('MTM_STAFF_HASH',hash_(p));ui.alert('Staff passphrase saved successfully.');
}
function staffLogin(pass){
 const c=CacheService.getScriptCache(),n=Number(c.get('MTM_FAILS')||0);if(n>=6)return{ok:false,message:'Too many attempts. Wait 10 minutes.'};
 const saved=PropertiesService.getScriptProperties().getProperty('MTM_STAFF_HASH');if(!saved)return{ok:false,message:'Administrator must first run setStaffPassphrase in Apps Script.'};
 if(hash_(String(pass||''))!==saved){c.put('MTM_FAILS',String(n+1),600);return{ok:false,message:'Incorrect passphrase.'};}
 c.remove('MTM_FAILS');const t=Utilities.getUuid()+Utilities.getUuid();c.put('MTM_STAFF_'+t,'1',21600);return{ok:true,token:t};
}
function staffLogout(t){if(t)CacheService.getScriptCache().remove('MTM_STAFF_'+t);return{ok:true};}
function staffListBookings(t){
 auth_(t);const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);if(!sh||sh.getLastRow()<2)return{bookings:[]};ensureHeaders(sh);
 const m=mapHeaders_(sh),v=sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).getValues(),a=[];
 for(let i=v.length-1;i>=0&&a.length<150;i--){const x=v[i];a.push({row:i+2,leadId:String(x[m['Lead ID']-1]||''),name:String(x[m['Guest Name']-1]||''),mobile:String(x[m['Mobile']-1]||''),checkin:date_(x[m['Check-in']-1]),checkout:date_(x[m['Check-out']-1]),room:String(x[m['Room Preference']-1]||''),status:String(x[m['Lead Status']-1]||''),advance:String(x[m['Advance Received (INR)']-1]||''),bookingRef:String(x[m['Booking Ref']-1]||'')});}
 return{bookings:a};
}
function staffGenerateVoucher(t,row){
 auth_(t);const sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME),r=Number(row);if(!sh||!Number.isInteger(r)||r<2||r>sh.getLastRow())throw new Error('Select a valid guest booking.');
 ensureHeaders(sh);const m=mapHeaders_(sh),v=sh.getRange(r,1,1,sh.getLastColumn()).getValues()[0],d={};Object.keys(m).forEach(k=>d[k]=v[m[k]-1]);
 if(String(d['Lead Status']).toLowerCase().trim()!=='confirmed')throw new Error('Voucher blocked: first verify room availability and set Lead Status to Confirmed.');
 const paid=num_(d['Advance Received (INR)']);if(paid<=0)throw new Error('Voucher blocked: enter the verified advance received amount in the Sheet.');
 if(!d['Guest Name']||!d['Mobile']||!d['Check-in']||!d['Check-out'])throw new Error('Guest name, mobile and stay dates are required.');
 const id=d['Voucher ID']||('MTM-'+Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyyMMdd')+'-'+String(r-1).padStart(4,'0')),total=num_(d['Quoted Amount (INR)']),bal=Math.max(0,total-paid);
 const html=voucher_(d,id,total,paid,bal),blob=HtmlService.createHtmlOutput(html).getBlob().getAs(MimeType.PDF).setName(id+'_Mountain_Trail_Manali.pdf');
 const it=DriveApp.getFoldersByName(FOLDER_NAME),folder=it.hasNext()?it.next():DriveApp.createFolder(FOLDER_NAME),file=folder.createFile(blob);
 sh.getRange(r,m['Voucher ID']).setValue(id);sh.getRange(r,m['Voucher PDF URL']).setValue(file.getUrl());sh.getRange(r,m['Voucher Generated At']).setValue(new Date());
 let phone=String(d['Mobile']).replace(/\D/g,'');if(phone.length===10)phone='91'+phone;
 return{voucherId:id,fileName:blob.getName(),pdfBase64:Utilities.base64Encode(blob.getBytes()),whatsappUrl:'https://wa.me/'+phone+'?text='+encodeURIComponent('Hello '+d['Guest Name']+', your room booking at Mountain Trail Manali is confirmed. Please find your confirmation voucher attached.')};
}
function auth_(t){if(!t||CacheService.getScriptCache().get('MTM_STAFF_'+t)!=='1')throw new Error('Staff session expired. Sign in again.');}
function hash_(s){return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,s,Utilities.Charset.UTF_8).map(b=>('0'+((b+256)%256).toString(16)).slice(-2)).join('');}
function ensureHeaders(sh){if(sh.getLastRow()===0)sh.getRange(1,1,1,HEADERS.length).setValues([HEADERS]);else{const h=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(String);HEADERS.forEach(x=>{if(h.indexOf(x)<0){sh.getRange(1,sh.getLastColumn()+1).setValue(x);h.push(x);}});}sh.setFrozenRows(1);sh.getRange(1,1,1,sh.getLastColumn()).setFontWeight('bold').setBackground('#183b32').setFontColor('#fff');}
function mapHeaders_(sh){const a=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0],m={};a.forEach((x,i)=>{if(x)m[String(x).trim()]=i+1;});return m;}
function date_(v){return v instanceof Date?Utilities.formatDate(v,Session.getScriptTimeZone(),'dd MMM yyyy'):String(v||'');}
function num_(v){const n=Number(String(v==null?'':v).replace(/[₹,\s]/g,''));return isFinite(n)?n:0;}
function safeCell(v){const s=String(v||'').trim().slice(0,1000);if(!s)return'';const c=s.charAt(0);return(c==='='||c==='+'||c==='-'||c==='@')?"'"+s:s;}
function esc_(v){return String(v==null?'':v).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&#39;');}
function jsonOutput(v){return ContentService.createTextOutput(JSON.stringify(v)).setMimeType(ContentService.MimeType.JSON);}
function voucher_(d,id,total,paid,bal){const dt=v=>v instanceof Date?Utilities.formatDate(v,Session.getScriptTimeZone(),'dd MMM yyyy'):esc_(v);return '<html><head><meta charset="utf-8"><style>body{font:12px Arial;color:#20352c;padding:30px}.head{background:#183b32;color:white;padding:22px}h1{font-size:23px;margin:0}h2{font-size:13px;color:#9b7138}section{border:1px solid #dce3dd;padding:14px;margin-top:16px}table{width:100%;border-collapse:collapse}td{padding:7px;border-bottom:1px solid #eee}td:first-child{color:#68766e;width:35%}.foot{background:#f5f2e9;padding:13px;margin-top:16px}</style></head><body><div class="head"><h1>MOUNTAIN TRAIL MANALI</h1>GUEST ROOM CONFIRMATION VOUCHER<br><br>Hadimba Temple Road, Siyal, Manali, Himachal Pradesh<br>+91 80914 58091<br><br>VOUCHER ID: <b>'+esc_(id)+'</b></div><section><h2>BOOKING CONFIRMED — GUEST DETAILS</h2><table><tr><td>Guest name</td><td>'+esc_(d['Guest Name'])+'</td></tr><tr><td>Mobile</td><td>'+esc_(d['Mobile'])+'</td></tr><tr><td>Booking reference</td><td>'+esc_(d['Booking Ref']||id)+'</td></tr><tr><td>Guests</td><td>'+esc_(d['Adults'])+' Adults, '+esc_(d['Children']||0)+' Children</td></tr></table></section><section><h2>STAY DETAILS</h2><table><tr><td>Check-in</td><td>'+dt(d['Check-in'])+'</td></tr><tr><td>Check-out</td><td>'+dt(d['Check-out'])+'</td></tr><tr><td>Room</td><td>'+esc_(d['Room Preference'])+'</td></tr><tr><td>Meal plan</td><td>'+esc_(d['Meal Plan'])+'</td></tr></table></section><section><h2>PAYMENT SUMMARY</h2><table><tr><td>Total amount</td><td>₹'+total.toLocaleString('en-IN')+'</td></tr><tr><td>Advance received</td><td>₹'+paid.toLocaleString('en-IN')+'</td></tr><tr><td>Balance payable</td><td>₹'+bal.toLocaleString('en-IN')+'</td></tr></table></section><section><h2>NOTES</h2>'+esc_(d['Team Notes']||d['Guest Request']||'—')+'</section><div class="foot">Check-in: 11:00 AM | Check-out: 10:00 AM<br>Please present this voucher at check-in. Changes are subject to hotel confirmation.<br><br>We look forward to welcoming you!<br><b>MOUNTAIN TRAIL MANALI</b></div></body></html>';}
