const SHEET_NAME = 'Guest Enquiries';
const VOUCHER_FOLDER = 'Mountain Trail Manali - Guest Confirmation Vouchers';
const HEADERS = ['Created At','Lead ID','Guest Name','Mobile','Check-in','Check-out','Adults','Children','Room Preference','Meal Plan','Guest Request','Source','Lead Status','Assigned To','Quoted Amount (INR)','Advance Received (INR)','Follow-up Date','Booking Ref','Team Notes','Voucher ID','Voucher PDF URL','Voucher Generated At'];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('MTM Booking Tools')
    .addItem('Generate voucher for selected booking','generateVoucherForSelectedRow').addToUi();
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (d.website) return jsonOutput({ok:true});
    if (!d.name || !d.mobile || !d.checkin || !d.checkout) return jsonOutput({ok:false,error:'Missing required fields'});
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(SHEET_NAME);
    if (!sh) sh = ss.insertSheet(SHEET_NAME);
    ensureHeaders(sh);
    const id = 'MTM-' + Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyMMdd-HHmmss') + '-' + Math.floor(Math.random()*900+100);
    sh.appendRow([new Date(),id,safeCell(d.name),safeCell(d.mobile),safeCell(d.checkin),safeCell(d.checkout),safeCell(d.adults),safeCell(d.children),safeCell(d.room),safeCell(d.meal),safeCell(d.message),safeCell(d.source),'New Lead','','','','','','','','','']);
    return jsonOutput({ok:true,leadId:id});
  } catch(err) {
    return jsonOutput({ok:false,error:String(err)});
  } finally { try { lock.releaseLock(); } catch(ignored) {} }
}

function ensureHeaders(sh) {
  if (sh.getLastRow() === 0) sh.getRange(1,1,1,HEADERS.length).setValues([HEADERS]);
  else {
    const existing = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(String);
    HEADERS.forEach(h => { if (existing.indexOf(h) === -1) { sh.getRange(1,sh.getLastColumn()+1).setValue(h); existing.push(h); } });
  }
  sh.setFrozenRows(1);
  sh.getRange(1,1,1,sh.getLastColumn()).setFontWeight('bold').setBackground('#183b32').setFontColor('#ffffff');
}

function generateVoucherForSelectedRow() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sh) throw new Error('Guest Enquiries sheet not found.');
  ensureHeaders(sh);
  const row = sh.getActiveRange().getRow();
  if (row < 2) { SpreadsheetApp.getUi().alert('Select a guest booking row first.'); return; }
  const map = headerMap(sh), vals = sh.getRange(row,1,1,sh.getLastColumn()).getValues()[0], d = {};
  Object.keys(map).forEach(k => d[k] = vals[map[k]-1]);
  if (String(d['Lead Status']).toLowerCase().trim() !== 'confirmed') { SpreadsheetApp.getUi().alert('Voucher blocked: verify availability and set Lead Status to Confirmed.'); return; }
  if (toNumber(d['Advance Received (INR)']) <= 0) { SpreadsheetApp.getUi().alert('Voucher blocked: enter advance received amount first.'); return; }
  if (!d['Guest Name'] || !d['Mobile'] || !d['Check-in'] || !d['Check-out']) { SpreadsheetApp.getUi().alert('Guest name, mobile and stay dates are required.'); return; }
  const id = d['Voucher ID'] || ('MTM-' + Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyyMMdd') + '-' + String(row-1).padStart(4,'0'));
  const total = toNumber(d['Quoted Amount (INR)']), paid = toNumber(d['Advance Received (INR)']), balance = Math.max(0,total-paid);
  const html = voucherHtml(d,id,total,paid,balance);
  const pdf = HtmlService.createHtmlOutput(html).getBlob().getAs(MimeType.PDF).setName(id + '_Mountain_Trail_Manali.pdf');
  const folders = DriveApp.getFoldersByName(VOUCHER_FOLDER), folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(VOUCHER_FOLDER);
  const file = folder.createFile(pdf);
  sh.getRange(row,map['Voucher ID']).setValue(id);
  sh.getRange(row,map['Voucher PDF URL']).setValue(file.getUrl());
  sh.getRange(row,map['Voucher Generated At']).setValue(new Date());
  let phone = String(d['Mobile']).replace(/\\D/g,'');
  if (phone.length === 10) phone = '91' + phone;
  const wa = 'https://wa.me/' + phone + '?text=' + encodeURIComponent('Hello ' + d['Guest Name'] + ', your Mountain Trail Manali room booking is confirmed. Please find your confirmation voucher attached.');
  const dialog = HtmlService.createHtmlOutput('<div style="font:14px Arial;padding:18px"><h2>Voucher generated</h2><p>Voucher ID: <b>'+escapeHtml(id)+'</b></p><p><a target="_blank" href="'+file.getUrl()+'">Open / download PDF</a></p><p>Download the PDF, attach it manually in WhatsApp, then send.</p><p><a target="_blank" href="'+wa+'">Open guest WhatsApp</a></p></div>').setWidth(420).setHeight(260);
  SpreadsheetApp.getUi().showModalDialog(dialog,'Mountain Trail Manali Voucher');
}

function voucherHtml(d,id,total,paid,balance) {
  const dt = v => v instanceof Date ? Utilities.formatDate(v,Session.getScriptTimeZone(),'dd MMM yyyy') : escapeHtml(v);
  return '<html><head><meta charset="utf-8"><style>body{font:12px Arial;color:#20352c;padding:30px}.head{background:#183b32;color:white;padding:22px}h1{font-size:23px;margin:0}h2{font-size:13px;color:#9b7138}section{border:1px solid #dce3dd;padding:14px;margin-top:16px}table{width:100%;border-collapse:collapse}td{padding:7px;border-bottom:1px solid #eee}td:first-child{color:#68766e;width:35%}.foot{background:#f5f2e9;padding:13px;margin-top:16px}</style></head><body><div class="head"><h1>MOUNTAIN TRAIL MANALI</h1>GUEST ROOM CONFIRMATION VOUCHER<br><br>Hadimba Temple Road, Siyal, Manali, Himachal Pradesh<br>+91 80914 58091<br><br>VOUCHER ID: <b>'+escapeHtml(id)+'</b></div><section><h2>BOOKING CONFIRMED — GUEST DETAILS</h2><table><tr><td>Guest name</td><td>'+escapeHtml(d['Guest Name'])+'</td></tr><tr><td>Mobile</td><td>'+escapeHtml(d['Mobile'])+'</td></tr><tr><td>Booking reference</td><td>'+escapeHtml(d['Booking Ref']||id)+'</td></tr><tr><td>Guests</td><td>'+escapeHtml(d['Adults'])+' Adults, '+escapeHtml(d['Children']||0)+' Children</td></tr></table></section><section><h2>STAY DETAILS</h2><table><tr><td>Check-in</td><td>'+dt(d['Check-in'])+'</td></tr><tr><td>Check-out</td><td>'+dt(d['Check-out'])+'</td></tr><tr><td>Room</td><td>'+escapeHtml(d['Room Preference'])+'</td></tr><tr><td>Meal plan</td><td>'+escapeHtml(d['Meal Plan'])+'</td></tr></table></section><section><h2>PAYMENT SUMMARY</h2><table><tr><td>Total</td><td>₹'+total.toLocaleString('en-IN')+'</td></tr><tr><td>Advance received</td><td>₹'+paid.toLocaleString('en-IN')+'</td></tr><tr><td>Balance payable</td><td>₹'+balance.toLocaleString('en-IN')+'</td></tr></table></section><section><h2>NOTES</h2>'+escapeHtml(d['Team Notes']||d['Guest Request']||'—')+'</section><div class="foot">Check-in: 11:00 AM | Check-out: 10:00 AM<br>Please present this voucher at check-in. Changes are subject to hotel confirmation.<br><br>We look forward to welcoming you!<br><b>MOUNTAIN TRAIL MANALI</b></div></body></html>';
}
function headerMap(sh) { const a=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0],m={}; a.forEach((v,i)=>{if(v)m[String(v).trim()]=i+1;}); return m; }
function toNumber(v) { const n=Number(String(v==null?'':v).replace(/[₹,\\s]/g,'')); return isFinite(n)?n:0; }
function safeCell(v) { const s=String(v||'').trim().slice(0,1000); if(!s)return ''; const c=s.charAt(0); return (c==='='||c==='+'||c==='-'||c==='@') ? "'"+s : s; }
function escapeHtml(v) { return String(v==null?'':v).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&#39;'); }
function jsonOutput(v) { return ContentService.createTextOutput(JSON.stringify(v)).setMimeType(ContentService.MimeType.JSON); }
