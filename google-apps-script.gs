const SHEET_NAME = 'Guest Enquiries';
const FOLDER_NAME = 'Mountain Trail Manali - Guest Confirmation Vouchers';
const HEADERS = ['Created At','Lead ID','Guest Name','Mobile','Check-in','Check-out','Adults','Children','Room Preference','Meal Plan','Guest Request','Source','Lead Status','Assigned To','Quoted Amount (INR)','Advance Received (INR)','Follow-up Date','Booking Ref','Team Notes','Voucher ID','Voucher PDF URL','Voucher Generated At'];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('MTM Booking Desk')
    .addItem('Open Booking Confirmation & Voucher Page', 'openVoucherSidebar')
    .addItem('Set / Reset Staff Passphrase', 'setStaffPassphrase')
    .addToUi();
}
function openVoucherSidebar() {
  SpreadsheetApp.getUi().showSidebar(
    HtmlService.createHtmlOutputFromFile('staff').setTitle('MTM Booking Confirmation & Voucher Desk')
  );
}
function doGet() {
  return HtmlService.createHtmlOutputFromFile('staff')
    .setTitle('Mountain Trail Manali | Staff Voucher Desk')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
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
    const id = 'MTM-' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyMMdd-HHmmss') + '-' + Math.floor(Math.random()*900+100);
    sh.appendRow([new Date(),id,safeCell(d.name),safeCell(d.mobile),safeCell(d.checkin),safeCell(d.checkout),safeCell(d.adults),safeCell(d.children),safeCell(d.room),safeCell(d.meal),safeCell(d.message),safeCell(d.source),'New Lead','','','','','','','','','']);
    return jsonOutput({ok:true,leadId:id});
  } catch (err) {
    return jsonOutput({ok:false,error:String(err)});
  } finally {
    try { lock.releaseLock(); } catch (ignored) {}
  }
}
function setStaffPassphrase() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Set staff passphrase','Create a private passphrase of at least 12 characters.',ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const p = r.getResponseText();
  if (!p || p.length < 12) { ui.alert('Please use at least 12 characters.'); return; }
  PropertiesService.getScriptProperties().setProperty('MTM_STAFF_HASH', hashText(p));
  ui.alert('Staff passphrase saved.');
}
function staffLogin(pass) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('MTM_LOGIN_FAILS') || 0);
  if (fails >= 6) return {ok:false,message:'Too many attempts. Wait 10 minutes.'};
  const saved = PropertiesService.getScriptProperties().getProperty('MTM_STAFF_HASH');
  if (!saved) return {ok:false,message:'Set the staff passphrase first from the MTM Booking Desk menu.'};
  if (hashText(String(pass || '')) !== saved) {
    cache.put('MTM_LOGIN_FAILS', String(fails + 1), 600);
    return {ok:false,message:'Incorrect passphrase.'};
  }
  cache.remove('MTM_LOGIN_FAILS');
  const token = Utilities.getUuid() + Utilities.getUuid();
  cache.put('MTM_STAFF_' + token, '1', 21600);
  return {ok:true,token:token};
}
function staffLogout(token) {
  if (token) CacheService.getScriptCache().remove('MTM_STAFF_' + token);
  return {ok:true};
}
function staffListBookings(token) {
  checkStaff(token);
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sh || sh.getLastRow() < 2) return {bookings:[]};
  ensureHeaders(sh);
  const m = headerMap(sh);
  const values = sh.getRange(2,1,sh.getLastRow()-1,sh.getLastColumn()).getValues();
  const bookings = [];
  for (let i = values.length - 1; i >= 0 && bookings.length < 150; i--) {
    const v = values[i];
    bookings.push({
      row:i+2,
      leadId:String(v[m['Lead ID']-1] || ''),
      name:String(v[m['Guest Name']-1] || ''),
      mobile:String(v[m['Mobile']-1] || ''),
      checkin:dateText(v[m['Check-in']-1]),
      checkout:dateText(v[m['Check-out']-1]),
      room:String(v[m['Room Preference']-1] || ''),
      status:String(v[m['Lead Status']-1] || ''),
      advance:String(v[m['Advance Received (INR)']-1] || ''),
      bookingRef:String(v[m['Booking Ref']-1] || ''),
      voucherId:String(v[m['Voucher ID']-1] || ''),
      voucherUrl:String(v[m['Voucher PDF URL']-1] || ''),
      voucherGenerated:dateText(v[m['Voucher Generated At']-1])
    });
  }
  return {bookings:bookings};
}
function staffGenerateVoucher(token, rowNumber) {
  checkStaff(token);
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  const row = Number(rowNumber);
  if (!sh || !Number.isInteger(row) || row < 2 || row > sh.getLastRow()) throw new Error('Booking row not found.');
  ensureHeaders(sh);
  const m = headerMap(sh);
  const v = sh.getRange(row,1,1,sh.getLastColumn()).getValues()[0];
  const d = {};
  Object.keys(m).forEach(function(k){ d[k] = v[m[k]-1]; });
  if (String(d['Lead Status']).toLowerCase().trim() !== 'confirmed') throw new Error('Confirm the booking in the Sheet after checking room availability.');
  const advance = toAmount(d['Advance Received (INR)']);
  if (advance <= 0) throw new Error('Enter the verified advance received amount in the Sheet first.');
  if (!d['Guest Name'] || !d['Mobile'] || !d['Check-in'] || !d['Check-out']) throw new Error('Guest name, mobile, check-in and check-out are required.');

  // One-time save: reuse the existing Drive PDF instead of creating duplicates.
  const existingUrl = String(d['Voucher PDF URL'] || '').trim();
  if (existingUrl) {
    const match = existingUrl.match(/[-\\w]{25,}/);
    const fileId = match ? match[0] : '';
    const file = fileId ? DriveApp.getFileById(fileId) : null;
    if (file) {
      return {
        voucherId:String(d['Voucher ID'] || file.getName()),
        fileName:file.getName(),
        viewUrl:file.getUrl(),
        downloadUrl:'https://drive.google.com/uc?export=download&id=' + file.getId(),
        whatsappUrl:makeWhatsappUrl(d),
        alreadySaved:true
      };
    }
  }

  const total = toAmount(d['Quoted Amount (INR)']);
  const balance = Math.max(0,total-advance);
  const voucherId = d['Voucher ID'] || ('MTM-' + Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyyMMdd') + '-' + String(row-1).padStart(4,'0'));
  const html = buildVoucher(d,voucherId,total,advance,balance);
  const pdf = HtmlService.createHtmlOutput(html).getBlob().getAs(MimeType.PDF);
  const checkin = d['Check-in'] instanceof Date
    ? Utilities.formatDate(d['Check-in'],Session.getScriptTimeZone(),'yyyy-MM-dd')
    : String(d['Check-in']).replace(/[^0-9-]/g,'').slice(0,10);
  const guestSlug = String(d['Guest Name']).replace(/[^a-zA-Z0-9 -]/g,'').trim().replace(/\\s+/g,'-').slice(0,35) || 'Guest';
  pdf.setName(checkin + '_' + guestSlug + '_' + voucherId + '.pdf');
  const folders = DriveApp.getFoldersByName(FOLDER_NAME);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(FOLDER_NAME);
  const file = folder.createFile(pdf);
  sh.getRange(row,m['Voucher ID']).setValue(voucherId);
  sh.getRange(row,m['Voucher PDF URL']).setValue(file.getUrl());
  sh.getRange(row,m['Voucher Generated At']).setValue(new Date());
  return {
    voucherId:voucherId,
    fileName:file.getName(),
    viewUrl:file.getUrl(),
    downloadUrl:'https://drive.google.com/uc?export=download&id=' + file.getId(),
    whatsappUrl:makeWhatsappUrl(d),
    alreadySaved:false
  };
}
function makeWhatsappUrl(d) {
  let phone = String(d['Mobile']).replace(/[^0-9]/g,'');
  if (phone.length === 10) phone = '91' + phone;
  return 'https://wa.me/' + phone + '?text=' + encodeURIComponent('Hello ' + d['Guest Name'] + ', your Mountain Trail Manali room booking is confirmed. Your voucher is ready.');
}
function checkStaff(token) {
  if (!token || CacheService.getScriptCache().get('MTM_STAFF_' + token) !== '1') throw new Error('Staff session expired. Please sign in again.');
}
function ensureHeaders(sh) {
  if (sh.getLastRow() === 0) sh.getRange(1,1,1,HEADERS.length).setValues([HEADERS]);
  else {
    const existing = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(String);
    HEADERS.forEach(function(h) {
      if (existing.indexOf(h) === -1) {
        sh.getRange(1,sh.getLastColumn()+1).setValue(h);
        existing.push(h);
      }
    });
  }
  sh.setFrozenRows(1);
  sh.getRange(1,1,1,sh.getLastColumn()).setFontWeight('bold').setBackground('#111d43').setFontColor('#ffffff');
}
function headerMap(sh) {
  const cells = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0];
  const map = {};
  cells.forEach(function(v,i){ if (v) map[String(v).trim()] = i+1; });
  return map;
}
function hashText(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,s,Utilities.Charset.UTF_8)
    .map(function(b){return ('0'+((b+256)%256).toString(16)).slice(-2);}).join('');
}
function dateText(v) {
  return v instanceof Date ? Utilities.formatDate(v,Session.getScriptTimeZone(),'dd MMM yyyy') : String(v || '');
}
function toAmount(v) {
  const n = Number(String(v == null ? '' : v).replace(/[₹,\s]/g,''));
  return isFinite(n) ? n : 0;
}
function safeCell(v) {
  const s = String(v || '').trim().slice(0,1000);
  if (!s) return '';
  const c = s.charAt(0);
  return (c === '=' || c === '+' || c === '-' || c === '@') ? "'" + s : s;
}
function escapeHtml(v) {
  return String(v == null ? '' : v).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&#39;');
}
function jsonOutput(v) {
  return ContentService.createTextOutput(JSON.stringify(v)).setMimeType(ContentService.MimeType.JSON);
}
function buildVoucher(d,id,total,advance,balance) {
  const fmt = function(v){return v instanceof Date ? Utilities.formatDate(v,Session.getScriptTimeZone(),'dd MMM yyyy') : escapeHtml(v);};
  const money = function(v){return '₹' + Number(v || 0).toLocaleString('en-IN');};
  return '<html><head><meta charset="utf-8"><style>'+
  '@page{size:A4 portrait;margin:9mm}*{box-sizing:border-box}body{font:10px Arial,sans-serif;color:#17213e;margin:0;line-height:1.3}'+
  '.top{background:#111d43;color:#fff;padding:16px 20px;border-bottom:4px solid #ffb52e}.head{display:flex;align-items:center;gap:12px}.mark{width:48px;height:38px;flex:none}.brand{font-size:20px;font-weight:700;letter-spacing:1.4px}.sub{font-size:8px;letter-spacing:2px;color:#cbd8f0;margin-top:3px}.doc{margin-top:12px;font-size:14px;letter-spacing:1px;font-weight:700}.id{margin-top:4px;color:#ffcf70;font-size:9px}'+
  '.status{display:inline-block;background:#e8efff;color:#233665;padding:5px 9px;border-radius:14px;font-weight:bold;margin:12px 0 4px}.intro{color:#63708a;line-height:1.4;margin:3px 0 9px}.section{border:1px solid #cbd8f0;margin:8px 0 0;padding:9px 12px;border-radius:5px;page-break-inside:avoid;break-inside:avoid}'+
  'h2{font-size:9px;letter-spacing:1.2px;color:#4d86f7;margin:0 0 5px}table{width:100%;border-collapse:collapse}td{padding:4px 3px;border-bottom:1px solid #edf0fa;vertical-align:top}td:first-child{width:34%;color:#63708a}td:last-child{font-weight:600;color:#17213e}.pay{background:#f2f5ff}.balance td{font-size:11px;font-weight:800}.foot{margin-top:9px;padding:10px 12px;background:#111d43;color:#fff;line-height:1.4;page-break-inside:avoid;break-inside:avoid}.foot b{color:#ffb52e}.contact{font-size:8px;color:#cbd8f0;margin-top:4px}'+
  '</style></head><body><div class="top"><div class="head"><svg class="mark" viewBox="0 0 64 48"><path fill="#fff" d="M5 40 22 8q3-5 9 0l28 32H44L31 24 20 40z"/><path fill="#4d86f7" d="M25 40V27q0-5 6-5t6 5v13z"/></svg><div><div class="brand">MOUNTAIN TRAIL MANALI</div><div class="sub">A HIMALAYAN STAY EXPERIENCE</div></div></div><div class="doc">GUEST ROOM CONFIRMATION</div><div class="id">VOUCHER NO. '+escapeHtml(id)+'</div></div>'+
  '<div class="status">BOOKING CONFIRMED</div><div class="intro">Dear '+escapeHtml(d['Guest Name'])+', thank you for choosing Mountain Trail Manali. We are pleased to confirm your stay. Please present this voucher at check-in.</div>'+
  '<div class="section"><h2>GUEST & BOOKING DETAILS</h2><table><tr><td>Guest name</td><td>'+escapeHtml(d['Guest Name'])+'</td></tr><tr><td>Mobile</td><td>'+escapeHtml(d['Mobile'])+'</td></tr><tr><td>Booking reference</td><td>'+escapeHtml(d['Booking Ref'] || id)+'</td></tr><tr><td>Guests</td><td>'+escapeHtml(d['Adults'] || '—')+' Adults · '+escapeHtml(d['Children'] || 0)+' Children</td></tr></table></div>'+
  '<div class="section"><h2>YOUR STAY</h2><table><tr><td>Check-in</td><td>'+fmt(d['Check-in'])+' · 11:00 AM</td></tr><tr><td>Check-out</td><td>'+fmt(d['Check-out'])+' · 10:00 AM</td></tr><tr><td>Room category</td><td>'+escapeHtml(d['Room Preference'] || 'As confirmed')+'</td></tr><tr><td>Meal plan</td><td>'+escapeHtml(d['Meal Plan'] || 'As confirmed')+'</td></tr></table></div>'+
  '<div class="section pay"><h2>PAYMENT SUMMARY</h2><table><tr><td>Total booking amount</td><td>'+money(total)+'</td></tr><tr><td>Advance received</td><td>'+money(advance)+'</td></tr><tr class="balance"><td>Balance payable</td><td>'+money(balance)+'</td></tr></table></div>'+
  '<div class="foot"><b>WE LOOK FORWARD TO WELCOMING YOU TO MANALI.</b><br>Mountain Trail Manali<div class="contact">Hadimba Temple Road, Siyal, Manali, Himachal Pradesh · Reservations: +91 98160 03738<br>Check-in 11:00 AM · Check-out 10:00 AM</div></div></body></html>';
}
