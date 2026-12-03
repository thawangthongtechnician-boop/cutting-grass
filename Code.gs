/*************************************************
 * ระบบแจ้งตัดหญ้าพื้นที่สาธารณะ ทต.ท่าวังทอง  (เวอร์ชันแก้ไข)
 * วางทับไฟล์ "รหัส.gs" (Code.gs) เดิมทั้งไฟล์
 * เวอร์ชัน PWA/GitHub Pages: เพิ่ม doPost() เป็น JSON API (ไม่ต้องมี index.html/admin.html ใน Apps Script แล้ว)
 *************************************************/
const CFG = {
  FOLDER: 'รูปภาพแจ้งตัดหญ้า ทต.ท่าวังทอง',
  ORG: 'เทศบาลตำบลท่าวังทอง',
  NEAR_METER: 150,          // ระยะที่ถือว่าเป็นเรื่องใกล้เคียง (เมตร)
  KEEP_YEARS: 5,
  TZ: 'Asia/Bangkok',
  // FILE_ID ของโลโก้ใน Google Drive (จะวางเป็นลิงก์เต็มก็ได้ ระบบดึง ID ให้เอง)
  LOGO: '1o0FsSsczBmDwIcJ0n42t_JzaZp9eSUEU',
  MAX_PHOTOS: 3,
  MAX_PHOTO_B64: 4000000    // ขนาดสูงสุดต่อรูป (ตัวอักษร base64) ≈ 3 MB
};

// เลขเวอร์ชัน — ต้องตรงกับ HTML_VERSION ใน index.html / admin.html (หน้าเว็บจะเตือนถ้าวางไฟล์ไม่ครบ)
const APP_VERSION = '2026-12-03-PWA';
function getVersion(){ return APP_VERSION; }

const SHEETS = {
  Reports: ['เลขที่เรื่อง','วันเวลาแจ้ง','ชื่อผู้แจ้ง','เบอร์โทร','หมู่ที่','จุดที่ตัด','ประเภทพื้นที่',
            'lat','lng','รูปก่อน','สถานะ','รายละเอียด','ชุดที่รับผิดชอบ','วันเวลามอบหมาย','วันเวลารับงาน',
            'วันเวลาเสร็จ','จำนวนคน','หมายเหตุผลงาน','รูปหลัง','เหตุผลตีกลับ','ผู้อนุมัติ'],
  Users:   ['Username','PasswordHash','ชื่อ-สกุล','ระดับสิทธิ์','ชุด','เบอร์โทร','สถานะ','เข้าใช้ล่าสุด'],
  Plans:   ['รหัสแผน','ชื่อเส้นทาง/จุด','หมู่ที่','lat','lng','รอบตัด(วัน)','วันที่ตัดล่าสุด','วันครบกำหนด','ชุดที่รับผิดชอบ','หมายเหตุ'],
  Log:     ['วันเวลา','ผู้ใช้','การกระทำ','เลขที่เรื่อง','รายละเอียด']
};

// คอลัมน์ที่ตั้งเป็น "ข้อความล้วน" กัน Google Sheets แปลงเอง (เช่น 0812345678 -> 812345678, 3/2 -> วันที่)
const TEXT_COLS = {
  Reports: [1,3,4,5,6,7,12,13,18,20,21],
  Users:   [1,3,5,6]
};

function ss(){ return SpreadsheetApp.getActiveSpreadsheet(); }
function sh(n){
  const s = ss().getSheetByName(n);
  if(!s) throw new Error('ไม่พบชีต "' + n + '" — กรุณารันฟังก์ชัน setup() หนึ่งครั้งก่อน');
  return s;
}

/*** ---------- ติดตั้งครั้งแรก (รันครั้งเดียว รันซ้ำได้ปลอดภัย) ---------- ***/
function setup(){
  Object.keys(SHEETS).forEach(name=>{
    let s = ss().getSheetByName(name);
    if(!s){ s = ss().insertSheet(name); }
    if(s.getLastRow()===0){
      s.getRange(1,1,1,SHEETS[name].length).setValues([SHEETS[name]])
       .setBackground('#1B3A6B').setFontColor('#fff').setFontWeight('bold');
      s.setFrozenRows(1);
    }
    (TEXT_COLS[name]||[]).forEach(c=>{
      s.getRange(2, c, Math.max(s.getMaxRows()-1, 1), 1).setNumberFormat('@');
    });
  });
  // โฟลเดอร์รูป
  const f = getFolder();
  PropertiesService.getScriptProperties().setProperty('FOLDER_ID', f.getId());
  // บัญชีแอดมินเริ่มต้น
  if(sh('Users').getLastRow()<2){
    sh('Users').appendRow(['admin', hash('a12345'), 'ผู้ดูแลระบบ', 'admin', '', '054-412953', 'ใช้งาน', '']);
  }
  // ลบชีตว่างที่ Google สร้างมาให้
  const s1 = ss().getSheetByName('Sheet1') || ss().getSheetByName('ชีต1');
  if(s1 && ss().getSheets().length > 1) ss().deleteSheet(s1);
  return 'ติดตั้งเรียบร้อย โฟลเดอร์รูป: ' + f.getUrl();
}

function getFolder(){
  const id = PropertiesService.getScriptProperties().getProperty('FOLDER_ID');
  if(id){ try{ return DriveApp.getFolderById(id); }catch(e){} }
  const it = DriveApp.getFoldersByName(CFG.FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(CFG.FOLDER);
}

/*** ---------- เสิร์ฟหน้าเว็บ / API ---------- ***/
function jsonOut(obj){
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function doGet(e){
  const p = (e && e.parameter) || {};
  const page = p.page === 'admin' ? 'admin' : 'index';
  let html;
  try{ html = HtmlService.createHtmlOutputFromFile(page).getContent(); }
  catch(err){
    // โหมด PWA/GitHub Pages: ไม่มีไฟล์ HTML ในโปรเจกต์ Apps Script — ตอบสถานะ API แทน (ใช้ทดสอบว่า Deploy ถูกต้อง)
    return jsonOut({ok:true, api:true, version:APP_VERSION, msg:'API พร้อมใช้งาน (ใช้งานผ่านแอปบน GitHub Pages)'});
  }
  // รหัสเข้าสู่ระบบแบบใช้ครั้งเดียวจากหน้าแรก (createHandoff) — ให้เข้าหน้าจัดการได้เลยโดยไม่ต้องล็อกอินซ้ำ
  const h = String(p.h || '');
  if(page === 'admin' && /^[A-Za-z0-9-]{20,64}$/.test(h))
    html = html.replace("window.__HANDOFF=''", "window.__HANDOFF='" + h + "'");
  return HtmlService.createHtmlOutput(html)
    .setTitle('แจ้งตัดหญ้าพื้นที่สาธารณะ ทต.ท่าวังทอง')
    .addMetaTag('viewport','width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/*** ---------- JSON API สำหรับแอปบน GitHub Pages ----------
 * หน้าเว็บส่ง POST (text/plain) เป็น {"fn":"ชื่อฟังก์ชัน","args":[...]} มาที่ลิงก์ Web App
 * อนุญาตเฉพาะฟังก์ชันในรายการนี้เท่านั้น (ฟังก์ชันภายใน เช่น setup, resetAdminPassword เรียกจากภายนอกไม่ได้)
 * สิทธิ์ของแต่ละฟังก์ชันยังตรวจด้วย token ภายในฟังก์ชันเหมือนเดิม */
const API = {
  getVersion, getLogo, getStats, getMapPins, trackReport, checkNearby, submitReport,
  login, logout, createHandoff, redeemHandoff, changePassword,
  listReports, assignJob, rejectReport, updateReport, deleteReport,
  crewJobs, crewAccept, crewBounce, crewFinish,
  listPlans, savePlan, planDone, planUrgent, planPostpone,
  listUsers, saveUser, deleteUser, monthlyReport, backupAll
};
function doPost(e){
  try{
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const fn = String(req.fn || '');
    if(!Object.prototype.hasOwnProperty.call(API, fn)) throw new Error('ไม่รู้จักคำสั่ง: ' + fn);
    const args = Array.isArray(req.args) ? req.args : [];
    const result = API[fn].apply(null, args);
    return jsonOut({ok:true, result: result === undefined ? null : result});
  }catch(err){
    return jsonOut({ok:false, error: String((err && err.message) || err)});
  }
}
// URL จริงของเว็บแอป (หน้าเว็บอยู่ใน iframe จึงใช้ location.pathname ไม่ได้)
function getAppUrl(){ return ScriptApp.getService().getUrl(); }

/*** ---------- เครื่องมือช่วย ---------- ***/
function hash(s){
  return Utilities.base64Encode(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s + '|TWT-salt'));
}
const TH_M = ['ม.ค.','ก.พ.','มี.ค.','เม.ย.','พ.ค.','มิ.ย.','ก.ค.','ส.ค.','ก.ย.','ต.ค.','พ.ย.','ธ.ค.'];

// แปลงค่าเวลาเป็นมิลลิวินาที (ตัวเลข) — ห้ามส่ง Date ไปหน้าเว็บ เพราะ google.script.run จะคืนค่า null
function toMs(v){
  if(v === '' || v == null) return '';
  const t = (v instanceof Date) ? v.getTime() : new Date(v).getTime();
  return isNaN(t) ? '' : t;
}
function tp(ms, f){ return Number(Utilities.formatDate(new Date(ms), CFG.TZ, f)); }
function ymKey(ms){ return Utilities.formatDate(new Date(ms), CFG.TZ, 'yyyy-MM'); }
function dayNo(v){
  const a = Utilities.formatDate(new Date(v), CFG.TZ, 'yyyy-M-d').split('-').map(Number);
  return Date.UTC(a[0], a[1]-1, a[2]) / 86400000;
}
function thDate(v){
  const t = toMs(v); if(t === '') return '';
  return tp(t,'d') + ' ' + TH_M[tp(t,'M')-1] + ' ' + (tp(t,'yyyy')+543);
}
function thDT(v){
  const t = toMs(v); if(t === '') return '';
  const p = n => String(n).padStart(2,'0');
  return thDate(t) + ' เวลา ' + p(tp(t,'H')) + '.' + p(tp(t,'m')) + ' น.';
}

// ทำความสะอาดข้อความที่ผู้ใช้พิมพ์ (ตัดอักขระควบคุม, จำกัดความยาว, กัน formula injection ใน Sheets)
function clean(v, max){
  let s = String(v == null ? '' : v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g,'').trim();
  if(max) s = s.substring(0, max);
  if(/^[=+\-@]/.test(s)) s = ' ' + s;
  return s;
}
function normPhone(x){
  let d = String(x == null ? '' : x).replace(/\D/g,'');
  if((d.length === 8 || d.length === 9) && d[0] !== '0') d = '0' + d;   // Sheets ตัดเลข 0 หน้าทิ้ง
  return d;
}
function fmtPhone(x){
  const d = normPhone(x);
  if(d.length === 10) return d.slice(0,3) + '-' + d.slice(3,6) + '-' + d.slice(6);
  if(d.length === 9)  return d.slice(0,3) + '-' + d.slice(3);
  return d;
}

// ตรวจพิกัด: เว้นว่างทั้งคู่ได้ (คืน '') / ถ้ากรอกต้องครบทั้ง lat และ lng เป็นตัวเลขในช่วงถูกต้อง
function parseGps(lat, lng){
  const blank = v => String(v == null ? '' : v).trim() === '';
  if(blank(lat) && blank(lng)) return {lat:'', lng:''};
  const la = parseFloat(lat), lo = parseFloat(lng);
  if(!(isFinite(la) && isFinite(lo) && Math.abs(la) <= 90 && Math.abs(lo) <= 180))
    throw new Error('พิกัดไม่ถูกต้อง — ต้องกรอกทั้งละติจูดและลองจิจูดเป็นตัวเลข เช่น 19.16640 และ 99.90320');
  return {lat: la, lng: lo};
}
function fmtGps(a, b){ return (isFinite(a) && isFinite(b)) ? a.toFixed(6) + ', ' + b.toFixed(6) : 'ไม่มี'; }
// แก้พิกัดของเรื่องแจ้ง (จุดที่ตัดหญ้า) + บันทึกค่าเดิม→ค่าใหม่ลงชีต Log; ไม่เปลี่ยนแปลงถ้าค่าเท่าเดิม
function applyGps(row, gps, user, id, action){
  const oa = parseFloat(getCell('Reports', row, 'lat')), ob = parseFloat(getCell('Reports', row, 'lng'));
  const hadOld = isFinite(oa) && isFinite(ob);
  const same = gps.lat === '' ? !hadOld : (hadOld && Math.abs(gps.lat - oa) < 1e-7 && Math.abs(gps.lng - ob) < 1e-7);
  if(same) return false;
  setCell('Reports', row, 'lat', gps.lat);
  setCell('Reports', row, 'lng', gps.lng);
  logIt(user, action, id, 'จาก (' + fmtGps(oa, ob) + ') เป็น (' + (gps.lat === '' ? 'ไม่มี' : fmtGps(gps.lat, gps.lng)) + ')');
  return true;
}

function rows(name){
  const s = sh(name), lr = s.getLastRow();
  if(lr < 2) return [];
  const head = SHEETS[name];
  return s.getRange(2,1,lr-1,head.length).getValues()
    .map((r,i)=>{ const o={_row:i+2}; head.forEach((h,j)=>o[h]=r[j]); return o; });
}
function findRow(name, col, val){
  const s = sh(name), lr = s.getLastRow();
  if(lr<2) return 0;
  const c = SHEETS[name].indexOf(col)+1;
  const v = s.getRange(2,c,lr-1,1).getValues();
  for(let i=0;i<v.length;i++) if(String(v[i][0])===String(val)) return i+2;
  return 0;
}
function setCell(name,row,col,val){
  sh(name).getRange(row, SHEETS[name].indexOf(col)+1).setValue(val);
}
function getCell(name,row,col){
  return sh(name).getRange(row, SHEETS[name].indexOf(col)+1).getValue();
}
function logIt(user,act,id,detail){
  try{ sh('Log').appendRow([new Date(), clean(user||'-',60), act, id||'-', clean(detail||'',300)]); }
  catch(e){ console.error('logIt: ' + e.message); }
}
function reportRow(id){
  const row = findRow('Reports','เลขที่เรื่อง', id);
  if(!row) throw new Error('ไม่พบเลขที่เรื่องนี้');
  return row;
}

/*** ---------- เลขที่เรื่องอัตโนมัติ ---------- ***/
function nextId(){
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try{
    const p = PropertiesService.getScriptProperties();
    const be = tp(Date.now(),'yyyy') + 543;
    const key = 'SEQ_' + be;
    const n = Number(p.getProperty(key) || 0) + 1;
    p.setProperty(key, n);
    return 'TWT-' + be + '-' + String(n).padStart(4,'0');
  } finally { lock.releaseLock(); }
}

/*** ---------- เข้าสู่ระบบ ---------- ***/
function login(u, p){
  u = String(u||'').trim().substring(0,60);
  p = String(p||'');
  if(!u || !p) return {ok:false, msg:'กรุณากรอกชื่อผู้ใช้และรหัสผ่าน'};
  const cache = CacheService.getScriptCache();
  const fk = 'F_' + u.toLowerCase();
  const fails = Number(cache.get(fk) || 0);
  if(fails >= 5) return {ok:false, msg:'กรอกรหัสผิดหลายครั้ง กรุณารอ 10 นาทีแล้วลองใหม่'};
  const r = rows('Users').find(x => String(x.Username).trim() === u);
  if(!r || r.PasswordHash !== hash(p)){
    cache.put(fk, String(fails+1), 600);
    return {ok:false, msg:'ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง'};
  }
  if(r['สถานะ'] !== 'ใช้งาน') return {ok:false, msg:'บัญชีนี้ถูกระงับการใช้งาน'};
  cache.remove(fk);
  const token = Utilities.getUuid();
  cache.put('T_'+token,
    JSON.stringify({u:r.Username, role:r['ระดับสิทธิ์'], name:r['ชื่อ-สกุล'], crew:r['ชุด']}), 21600);
  setCell('Users', r._row, 'เข้าใช้ล่าสุด', new Date());
  logIt(r.Username,'เข้าสู่ระบบ','','');
  return {ok:true, token, role:r['ระดับสิทธิ์'], name:r['ชื่อ-สกุล'], crew:r['ชุด']};
}
function logout(token){
  try{ CacheService.getScriptCache().remove('T_'+token); }catch(e){}
  return {ok:true};
}
// ส่งต่อเซสชันจากหน้าแรกไปหน้าจัดการ: ออกรหัสใช้ครั้งเดียว อายุ 2 นาที (ไม่ใส่โทเค็นจริงลงใน URL)
function createHandoff(token){
  auth(token, ['admin','officer']);
  const code = Utilities.getUuid();
  CacheService.getScriptCache().put('H_' + code, token, 120);
  return {ok:true, code};
}
function redeemHandoff(code){
  code = String(code || '');
  if(!/^[A-Za-z0-9-]{20,64}$/.test(code)) return {ok:false};
  const cache = CacheService.getScriptCache();
  const token = cache.get('H_' + code);
  cache.remove('H_' + code);                       // ใช้ได้ครั้งเดียว
  if(!token) return {ok:false};
  const c = cache.get('T_' + token);
  if(!c) return {ok:false};
  const s = JSON.parse(c);
  if(['admin','officer'].indexOf(s.role) < 0) return {ok:false};
  return {ok:true, token, role:s.role, name:s.name, crew:s.crew};
}
function auth(token, roles){
  const c = token ? CacheService.getScriptCache().get('T_'+token) : null;
  if(!c) throw new Error('เซสชันหมดอายุ กรุณาเข้าสู่ระบบใหม่');
  const s = JSON.parse(c);
  if(roles && roles.indexOf(s.role) < 0) throw new Error('ไม่มีสิทธิ์ใช้งานส่วนนี้');
  return s;
}
function changePassword(token, oldP, newP){
  const s = auth(token);
  newP = String(newP||'');
  if(newP.length < 5) return {ok:false, msg:'รหัสผ่านใหม่ต้องยาวอย่างน้อย 5 ตัว'};
  const row = findRow('Users','Username', s.u);
  if(!row) throw new Error('ไม่พบบัญชีผู้ใช้');
  const cur = sh('Users').getRange(row, 2).getValue();
  if(cur !== hash(String(oldP||''))) return {ok:false, msg:'รหัสผ่านเดิมไม่ถูกต้อง'};
  setCell('Users', row, 'PasswordHash', hash(newP));
  logIt(s.u,'เปลี่ยนรหัสผ่าน','','');
  return {ok:true};
}

/*** ---------- บันทึกรูปลง Drive ---------- ***/
function savePhotos(list, id, tag){
  if(!list || !list.length) return '';
  const folder = getFolder();
  const ids = [];
  list.slice(0, CFG.MAX_PHOTOS).forEach((p,i)=>{
    if(!p || !p.b64 || String(p.b64).length > CFG.MAX_PHOTO_B64) return;
    // หน้าเว็บย่อรูปเป็น JPEG เสมอ จึงบังคับชนิดไฟล์เป็น jpeg (ไม่เชื่อ mime จากเบราว์เซอร์)
    const blob = Utilities.newBlob(Utilities.base64Decode(p.b64), 'image/jpeg', `${id}_${tag}_${i+1}.jpg`);
    const f = folder.createFile(blob);
    try{ f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); }
    catch(e){ console.error('setSharing: ' + e.message); }   // องค์กรบางแห่งปิดการแชร์ — อย่าให้ทั้งเรื่องล้ม
    ids.push(f.getId());
  });
  return ids.join(',');
}
function photoUrl(fileIds){
  if(!fileIds) return [];
  return String(fileIds).split(',').filter(String)
    .map(id => 'https://drive.google.com/thumbnail?id=' + id + '&sz=w1200');
}

/*** ---------- ประชาชน: ส่งเรื่อง ---------- ***/
const TYPES = ['ทั้งซอย','ที่รกร้างข้างทาง','ทั้งพื้นที่','อื่นๆ'];
function submitReport(d){
  d = d || {};
  const name = clean(d.name, 80);
  const phone = fmtPhone(d.phone);
  const moo = clean(d.moo, 60);
  const loc = clean(d.location, 200);
  if(!name || normPhone(phone).length < 9 || !moo || !loc) throw new Error('ข้อมูลไม่ครบถ้วน กรุณาตรวจสอบอีกครั้ง');
  if(!d.photos || !d.photos.length) throw new Error('กรุณาแนบรูปถ่ายอย่างน้อย 1 รูป');
  const type = TYPES.indexOf(d.type) >= 0 ? d.type : 'อื่นๆ';
  const la = parseFloat(d.lat), lo = parseFloat(d.lng);
  const hasGps = isFinite(la) && isFinite(lo) && Math.abs(la) <= 90 && Math.abs(lo) <= 180;

  const id = nextId();
  const now = new Date();
  const img = savePhotos(d.photos, id, 'before');
  if(!img) throw new Error('บันทึกรูปไม่สำเร็จ กรุณาลองใหม่อีกครั้ง');
  sh('Reports').appendRow([
    id, now, name, phone, moo, loc, type,
    hasGps ? la : '', hasGps ? lo : '', img, 'รับเรื่อง', clean(d.note, 500),
    '','','','','','','','',''
  ]);
  logIt(phone,'แจ้งเรื่องใหม่',id,loc);
  return {ok:true, id, dateText: thDT(now)};
}

/*** ---------- ตรวจเรื่องใกล้เคียง ---------- ***/
function checkNearby(lat, lng, moo, text){
  const open = ['รับเรื่อง','อนุมัติแล้ว','รอชุดรับงาน','กำลังดำเนินการ'];
  const la = parseFloat(lat), lo = parseFloat(lng);
  const hasGps = isFinite(la) && isFinite(lo);
  const t = String(text||'').trim().substring(0,8);
  return rows('Reports')
    .filter(r => open.indexOf(r['สถานะ']) >= 0)
    .filter(r => {
      const rla = parseFloat(r.lat), rlo = parseFloat(r.lng);
      if(hasGps && isFinite(rla) && isFinite(rlo)) return dist(la,lo,rla,rlo) <= CFG.NEAR_METER;
      return t && String(r['หมู่ที่'])===String(moo) && String(r['จุดที่ตัด']).indexOf(t) >= 0;
    })
    .slice(0,3)
    .map(r => ({id:r['เลขที่เรื่อง'], loc:r['จุดที่ตัด'], status:r['สถานะ'], date:thDT(r['วันเวลาแจ้ง'])}));
}
function dist(a,b,c,d){
  const R=6371000, t=x=>x*Math.PI/180;
  const dLa=t(c-a), dLo=t(d-b);
  const h=Math.sin(dLa/2)**2 + Math.cos(t(a))*Math.cos(t(c))*Math.sin(dLo/2)**2;
  return 2*R*Math.asin(Math.sqrt(h));
}

/*** ---------- รูปแบบข้อมูลที่ส่งออกไปหน้าเว็บ ---------- ***/
// สำหรับเจ้าหน้าที่ที่ล็อกอินแล้ว (ครบทุกฟิลด์)
function pub(r){
  return {
    id:r['เลขที่เรื่อง'], date:thDT(r['วันเวลาแจ้ง']), ts:toMs(r['วันเวลาแจ้ง']),
    name:r['ชื่อผู้แจ้ง'], phone:r['เบอร์โทร'],
    moo:r['หมู่ที่'], loc:r['จุดที่ตัด'], type:r['ประเภทพื้นที่'],
    status:r['สถานะ'], crew:r['ชุดที่รับผิดชอบ'],
    assigned:thDT(r['วันเวลามอบหมาย']), accepted:thDT(r['วันเวลารับงาน']),
    done:thDT(r['วันเวลาเสร็จ']), doneTs:toMs(r['วันเวลาเสร็จ']),
    people:r['จำนวนคน'], workNote:r['หมายเหตุผลงาน'], reject:r['เหตุผลตีกลับ'],
    note:r['รายละเอียด'], lat:r.lat, lng:r.lng,
    before:photoUrl(r['รูปก่อน']), after:photoUrl(r['รูปหลัง'])
  };
}
// สำหรับประชาชนทั่วไป — ไม่มีชื่อ/เบอร์โทรผู้แจ้ง (กันข้อมูลส่วนบุคคลรั่ว)
function pubOpen(r){
  return {
    id:r['เลขที่เรื่อง'], date:thDT(r['วันเวลาแจ้ง']),
    moo:r['หมู่ที่'], loc:r['จุดที่ตัด'], type:r['ประเภทพื้นที่'],
    status:r['สถานะ'], crew:r['ชุดที่รับผิดชอบ'],
    done:thDT(r['วันเวลาเสร็จ']),
    reject:(r['สถานะ']==='ไม่อนุมัติ' || r['สถานะ']==='ไม่สามารถดำเนินการได้') ? r['เหตุผลตีกลับ'] : '',
    before:photoUrl(r['รูปก่อน']), after:photoUrl(r['รูปหลัง'])
  };
}
function pin(r){
  return {id:r['เลขที่เรื่อง'], loc:r['จุดที่ตัด'], moo:r['หมู่ที่'], status:r['สถานะ'],
          done:thDT(r['วันเวลาเสร็จ']), lat:Number(r.lat), lng:Number(r.lng)};
}

/*** ---------- ประชาชน: ติดตามสถานะ + สถิติ + แผนที่ ---------- ***/
function trackReport(q){
  const raw = String(q||'').trim();
  if(!raw) return [];
  const key = s => String(s||'').replace(/[-\s]/g,'').toUpperCase();
  const qk = key(raw);
  const byPhone = !/[A-Za-z]/.test(raw);          // มีตัวอักษร = เลขที่เรื่อง, ไม่มี = เบอร์โทร
  const qp = normPhone(raw);
  return rows('Reports')
    .filter(r => key(r['เลขที่เรื่อง']) === qk ||
                 (byPhone && qp.length >= 9 && normPhone(r['เบอร์โทร']) === qp))
    .sort((a,b)=> (toMs(b['วันเวลาแจ้ง'])||0) - (toMs(a['วันเวลาแจ้ง'])||0))
    .map(pubOpen);
}
function getStats(){
  const cur = ymKey(Date.now());
  const all = rows('Reports').filter(r=>{
    const t = toMs(r['วันเวลาแจ้ง']);
    return t !== '' && ymKey(t) === cur;
  });
  return {
    total: all.length,
    done: all.filter(r=>r['สถานะ']==='เสร็จสิ้น').length,
    doing: all.filter(r=>r['สถานะ']==='กำลังดำเนินการ').length
  };
}
function getMapPins(){
  return rows('Reports')
    .filter(r => isFinite(parseFloat(r.lat)) && isFinite(parseFloat(r.lng)) && r.lat !== '' && r.lng !== '')
    .map(pin);
}

/*** ---------- แอดมิน: อนุมัติ / มอบหมาย / ไม่อนุมัติ ---------- ***/
function listReports(token, f){
  auth(token, ['admin','officer']);
  let d = rows('Reports').map(pub);
  f = f || {};
  if(f.status && f.status!=='ทุกสถานะ') d = d.filter(r=>r.status===f.status);
  if(f.moo && f.moo!=='ทุกหมู่บ้าน')    d = d.filter(r=>String(r.moo)===String(f.moo));
  if(f.crew && f.crew!=='ทุกชุด')       d = d.filter(r=>r.crew===f.crew);
  return d.reverse();
}
function assignJob(token, id, crew, due, note){
  const s = auth(token, ['admin']);
  const row = reportRow(id);
  crew = clean(crew, 60);
  if(!crew) throw new Error('กรุณาเลือกชุดตัดหญ้า');
  setCell('Reports',row,'สถานะ','รอชุดรับงาน');
  setCell('Reports',row,'ชุดที่รับผิดชอบ',crew);
  setCell('Reports',row,'วันเวลามอบหมาย', new Date());
  setCell('Reports',row,'ผู้อนุมัติ', s.name);
  // วันกำหนดเสร็จ + หมายเหตุถึงชุด (เดิมรับค่ามาแต่ไม่ได้บันทึก) เก็บรวมในช่อง "หมายเหตุผลงาน"
  const parts = [];
  if(due){
    const t = toMs(String(due) + 'T00:00:00+07:00');
    if(t !== '') parts.push('กำหนดแล้วเสร็จ ' + thDate(t));
  }
  const nt = clean(note, 300);
  if(nt) parts.push(nt);
  if(parts.length) setCell('Reports',row,'หมายเหตุผลงาน', parts.join(' · '));
  logIt(s.u,'อนุมัติและมอบหมาย',id,crew);
  return {ok:true};
}
function rejectReport(token, id, reason, detail){
  const s = auth(token, ['admin']);
  const row = reportRow(id);
  const r = clean(reason, 100), dt = clean(detail, 300);
  setCell('Reports',row,'สถานะ','ไม่อนุมัติ');
  setCell('Reports',row,'เหตุผลตีกลับ', r + (dt ? ' — '+dt : ''));
  setCell('Reports',row,'ผู้อนุมัติ', s.name);
  logIt(s.u,'ไม่อนุมัติ',id,r);
  return {ok:true};
}
const EDITABLE = ['ชื่อผู้แจ้ง','เบอร์โทร','หมู่ที่','จุดที่ตัด','ประเภทพื้นที่','รายละเอียด'];
function updateReport(token, id, patch){
  const s = auth(token, ['admin']);
  const row = reportRow(id);
  patch = patch || {};
  // พิกัดจุดตัดหญ้า (แก้เมื่อชาวบ้านปักหมุดคลาดเคลื่อน) — ตรวจก่อนเขียนอะไรทั้งสิ้น
  const has = k => Object.prototype.hasOwnProperty.call(patch, k);
  const gps = (has('lat') || has('lng')) ? parseGps(patch.lat, patch.lng) : null;
  Object.keys(patch).forEach(k=>{
    if(EDITABLE.indexOf(k) < 0) return;
    setCell('Reports', row, k, k==='เบอร์โทร' ? fmtPhone(patch[k]) : clean(patch[k], 500));
  });
  if(gps) applyGps(row, gps, s.u, id, 'แก้พิกัดเรื่องแจ้ง');
  logIt(s.u,'แก้ไขเรื่องแจ้ง',id,'');
  return {ok:true};
}
function deleteReport(token, id){
  const s = auth(token, ['admin']);
  const row = reportRow(id);
  sh('Reports').deleteRow(row);
  logIt(s.u,'ลบเรื่องแจ้ง',id,'');
  return {ok:true};
}

/*** ---------- ชุดตัดหญ้า ---------- ***/
// ชุดตัดหญ้าทำได้เฉพาะงานของชุดตัวเอง และเฉพาะสถานะที่ถูกต้อง
function crewGuard(s, row, allowed){
  const st = getCell('Reports', row, 'สถานะ');
  if(allowed.indexOf(st) < 0) throw new Error('สถานะงานเปลี่ยนไปแล้ว (' + st + ') กรุณากดรีเฟรชหน้าจอ');
  if(s.role !== 'admin' && (!s.crew || String(getCell('Reports', row, 'ชุดที่รับผิดชอบ')) !== String(s.crew)))
    throw new Error('งานนี้ไม่ได้มอบหมายให้ชุดของท่าน');
}
// ชุดตัดหญ้าเห็นเฉพาะงานของชุดตัวเอง / แอดมินและเจ้าหน้าที่เห็นทุกชุด (เจ้าหน้าที่ดูได้อย่างเดียว ทำงานแทนชุดไม่ได้)
function crewJobs(token){
  const s = auth(token, ['crew','admin','officer']);
  return rows('Reports')
    .filter(r => s.role!=='crew' || r['ชุดที่รับผิดชอบ']===s.crew)
    .filter(r => ['รอชุดรับงาน','กำลังดำเนินการ','เสร็จสิ้น','ไม่สามารถดำเนินการได้'].indexOf(r['สถานะ'])>=0)
    .map(pub).reverse();
}
function crewAccept(token, id){
  const s = auth(token, ['crew','admin']);
  const row = reportRow(id);
  crewGuard(s, row, ['รอชุดรับงาน']);
  setCell('Reports',row,'สถานะ','กำลังดำเนินการ');
  setCell('Reports',row,'วันเวลารับงาน', new Date());
  logIt(s.u,'รับงาน',id,'');
  return {ok:true};
}
function crewBounce(token, id, reason){
  const s = auth(token, ['crew','admin']);
  const row = reportRow(id);
  crewGuard(s, row, ['รอชุดรับงาน','กำลังดำเนินการ']);
  const r = clean(reason, 300);
  if(!r) throw new Error('กรุณาระบุเหตุผล');
  setCell('Reports',row,'สถานะ','ไม่สามารถดำเนินการได้');
  setCell('Reports',row,'เหตุผลตีกลับ', r);
  logIt(s.u,'ตีกลับงาน',id,r);
  return {ok:true};
}
function crewFinish(token, id, d){
  const s = auth(token, ['crew','admin']);
  const row = reportRow(id);
  crewGuard(s, row, ['กำลังดำเนินการ']);
  d = d || {};
  if(!d.photos || !d.photos.length) throw new Error('กรุณาแนบรูปหลังดำเนินการอย่างน้อย 1 รูป');
  // พิกัดจุดตัดหญ้าจริง (ไม่บังคับ): ถ้าส่งมา ตรวจก่อนบันทึกอะไร — ผิดรูปแบบจะไม่ปิดงานครึ่ง ๆ กลาง ๆ
  const blank = v => String(v == null ? '' : v).trim() === '';
  const gps = (blank(d.lat) && blank(d.lng)) ? null : parseGps(d.lat, d.lng);
  const img = savePhotos(d.photos, id, 'after');
  if(!img) throw new Error('บันทึกรูปไม่สำเร็จ กรุณาลองใหม่อีกครั้ง');
  const people = Math.max(0, Math.min(999, parseInt(d.people,10) || 0));
  setCell('Reports',row,'รูปหลัง', img);
  setCell('Reports',row,'จำนวนคน', people);
  setCell('Reports',row,'หมายเหตุผลงาน', clean(d.note, 500));
  setCell('Reports',row,'วันเวลาเสร็จ', new Date());
  setCell('Reports',row,'สถานะ','เสร็จสิ้น');
  if(gps) applyGps(row, gps, s.u, id, 'แก้พิกัดตอนปิดงาน');
  logIt(s.u,'ปิดงาน',id,'');
  // งานที่สร้างจาก "สั่งตัดด่วน" ผูกกับแผนไว้ด้วย [แผน PL-xxxxxx] — ปิดงานแล้วบันทึกแผนว่าตัดแล้วอัตโนมัติ
  try{
    const m = String(getCell('Reports', row, 'รายละเอียด')).match(/\[แผน (PL-[A-Z0-9]+)\]/);
    if(m && markPlanDone(m[1])) logIt(s.u,'ปิดแผนงานอัตโนมัติ',id,m[1]);
  }catch(e){ console.error('markPlanDone: ' + e.message); }
  return {ok:true};
}

/*** ---------- แผนงานประจำ ---------- ***/
function listPlans(token){
  auth(token, ['admin','officer']);
  const today = dayNo(Date.now());
  return rows('Plans').map(p=>{
    const dueMs = toMs(p['วันครบกำหนด']);
    const lastMs = toMs(p['วันที่ตัดล่าสุด']);
    const diff = dueMs === '' ? null : Math.round(dayNo(dueMs) - today);
    return {
      code:p['รหัสแผน'], name:p['ชื่อเส้นทาง/จุด'], moo:p['หมู่ที่'],
      cycle:p['รอบตัด(วัน)'],
      last:thDate(lastMs),
      lastISO: lastMs === '' ? '' : Utilities.formatDate(new Date(lastMs), CFG.TZ, 'yyyy-MM-dd'),
      due:thDate(dueMs), crew:p['ชุดที่รับผิดชอบ'],
      lat:p.lat, lng:p.lng, note:p['หมายเหตุ'],
      diff, alert: diff===null ? '' : (diff<0 ? 'เกิน '+Math.abs(diff)+' วัน'
                                     : diff<=7 ? 'อีก '+diff+' วัน' : 'ปกติ')
    };
  });
}
function savePlan(token, p){
  auth(token, ['admin','officer']);
  p = p || {};
  const name = clean(p.name, 120);
  if(!name) throw new Error('กรุณากรอกชื่อเส้นทาง/จุด');
  const cycle = parseInt(p.cycle, 10);
  if(!(cycle >= 1 && cycle <= 365)) throw new Error('รอบการตัดต้องอยู่ระหว่าง 1 - 365 วัน');
  const lastMs = p.last ? toMs(String(p.last) + 'T00:00:00+07:00') : Date.now();
  if(lastMs === '') throw new Error('วันที่ตัดล่าสุดไม่ถูกต้อง');
  const last = new Date(lastMs);
  const due = new Date(lastMs + cycle*86400000);
  const code = p.code || 'PL-' + Utilities.getUuid().substring(0,6).toUpperCase();
  const row = p.code ? findRow('Plans','รหัสแผน', p.code) : 0;
  const oldNote = row ? getCell('Plans', row, 'หมายเหตุ') : '';
  // พิกัด: ไม่กรอกเลยได้ / ถ้ากรอกต้องครบทั้ง lat และ lng เป็นตัวเลขที่อยู่ในช่วงถูกต้อง
  const gps = parseGps(p.lat, p.lng);
  const vals = [code, name, clean(p.moo,40), gps.lat, gps.lng, cycle, last, due,
                clean(p.crew,60), p.note !== undefined ? clean(p.note,300) : oldNote];
  if(row) sh('Plans').getRange(row,1,1,vals.length).setValues([vals]);
  else sh('Plans').appendRow(vals);
  return {ok:true, code};
}
// บันทึกว่าตัดแล้ววันนี้ + คำนวณรอบถัดไป (ใช้ทั้งปุ่ม "ตัดแล้ว" และตอนชุดตัดหญ้าปิดงานสั่งด่วน)
function markPlanDone(code){
  const row = findRow('Plans','รหัสแผน', code);
  if(!row) return false;
  const cycle = Number(getCell('Plans', row, 'รอบตัด(วัน)')) || 1;
  const now = new Date();
  setCell('Plans',row,'วันที่ตัดล่าสุด', now);
  setCell('Plans',row,'วันครบกำหนด', new Date(now.getTime() + cycle*86400000));
  return true;
}
function planDone(token, code){
  auth(token, ['admin','officer']);
  if(!markPlanDone(code)) throw new Error('ไม่พบแผนงานนี้');
  return {ok:true};
}
// สั่งตัดด่วนจากแผนงานประจำ: สร้างงานให้ชุดตัดหญ้าทันที (สถานะ รอชุดรับงาน, กำหนดเสร็จวันนี้)
// และขยับวันครบกำหนดของแผนเป็นวันนี้ — เมื่อชุดตัดหญ้าปิดงาน ระบบจะบันทึกแผนว่าตัดแล้วให้อัตโนมัติ
function planUrgent(token, code, crew, note, moo){
  const s = auth(token, ['admin']);
  const prow = findRow('Plans','รหัสแผน', code);
  if(!prow) throw new Error('ไม่พบแผนงานนี้');
  crew = clean(crew, 60);
  if(!crew) throw new Error('กรุณาเลือกชุดตัดหญ้า');
  const name = clean(getCell('Plans', prow, 'ชื่อเส้นทาง/จุด'), 200);
  const mooTxt = clean(moo || getCell('Plans', prow, 'หมู่ที่'), 60);
  const la = parseFloat(getCell('Plans', prow, 'lat')), lo = parseFloat(getCell('Plans', prow, 'lng'));
  const hasGps = isFinite(la) && isFinite(lo);
  const now = new Date();
  const id = nextId();
  const nt = clean(note, 300);
  const work = ['กำหนดแล้วเสร็จ ' + thDate(now), '🚨 ตัดด่วนจากแผนงานประจำ'];
  if(nt) work.push(nt);
  sh('Reports').appendRow([
    id, now, 'เจ้าหน้าที่ (แผนงานประจำ)', '', mooTxt, name, 'อื่นๆ',
    hasGps ? la : '', hasGps ? lo : '', '', 'รอชุดรับงาน',
    '[แผน ' + code + '] สั่งตัดด่วนจากแผนงานประจำ',
    crew, now, '', '', '', work.join(' · '), '', '', s.name
  ]);
  setCell('Plans', prow, 'วันครบกำหนด', now);
  setCell('Plans', prow, 'หมายเหตุ', 'สั่งตัดด่วน เลขที่เรื่อง ' + id + (nt ? ' — ' + nt : ''));
  logIt(s.u, 'สั่งตัดด่วนจากแผน', id, code + ' → ' + crew);
  return {ok:true, id};
}
function planPostpone(token, code, newDue, reason){
  auth(token, ['admin']);
  const row = findRow('Plans','รหัสแผน', code);
  if(!row) throw new Error('ไม่พบแผนงานนี้');
  const t = toMs(String(newDue) + 'T00:00:00+07:00');
  if(t === '') throw new Error('วันครบกำหนดใหม่ไม่ถูกต้อง');
  setCell('Plans',row,'วันครบกำหนด', new Date(t));
  setCell('Plans',row,'หมายเหตุ','เลื่อนกำหนด: ' + clean(reason, 200));
  return {ok:true};
}

/*** ---------- จัดการผู้ใช้ ---------- ***/
function listUsers(token){
  auth(token, ['admin']);
  return rows('Users').map(u=>({
    username:u.Username, name:u['ชื่อ-สกุล'], role:u['ระดับสิทธิ์'],
    crew:u['ชุด'], phone:u['เบอร์โทร'], status:u['สถานะ'], last:thDT(u['เข้าใช้ล่าสุด'])
  }));
}
function saveUser(token, u){
  const s = auth(token, ['admin']);
  u = u || {};
  const username = String(u.username||'').trim();
  if(!/^[A-Za-z0-9_.\-]{3,30}$/.test(username)) throw new Error('ชื่อผู้ใช้ต้องเป็นตัวอักษรอังกฤษ/ตัวเลข ยาว 3-30 ตัว');
  const role = ['admin','officer','crew'].indexOf(u.role) >= 0 ? u.role : 'crew';
  const status = u.status === 'ระงับ' ? 'ระงับ' : 'ใช้งาน';
  const crew = role === 'crew' ? clean(u.crew, 60) : '';
  const name = clean(u.name, 80);
  if(!name) throw new Error('กรุณากรอกชื่อ-สกุล');
  if(u.password && String(u.password).length < 5) throw new Error('รหัสผ่านต้องยาวอย่างน้อย 5 ตัว');
  if(s.u === username && (role !== 'admin' || status !== 'ใช้งาน'))
    throw new Error('ไม่สามารถลดสิทธิ์หรือระงับบัญชีของตัวเองได้');
  const row = findRow('Users','Username', username);
  if(row){
    setCell('Users',row,'ชื่อ-สกุล',name);
    setCell('Users',row,'ระดับสิทธิ์',role);
    setCell('Users',row,'ชุด',crew);
    setCell('Users',row,'เบอร์โทร',fmtPhone(u.phone));
    setCell('Users',row,'สถานะ',status);
    if(u.password) setCell('Users',row,'PasswordHash', hash(String(u.password)));
  } else {
    sh('Users').appendRow([username, hash(String(u.password||'a12345')), name, role,
                           crew, fmtPhone(u.phone), status, '']);
  }
  logIt(s.u,'บันทึกผู้ใช้',username,role);
  return {ok:true};
}
function deleteUser(token, username){
  const s = auth(token, ['admin']);
  if(username === 'admin') throw new Error('ห้ามลบบัญชีแอดมินหลัก');
  if(username === s.u) throw new Error('ไม่สามารถลบบัญชีของตัวเองได้');
  const row = findRow('Users','Username', username);
  if(!row) throw new Error('ไม่พบผู้ใช้นี้');
  sh('Users').deleteRow(row);
  logIt(s.u,'ลบผู้ใช้',username,'');
  return {ok:true};
}

/*** ---------- รายงาน + สำรองข้อมูล ---------- ***/
function monthlyReport(token, year, month){
  auth(token, ['admin','officer']);
  const key = year + '-' + String(Number(month)+1).padStart(2,'0');
  const all = rows('Reports').filter(r=>{
    const t = toMs(r['วันเวลาแจ้ง']);
    return t !== '' && ymKey(t) === key;
  });
  const cnt = st => all.filter(r=>r['สถานะ']===st).length;
  return {
    total: all.length, done: cnt('เสร็จสิ้น'), doing: cnt('กำลังดำเนินการ'),
    waiting: cnt('รับเรื่อง') + cnt('รอชุดรับงาน'),
    fail: cnt('ไม่อนุมัติ') + cnt('ไม่สามารถดำเนินการได้'),
    jobs: all.map(r=>[r['เลขที่เรื่อง'], thDT(r['วันเวลาแจ้ง']), r['ชื่อผู้แจ้ง'], r['หมู่ที่'],
                      r['จุดที่ตัด'], r['ประเภทพื้นที่'], r['ชุดที่รับผิดชอบ']||'-',
                      thDT(r['วันเวลาเสร็จ'])||'-', r['สถานะ']])
  };
}
function backupAll(token){
  const s = auth(token, ['admin']);
  const name = 'สำรองข้อมูลแจ้งตัดหญ้า ' + Utilities.formatDate(new Date(),CFG.TZ,'yyyy-MM-dd_HHmm');
  const copy = DriveApp.getFileById(ss().getId()).makeCopy(name, getFolder());
  logIt(s.u,'สำรองข้อมูล','',name);
  return {ok:true, url: copy.getUrl()};
}

/*** ---------- โลโก้เทศบาล ---------- ***/
function extractId(s){
  s = String(s||'').trim();
  const m = s.match(/[-\w]{25,}/);       // ดึง ID จากลิงก์ .../file/d/ID/view หรือ ?id=ID
  return m ? m[0] : s;
}
function getLogo(){
  const cache = CacheService.getScriptCache();
  try{ const hit = cache.get('LOGO_URI'); if(hit) return hit; }catch(e){}
  try{
    const b = DriveApp.getFileById(extractId(CFG.LOGO)).getBlob();
    const type = b.getContentType() || '';
    if(type.indexOf('image/') !== 0) throw new Error('ไฟล์นี้ไม่ใช่รูปภาพ (' + type + ')');
    const uri = 'data:' + type + ';base64,' + Utilities.base64Encode(b.getBytes());
    try{ if(uri.length < 95000) cache.put('LOGO_URI', uri, 21600); }catch(e){}   // แคชรับได้ไม่เกิน ~100KB
    return uri;
  }catch(e){
    console.error('getLogo: ' + e.message);
    return '';
  }
}

/*** ---------- ตัวช่วยตรวจปัญหา (รันจากตัวแก้ไข ดูผลที่ "บันทึกการทำงาน") ---------- ***/
function diagnose(){
  const out = [];
  Object.keys(SHEETS).forEach(n=> out.push('ชีต ' + n + ': ' + (ss().getSheetByName(n) ? 'มี' : 'ไม่มี — ให้รัน setup()')));
  try{
    const f = DriveApp.getFileById(extractId(CFG.LOGO));
    out.push('โลโก้: OK  ชื่อ=' + f.getName() + '  ชนิด=' + f.getMimeType() + '  ขนาด=' + f.getSize() + ' ไบต์');
  }catch(e){ out.push('โลโก้: อ่านไม่ได้ — ' + e.message + '  (ตรวจ CFG.LOGO และสิทธิ์ของไฟล์)'); }
  out.push('URL เว็บแอป: ' + ScriptApp.getService().getUrl());
  out.push('เขตเวลาโปรเจกต์: ' + Session.getScriptTimeZone() + '  (แนะนำ ' + CFG.TZ + ')');
  Logger.log(out.join('\n'));
  return out.join('\n');
}

/*** ---------- กู้บัญชีแอดมิน (รันจากตัวแก้ไขเมื่อเข้าระบบไม่ได้) ---------- ***/
// ใช้เมื่อ: พิมพ์รหัสผ่านลงช่อง PasswordHash เอง, ลืมรหัส, หรือโดนล็อกเพราะใส่ผิดหลายครั้ง
// ผลลัพธ์: ตั้ง username "admin" รหัสผ่านเป็น a12345, สิทธิ์ admin, สถานะ ใช้งาน และปลดล็อก
function resetAdminPassword(){
  const NEW_PASSWORD = 'a12345';          // เปลี่ยนเป็นรหัสที่ต้องการได้
  const s = sh('Users');
  let row = findRow('Users','Username','admin');
  if(!row){
    s.appendRow(['admin', hash(NEW_PASSWORD), 'ผู้ดูแลระบบ', 'admin', '', '054-412953', 'ใช้งาน', '']);
  } else {
    setCell('Users', row, 'PasswordHash', hash(NEW_PASSWORD));
    setCell('Users', row, 'ระดับสิทธิ์', 'admin');
    setCell('Users', row, 'สถานะ', 'ใช้งาน');
  }
  CacheService.getScriptCache().remove('F_admin');   // ปลดล็อกกรณีใส่รหัสผิดเกิน 5 ครั้ง
  const msg = 'รีเซ็ตแล้ว: เข้าสู่ระบบด้วย admin / ' + NEW_PASSWORD + ' (แล้วรีบเปลี่ยนรหัสผ่าน)';
  Logger.log(msg);
  return msg;
}