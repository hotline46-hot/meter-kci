/**
 * Backend for the meter-register app (GitHub Pages) — stores records in this Google Sheet.
 * Passcodes live in Script Properties (SAVE_CODE, EXPORT_CODE, TRASH_CODE), never in the public repo.
 * TRASH_CODE opens the deleted-jobs list (งานที่ถูกลบ); add it by hand in Project Settings > Script Properties.
 * One-time setup: fill the two codes below, run setup() once, then clear them again.
 */
const SETUP_SAVE_CODE = '';
const SETUP_EXPORT_CODE = '';

const SHEET = 'ทะเบียนมิเตอร์';
const TRASH = 'งานที่ถูกลบ';
const COLS = [
  ['id','รหัสรายการ'],['kind','หมวดงาน'],['date','วันที่ (ค.ศ.)'],['job','ประเภทงาน'],['ca','CA'],
  ['fname','ชื่อ-นามสกุล'],['village','บ้าน/หมู่'],['tambon','ตำบล'],['amphoe','อำเภอ'],['province','จังหวัด'],
  ['peaOld','PEA เก่า/เดิม'],['typeOld','ประเภทเก่า'],['unitOld','หน่วยเก่า'],
  ['peaNew','PEA ใหม่/ติดตั้ง'],['typeNew','ประเภทใหม่'],['unitNew','หน่วยใหม่'],
  ['cause','สาเหตุชำรุด'],['by','ผู้ปฏิบัติงาน'],['note','หมายเหตุ'],['lat','Lat'],['lng','Long'],
  ['at','บันทึกเมื่อ'],['edited','แก้ไขล่าสุด'],
  ['phaseOld','เฟส/สาย เก่า'],['phaseNew','เฟส/สาย ใหม่'],
  ['pos','จุดติดตั้ง'],['line','เฟสที่ต่อ'],
  ['photo','รูปมิเตอร์ (Drive ID)']
];
const KIND_TH = {replace:'สับเปลี่ยนมิเตอร์ชำรุด', install:'ติดตั้งมิเตอร์'};

function setup() {
  const p = PropertiesService.getScriptProperties();
  if (SETUP_SAVE_CODE) p.setProperty('SAVE_CODE', SETUP_SAVE_CODE);
  if (SETUP_EXPORT_CODE) p.setProperty('EXPORT_CODE', SETUP_EXPORT_CODE);
  sheet_();
  if (!p.getProperty('SAVE_CODE') || !p.getProperty('EXPORT_CODE')) throw new Error('ยังไม่ได้ตั้งรหัส: ใส่ SETUP_SAVE_CODE และ SETUP_EXPORT_CODE แล้วรัน setup() อีกครั้ง');
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET, 0);
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS.map(c => c[1])]).setFontWeight('bold').setBackground('#ece3f7');
    sh.setFrozenRows(1);
    sh.getRange(1, 1, sh.getMaxRows(), COLS.length).setNumberFormat('@'); // keep leading zeros in CA/PEA
    sh.setColumnWidths(1, COLS.length, 120);
  }
  if (sh.getMaxColumns() < COLS.length) sh.insertColumnsAfter(sh.getMaxColumns(), COLS.length - sh.getMaxColumns());
  const head = sh.getRange(1, 1, 1, COLS.length).getValues()[0];   // add headers for newly added columns
  COLS.forEach((c, i) => { if (!head[i]) sh.getRange(1, i + 1).setValue(c[1]).setFontWeight('bold').setBackground('#ece3f7'); });
  return sh;
}

const out_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const fmt_ = ms => ms ? Utilities.formatDate(new Date(Number(ms)), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss') : '';
const parseTs_ = s => { if (!s) return ''; const d = new Date(String(s).replace(' ', 'T') + '+07:00'); return isNaN(d) ? '' : d.getTime(); };

function toRow_(r) {
  return COLS.map(([k]) => {
    if (k === 'kind') return KIND_TH[r.kind] || KIND_TH.replace;
    if (k === 'at' || k === 'edited') return fmt_(r[k]);
    return r[k] == null ? '' : String(r[k]);
  });
}
function fromRow_(v) {
  const r = {};
  COLS.forEach(([k], i) => {
    let x = v[i];
    if (x instanceof Date) x = Utilities.formatDate(x, 'Asia/Bangkok', k === 'date' ? 'yyyy-MM-dd' : 'yyyy-MM-dd HH:mm:ss');
    x = x == null ? '' : String(x);
    if (k === 'kind') x = x === KIND_TH.install || x === 'install' ? 'install' : 'replace';
    if (k === 'at' || k === 'edited') x = parseTs_(x);
    if ((k === 'lat' || k === 'lng') && x !== '') x = Number(x);
    if (x !== '' || k === 'kind') r[k] = x;
  });
  return r;
}

function list_() {
  const sh = sheet_(); const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, COLS.length).getValues().filter(v => v[0]).map(fromRow_);
}

// simple brute-force brake: 20 wrong codes in 10 minutes locks all writes for 10 minutes
function codeOk_(kind, code) {
  const c = CacheService.getScriptCache();
  if (Number(c.get('fails') || 0) >= 20) return 'locked';
  const want = PropertiesService.getScriptProperties().getProperty(kind === 'export' ? 'EXPORT_CODE' : kind === 'trash' ? 'TRASH_CODE' : 'SAVE_CODE');
  if (want && String(code || '') === want) return 'ok';
  c.put('fails', String(Number(c.get('fails') || 0) + 1), 600);
  return 'bad';
}

// deleted jobs are moved here instead of disappearing: column A = deleted at, then the same columns as SHEET
function trash_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(TRASH);
  if (!sh) {
    sh = ss.insertSheet(TRASH);
    sh.getRange(1, 1, 1, COLS.length + 1).setValues([['ลบเมื่อ'].concat(COLS.map(c => c[1]))]).setFontWeight('bold').setBackground('#fde8e8');
    sh.setFrozenRows(1);
    sh.getRange(1, 1, sh.getMaxRows(), COLS.length + 1).setNumberFormat('@');
  }
  if (sh.getMaxColumns() < COLS.length + 1) sh.insertColumnsAfter(sh.getMaxColumns(), COLS.length + 1 - sh.getMaxColumns());
  return sh;
}
function trashList_() {
  const t = trash_(); const n = t.getLastRow() - 1;
  if (n < 1) return [];
  return t.getRange(2, 1, n, COLS.length + 1).getValues().filter(v => v[1]).map(v => {
    let d = v[0]; if (d instanceof Date) d = Utilities.formatDate(d, 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
    return {delAt: String(d || ''), rec: fromRow_(v.slice(1))};
  }).reverse();
}

// saves a meter photo (data URL) to Drive, viewable by link; returns the file id
function savePhoto_(dataUrl, r) {
  const m = String(dataUrl || '').match(/^data:(image\/[\w+.-]+);base64,(.+)$/);
  if (!m) return '';
  const p = PropertiesService.getScriptProperties();
  let folder = null;
  const fid = p.getProperty('PHOTO_FOLDER');
  if (fid) { try { folder = DriveApp.getFolderById(fid); } catch (_) { folder = null; } }
  if (!folder) { folder = DriveApp.createFolder('METER KCE รูปมิเตอร์'); p.setProperty('PHOTO_FOLDER', folder.getId()); }
  const name = (r.date || '') + '_' + (r.peaOld || r.peaNew || r.ca || r.id) + '.jpg';
  const file = folder.createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], name));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getId();
}

// run once from the editor to grant Drive permission
function authorizeDrive() { DriveApp.getRootFolder(); }

// returns the duplicated meter number if another record has the same PEA NO. on the same date, else ''
function dupOf_(r) {
  const nz = v => String(v == null ? '' : v).replace(/\s+/g, '').toUpperCase();
  const mine = [r.peaOld, r.peaNew].map(nz).filter(String);
  if (!mine.length || !r.date) return '';
  for (const x of list_()) {
    if (String(x.id) === String(r.id) || x.date !== r.date) continue;
    const hit = [x.peaOld, x.peaNew].map(nz).find(v => v && mine.indexOf(v) >= 0);
    if (hit) return hit;
  }
  return '';
}


// ---------- MRM customer base (tab "ฐานข้อมูล MRM"), looked up one record at a time ----------
const MRM_SHEET = 'ฐานข้อมูล MRM';
const MRM_COLS = [['ca','CA'],['pea','PEA No.'],['name','ชื่อ'],['addr','ที่อยู่'],['inst','การติดตั้ง'],
  ['portion','Portion'],['mru','MRU'],['ptc','เครื่อง PTC'],['six','หมายเลข 6 หลัก'],
  ['lat','Lat'],['lng','Long'],['unit','เลขอ่านล่าสุด'],['bill','บิลเดือน']];

function mrmSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(MRM_SHEET);
  if (!sh) {
    sh = ss.insertSheet(MRM_SHEET);
    sh.getRange(1, 1, 1, MRM_COLS.length).setValues([MRM_COLS.map(c => c[1])]).setFontWeight('bold').setBackground('#ece3f7');
    sh.setFrozenRows(1);
    sh.getRange(1, 1, sh.getMaxRows(), MRM_COLS.length).setNumberFormat('@');
  }
  return sh;
}

// exact match on CA or PEA No. (leading zeros ignored); returns one record or null
function mrmFind_(q) {
  const nz = v => String(v == null ? '' : v).replace(/\s+/g, '').replace(/^0+/, '').toUpperCase();
  const key = nz(q);
  if (key.length < 6) return null;
  const sh = mrmSheet_(); const n = sh.getLastRow() - 1;
  if (n < 1) return null;
  const v = sh.getRange(2, 1, n, 2).getValues();
  for (let i = 0; i < n; i++) {
    if (nz(v[i][0]) === key || nz(v[i][1]) === key) {
      const row = sh.getRange(i + 2, 1, 1, MRM_COLS.length).getValues()[0];
      const r = {}; MRM_COLS.forEach(([k], j) => { if (row[j] !== '' && row[j] != null) r[k] = String(row[j]); });
      return r;
    }
  }
  return null;
}
// date of the data: cell P1 of the MRM tab (yyyy-MM-dd), written when the tab is refreshed
function mrmAsof_() {
  const v = mrmSheet_().getRange('P1').getValue();
  return v instanceof Date ? Utilities.formatDate(v, 'Asia/Bangkok', 'yyyy-MM-dd') : String(v || '');
}


// adds or updates MRM rows (keyed by CA), stamps the data date in P1
function mrmPut_(rows) {
  const sh = mrmSheet_(); const n = sh.getLastRow() - 1; const W = MRM_COLS.length;
  const nz = v => String(v == null ? '' : v).replace(/\s+/g, '').replace(/^0+/, '');
  const data = n > 0 ? sh.getRange(2, 1, n, W).getValues().map(r => r.map(String)) : [];
  const at = {}; data.forEach((r, i) => { at[nz(r[0])] = i; });
  let added = 0, updated = 0;
  (rows || []).forEach(r => {
    if (!r || !nz(r.ca)) return;
    const row = MRM_COLS.map(([k]) => r[k] == null ? '' : String(r[k]));
    const i = at[nz(r.ca)];
    if (i != null) { row.forEach((v, j) => { if (v !== '') data[i][j] = v; }); updated++; }   // keep stored values the file lacks
    else { at[nz(r.ca)] = data.length; data.push(row); added++; }
  });
  if (data.length) sh.getRange(2, 1, data.length, W).setNumberFormat('@').setValues(data);
  sh.getRange('O1:P1').setValues([['ข้อมูล ณ', Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd')]]);
  return {added: added, updated: updated, total: data.length};
}

function doGet() {
  return out_({ok: true, rows: list_()});
}

function doPost(e) {
  let b; try { b = JSON.parse(e.postData.contents); } catch (_) { return out_({ok: false, error: 'badjson'}); }
  const chk = codeOk_(b.action === 'check' ? b.kind : b.action === 'mrmPut' ? 'export' : (b.action === 'trash' || b.action === 'restore') ? 'trash' : 'save', b.code);
  if (chk !== 'ok') return out_({ok: false, error: chk});
  if (b.action === 'check') return out_({ok: true});
  if (b.action === 'trash') return out_({ok: true, rows: trashList_()});
  if (b.action === 'mrm') return out_({ok: true, rec: mrmFind_(b.q), asof: mrmAsof_()});
  if (b.action === 'mrmPut') { const l = LockService.getScriptLock(); l.waitLock(30000); try { return out_(Object.assign({ok: true}, mrmPut_(b.rows))); } finally { l.releaseLock(); } }
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = sheet_(); const n = sh.getLastRow() - 1;
    const ids = n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(v => String(v[0])) : [];
    if (b.action === 'put' || b.action === 'bulk') {
      const recs = b.action === 'put' ? [b.rec] : (b.recs || []);
      if (b.action === 'put' && b.rec) {            // block duplicate: same meter number on the same date
        const d = dupOf_(b.rec);
        if (d) return out_({ok: false, error: 'dup:' + d});
      }
      let photo = '';
      if (b.action === 'put' && b.rec && b.photo) { try { photo = savePhoto_(b.photo, b.rec); } catch (err) { photo = ''; } if (photo) b.rec.photo = photo; }
      recs.forEach(r => {
        if (!r || !r.id) return;
        const i = ids.indexOf(String(r.id));
        if (i >= 0) sh.getRange(i + 2, 1, 1, COLS.length).setNumberFormat('@').setValues([toRow_(r)]);
        else { sh.getRange(sh.getLastRow() + 1, 1, 1, COLS.length).setNumberFormat('@').setValues([toRow_(r)]); ids.push(String(r.id)); }
      });
      return out_(photo ? {ok: true, photo: photo} : {ok: true});
    }
    if (b.action === 'del') {
      const i = ids.indexOf(String(b.id));
      if (i >= 0) {
        const v = sh.getRange(i + 2, 1, 1, COLS.length).getValues()[0].map(x => x instanceof Date ? Utilities.formatDate(x, 'Asia/Bangkok', 'yyyy-MM-dd') : String(x == null ? '' : x));
        const t = trash_();
        t.getRange(t.getLastRow() + 1, 1, 1, COLS.length + 1).setNumberFormat('@').setValues([[fmt_(Date.now())].concat(v)]);
        sh.deleteRow(i + 2);
      }
      return out_({ok: true});
    }
    if (b.action === 'restore') {
      const t = trash_(); const m = t.getLastRow() - 1;
      const tids = m > 0 ? t.getRange(2, 2, m, 1).getValues().map(v => String(v[0])) : [];
      const j = tids.lastIndexOf(String(b.id));
      if (j < 0) return out_({ok: false, error: 'notfound'});
      const v = t.getRange(j + 2, 2, 1, COLS.length).getValues()[0].map(x => x instanceof Date ? Utilities.formatDate(x, 'Asia/Bangkok', 'yyyy-MM-dd') : String(x == null ? '' : x));
      if (ids.indexOf(String(b.id)) < 0) sh.getRange(sh.getLastRow() + 1, 1, 1, COLS.length).setNumberFormat('@').setValues([v]);
      t.deleteRow(j + 2);
      return out_({ok: true, rec: fromRow_(v)});
    }
    return out_({ok: false, error: 'badaction'});
  } finally { lock.releaseLock(); }
}
