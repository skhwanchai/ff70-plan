/**
 * ระบบบันทึกรายจ่าย โครงการ FF70
 * ติดตั้งใน Google Sheet "รายจ่าย MULTIYEAR FF70" (ส่วนขยาย > Apps Script)
 * Deploy เป็นเว็บแอป: Execute as = Me, Who has access = Anyone
 *
 * แผ่นงานที่ใช้
 *  - รายการ : บันทึกรายจ่ายทีละแถว
 *  - ตั้งค่า : สมาชิก (A:B) รายการงบ (D:H) กิจกรรม (J) รหัสผ่าน (L2)
 *  - Dashboard : สูตรสรุป (สคริปต์ไม่ได้เขียน)
 */

const FOLDER_ID = '1Je6DXKzKKWxZIuwLQ0VLNv6vlEUiwFdP'; // โฟลเดอร์ "งบประมาณ" เก็บใบเสร็จ
const SH_LIST = 'รายการ';
const SH_SET = 'ตั้งค่า';
const FY_START = new Date(2026, 9, 1); // 1 ต.ค. 2569 = เดือนที่ 1
const TZ = 'Asia/Bangkok';
const MAX_FILE_MB = 10;

function doGet(e) {
  return handle_(() => {
    const p = (e && e.parameter) || {};
    checkPin_(p.pin);
    return { ok: true, config: readConfig_(), rows: readRows_() };
  });
}

function doPost(e) {
  return handle_(() => {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    checkPin_(body.pin);
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      if (body.action === 'add') return { ok: true, row: addRow_(body) };
      if (body.action === 'attach') return { ok: true, row: attach_(body) };
      if (body.action === 'delete') return { ok: true, id: delete_(body) };
      throw new Error('ไม่รู้จักคำสั่ง ' + body.action);
    } finally {
      lock.releaseLock();
    }
  });
}

function handle_(fn) {
  let out;
  try { out = fn(); } catch (err) { out = { ok: false, error: String(err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function checkPin_(pin) {
  const real = String(ss_().getSheetByName(SH_SET).getRange('L2').getDisplayValue()).trim();
  if (!real) throw new Error('ยังไม่ได้ตั้งรหัสผ่านในแผ่นงานตั้งค่า ช่อง L2');
  if (String(pin || '').trim() !== real) throw new Error('รหัสผ่านไม่ถูกต้อง');
}

function readConfig_() {
  const sh = ss_().getSheetByName(SH_SET);
  const last = Math.max(sh.getLastRow(), 2);
  const v = sh.getRange(2, 1, last - 1, 10).getValues();
  const members = v.filter(r => r[0] !== '').map(r => ({ name: String(r[0]).trim(), role: String(r[1]).trim() || 'member' }));
  const budget = v.filter(r => r[3] !== '').map(r => ({ code: String(r[3]).trim(), group: String(r[4]), name: String(r[5]), cat: String(r[6]), budget: Number(r[7]) || 0 }));
  const activities = v.filter(r => r[9] !== '').map(r => String(r[9]).trim());
  return { members, budget, activities };
}

function readRows_() {
  const sh = ss_().getSheetByName(SH_LIST);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 13).getValues().filter(r => r[12] !== '').map(rowObj_);
}

function rowObj_(r) {
  const d = r[0] instanceof Date ? Utilities.formatDate(r[0], TZ, 'yyyy-MM-dd') : String(r[0]);
  const t = r[11] instanceof Date ? Utilities.formatDate(r[11], TZ, 'yyyy-MM-dd HH:mm') : String(r[11]);
  return { date: d, month: r[1], activity: r[2], code: r[3], item: r[4], cat: r[5], detail: r[6], amount: Number(r[7]) || 0, payer: r[8], note: r[9], receipt: r[10], saved: t, id: String(r[12]) };
}

function fiscalMonth_(d) {
  const m = (d.getFullYear() - FY_START.getFullYear()) * 12 + d.getMonth() - FY_START.getMonth() + 1;
  return m >= 1 && m <= 12 ? m : '';
}

function addRow_(b) {
  const cfg = readConfig_();
  const line = cfg.budget.find(x => x.code === b.code);
  if (!line) throw new Error('ไม่พบรายการงบ ' + b.code);
  const amount = Number(b.amount);
  if (!(amount > 0)) throw new Error('จำนวนเงินต้องมากกว่า 0');
  if (!b.payer) throw new Error('กรุณาเลือกผู้สำรองจ่าย');
  if (!b.detail) throw new Error('กรุณากรอกรายละเอียด');
  const parts = String(b.date || '').split('-').map(Number);
  const date = parts.length === 3 ? new Date(parts[0], parts[1] - 1, parts[2], 12) : new Date();
  const id = Utilities.getUuid().slice(0, 8);
  const activity = String(b.activity || 'ไม่ระบุกิจกรรม');
  const url = b.file ? saveFile_(b.file, activity, Utilities.formatDate(date, TZ, 'yyyy-MM-dd') + '_' + line.code + '_' + amount + '_' + id) : '';
  const row = [date, fiscalMonth_(date), activity, line.code, line.name, line.group, String(b.detail), amount, String(b.payer), String(b.note || ''), url, new Date(), id];
  const sh = ss_().getSheetByName(SH_LIST);
  sh.appendRow(row);
  sh.getRange(sh.getLastRow(), 1).setNumberFormat('dd/mm/yyyy');
  sh.getRange(sh.getLastRow(), 8).setNumberFormat('#,##0.00');
  sh.getRange(sh.getLastRow(), 12).setNumberFormat('dd/mm/yyyy HH:mm');
  return rowObj_(row);
}

function findRow_(id) {
  const sh = ss_().getSheetByName(SH_LIST);
  const n = sh.getLastRow() - 1;
  if (n < 1) throw new Error('ไม่พบรายการ');
  const ids = sh.getRange(2, 13, n, 1).getValues().map(r => String(r[0]));
  const i = ids.indexOf(String(id));
  if (i < 0) throw new Error('ไม่พบรายการ ' + id);
  return { sh, rowNo: i + 2 };
}

function attach_(b) {
  if (!b.file) throw new Error('ไม่มีไฟล์ใบเสร็จ');
  const f = findRow_(b.id);
  const r = f.sh.getRange(f.rowNo, 1, 1, 13).getValues()[0];
  const name = (r[0] instanceof Date ? Utilities.formatDate(r[0], TZ, 'yyyy-MM-dd') : 'receipt') + '_' + r[3] + '_' + r[7] + '_' + r[12];
  const url = saveFile_(b.file, String(r[2] || 'ไม่ระบุกิจกรรม'), name);
  const old = String(r[10] || '');
  f.sh.getRange(f.rowNo, 11).setValue(old ? old + '\n' + url : url);
  r[10] = old ? old + '\n' + url : url;
  return rowObj_(r);
}

function delete_(b) {
  const cfg = readConfig_();
  const who = cfg.members.find(m => m.name === b.by);
  if (!who || who.role !== 'admin') throw new Error('ลบได้เฉพาะผู้ที่มีบทบาท admin ในแผ่นงานตั้งค่า');
  const f = findRow_(b.id);
  f.sh.deleteRow(f.rowNo);
  return b.id;
}

function saveFile_(file, activity, baseName) {
  const bytes = Utilities.base64Decode(file.data);
  if (bytes.length > MAX_FILE_MB * 1024 * 1024) throw new Error('ไฟล์ใหญ่เกิน ' + MAX_FILE_MB + ' MB');
  const type = file.type || 'image/jpeg';
  const ext = type === 'application/pdf' ? '.pdf' : type === 'image/png' ? '.png' : '.jpg';
  const root = DriveApp.getFolderById(FOLDER_ID);
  const it = root.getFoldersByName(activity);
  const folder = it.hasNext() ? it.next() : root.createFolder(activity);
  const blob = Utilities.newBlob(bytes, type, baseName + ext);
  return folder.createFile(blob).getUrl();
}

/** กด Run ฟังก์ชันนี้ครั้งแรกในหน้า Apps Script เพื่ออนุญาตสิทธิ์ Sheet และ Drive */
function setup() {
  checkPin_(ss_().getSheetByName(SH_SET).getRange('L2').getDisplayValue());
  DriveApp.getFolderById(FOLDER_ID).getName();
  Logger.log('พร้อมใช้งาน: ' + JSON.stringify(readConfig_().budget.length) + ' รายการงบ');
}
