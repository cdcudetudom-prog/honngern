/**
 * โหลเงิน — แอปรายรับรายจ่ายของครอบครัว (Google Apps Script + Google ชีต)
 * ติดตั้ง: เปิดชีต > เมนู "โหลเงิน" > ตั้งค่าครั้งแรก > เพิ่มสมาชิก แล้ว Deploy เป็น Web app
 * ฟังก์ชันที่ลงท้ายด้วย _ เรียกจากหน้าเว็บไม่ได้ หน้าเว็บเรียกได้เฉพาะ api()
 */
const TZ = 'Asia/Bangkok';
const SH = { m: 'สมาชิก', t: 'รายการ', b: 'งบ', p: 'ภาพ' };
const HEAD = {
  m: ['id', 'ชื่อ', 'สี', 'pinHash', 'smsKey', 'เป้าออมต่อเดือน', 'เป้าออมต่อปี', 'รายรับตามแผน', 'รายรับที่ต้องหาเพิ่ม', 'แชร์รายจ่าย', 'ร่วมเป้าครอบครัว'],
  t: ['id', 'สร้างเมื่อ', 'memberId', 'ชื่อสมาชิก', 'วันที่', 'เวลา', 'ชนิด', 'จำนวน', 'คู่รายการ', 'ประเภท', 'ธนาคาร', 'ที่มา', 'สถานะ', 'ข้อความ', 'hash', 'หมายเหตุ'],
  b: ['memberId', 'ประเภท', 'งบต่อเดือน'],
  p: ['key', 'ตำแหน่ง', 'ส่วนที่', 'ข้อมูลภาพ']
};
const NUM_COL = { m: 6, t: 8, b: 3, p: 2 };            // คอลัมน์ตัวเลข ที่เหลือเก็บเป็นข้อความ
const MOVE = 'โอนระหว่างบัญชี';                    // ไม่นับเป็นรายรับหรือรายจ่าย
const CATS = {
  out: [['อาหาร', '#FFB59E'], ['บ้าน น้ำ ไฟ', '#8FB8F6'], ['เดินทาง', '#F8D77E'], ['ครอบครัว', '#C3A6F2'], ['ช้อปปิ้ง', '#F59BBE'], ['สุขภาพ', '#7FD6BE'], ['การศึกษา', '#9ADCF0'], ['ผ่อนและหนี้', '#C9B29B'], ['รายจ่ายอื่น', '#B9BCD0'], [MOVE, '#E4E1F7']],
  in: [['เงินเดือน', '#7FD6BE'], ['งานพิเศษ', '#8FB8F6'], ['ขายของ', '#F8D77E'], ['ได้รับจากครอบครัว', '#C3A6F2'], ['รายรับอื่น', '#B9BCD0'], [MOVE, '#E4E1F7']]
};
const COLORS = ['#8FB8F6', '#FFB59E', '#7FD6BE', '#C3A6F2', '#F8D77E', '#F59BBE'];
const NOTI = 'แจ้งเตือน', LINE = 'LINE BAAC', PLUS = '+สลิป';
const SHARE = ['off', 'sum', 'all'];              // ไม่แสดง / เฉพาะยอดแต่ละประเภท / ทุกรายการ
const PENDING = 'รอตรวจ', DONE = 'บันทึกแล้ว';

/* ---------- เมนูในชีต (เฉพาะเจ้าของชีต) ---------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('โหลเงิน')
    .addItem('1. ตั้งค่าครั้งแรก', 'menuSetup')
    .addItem('2. เพิ่มสมาชิก', 'menuAddMember')
    .addItem('3. เปิดระบบอ่านสลิป', 'menuSlip')
    .addItem('ตั้งรหัส PIN ใหม่ให้สมาชิก', 'menuResetPin')
    .addToUi();
}
function menuSetup() {
  const ui = SpreadsheetApp.getUi();
  setup_();
  ui.alert('ตั้งค่าเรียบร้อย', 'สร้างแผ่นงานครบแล้ว ขั้นต่อไปเลือกเมนู "2. เพิ่มสมาชิก"', ui.ButtonSet.OK);
}
function menuAddMember() {
  const ui = SpreadsheetApp.getUi();
  setup_();
  const r = ui.prompt('เพิ่มสมาชิก', 'ชื่อที่ใช้ในแอป เช่น พ่อ', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK || !r.getResponseText().trim()) return;
  try {
    const m = addMember_(r.getResponseText().trim());
    ui.alert('เพิ่ม ' + m.name + ' แล้ว', 'รหัส PIN: ' + m.pin + '\nจดไว้ให้เจ้าตัว รหัสนี้แสดงครั้งเดียว และเปลี่ยนได้ในหน้าตั้งค่าของแอป', ui.ButtonSet.OK);
  } catch (e) { ui.alert(e.message); }
}
function menuResetPin() {
  const ui = SpreadsheetApp.getUi(), all = members_();
  if (!all.length) return ui.alert('ยังไม่มีสมาชิก เลือกเมนู "2. เพิ่มสมาชิก" ก่อน');
  const r = ui.prompt('ตั้งรหัส PIN ใหม่ (1/2)', 'พิมพ์หมายเลขของสมาชิก\n\n' + all.map((m, i) => (i + 1) + ' = ' + m.name).join('\n'), ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const said = r.getResponseText().trim(), m = all[Number(digits_(said)) - 1] || all.find((x) => x.name === said);
  if (!m) return ui.alert('ไม่พบสมาชิกหมายเลขนี้ ลองใหม่อีกครั้ง');
  const q = ui.prompt('ตั้งรหัส PIN ใหม่ให้ ' + m.name + ' (2/2)', 'พิมพ์เลข 6 หลักที่ต้องการ', ui.ButtonSet.OK_CANCEL);
  if (q.getSelectedButton() !== ui.Button.OK) return;
  const pin = digits_(q.getResponseText());
  if (!/^\d{6}$/.test(pin)) return ui.alert('ต้องเป็นตัวเลข 6 หลัก ยังไม่ได้เปลี่ยนรหัส');
  sheet_('m').getRange(m.row, 4).setValue(hash_(m.id + pin));
  SpreadsheetApp.flush();
  CacheService.getScriptCache().remove('f_' + m.id);
  const now = members_().find((x) => x.id === m.id);          // อ่านกลับมาตรวจว่าใช้ได้จริง
  ui.alert(now && now.pin === hash_(m.id + pin) ? 'ตั้งรหัสให้ ' + m.name + ' แล้ว ตรวจสอบแล้วใช้ได้' : 'บันทึกไม่สำเร็จ ลองใหม่อีกครั้ง');
}
/** ทดสอบสิทธิ์อ่านสลิป และขออนุญาตสิทธิ์ให้ครบก่อน Deploy */
function menuSlip() {
  const ui = SpreadsheetApp.getUi();
  if (typeof Drive === 'undefined') return ui.alert('ยังไม่ได้เพิ่มบริการ Drive API', 'เปิด Apps Script กดเครื่องหมาย + ข้าง "บริการ" (Services) เลือก Drive API รุ่น v3 กด "เพิ่ม" แล้วเลือกเมนูนี้อีกครั้ง', ui.ButtonSet.OK);
  try {
    const f = Drive.Files.create({ name: 'ทดสอบโหลเงิน', mimeType: 'application/vnd.google-apps.document' }, Utilities.newBlob('ok', 'text/plain', 'test.txt'));
    try { DocumentApp.openById(f.id).getBody().getText(); } finally { Drive.Files.remove(f.id); }
    ui.alert('พร้อมอ่านสลิปแล้ว', 'ขั้นสุดท้าย: Deploy > Manage deployments > แก้ไข > เลือก New version > Deploy', ui.ButtonSet.OK);
  } catch (e) { ui.alert('ยังใช้ไม่ได้', e.message, ui.ButtonSet.OK); }
}

/* ---------- ฐานข้อมูล ---------- */
function setup_() {
  const p = PropertiesService.getScriptProperties(), ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!p.getProperty('SALT')) p.setProperty('SALT', Utilities.getUuid() + Utilities.getUuid());
  p.setProperty('SHEET_ID', ss.getId());
  Object.keys(SH).forEach((k) => {
    const n = HEAD[k].length, had = ss.getSheetByName(SH[k]);
    if (had) { had.getRange(1, 1, 1, n).setValues([HEAD[k]]).setFontWeight('bold').setBackground('#E4E1F7'); return; }   // เติมหัวตารางของรุ่นใหม่ ข้อมูลเดิมอยู่ครบ
    make_(ss, k);
  });
}
function make_(ss, k) {
  const s = ss.insertSheet(SH[k]), n = HEAD[k].length;
  s.getRange(1, 1, s.getMaxRows(), n).setNumberFormat('@');
  s.getRange(2, NUM_COL[k], s.getMaxRows() - 1, 1).setNumberFormat('#,##0.00');
  s.getRange(1, 1, 1, n).setValues([HEAD[k]]).setFontWeight('bold').setBackground('#E4E1F7');
  s.setFrozenRows(1);
  return s;
}
function sheet_(k) {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  const ss = id && SpreadsheetApp.openById(id), s = ss && (ss.getSheetByName(SH[k]) || (k === 'p' ? make_(ss, k) : null));
  if (!s) throw new Error('ยังไม่ได้ตั้งค่า เปิดชีตแล้วเลือกเมนู "โหลเงิน" > "ตั้งค่าครั้งแรก"');
  return s;
}
function rows_(k) {
  const s = sheet_(k), n = s.getLastRow() - 1;
  return n > 0 ? s.getRange(2, 1, n, HEAD[k].length).getValues() : [];
}
function add_(k, row) {
  const s = sheet_(k), at = s.getLastRow() + 1;
  if (at > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), 500);
  s.getRange(at, 1, 1, row.length).setValues([row]);
}
function lock_(fn) {
  const l = LockService.getScriptLock();
  l.waitLock(20000);
  try { const r = fn(); SpreadsheetApp.flush(); return r; } finally { l.releaseLock(); }
}
function text_(v, max) { return String(v == null ? '' : v).replace(/[\u0000-\u001f]+/g, ' ').trim().replace(/^[=+@]+/, '').slice(0, max || 80); }
function fmt_(d, f) { return Utilities.formatDate(d, TZ, f); }
function day_(v) { return v instanceof Date ? fmt_(v, 'yyyy-MM-dd') : String(v); }
function time_(v) { return v instanceof Date ? fmt_(v, 'HH:mm') : String(v); }

function members_() {
  return rows_('m').map((r, i) => ({ row: i + 2, id: String(r[0]), name: String(r[1]), color: r[2], pin: r[3], key: String(r[4]), goal: Number(r[5]) || 0, year: Number(r[6]) || 0, inc: Number(r[7]) || 0, extra: Number(r[8]) || 0, share: SHARE.indexOf(String(r[9])) >= 0 ? String(r[9]) : '', join: String(r[10]) === '1' })).filter((m) => m.id);
}
function addMember_(name) {
  name = text_(name, 20);
  const all = members_();
  if (!name || all.some((m) => m.name === name)) throw new Error('ชื่อว่างหรือซ้ำกับสมาชิกเดิม');
  const id = Utilities.getUuid().slice(0, 8), pin = newPin_();
  add_('m', [id, name, COLORS[all.length % COLORS.length], hash_(id + pin), Utilities.getUuid().replace(/-/g, ''), 0, 0, 0, 0, '', '']);
  return { id, name, pin };
}
/** เหลือเฉพาะตัวเลข และแปลงเลขไทยเป็นอารบิก */
function digits_(s) { return String(s == null ? '' : s).replace(/[๐-๙]/g, (x) => x.charCodeAt(0) - 3664).replace(/\D/g, ''); }
function newPin_() { return String(parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 10), 16) % 1000000).padStart(6, '0'); }
function hash_(s) {
  const salt = PropertiesService.getScriptProperties().getProperty('SALT');
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + s, Utilities.Charset.UTF_8));
}
function txs_() {
  return rows_('t').map((r, i) => ({
    row: i + 2, id: String(r[0]), at: String(r[1]), m: String(r[2]), date: day_(r[4]), time: time_(r[5]), type: r[6], amt: Number(r[7]) || 0,
    party: String(r[8]), cat: String(r[9]), bank: String(r[10]), src: r[11], done: r[12] === DONE, raw: String(r[13]), hash: String(r[14]), note: r[15] instanceof Date ? day_(r[15]) : String(r[15] == null ? '' : r[15])
  })).filter((t) => t.id);
}

/* ---------- อ่านข้อความธนาคาร ---------- */
const TMON = ['มค', 'กพ', 'มีค', 'เมย', 'พค', 'มิย', 'กค', 'สค', 'กย', 'ตค', 'พย', 'ธค'];
const TDATE = /(?<![\d.,])(\d{1,2}) ?((?:ม|ก|มี|เม|พ|มิ|ส|ต|ธ)[. ]{0,2}[คพย])[. ]{0,2}(25\d{2}|\d{2})(?!\d)/;
function parseSms_(raw) {
  const s = String(raw).replace(/\u0E4D\u0E32/g, '\u0E33').replace(/\s+/g, ' ').trim().replace(TDATE, (x, d, m, y) => {
    const n = TMON.indexOf(m.replace(/[\s.]/g, '')) + 1;
    return n ? d + '/' + n + '/' + y + ' ' : x;
  }), now = new Date();
  const out = { type: '', amt: 0, party: '', date: fmt_(now, 'yyyy-MM-dd'), time: fmt_(now, 'HH:mm'), bank: '', stamped: false };
  if (/กรุงไทย|krungthai|\bKTB\b/i.test(s) || /^\d\d-\d\d-\d\d@\d\d:\d\d\s*บช/.test(s)) out.bank = 'กรุงไทย';
  else if (/ธ\.?\s?ก\.?\s?ส|BAAC/i.test(s)) out.bank = 'ธ.ก.ส.';

  // วันเวลา: ปีสองหลัก 60 ขึ้นไปถือเป็น พ.ศ. น้อยกว่านั้นถือเป็น ค.ศ.
  const D = /(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4}|\d{2})(?!\d)/, d = s.match(D);
  if (d) {
    let y = Number(d[3]);
    if (y < 100) y += y >= 60 ? 1957 : 2000; else if (y > 2400) y -= 543;
    const iso = y + '-' + d[2].padStart(2, '0') + '-' + d[1].padStart(2, '0');
    if (validDate_(iso) && iso <= fmt_(new Date(now.getTime() + 864e5), 'yyyy-MM-dd')) { out.date = iso; out.stamped = true; }
  }
  const T = /(\d{1,2}):(\d{2})(?::\d{2})?|(\d{1,2})\.(\d{2})\s*น/, t = s.replace(D, ' ').match(T);
  if (t) {
    const h = t[1] || t[3], mi = t[2] || t[4];
    if (Number(h) < 24 && Number(mi) < 60) out.time = h.padStart(2, '0') + ':' + mi;
  }

  // จำนวนเงิน: ข้ามยอดคงเหลือและค่าธรรมเนียม
  const a = s.replace(D, ' ').replace(T, ' '), re = /(?<![\dXx,.])([+\-−]?)\s?(\d{1,3}(?:,\d{3})+|\d+)(\.\d{1,2})?(?![\d,]*\d)(\s*(?:บาท|บ(?!ช|\/)|THB|baht))?/gi;
  let m, sign = '';
  while ((m = re.exec(a))) {
    if (!m[3] && !m[4]) continue;
    if (/^\s*%/.test(a.slice(re.lastIndex))) continue;
    if (/(คงเหลือ|ใช้ได้|เหลือ|ยอดเงินในบัญชี|ค่าธรรมเนียม|balance|bal\.?|available)[^\d]{0,12}$/i.test(a.slice(0, m.index))) continue;
    out.amt = Number((m[2] + (m[3] || '')).replace(/,/g, '')); sign = m[1];
    break;
  }

  // เข้าหรือออก: ใช้คำที่พบก่อน ถ้าไม่มีคำให้ดูเครื่องหมาย
  const IN = /เงินเข้า|โอนเข้า|รับโอน|รับเงิน|ฝากเงิน|(?<!เงิน)ฝาก|deposit|received|credit/i, OUT = /เงินออก|โอนออก|ถอน|ชำระ|จ่าย|หัก|ซื้อ|โอนเงิน(?!เข้า)|โอนไป|withdraw|debit|paid|payment/i;
  const i = s.search(IN), o = s.search(OUT);
  if (i >= 0 || o >= 0) out.type = o < 0 || (i >= 0 && i <= o) ? 'in' : 'out';
  else if (sign) out.type = sign === '+' ? 'in' : 'out';

  const p = s.match(/(?:ไปยัง|ไปที่|จาก(?!\s*(?:บัญชี|บช|บ\/ช))|ผ่าน)\s*:?\s*(.+?)(?=\s+(?:[+\-]?\d|คงเหลือ|ใช้ได้|เหลือ|วันที่|เวลา|จำนวน|เมื่อ|บัญชี|บช)|$)/);
  if (p) out.party = text_(p[1].replace(/\s*[Xx]{2,}.*$/, ''), 60);   // ตัดเลขบัญชีที่ปิดไว้ออก
  return out;
}
function validDate_(s) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) return false;
  const p = s.split('-').map(Number), d = new Date(Date.UTC(p[0], p[1] - 1, p[2]));
  return d.getUTCMonth() === p[1] - 1 && d.getUTCDate() === p[2] && p[0] > 2000;
}
/** เก็บข้อความโดยปิดเลขยาวเหลือ 4 ตัวท้าย */
function mask_(s) { return text_(s, 300).replace(/\d{6,}/g, (x) => 'x' + x.slice(-4)); }
function smsHash_(mid, raw) { return hash_(mid + String(raw).replace(/\s+/g, '')).slice(0, 24); }
function isDup_(all, h, stamped) {
  const now = Date.now();
  return all.some((t) => t.hash.split('|').indexOf(h) >= 0 && (stamped || now - new Date(t.at).getTime() < 180000));
}
/** ใช้ประเภทล่าสุดที่เจ้าของเคยเลือกให้คู่รายการเดียวกัน */
function guess_(all, mid, p) {
  if (!p.party) return '';
  const hit = all.filter((t) => t.m === mid && t.done && t.type === p.type && t.party === p.party).pop();
  return hit ? hit.cat : '';
}
function insert_(m, t, src, done, raw, h) {
  const id = Utilities.getUuid().slice(0, 13);
  add_('t', [id, new Date().toISOString(), m.id, m.name, t.date, t.time, t.type, t.amt, t.party, t.cat || '', t.bank || '', src, done ? DONE : PENDING, raw || '', h || '']);
  if (t.note) note_(sheet_('t').getLastRow(), t.note);
}

/** หมายเหตุเก็บเป็นข้อความเสมอ กันชีตแปลง 1/2 เป็นวันที่ */
function note_(row, s) { sheet_('t').getRange(row, 16).setNumberFormat('@').setValue(s); }

/* ---------- อ่านสลิป ---------- */
const TITLE = /(?:นางสาว|นาง|นาย|น\.\s?ส\.|ด\.\s?[ชญ]\.|\bMRS?\b\.?|\bMISS\b|\bMS\b\.?)\s*\S.*$/i;
/** แยกข้อความที่แปลงจากภาพสลิป ทนต่อลำดับบรรทัดที่สลับและตัวอักษรที่เพี้ยนบางส่วน */
function parseSlip_(raw) {
  const s = String(raw).replace(/\u0E4D\u0E32/g, '\u0E33').replace(/[ \t\u00a0]+/g, ' '), now = new Date();
  const out = { type: 'out', amt: 0, fee: 0, date: fmt_(now, 'yyyy-MM-dd'), time: fmt_(now, 'HH:mm'), stamped: false, bank: '', from: '', to: '', ref: '' };
  const D = TDATE, d = s.match(D);
  if (d) {
    const mo = TMON.indexOf(d[2].replace(/[\s.]/g, '')) + 1, y = Number(d[3]) + (d[3].length === 2 ? 1957 : -543);
    const iso = y + '-' + String(mo).padStart(2, '0') + '-' + d[1].padStart(2, '0');
    if (mo && validDate_(iso) && iso <= fmt_(new Date(now.getTime() + 864e5), 'yyyy-MM-dd')) { out.date = iso; out.stamped = true; }
  }
  const t = s.replace(D, ' ').match(/(?<!\d)([01]?\d|2[0-3]):([0-5]\d)/);
  if (t) out.time = t[1].padStart(2, '0') + ':' + t[2]; else out.stamped = false;
  const nums = (s.replace(D, ' ').match(/(?<![\d.,])(?:\d{1,3}(?:,\d{3})+|\d+)\.\d{2}(?!\d)/g) || []).map((x) => Number(x.replace(/,/g, '')));
  out.amt = nums[0] || 0;                                   // สลิปทั้งสองธนาคารแสดงจำนวนเงินก่อนค่าธรรมเนียม
  if (/ค่าธรรมเนียม/.test(s)) out.fee = nums[1] || 0;
  const ref = s.match(/\b(?=[A-Za-z]*\d)[A-Za-z]{1,4}[A-Za-z0-9]{12,}\b/);
  if (ref) out.ref = ref[0];
  if (/Agricultur|Essence|การเกษตร|BAAC|ธ\.?ก\.?ส\.|หัสทำ.{1,3}ยการ/i.test(s) || /^MTI\d/.test(out.ref)) out.bank = 'ธ.ก.ส.';
  else if (/Krungthai/i.test(s)) out.bank = 'กรุงไทย';

  const lines = s.split(/\n+/).map((x) => x.trim()).filter(Boolean), names = lines.map((x) => (x.match(TITLE) || [''])[0]).filter(Boolean).map((x) => text_(x, 60));
  out.from = names[0] || ''; out.to = names[1] || '';
  if (!out.to) {                                             // ผู้รับเป็นร้านหรือบริษัท ไม่มีคำนำหน้าชื่อ
    const at = lines.findIndex((x) => /ไปยัง|ไปที่|^ถึง/.test(x));
    const rest = lines.slice(Math.max(at, 0)).map((x) => x.replace(/^.*?(ไปยัง|ไปที่|^ถึง)\s*/, ''))
      .filter((x) => x !== '' && !TITLE.test(x) && !/^(ธนาคาร)?\s*(กรุงไทย|กสิกรไทย|กรุงเทพ|ไทยพาณิชย์|กรุงศรี.*|ออมสิน|ทหารไทย.*|ทีทีบี|ttb|SCB|KBANK|ธ\.?ก\.?ส\.?|พร้อมเพย์|PromptPay)$/i.test(x) && !/X{2,}|\d{6,}|\d\.\d{2}|^จาก|จำนวน|ค่าธรรมเนียม|วันที่|หัสอ|หัสทำ|สแกน|บาท|สำเร|Krungthai|เลขที่|Biller|Merchant|หมายเลข/i.test(x) && (x.match(/[A-Za-zก-ฮ]/g) || []).length >= 4);
    if (at >= 0 && rest.length) out.to = text_(rest[0], 60);
  }
  return out;
}
/** ชื่อเดียวกันหรือไม่ โดยไม่สนคำนำหน้าและนามสกุลที่ธนาคารย่อ */
function same_(a, b) {
  const f = (x) => x.replace(/^(นางสาว|นาง|นาย|น\.\s?ส\.|MRS?\.?|MISS|MS\.?)\s*/i, '').replace(/[\s.*]/g, '').toLowerCase();
  a = f(a); b = f(b);
  return Math.min(a.length, b.length) >= 5 && (a.indexOf(b) === 0 || b.indexOf(a) === 0);
}
/** หารายการยอดเดียวกันที่เวลาห่างไม่เกิน 10 นาที เลือกที่ใกล้ที่สุด */
function near_(all, mid, type, amts, date, time, span) {
  const ms = (d, t) => new Date(d + 'T' + (t || '00:00') + ':00Z').getTime(), at = ms(date, time), gap = (t) => Math.abs(ms(t.date, t.time) - at);
  return all.filter((t) => t.m === mid && t.type === type && amts.indexOf(t.amt) >= 0 && (span || t.hash.indexOf('|') < 0) && gap(t) <= (span || 600000)).sort((a, b) => gap(a) - gap(b))[0];
}
/** แปลงภาพเป็นข้อความด้วย Google Drive แล้วลบไฟล์ทันที */
function ocr_(b64) {
  if (typeof Drive === 'undefined') throw new Error('ยังไม่ได้เปิดระบบอ่านสลิป ให้เจ้าของชีตเลือกเมนู "โหลเงิน" > "เปิดระบบอ่านสลิป"');
  if (!/^[A-Za-z0-9+\/=]{100,6000000}$/.test(b64)) throw new Error('ไฟล์นี้ใช้ไม่ได้ เลือกรูปสลิปแล้วลองใหม่');
  const f = Drive.Files.create({ name: 'slip-' + Date.now(), mimeType: 'application/vnd.google-apps.document' }, Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', 'slip.jpg'), { ocrLanguage: 'th' });
  try { return DocumentApp.openById(f.id).getBody().getText(); } finally { Drive.Files.remove(f.id); }
}
function slip_(m, a) {
  const txt = ocr_(String(a.img || '')), p = parseSlip_(txt), n = parseSms_(txt);
  // ภาพข้อความแจ้งเตือน เช่น BAAC Connect ไม่มีผู้รับหรือรหัสรายการแบบสลิป
  const note = !p.ref && !/ไปยัง|สำเร/.test(txt.replace(/\u0E4D\u0E32/g, '\u0E33')) && n.amt && n.type;
  if (note) Object.assign(p, { type: n.type, amt: n.amt, fee: 0, date: n.date, time: n.time, stamped: n.stamped, bank: n.bank, from: '', to: '' });
  if (!p.amt) throw new Error('อ่านยอดเงินไม่ได้ ใช้ภาพสลิปต้นฉบับ หรือกรอกเอง');
  return lock_(() => {
    const all = txs_(), h = hash_(m.id + (p.ref || [p.date, p.time, p.amt, p.to].join())).slice(0, 24);
    if (isDup_(all, h, true)) return { result: 'dup', amt: p.amt, data: data_(m) };
    const own = !!(p.from && p.to && same_(p.from, p.to)), amts = [p.amt, Math.round((p.amt + p.fee) * 100) / 100];
    const sms = all.filter((t) => t.src !== 'สลิป'), find = (type) => p.stamped ? near_(sms, m.id, type, amts, p.date, p.time) : null;
    const hit = note ? find(p.type) : find('out') || (own ? null : find('in')), s = sheet_('t');
    p.type = hit ? hit.type : p.type;
    p.party = p.type === 'in' ? p.from : p.to;
    p.cat = own ? MOVE : guess_(all, m.id, p);
    const info = note ? mask_('ภาพข้อความ ' + txt) : mask_('สลิป จาก ' + (p.from || '-') + ' ไปยัง ' + (p.to || '-') + (p.fee ? ' ค่าธรรมเนียม ' + p.fee : '') + (p.ref ? ' รหัส ' + p.ref : ''));
    if (hit) {
      s.getRange(hit.row, 9, 1, 2).setValues([[hit.party || p.party, hit.cat || p.cat]]);
      s.getRange(hit.row, 12).setValue(hit.src + PLUS);
      s.getRange(hit.row, 14, 1, 2).setValues([[text_(hit.raw + ' ' + info, 500), hit.hash + '|' + h]]);
    } else { p.amt = amts[1]; insert_(m, p, 'สลิป', false, info, h); }
    if (own) {                                               // อีกฝั่งของการโอนหาตัวเอง
      const o = find('in');
      if (o && !o.done && !o.cat) s.getRange(o.row, 10).setValue(MOVE);
    }
    SpreadsheetApp.flush();
    return { result: hit ? 'merged' : 'new', amt: p.amt, party: p.party, own, checkDate: !p.stamped, data: data_(m) };
  });
}

/**
 * รับข้อความจากแอปในมือถือ: POST มาที่ URL?key=รหัสของสมาชิก (SMS)
 * URL?key=รหัส&from=baac (การแจ้งเตือนของแอป ธ.ก.ส. และกรุงไทย) หรือ &from=line (BAAC Connect ใน LINE)
 */
function doPost(e) {
  const reply = (s) => ContentService.createTextOutput(s);
  try {
    if (e.parameter && e.parameter.api === '1') {               // หน้าเว็บที่อยู่นอก Apps Script เช่น GitHub Pages ใช้ PIN และสิทธิ์ชุดเดียวกัน
      const b = JSON.parse(e.postData.contents);
      return reply(JSON.stringify(api(String(b.name), b.token, b.a)));
    }
    const q = e.parameter || {}, key = String(q.key || ''), raw = String((e.postData && e.postData.contents) || '').slice(0, 600);
    const m = key.length >= 20 && members_().find((x) => x.key === key);
    if (!m) return reply('invalid key');
    const src = q.from === 'baac' ? NOTI : q.from === 'line' ? LINE : 'SMS', r = receive_(m, raw, src);
    // จำเฉพาะผลล่าสุดไว้ให้ตรวจในหน้าตั้งค่า ไม่เก็บข้อความ
    CacheService.getScriptCache().put('r_' + src + m.id, JSON.stringify({ at: fmt_(new Date(), 'yyyy-MM-dd HH:mm'), r }), 21600);
    return reply(r);
  } catch (err) { return reply('error'); }
}
function receive_(m, raw, src) {
  // LINE: รับเฉพาะที่ขึ้นต้นด้วยชื่อบัญชี BAAC แชตอื่นทิ้งทันทีโดยไม่บันทึก
  if (src === LINE && !/^[^A-Za-z0-9ก-๙]*BAAC/i.test(raw)) return 'notbaac';
  if (/OTP|password|passcode|รหัสผ่าน|รหัส(?!\s*(ทำ|ทํา|อ้างอิง|รายการ))/i.test(raw)) return 'otp';
  const p = parseSms_(raw);
  if (!p.amt) return 'noamount';
  // แอป ธ.ก.ส. ขึ้นต้น "แจ้งเตือนธุรกรรม" ส่วนกรุงไทยแสดงบัญชีแบบ XXX-X-XX000-0 ก่อนชื่อธนาคารปลายทาง
  if (src === LINE || /^\s*แจ้งเตือนธุรกรรม|BAAC/i.test(raw)) p.bank = 'ธ.ก.ส.';
  else if (src === NOTI) p.bank = /Krungthai|กรุงไทย|X{3}-X-X{2}\d/i.test(raw) ? 'กรุงไทย' : 'ธ.ก.ส.';
  return lock_(() => {
    const all = txs_(), h = smsHash_(m.id, raw);
    if (isDup_(all, h, p.stamped)) return 'duplicate';
    // ธนาคารเดียวกันแจ้งรายการเดียวกันหลายช่องทาง (SMS แอป LINE) ด้วยข้อความต่างกัน
    const auto = all.filter((t) => { const s = t.src.replace(PLUS, ''); return s !== src && [NOTI, LINE, 'SMS'].indexOf(s) >= 0 && t.bank === p.bank; });
    if (near_(auto, m.id, p.type, [p.amt], p.date, p.time, 300000)) return 'duplicate';
    // ข้อความเข้าทันทีที่เกิดรายการ จึงใช้เวลาที่ได้รับเทียบกับสลิปได้แม้ไม่มีเวลาในข้อความ
    const s = near_(all.filter((t) => t.src === 'สลิป'), m.id, p.type, [p.amt], p.date, p.time);
    if (s) { sheet_('t').getRange(s.row, 12).setValue(src + PLUS); sheet_('t').getRange(s.row, 15).setValue(s.hash + '|' + h); return 'merged'; }
    p.cat = guess_(all, m.id, p);
    // เงินออกจากธนาคารหนึ่งและเข้าอีกธนาคารด้วยยอดเดียวกัน เสนอเป็นการโอนระหว่างบัญชีทั้งสองฝั่ง รอให้ยืนยัน
    const pair = p.bank && p.type && near_(all.filter((t) => !t.done && t.bank && t.bank !== p.bank && (!t.cat || t.cat === MOVE)), m.id, p.type === 'in' ? 'out' : 'in', [p.amt], p.date, p.time, 600000);
    if (pair && !p.cat) { p.cat = MOVE; sheet_('t').getRange(pair.row, 10).setValue(MOVE); }
    insert_(m, p, src, false, mask_(raw), h);
    return 'ok';
  });
}

/* ---------- หน้าเว็บ ---------- */
function doGet() {
  const page = HtmlService.createHtmlOutputFromFile('Index');
  try { page.append(HtmlService.createHtmlOutputFromFile('Bg').getContent()); } catch (e) { /* ไม่มีไฟล์ Bg ใช้พื้นหลังสีแทน */ }
  return page.setTitle('โหลเงิน').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
/** ประตูเดียวที่หน้าเว็บเรียกได้ */
function api(name, token, a) {
  try {
    a = a || {};
    if (name === 'members') return { ok: 1, data: public_() };
    if (name === 'login') return { ok: 1, data: login_(a) };
    const cache = CacheService.getScriptCache(), mid = token && cache.get('s_' + token), m = mid && members_().find((x) => x.id === mid);
    if (!m) return { ok: 0, error: 'SESSION' };
    cache.put('s_' + token, mid, 21600);
    if (!Object.prototype.hasOwnProperty.call(ACT, name)) throw new Error('ไม่รู้จักคำสั่งนี้');
    return { ok: 1, data: ACT[name](m, a, token) };
  } catch (e) { return { ok: 0, error: e.message }; }
}
function login_(a) {
  const cache = CacheService.getScriptCache(), m = members_().find((x) => x.id === a.id);
  if (!m) throw new Error('ไม่พบสมาชิก');
  return lock_(() => {
    const k = 'f_' + m.id, n = Number(cache.get(k)) || 0;
    if (n >= 5) throw new Error('ใส่รหัสผิด 5 ครั้ง รอ 15 นาทีแล้วลองใหม่');
    if (/^\d{1,6}$/.test(String(m.pin))) {                     // เจ้าของชีตพิมพ์ PIN ลงในช่อง pinHash เอง ให้ใช้ได้และเข้ารหัสทันที
      m.pin = hash_(m.id + String(m.pin).padStart(6, '0'));
      sheet_('m').getRange(m.row, 4).setValue(m.pin);
    }
    if (hash_(m.id + digits_(a.pin)) !== m.pin) { cache.put(k, String(n + 1), 900); throw new Error('รหัส PIN ไม่ถูกต้อง เหลืออีก ' + (4 - n) + ' ครั้ง'); }
    cache.remove(k);
    const token = Utilities.getUuid() + Utilities.getUuid();
    cache.put('s_' + token, m.id, 21600);
    return { token };
  });
}
const ACT = {
  data: (m) => data_(m),
  logout: (m, a, token) => { CacheService.getScriptCache().remove('s_' + token); return 1; },
  contest: (m, a) => contest_(/^\d{4}-\d{2}$/.test(a.month) ? a.month : fmt_(new Date(), 'yyyy-MM')),
  parse: (m, a) => {
    const raw = String(a.text || '').slice(0, 600), p = parseSms_(raw), all = txs_();
    if (!p.amt) throw new Error('ไม่พบจำนวนเงินในข้อความ ตรวจข้อความอีกครั้ง หรือเลือก "กรอกเอง"');
    p.cat = guess_(all, m.id, p);
    p.dup = isDup_(all, smsHash_(m.id, raw), p.stamped) || !!(p.stamped && near_(all.filter((t) => t.src === 'สลิป'), m.id, p.type, [p.amt], p.date, p.time));
    return p;
  },
  save: (m, a) => {
    const t = { type: a.type, amt: Math.round(Number(a.amt) * 100) / 100, party: text_(a.party, 60), note: text_(a.note, 100), date: String(a.date), time: /^\d{2}:\d{2}$/.test(a.time) ? a.time : '00:00', cat: String(a.cat), bank: ['กรุงไทย', 'ธ.ก.ส.', 'เงินสด', 'อื่น ๆ'].indexOf(a.bank) >= 0 ? a.bank : '' };
    if (t.type !== 'in' && t.type !== 'out') throw new Error('เลือกว่าเป็นรายรับหรือรายจ่าย');
    if (!(t.amt > 0 && t.amt < 1e8)) throw new Error('กรอกจำนวนเงินให้มากกว่า 0');
    if (!validDate_(t.date)) throw new Error('เลือกวันที่');
    if (!CATS[t.type].some((c) => c[0] === t.cat)) throw new Error('เลือกประเภทก่อนบันทึก');
    return lock_(() => {
      if (a.id) {
        const old = own_(m, a.id);
        sheet_('t').getRange(old.row, 5, 1, 7).setValues([[t.date, t.time, t.type, t.amt, t.party, t.cat, t.bank]]);
        sheet_('t').getRange(old.row, 13).setValue(DONE);
        if (t.note !== old.note && a.note !== undefined) note_(old.row, t.note);
      } else insert_(m, t, a.raw ? 'วางข้อความ' : 'กรอกเอง', true, a.raw ? mask_(a.raw) : '', a.raw ? smsHash_(m.id, a.raw) : '');
      SpreadsheetApp.flush();
      return data_(m);
    });
  },
  slip: (m, a) => slip_(m, a),
  old: (m) => old_(m),
  family: (m, a) => family_(m, a),
  fgoal: (m, a) => fgoal_(m, year_(a.year)),
  fset: (m, a) => lock_(() => {
    const y = year_(a.year), goal = Number(a.goal), start = Number(a.start) || 0, s = sheet_('b');
    if (!(goal > 0 && goal < 1e9) || start < 0 || start >= 1e9) throw new Error('ใส่เป้าหมายให้มากกว่า 0');
    [['เป้าปี ' + y, goal], ['ตั้งต้นปี ' + y, start]].forEach((x) => {
      const i = rows_('b').findIndex((r) => r[0] === FAMILY && r[1] === x[0]);
      if (i >= 0) s.getRange(i + 2, 3).setValue(x[1]); else add_('b', [FAMILY, x[0], x[1]]);
      SpreadsheetApp.flush();
    });
    return fgoal_(m, y);
  }),
  join: (m, a) => { sheet_('m').getRange(m.row, 11).setValue(a.on ? '1' : ''); SpreadsheetApp.flush(); return fgoal_(m, year_(a.year)); },
  share: (m, a) => {
    if (SHARE.indexOf(a.v) < 0) throw new Error('เลือกระดับการแชร์');
    sheet_('m').getRange(m.row, 10).setValue(a.v); SpreadsheetApp.flush(); m.share = a.v;
    return data_(m);
  },
  photos: () => photos_(),
  photo: (m, a) => photo_(m, a),
  del: (m, a) => lock_(() => { sheet_('t').deleteRow(own_(m, a.id).row); SpreadsheetApp.flush(); return data_(m); }),
  plan: (m, a) => lock_(() => {
    const goal = Math.max(0, Number(a.goal) || 0), year = Math.max(0, Number(a.year) || 0), s = sheet_('b');
    sheet_('m').getRange(m.row, 6, 1, 2).setValues([[goal, year]]);
    const keep = rows_('b').filter((r) => r[0] && String(r[0]) !== m.id);
    CATS.out.forEach((c) => { const v = Number((a.budgets || {})[c[0]]); if (c[0] !== MOVE && v > 0) keep.push([m.id, c[0], v]); });
    const n = s.getLastRow() - 1;
    if (n > 0) s.getRange(2, 1, n, 3).clearContent();
    if (keep.length > s.getMaxRows() - 1) s.insertRowsAfter(s.getMaxRows(), keep.length);
    if (keep.length) s.getRange(2, 1, keep.length, 3).setValues(keep);
    SpreadsheetApp.flush();
    m.goal = goal; m.year = year;
    if (a.income !== undefined) {                              // มาจากหน้าแผนเงิน
      m.inc = Math.max(0, Number(a.income) || 0); m.extra = Math.max(0, Number(a.extra) || 0);
      sheet_('m').getRange(m.row, 8, 1, 2).setValues([[m.inc, m.extra]]);
    }
    return data_(m);
  }),
  pin: (m, a) => {
    if (hash_(m.id + digits_(a.old)) !== m.pin) throw new Error('รหัสเดิมไม่ถูกต้อง');
    if (!/^\d{6}$/.test(a.pin)) throw new Error('รหัสใหม่ต้องเป็นตัวเลข 6 หลัก');
    sheet_('m').getRange(m.row, 4).setValue(hash_(m.id + a.pin));
    return 1;
  }
};
function own_(m, id) {
  const t = txs_().find((x) => x.id === id && x.m === m.id);
  if (!t) throw new Error('ไม่พบรายการนี้ อาจถูกลบไปแล้ว');
  return t;
}
/** ส่งรายการละเอียดตั้งแต่ต้นปีที่แล้ว ก่อนหน้านั้นส่งเป็นยอดรวมรายวันเมื่อเปิดสถิติย้อนหลัง */
function from_(today) { return (Number(today.slice(0, 4)) - 1) + '-01-01'; }
function old_(m) {
  const from = from_(fmt_(new Date(), 'yyyy-MM-dd')), g = {};
  txs_().forEach((t) => {
    if (t.m !== m.id || !t.done || t.cat === MOVE || t.date >= from) return;
    const k = [t.date, t.type, t.cat].join('|');
    g[k] = (g[k] || 0) + t.amt;
  });
  return Object.keys(g).map((k) => { const p = k.split('|'); return { date: p[0], type: p[1], cat: p[2], amt: Math.round(g[k] * 100) / 100, done: true }; });
}

/* ---------- รูปสมาชิกและภาพครอบครัว: แบ่งเก็บในชีต ส่งให้เฉพาะผู้ที่เข้าสู่ระบบ ---------- */
const PART = 45000;
function photos_() {
  const g = {};
  rows_('p').forEach((r) => { if (r[0]) { const x = g[r[0]] = g[r[0]] || { pos: Number(r[1]) || 0, parts: [] }; x.parts[Number(r[2])] = String(r[3]); } });
  Object.keys(g).forEach((k) => { g[k] = { pos: g[k].pos, img: g[k].parts.join('') }; });
  return g;
}
/** รายชื่อหน้าเข้าระบบ แนบรูปเฉพาะคนที่เลือก "แสดงที่หน้าเข้าระบบ" (ตำแหน่ง = 1) */
function public_() {
  let g = {}; try { g = photos_(); } catch (e) { /* ไม่มีรูปก็ยังเข้าระบบได้ */ }
  return members_().map((m) => { const o = { id: m.id, name: m.name, color: m.color }; if (g[m.id] && g[m.id].pos === 1) o.img = g[m.id].img; return o; });
}
function photo_(m, a) {
  const key = a.kind === 'family' ? 'family' : m.id, img = String(a.img || ''), pos = Math.max(0, Math.min(100, Number(a.pos) || 0));
  if (img && !/^\/9j\/[A-Za-z0-9+\/=]{100,450000}$/.test(img)) throw new Error('รูปนี้ใช้ไม่ได้หรือใหญ่เกินไป เลือกรูปอื่น');
  return lock_(() => {
    const s = sheet_('p'), rows = rows_('p');
    for (let i = rows.length - 1; i >= 0; i--) if (String(rows[i][0]) === key) s.deleteRow(i + 2);
    SpreadsheetApp.flush();
    for (let i = 0; i * PART < img.length; i++) add_('p', [key, pos, i, img.slice(i * PART, (i + 1) * PART)]);
    SpreadsheetApp.flush();
    return photos_();
  });
}
function data_(m) {
  const now = new Date(), today = fmt_(now, 'yyyy-MM-dd'), from = from_(today), budgets = {};
  rows_('b').forEach((r) => { if (String(r[0]) === m.id) budgets[r[1]] = Number(r[2]); });
  return {
    me: { id: m.id, name: m.name, color: m.color, goal: m.goal, year: m.year, inc: m.inc, extra: m.extra, share: m.share }, today, from, budgets, cats: CATS, move: MOVE,
    hook: ScriptApp.getService().getUrl() + '?key=' + m.key,
    got: [['SMS', 'SMS กรุงไทย'], [NOTI, 'แอปธนาคาร'], [LINE, 'LINE BAAC Connect']].map((x) => { const g = CacheService.getScriptCache().get('r_' + x[0] + m.id); return Object.assign({ name: x[1] }, g ? JSON.parse(g) : {}); }),
    tx: txs_().filter((t) => t.m === m.id && (t.date >= from || !t.done)).map((t) => ({ id: t.id, date: t.date, time: t.time, type: t.type, amt: t.amt, party: t.party, cat: t.cat, bank: t.bank, src: t.src, done: t.done, raw: t.raw, note: t.note })),
    fam: fgoal_(m, Number(today.slice(0, 4))),
    contest: contest_(today.slice(0, 7))
  };
}

/* ---------- เป้าหมายครอบครัว: ยอดเก็บ = รายรับ - รายจ่าย ของคนที่เลือกร่วม เงินที่โอนให้กันในบ้านหักล้างกันเอง ---------- */
const FAMILY = 'family';
function year_(v) { const y = Number(v), n = Number(fmt_(new Date(), 'yyyy')); if (!(y >= 2020 && y <= n + 1)) throw new Error('ปีไม่ถูกต้อง'); return y; }
function fgoal_(me, y) {
  const all = txs_(), mo = fmt_(new Date(), 'yyyy-MM'), b = rows_('b'), get = (k) => { const r = b.find((x) => x[0] === FAMILY && x[1] === k + y); return r ? Number(r[2]) || 0 : 0; };
  return { year: y, goal: get('เป้าปี '), start: get('ตั้งต้นปี '), members: members_().map((m) => {
    const o = { id: m.id, name: m.name, color: m.color, self: m.id === me.id, join: m.join };
    if (!m.join) return o;
    const net = (p) => Math.round(all.reduce((s, t) => s + (t.m === m.id && t.done && t.cat !== MOVE && t.date.indexOf(p) === 0 ? (t.type === 'in' ? t.amt : t.type === 'out' ? -t.amt : 0) : 0), 0) * 100) / 100;
    o.net = net(y + '-'); o.month = net(mo); o.goal = m.goal;
    return o;
  }) };
}

/* ---------- รายจ่ายทั้งบ้าน: ส่งตามระดับที่เจ้าของเลือกแชร์ ไม่ส่งรายรับของใคร ---------- */
function family_(me, a) {
  const d = ['a', 'b', 'pa', 'pb'].map((k) => String(a[k])), all = txs_().filter((t) => t.done && t.type === 'out' && t.cat !== MOVE);
  if (!d.every(validDate_)) throw new Error('ช่วงวันที่ไม่ถูกต้อง');
  const sum = (l) => l.reduce((o, t) => { o[t.cat] = Math.round(((o[t.cat] || 0) + t.amt) * 100) / 100; return o; }, {});
  return members_().map((m) => {
    const self = m.id === me.id, lv = self ? 'all' : m.share, out = { id: m.id, name: m.name, color: m.color, self, share: m.share };
    if (lv !== 'sum' && lv !== 'all') return out;
    const mine = all.filter((t) => t.m === m.id), now = mine.filter((t) => t.date >= d[0] && t.date <= d[1]);
    out.now = sum(now); out.prev = sum(mine.filter((t) => t.date >= d[2] && t.date <= d[3])); out.n = now.length;
    if (lv === 'all') out.items = now.sort((x, y) => (y.date + y.time).localeCompare(x.date + x.time)).slice(0, 400).map((t) => ({ date: t.date, time: t.time, amt: t.amt, party: t.party, cat: t.cat, note: t.note }));
    return out;
  });
}

/* ---------- การแข่งขัน: ส่งเฉพาะคะแนน ไม่ส่งยอดเงินของคนอื่น ---------- */
function contest_(month) {
  const ms = members_(), all = txs_(), bud = rows_('b');
  const score = (m, mo) => {
    const mine = all.filter((t) => t.m === m.id && t.date.slice(0, 7) === mo), ok = mine.filter((t) => t.done), use = ok.filter((t) => t.cat !== MOVE);
    const b = bud.filter((r) => String(r[0]) === m.id), z = { id: m.id, name: m.name, color: m.color, save: 0, budget: 0, check: 0, total: 0, hasGoal: m.goal > 0, budgets: b.length, kept: 0 };
    if (!ok.length) return z;
    const sum = (f) => use.filter(f).reduce((s, t) => s + t.amt, 0), net = sum((t) => t.type === 'in') - sum((t) => t.type === 'out');
    z.kept = b.filter((r) => sum((t) => t.type === 'out' && t.cat === r[1]) <= Number(r[2])).length;
    z.save = m.goal > 0 ? Math.round(Math.max(0, Math.min(1, net / m.goal)) * 50) : 0;
    z.budget = b.length ? Math.round(z.kept / b.length * 30) : 0;
    z.check = Math.round(ok.length / mine.length * 20);
    z.total = z.save + z.budget + z.check;
    return z;
  };
  const past = [];
  for (let i = 1; i <= 5; i++) {
    const p = month.split('-').map(Number), d = new Date(Date.UTC(p[0], p[1] - 1 - i, 1)), mo = d.toISOString().slice(0, 7);
    const r = ms.map((m) => score(m, mo)), top = Math.max.apply(null, r.map((x) => x.total).concat(0));
    if (top) past.push({ month: mo, score: top, names: r.filter((x) => x.total === top).map((x) => x.name) });
  }
  return { month, rank: ms.map((m) => score(m, month)).sort((a, b) => b.total - a.total), past };
}
