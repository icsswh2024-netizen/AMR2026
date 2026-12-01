/**
 * ระบบประเมินความพึงพอใจ – Siriraj Antimicrobial Stewardship Workshop
 * Backend: Google Apps Script + Google Sheets
 *
 * ข้อมูลทั้งหมดบันทึกลงชีตนี้:
 * https://docs.google.com/spreadsheets/d/1mMjp1RJFEvXO9Q13_GzVBLouWI7KV0Qsz7ZmkXHWmBk/edit
 * (แท็บ "EvaluationResponses" – ใช้โครงสร้างคอลัมน์เดิมที่มีอยู่แล้ว และเพิ่มคอลัมน์ Percentage ต่อท้าย)
 *
 * วิธีใช้: วางไฟล์นี้เป็น Code.gs และ Index.html ในโปรเจกต์ Apps Script
 * → รันฟังก์ชัน setup() หนึ่งครั้ง → Deploy เป็น Web app (Execute as: Me, Access: Anyone)
 * รายละเอียดดูในไฟล์ คู่มือติดตั้ง.md
 */

const SPREADSHEET_ID = '1mMjp1RJFEvXO9Q13_GzVBLouWI7KV0Qsz7ZmkXHWmBk';
const SHEET_NAME = 'EvaluationResponses';
const PROJECT_TITLE = 'การส่งเสริมการใช้ยาต้านจุลชีพอย่างสมเหตุผล (Siriraj Antimicrobial Stewardship Workshop)';
const EVENT_DATE = '2 ธันวาคม พ.ศ. 2569';
const QUESTION_COUNT = 12;

function book_() { return SpreadsheetApp.openById(SPREADSHEET_ID); }

function headers_() {
  // ตรงกับหัวตารางเดิมในแท็บ EvaluationResponses (A–V) + Percentage (W)
  const head = ['Timestamp', 'Role', 'Department'];
  for (let i = 1; i <= QUESTION_COUNT; i++) head.push('Q' + i);
  return head.concat(['TotalScore', 'MaxScore', 'AverageScore', 'Interpretation', 'Suggestion', 'ProjectTitle', 'EventDate', 'Percentage']);
}

const QUESTIONS = [
  'การถ่ายทอดความรู้ของวิทยากรโดยภาพรวมมีความชัดเจน',
  'เนื้อหาโดยภาพรวม ทันสมัย ครอบคลุม และเหมาะสมกับผู้เข้าอบรม',
  'ความรู้สามารถนำไปใช้ปฏิบัติได้จริง',
  'สื่อที่ใช้ในการถ่ายทอดความรู้ เข้าใจง่าย ชัดเจน',
  'ความสามารถการตอบข้อซักถามในการฝึกอบรม',
  'วิธีการและรูปแบบกิจกรรมที่ใช้ในการฝึกอบรม',
  'ระยะเวลาในการอบรมเหมาะสม',
  'สถานที่และบรรยากาศในการอบรม',
  'อาหารและเครื่องดื่มเหมาะสม',
  'ท่านมีส่วนร่วมในกิจกรรมการฝึกอบรม',
  'ท่านสามารถนำความรู้และทักษะที่ได้รับจากการฝึกอบรมไปใช้ได้จริง',
  'ท่านมีความพึงพอใจต่อภาพรวมในการอบรมครั้งนี้'
];

/**
 * เปิดแท็บเก็บข้อมูล และสร้าง/ซ่อมหัวตารางให้อัตโนมัติทุกครั้งที่มีการบันทึก
 * - ไม่มีแท็บ → สร้างแท็บใหม่พร้อมหัวตาราง
 * - มีแท็บแต่หัวตารางว่างหรือขาดบางคอลัมน์ → เติมเฉพาะช่องที่ว่าง (ไม่ทับข้อมูลเดิม)
 */
function sheet_() {
  const ss = book_();
  const head = headers_();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getMaxColumns() < head.length) sh.insertColumnsAfter(sh.getMaxColumns(), head.length - sh.getMaxColumns());

  const range = sh.getRange(1, 1, 1, head.length);
  const current = range.getValues()[0];
  let changed = false;
  const next = current.map((v, i) => { if (v === '' || v === null) { changed = true; return head[i]; } return v; });
  if (changed) {
    range.setValues([next]);
    range.setFontWeight('bold').setBackground('#003876').setFontColor('#ffffff')
         .setHorizontalAlignment('center').setVerticalAlignment('middle');
    sh.setFrozenRows(1);
    sh.setRowHeight(1, 32);
    // หมายเหตุบนหัวคอลัมน์ Q1–Q12 บอกข้อความคำถาม
    sh.getRange(1, 4, 1, QUESTION_COUNT).setNotes([QUESTIONS.map((q, i) => 'ข้อ ' + (i + 1) + ': ' + q)]);
    sh.setColumnWidth(1, 140); sh.setColumnWidth(2, 150); sh.setColumnWidth(3, 190);
    sh.setColumnWidths(4, QUESTION_COUNT, 44);
    legend_(ss);
  }
  if (!ss.getSheetByName(SUMMARY_NAME)) summary_(ss);
  return sh;
}

/**
 * แท็บ "สรุปผล" – ตารางสรุปด้วยสูตร + กราฟ อัปเดตเองทุกครั้งที่มีแถวใหม่
 * (สร้างครั้งเดียว ถ้าลบแท็บทิ้ง ระบบจะสร้างใหม่ให้ในการบันทึกครั้งถัดไป)
 */
const SUMMARY_NAME = 'สรุปผล';
const DIMENSIONS = [
  ['ด้านวิทยากร', [1, 5]],
  ['ด้านเนื้อหาและการนำไปใช้', [2, 3, 11]],
  ['ด้านสื่อและรูปแบบกิจกรรม', [4, 6, 10]],
  ['ด้านการจัดการ สถานที่ อาหาร', [7, 8, 9]],
  ['ความพึงพอใจภาพรวม', [12]]
];
function col_(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
function summary_(ss) {
  const sh = ss.insertSheet(SUMMARY_NAME, 0);
  const D = "'" + SHEET_NAME + "'!";
  const qCol = i => col_(3 + i);                     // Q1 = D … Q12 = O
  const level = c => '=IF(' + c + '="","",IFS(' + c + '>=4.5,"มากที่สุด",' + c + '>=3.5,"มาก",' + c + '>=2.5,"ปานกลาง",' + c + '>=1.5,"น้อย",TRUE,"น้อยที่สุด"))';
  const navy = '#003876';

  sh.getRange('A1').setValue('สรุปผลการประเมินความพึงพอใจ – ' + PROJECT_TITLE).setFontSize(14).setFontWeight('bold').setFontColor(navy);
  sh.getRange('A2').setValue(EVENT_DATE + ' · อัปเดตอัตโนมัติจากแท็บ ' + SHEET_NAME).setFontColor('#5b6b7e');

  // ภาพรวม
  sh.getRange('A4:B8').setValues([
    ['ภาพรวม', ''],
    ['จำนวนผู้ตอบ (คน)', '=COUNTA(' + D + 'B2:B)'],
    ['คะแนนเฉลี่ยรวม (เต็ม 5)', '=IFERROR(ROUND(AVERAGE(' + D + 'D2:O),2),"")'],
    ['ร้อยละความพึงพอใจ', '=IFERROR(B6/5,"")'],
    ['ระดับความพึงพอใจ', level('B6')]
  ]);
  sh.getRange('B7').setNumberFormat('0.0%');

  // รายข้อ
  const top = 10;
  const head = ['ข้อ', 'รายการประเมิน', 'ด้าน', 'มากที่สุด (5)', 'มาก (4)', 'ปานกลาง (3)', 'น้อย (2)', 'น้อยที่สุด (1)', 'ค่าเฉลี่ย', 'S.D.', 'ร้อยละ', 'แปลผล'];
  sh.getRange(top, 1, 1, head.length).setValues([head]);
  const dimOf = q => DIMENSIONS.filter(d => d[1].indexOf(q) >= 0)[0][0];
  const rows = QUESTIONS.map((t, i) => {
    const r = top + 1 + i, c = D + qCol(i + 1) + '2:' + qCol(i + 1);
    return [i + 1, t, dimOf(i + 1),
      '=COUNTIF(' + c + ',5)', '=COUNTIF(' + c + ',4)', '=COUNTIF(' + c + ',3)', '=COUNTIF(' + c + ',2)', '=COUNTIF(' + c + ',1)',
      '=IFERROR(ROUND(AVERAGE(' + c + '),2),"")', '=IFERROR(ROUND(STDEV(' + c + '),2),"")', '=IFERROR(I' + r + '/5,"")', level('I' + r)];
  });
  sh.getRange(top + 1, 1, rows.length, head.length).setValues(rows);
  sh.getRange(top + 1, 11, rows.length, 1).setNumberFormat('0.0%');

  // รายด้าน
  const dTop = top + QUESTION_COUNT + 3;
  sh.getRange(dTop, 1, 1, 5).setValues([['ด้าน', 'ข้อที่รวม', 'ค่าเฉลี่ย', 'ร้อยละ', 'แปลผล']]);
  sh.getRange(dTop + 1, 1, DIMENSIONS.length, 5).setValues(DIMENSIONS.map((d, k) => {
    const r = dTop + 1 + k;
    const cells = d[1].map(q => D + qCol(q) + '2:' + qCol(q)).join(',');
    return [d[0], d[1].join(', '), '=IFERROR(ROUND(AVERAGE(' + cells + '),2),"")', '=IFERROR(C' + r + '/5,"")', level('C' + r)];
  }));
  sh.getRange(dTop + 1, 4, DIMENSIONS.length, 1).setNumberFormat('0.0%');

  // จำแนกตามวิชาชีพ / หน่วยงาน (AverageScore อยู่คอลัมน์ R)
  const gTop = dTop + DIMENSIONS.length + 3;
  sh.getRange(gTop - 1, 1).setValue('จำแนกตามวิชาชีพ');
  sh.getRange(gTop - 1, 5).setValue('จำแนกตามโรงพยาบาล / หน่วยงาน');
  sh.getRange(gTop, 1).setFormula('=IFERROR(QUERY(' + D + 'B2:R,"select B, count(B), avg(R) where B <> \'\' group by B order by count(B) desc label B \'วิชาชีพ\', count(B) \'จำนวน (คน)\', avg(R) \'คะแนนเฉลี่ย\'",0),"ยังไม่มีข้อมูล")');
  sh.getRange(gTop, 5).setFormula('=IFERROR(QUERY(' + D + 'C2:R,"select C, count(C), avg(R) where C <> \'\' group by C order by count(C) desc label C \'หน่วยงาน\', count(C) \'จำนวน (คน)\', avg(R) \'คะแนนเฉลี่ย\'",0),"ยังไม่มีข้อมูล")');
  sh.getRange(gTop, 3, 40, 1).setNumberFormat('0.00');
  sh.getRange(gTop, 7, 40, 1).setNumberFormat('0.00');

  // รูปแบบ
  [sh.getRange('A4:B4'), sh.getRange(top, 1, 1, head.length), sh.getRange(dTop, 1, 1, 5), sh.getRange(gTop - 1, 1, 1, 3), sh.getRange(gTop - 1, 5, 1, 3)]
    .forEach(r => r.setFontWeight('bold').setBackground(navy).setFontColor('#ffffff'));
  sh.getRange(top + 1, 1, QUESTION_COUNT, head.length).applyRowBanding(SpreadsheetApp.BandingTheme.BLUE, false, false);
  sh.setColumnWidth(1, 190); sh.setColumnWidth(2, 380); sh.setColumnWidth(3, 200);
  sh.setColumnWidths(4, 9, 90);
  sh.setFrozenRows(2);

  // กราฟ
  sh.insertChart(sh.newChart().asBarChart()
    .addRange(sh.getRange(top, 1, QUESTION_COUNT + 1, 1)).addRange(sh.getRange(top, 9, QUESTION_COUNT + 1, 1))
    .setNumHeaders(1).setOption('title', 'คะแนนเฉลี่ยรายข้อ (เต็ม 5)').setOption('legend', { position: 'none' })
    .setOption('colors', ['#1f63c4']).setOption('hAxis', { minValue: 0, maxValue: 5 })
    .setPosition(2, 14, 0, 0).setOption('width', 560).setOption('height', 420).build());
  sh.insertChart(sh.newChart().asColumnChart()
    .addRange(sh.getRange(dTop, 1, DIMENSIONS.length + 1, 1)).addRange(sh.getRange(dTop, 3, DIMENSIONS.length + 1, 1))
    .setNumHeaders(1).setOption('title', 'คะแนนเฉลี่ยรายด้าน').setOption('legend', { position: 'none' })
    .setOption('colors', ['#0d9488']).setOption('vAxis', { minValue: 0, maxValue: 5 })
    .setPosition(24, 14, 0, 0).setOption('width', 560).setOption('height', 320).build());
}

/** แท็บ "คำอธิบายคอลัมน์" แสดงว่า Q1–Q12 คือคำถามข้อใด (สร้างครั้งเดียว) */
function legend_(ss) {
  const name = 'คำอธิบายคอลัมน์';
  if (ss.getSheetByName(name)) return;
  const sh = ss.insertSheet(name);
  const rows = [['คอลัมน์', 'ความหมาย']]
    .concat(QUESTIONS.map((q, i) => ['Q' + (i + 1), 'ข้อ ' + (i + 1) + ' ' + q + ' (1–5)']))
    .concat([['TotalScore', 'คะแนนรวม (เต็ม 60)'], ['AverageScore', 'คะแนนเฉลี่ย (เต็ม 5)'], ['Percentage', 'ร้อยละความพึงพอใจ'],
             ['Interpretation', 'ระดับ: ≥4.50 มากที่สุด, ≥3.50 มาก, ≥2.50 ปานกลาง, ≥1.50 น้อย, ต่ำกว่านั้น น้อยที่สุด']]);
  sh.getRange(1, 1, rows.length, 2).setValues(rows);
  sh.getRange(1, 1, 1, 2).setFontWeight('bold').setBackground('#003876').setFontColor('#ffffff');
  sh.setColumnWidth(1, 120); sh.setColumnWidth(2, 520); sh.setFrozenRows(1);
}

/** (ไม่บังคับ) รันเพื่อสร้างหัวตารางล่วงหน้า และเปลี่ยนรหัส Admin */
function setup() {
  sheet_();
  const ss = book_();
  if (!ss.getSheetByName(SUMMARY_NAME)) summary_(ss);
  // เปลี่ยนชื่อผู้ใช้/รหัสผ่านได้ที่นี่ แล้วรัน setup() ใหม่ (ไม่ถูกส่งไปที่หน้าเว็บ)
  PropertiesService.getScriptProperties().setProperties({ ADMIN_USER: 'icn', ADMIN_PASSWORD: '10725' });
  Logger.log('พร้อมใช้งาน: ' + book_().getUrl());
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('แบบประเมินความพึงพอใจ – Siriraj AMS Workshop')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** สำหรับกรณีวางหน้าเว็บไว้ที่อื่น (ตั้งค่า GAS_URL ใน Index.html) */
function doPost(e) {
  let out;
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.action === 'submit') out = { ok: true, data: submitResponse(body.data) };
    else if (body.action === 'dashboard') out = { ok: true, data: getDashboard(body.user, body.password) };
    else throw new Error('คำสั่งไม่ถูกต้อง');
  } catch (err) {
    out = { ok: false, error: err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function clean_(s, max) {
  return String(s == null ? '' : s).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max);
}

function level_(a) {
  return a >= 4.5 ? 'มากที่สุด' : a >= 3.5 ? 'มาก' : a >= 2.5 ? 'ปานกลาง' : a >= 1.5 ? 'น้อย' : 'น้อยที่สุด';
}

/** บันทึกคำตอบ 1 ชุด */
function submitResponse(data) {
  const role = clean_(data && data.role, 120);
  const dept = clean_(data && data.department, 160);
  const sugg = clean_(data && data.suggestion, 2000);
  if (!role || !dept) throw new Error('กรุณาระบุวิชาชีพและหน่วยงาน');
  const scores = [];
  for (let i = 1; i <= QUESTION_COUNT; i++) {
    const v = Number(data.scores && data.scores[i]);
    if (!(v >= 1 && v <= 5 && Math.round(v) === v)) throw new Error('คะแนนข้อ ' + i + ' ไม่ถูกต้อง');
    scores.push(v);
  }
  const total = scores.reduce((a, b) => a + b, 0);
  const avg = Math.round((total / QUESTION_COUNT) * 100) / 100;
  const pct = Math.round((total / (QUESTION_COUNT * 5)) * 1000) / 10;
  const safe = s => (/^[=+\-@]/.test(s) ? "'" + s : s); // กันข้อความถูกตีความเป็นสูตร

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    sheet_().appendRow([new Date(), safe(role), safe(dept)].concat(scores,
      [total, QUESTION_COUNT * 5, avg, level_(avg), safe(sugg), PROJECT_TITLE, EVENT_DATE, pct]));
  } finally {
    lock.releaseLock();
  }
  return { total: total, avg: avg, pct: pct };
}

/** ข้อมูลทั้งหมดสำหรับ Admin – ตรวจรหัสผ่านฝั่งเซิร์ฟเวอร์ */
function getDashboard(user, password) {
  const p = PropertiesService.getScriptProperties();
  const U = p.getProperty('ADMIN_USER') || 'icn', P = p.getProperty('ADMIN_PASSWORD') || '10725';
  if (String(user).trim() !== U || String(password).trim() !== P) {
    Utilities.sleep(800);
    throw new Error('ชื่อผู้ใช้งานหรือรหัสผ่านไม่ถูกต้อง');
  }
  const sh = sheet_();
  const width = headers_().length;
  const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, width).getValues() : [];
  const tz = Session.getScriptTimeZone();
  return {
    sheetUrl: book_().getUrl(),
    appUrl: ScriptApp.getService().getUrl(),
    responses: rows.filter(r => r[1] !== '').map(r => {
      const scores = {};
      // r[0] Timestamp, r[1] Role, r[2] Department, r[3..14] Q1–Q12
      for (let i = 1; i <= QUESTION_COUNT; i++) scores[i] = Number(r[2 + i]);
      return {
        timestamp: r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'dd/MM/yyyy HH:mm') : String(r[0]),
        role: String(r[1]),
        department: String(r[2]),
        scores: scores,
        suggestion: String(r[3 + QUESTION_COUNT + 4] || '')
      };
    })
  };
}
