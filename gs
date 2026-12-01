/**
 * ระบบประเมินความพึงพอใจ – Siriraj Antimicrobial Stewardship Workshop
 * Backend: Google Apps Script + Google Sheets
 *
 * ข้อมูลทั้งหมดบันทึกลงชีตนี้:
 * https://docs.google.com/spreadsheets/d/1mMjp1RJFEvXO9Q13_GzVBLouWI7KV0Qsz7ZmkXHWmBk/edit
 * (แท็บ "EvaluationResponses" – ใช้โครงสร้างคอลัมน์เดิมที่มีอยู่แล้ว และเพิ่มคอลัมน์ Percentage ต่อท้าย)
 *
 * ไฟล์เดียวจบ: วางทั้งไฟล์นี้แทนโค้ดเดิมใน Apps Script (ไม่ต้องมีไฟล์ HTML แยก)
 * → บันทึก → รัน setup() หนึ่งครั้ง → Deploy เวอร์ชันใหม่ (Execute as: Me, Access: Anyone)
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
  // หน้าเว็บทั้งหมดฝังอยู่ในไฟล์นี้ (PAGE_HTML ด้านล่างสุด) ไม่ต้องมีไฟล์ Index.html แยก
  return HtmlService.createHtmlOutput(PAGE_HTML)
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

/* ================= หน้าเว็บ (แบบประเมิน + Admin Dashboard) ================= */
const PAGE_HTML = [
  "<!DOCTYPE html>",
  "<html lang=\"th\">",
  "<head>",
  "<meta charset=\"UTF-8\">",
  "<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">",
  "<meta name=\"claude:viewport-fit-sides\" content=\"cover\">",
  "<title>แบบประเมิน AMS Workshop</title>",
  "<link href=\"https://fonts.googleapis.com/css2?family=Prompt:wght@500;600;700&family=Sarabun:wght@400;500;600;700&display=swap\" rel=\"stylesheet\">",
  "<script src=\"https://cdnjs.cloudflare.com/ajax/libs/qrcodejs/1.0.0/qrcode.min.js\"></script>",
  "<style>",
  "/* VOICE work – แบบประเมินทางการของคณะแพทย์ ใช้งานบนมือถือในห้องประชุม",
  "   IDEA แบบฟอร์มประเมินกระดาษของโรงพยาบาล: ตาราง 5 ระดับ ช่อง รวม/เฉลี่ย ท้ายตาราง",
  "   PICTURE ตาราง 12 ข้อที่กดได้ คือหัวใจของหน้า + แถบคะแนนสดติดล่างจอ",
  "   COLOUR ขาว, น้ำเงินศิริราช #003876, เขียวการแพทย์ #0d9488, ทองเฉพาะความคืบหน้า",
  "   TYPE Prompt (หัวเรื่อง) + Sarabun (เนื้อความ)",
  "   LAYOUT แถบงานสีน้ำเงินด้านบน แล้วส่วน 1–3 เป็นคอลัมน์เดียว 860px; มือถือเรียงลงตามลำดับ */",
  ":root{color-scheme:light dark;",
  "--bg:light-dark(#f3f6fa,#0b1420);--card:light-dark(#fff,#111d2b);--ink:light-dark(#0f1b2a,#e7edf5);--mute:light-dark(#5b6b7e,#9fb0c3);",
  "--line:light-dark(#dfe6ee,#24364a);--blue:light-dark(#003876,#8fb8ff);--blueFill:#003876;--teal:light-dark(#0d8a7e,#4fd1c0);",
  "--gold:#f5b400;--soft:light-dark(#eaf1fa,#16283d);--warn:light-dark(#fff2f2,#3a1a1d);--red:light-dark(#c62828,#ff8a80)}",
  ":root[data-theme=light]{color-scheme:light}:root[data-theme=dark]{color-scheme:dark}",
  "*{box-sizing:border-box;min-width:0}",
  "html,body{margin:0}",
  "body{background:var(--bg);color:var(--ink);font:16px/1.6 Sarabun,\"Noto Sans Thai\",system-ui,sans-serif;overflow-x:clip;padding-bottom:96px}",
  "h1,h2,h3,h4{font-family:Prompt,Sarabun,sans-serif;line-height:1.25;margin:0}",
  "button,input,select,textarea{font:inherit;color:inherit}",
  ".wrap{max-width:860px;margin:0 auto;padding-left:max(4vw,16px,env(safe-area-inset-left,0px));padding-right:max(4vw,16px,env(safe-area-inset-right,0px))}",
  "body{background-image:radial-gradient(light-dark(#cbd5e1,#1e3148) 1px,transparent 1px);background-size:24px 24px}",
  ".top{background:linear-gradient(90deg,#003876,#004b93 55%,#0d9488);color:#fff;position:sticky;top:0;z-index:20;box-shadow:0 4px 14px rgba(0,40,90,.18)}",
  ".top .wrap{display:flex;align-items:center;justify-content:space-between;gap:12px;padding-block:12px}",
  ".top small{display:block;font-size:13px;color:#d6e4f5;line-height:1.35}",
  ".top b{display:block;font-family:Prompt;font-weight:600;font-size:16px;line-height:1.35}",
  ".ghost,.adm{display:inline-flex;align-items:center;gap:8px;background:rgba(255,255,255,.14);border:1px solid rgba(255,255,255,.3);color:#fff;border-radius:12px;padding:9px 16px;font:500 15px Prompt;cursor:pointer;white-space:nowrap}",
  ".ghost:hover,.adm:hover{background:rgba(255,255,255,.24)}",
  ".adm svg{color:#fcd34d}",
  ".bar{height:5px;background:rgba(0,20,60,.35)}.bar i{display:block;height:100%;width:0;background:#fbbf24;transition:width .3s}",
  ".event{position:relative;margin-top:24px;background:var(--card);border:1px solid var(--line);border-radius:18px;box-shadow:0 6px 20px rgba(0,40,90,.08)}",
  ".event .band{position:relative;overflow:hidden;background:linear-gradient(90deg,#003876,#0056b3);color:#fff;padding:24px 26px;border-radius:18px 18px 0 0}",
  ".event .deco{position:absolute;right:-18px;bottom:-30px;width:150px;opacity:.13;pointer-events:none}",
  ".tag{display:inline-block;background:#fbbf24;color:#003876;font:600 13px Prompt;padding:4px 14px;border-radius:99px;box-shadow:0 1px 3px rgba(0,0,0,.15)}",
  ".event h1{position:relative;font-size:clamp(24px,3.6vw,30px);font-weight:700;margin:14px 0 6px;line-height:1.3}",
  ".event .en{position:relative;margin:0 0 12px;color:#dbe8f7;font-weight:500;font-size:16px}",
  ".event .by{position:relative;margin:0;display:flex;align-items:center;gap:8px;color:#c9dcf3;font-size:15px}",
  ".meta{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,280px),1fr));gap:16px 28px;padding:20px 26px;background:light-dark(#f8fafc,#0f1a27);border-top:1px solid var(--line)}",
  ".meta>div{display:flex;gap:14px;align-items:flex-start}",
  ".meta .ic2{flex:none;width:40px;height:40px;border-radius:12px;display:grid;place-items:center;margin-top:2px}",
  ".meta .ic2.b{background:light-dark(#dbeafe,#16304f);color:light-dark(#003876,#8fb8ff)}",
  ".meta .ic2.t{background:light-dark(#ccfbf1,#0f3633);color:light-dark(#0d9488,#4fd1c0)}",
  ".meta span{display:block;font-size:13px;color:var(--mute)}",
  ".meta strong{display:block;font-family:Prompt;font-weight:600;font-size:16px;color:var(--ink);line-height:1.4}",
  ".meta em{display:block;font-style:normal;color:var(--mute);font-size:15px}",
  ".howto{display:flex;gap:10px;align-items:flex-start;padding:16px 26px 30px;background:light-dark(#fffbeb,#2a2410);border-top:1px solid light-dark(#fde68a,#4a3f16);border-radius:0 0 18px 18px;color:light-dark(#78350f,#fcd9a0);font-size:15px}",
  ".howto .ii{flex:none;width:20px;height:20px;border-radius:50%;background:#d97706;color:#fff;display:grid;place-items:center;font:700 13px Prompt;margin-top:2px}",
  ".down{position:absolute;left:50%;bottom:-22px;transform:translateX(-50%);width:44px;height:44px;border-radius:50%;background:var(--card);border:1px solid var(--line);box-shadow:0 4px 12px rgba(0,40,90,.15);display:grid;place-items:center;cursor:pointer;color:var(--ink)}",
  ".down:hover{transform:translateX(-50%) translateY(2px)}",
  "main.wrap{padding-top:16px}",
  "@media(max-width:620px){.top small{font-size:12px}.top b{font-size:15px}.adm span{display:none}.event .band,.meta,.howto{padding-left:18px;padding-right:18px}.event .deco{width:110px}}",
  ".grp+.grp{margin-top:20px}",
  "[hidden]{display:none!important}",
  ".othRow{display:flex;gap:6px}",
  ".othRow input{border:2px solid var(--blueFill)!important;background:var(--card)!important}",
  ".back{flex:none;width:46px;border-radius:12px;border:1px solid var(--line);background:var(--soft);color:var(--blue);cursor:pointer;display:grid;place-items:center}",
  ".back:hover{border-color:var(--blue)}",
  "select{appearance:none;-webkit-appearance:none;padding-right:40px;cursor:pointer;background-image:url(\"data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='12' height='12' viewBox='0 0 24 24' fill='none' stroke='%235b6b7e' stroke-width='3' stroke-linecap='round'%3E%3Cpath d='M6 9l6 6 6-6'/%3E%3C/svg%3E\");background-repeat:no-repeat;background-position:right 14px center}",
  ".grp.miss select,.grp.miss .othRow input{border-color:var(--red)!important;box-shadow:0 0 0 3px color-mix(in srgb,var(--red) 20%,transparent)}",
  ".pills{display:flex;flex-wrap:wrap;gap:8px}",
  ".pgh{flex-basis:100%;font-size:14px;font-weight:600;color:var(--mute);margin:8px 0 -2px;display:flex;align-items:center;gap:10px}",
  ".pgh::after{content:\"\";flex:1;height:1px;background:var(--line)}",
  ".pgh:first-child{margin-top:0}",
  ".pill{position:relative}",
  ".pill input[type=radio]{position:absolute;opacity:0;pointer-events:none}",
  ".pill>label,.pill.oth{display:flex;align-items:center;gap:8px;min-height:44px;padding:8px 16px;border:1.5px solid var(--line);border-radius:99px;background:var(--card);cursor:pointer;font-weight:500;transition:all .15s}",
  ".pill>label:hover,.pill.oth:hover{border-color:var(--blue)}",
  ".pill input:checked+label{background:var(--blueFill);border-color:var(--blueFill);color:#fff}",
  ".pill input:checked+label::before{content:\"✓\";font-weight:700}",
  ".pill input:focus-visible+label{outline:2px solid var(--gold);outline-offset:2px}",
  ".pill.oth{padding:4px 6px 4px 16px;flex:1 1 260px;cursor:text}",
  ".pill.oth span{color:var(--mute);white-space:nowrap;font-size:15px}",
  ".pill.oth input[type=text]{border:0;background:transparent;padding:8px 8px;outline:0;flex:1;min-width:0}",
  ".pill.oth input[type=text]:focus{outline:0;background:transparent}",
  ".pill.oth.on{border-color:var(--blueFill);box-shadow:0 0 0 3px color-mix(in srgb,var(--blue) 22%,transparent);background:var(--card)}",
  ".pill.oth.on span{color:var(--blue);font-weight:600}",
  ".grp.miss .pills{outline:2px dashed var(--red);outline-offset:6px;border-radius:12px}",
  ".rate input[value=\"5\"]:checked+label{background:#0b7a5e;border-color:#0b7a5e}",
  ".rate input[value=\"4\"]:checked+label{background:#1f63c4;border-color:#1f63c4}",
  ".rate input[value=\"3\"]:checked+label{background:#f0a500;border-color:#f0a500;color:#2b1d00}",
  ".rate input[value=\"3\"]:checked+label small{color:#4a3500}",
  ".rate input[value=\"2\"]:checked+label{background:#e2620f;border-color:#e2620f}",
  ".rate input[value=\"1\"]:checked+label{background:#c62828;border-color:#c62828}",
  ".q.done p span{background:var(--teal);color:#fff}",
  ".q{position:relative;--zeb:var(--card)}",
  ".q:nth-child(odd){--zeb:light-dark(#ffffff,#111d2b)}",
  ".q:nth-child(even){--zeb:light-dark(#eef5fc,#132539)}",
  ".q{background:var(--zeb)}",
  ".q::before{content:\"\";position:absolute;left:0;top:0;bottom:0;width:4px;background:transparent;transition:background .2s}",
  ".q:nth-child(even)::before{background:light-dark(#c9dcf2,#24466b)}",
  ".q:hover{background:light-dark(#e3eefa,#18304a)}",
  ".q.done::before{background:var(--teal)}",
  ".q.miss{background:var(--warn)}",
  ".q.miss::before{background:var(--red)}",
  ".card{box-shadow:0 1px 2px rgba(0,40,90,.04),0 8px 24px rgba(0,40,90,.05)}",
  ".demo{background:#fff4cc;color:#4a3700;font-size:15px;padding:12px 16px;text-align:center;border-bottom:1px solid #f1d27a}",
  ".demo a{display:inline-block;margin:6px 0 0 8px;background:#003876;color:#fff;text-decoration:none;font:600 15px Prompt,sans-serif;padding:8px 18px;border-radius:10px}",
  ".card{background:var(--card);border:1px solid var(--line);border-radius:18px;margin-top:18px;overflow:hidden}",
  ".card>header{display:flex;align-items:center;justify-content:space-between;gap:10px;flex-wrap:wrap;padding:16px 20px;border-bottom:1px solid var(--line)}",
  ".card h2{font-size:18px;font-weight:600;display:flex;align-items:center;gap:10px}",
  ".num{display:inline-grid;place-items:center;width:28px;height:28px;border-radius:8px;background:var(--blueFill);color:#fff;font-size:14px;flex:none}",
  ".body{padding:18px 20px}",
  ".fields{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,300px),1fr));gap:16px}",
  "label.l{display:block;font-weight:600;margin-bottom:6px}label.l em{color:var(--red);font-style:normal}",
  "select,input[type=text],input[type=password],textarea{width:100%;border:1px solid var(--line);background:var(--bg);border-radius:12px;padding:11px 13px;font-size:16px}",
  "select:focus,input:focus,textarea:focus{outline:2px solid color-mix(in srgb,var(--blue) 45%,transparent);border-color:var(--blue);background:var(--card)}",
  ".other{margin-top:8px}",
  ".chip{font-size:13px;font-weight:600;background:var(--soft);color:var(--blue);padding:4px 12px;border-radius:99px}",
  ".scale{display:none}",
  ".q{display:grid;gap:10px;padding:14px 20px;border-top:1px solid var(--line);scroll-margin:120px;transition:background .2s}",
  ".q:first-of-type{border-top:0}",
  ".q.miss{background:var(--warn)}",
  ".q p{margin:0;display:flex;gap:10px;font-weight:500}",
  ".q p span{flex:none;display:inline-grid;place-items:center;width:26px;height:26px;border-radius:50%;background:var(--soft);color:var(--blue);font:600 13px Prompt}",
  ".rate{display:grid;grid-template-columns:repeat(5,minmax(0,1fr));gap:6px;border:0;margin:0;padding:0}",
  ".rate input{position:absolute;opacity:0;pointer-events:none}",
  ".rate label{display:grid;place-items:center;min-height:52px;border:1px solid var(--line);border-radius:12px;cursor:pointer;text-align:center;line-height:1.15;padding:4px 2px;background:var(--card);transition:all .15s}",
  ".rate label b{font:600 17px Prompt}.rate label small{font-size:13px;color:var(--mute)}",
  ".rate label:hover{border-color:var(--blue)}",
  ".rate input:checked+label{background:var(--blueFill);border-color:var(--blueFill);color:#fff}",
  ".rate input:checked+label small{color:#cfe0f5}",
  ".rate input:focus-visible+label{outline:2px solid var(--gold);outline-offset:2px}",
  "@media(min-width:760px){",
  " .scale{display:grid;grid-template-columns:1fr 330px;gap:16px;padding:10px 20px;background:var(--soft);font-size:13px;font-weight:600;color:var(--mute)}",
  " .scale div{display:grid;grid-template-columns:repeat(5,1fr);text-align:center;gap:6px}",
  " .q{grid-template-columns:1fr 330px;align-items:center;gap:16px}",
  " .rate label{min-height:44px}.rate label small{display:none}}",
  ".sum{display:flex;justify-content:space-between;align-items:center;gap:12px;flex-wrap:wrap;padding:14px 20px;background:var(--soft);border-top:1px solid var(--line)}",
  ".sum .k{display:flex;gap:24px}.sum .k div{text-align:right}",
  ".sum .k span{display:block;font-size:13px;color:var(--mute)}.sum .k strong{font:700 22px Prompt;color:var(--blue)}",
  ".sum .k strong.t{color:var(--teal)}",
  ".sum .k strong.p{color:light-dark(#4f46e5,#a5b4fc)}",
  ".sum .k{flex-wrap:wrap;row-gap:8px}",
  ".actions{display:flex;justify-content:flex-end;gap:10px;flex-wrap:wrap;margin:20px 0 8px}",
  ".btn{border:0;border-radius:12px;padding:13px 22px;font-weight:600;cursor:pointer;font-family:Prompt}",
  ".btn.primary{background:var(--blueFill);color:#fff;font-size:17px}.btn.primary:hover{background:#00285a}",
  ".btn.primary:disabled{opacity:.6;cursor:wait}",
  ".btn.line{background:var(--card);border:1px solid var(--line);color:var(--mute)}",
  ".dock{position:fixed;left:0;right:0;bottom:0;z-index:15;background:var(--card);border-top:1px solid var(--line);box-shadow:0 -4px 16px rgba(0,30,60,.08);padding-bottom:env(safe-area-inset-bottom,0px)}",
  ".dock .wrap{display:flex;align-items:center;gap:14px;padding-block:10px}",
  ".dock .p{flex:1;font-size:14px;color:var(--mute)}.dock .p b{color:var(--ink)}",
  ".dock .track{height:6px;border-radius:9px;background:var(--line);margin-top:4px;overflow:hidden}.dock .track i{display:block;height:100%;width:0;background:var(--teal);transition:width .3s}",
  ".dock .avg{font:700 20px Prompt;color:var(--teal);white-space:nowrap}",
  "footer{text-align:center;font-size:13px;color:var(--mute);padding:24px 16px}",
  ".ov{position:fixed;inset:0;z-index:50;background:rgba(5,15,30,.6);display:grid;place-items:center;padding:16px}",
  ".ov[hidden]{display:none!important}",
  ".box{background:var(--card);border-radius:20px;width:100%;max-width:420px;padding:24px;text-align:center}",
  ".box h3{font-size:20px;margin:10px 0 6px}.box p{color:var(--mute);margin:0 0 18px}",
  ".ic{width:56px;height:56px;border-radius:50%;display:grid;place-items:center;margin:0 auto;font:700 26px Prompt}",
  ".ic.ok{background:#d9f5ec;color:#047857}.ic.warn{background:#fff1d0;color:#a15c00}.ic.q{background:var(--soft);color:var(--blue)}",
  ".box .row{display:flex;gap:10px;justify-content:center}.box .row .btn{flex:1}",
  ".cd{font-size:14px!important;margin:0 0 12px!important}",
  ".endv{position:fixed;inset:0;z-index:60;background:linear-gradient(135deg,#003876,#0b5a8f 60%,#0d7f86);display:grid;place-items:center;padding:16px}",
  ".endv[hidden]{display:none!important}",
  ".endv .box{max-width:440px}",
  ".again{margin-top:6px;background:none;border:0;color:var(--mute);text-decoration:underline;cursor:pointer;font-size:14px}",
  ".res{background:var(--bg);border-radius:14px;padding:12px 16px;margin-bottom:18px;text-align:left}",
  ".res div{display:flex;justify-content:space-between;padding:4px 0}",
  ".login{text-align:left}.login label{display:block;font-size:14px;font-weight:600;margin:12px 0 4px}",
  ".err{color:var(--red);font-size:14px;margin-top:10px}",
  ".dash{position:fixed;inset:0;z-index:40;background:var(--bg);overflow-y:auto}",
  ".dash>.head{background:#00264f;color:#fff;position:sticky;top:0;z-index:2}",
  ".dash>.head .wrap{max-width:1180px;display:flex;justify-content:space-between;align-items:center;gap:10px;padding-block:12px}",
  ".dash>.head h2{font-size:18px}.dash>.head small{color:#b9cde6;font-size:13px}",
  ".dash .wrap.in{max-width:1180px;padding-block:20px 40px}",
  ".live{display:flex;align-items:center;gap:8px;font-size:14px;color:var(--mute);margin-bottom:12px}",
  ".live i{width:9px;height:9px;border-radius:50%;background:#10b981;box-shadow:0 0 0 4px color-mix(in srgb,#10b981 25%,transparent);flex:none}",
  ".live.demo i{background:#f59e0b;box-shadow:0 0 0 4px color-mix(in srgb,#f59e0b 25%,transparent)}",
  ".live.err i{background:#dc2626}",
  ".share{display:grid;grid-template-columns:auto minmax(0,1fr);gap:20px;align-items:center;margin-top:16px}",
  ".share p{margin:0 0 8px;color:var(--mute);font-size:15px}",
  ".share code{display:block;font-size:13px;background:var(--bg);border-radius:8px;padding:8px 10px;overflow-wrap:anywhere}",
  "#qr{background:#fff;padding:10px;border-radius:12px;border:1px solid var(--line);line-height:0}",
  "#qr img,#qr canvas{width:150px;height:150px}",
  ".qrbox{max-width:520px}#qrBig{display:grid;place-items:center;background:#fff;padding:16px;border-radius:16px}",
  "#qrBig img,#qrBig canvas{width:min(70vw,420px);height:auto}",
  "@media(max-width:560px){.share{grid-template-columns:1fr;justify-items:start}}",
  ".headline{font:600 clamp(18px,2.4vw,22px)/1.5 Prompt,Sarabun,sans-serif;margin:0 0 14px;color:var(--ink);background:var(--card);border:1px solid var(--line);border-left:5px solid var(--teal);border-radius:14px;padding:14px 18px}",
  ".headline b{color:var(--blue)}",
  ".hint{font:400 13px Sarabun,sans-serif;color:var(--mute)}",
  ".hbar{display:grid;grid-template-columns:minmax(0,13em) minmax(0,1fr) 4.6em;gap:10px;align-items:center;margin-bottom:9px;font-size:14px}",
  ".hbar .lab{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}",
  ".hbar .lab b{color:var(--mute);font-weight:600;margin-right:4px}",
  ".trk{position:relative;height:18px;background:var(--bg);border-radius:6px}",
  ".trk>i{position:absolute;left:0;top:0;bottom:0;border-radius:6px}",
  ".trk::after{content:\"\";position:absolute;top:-3px;bottom:-3px;left:90%;border-left:2px dashed color-mix(in srgb,var(--ink) 45%,transparent)}",
  ".hbar .v{text-align:right;font:700 15px Prompt,sans-serif;white-space:nowrap}",
  ".hbar .v small{display:block;font:400 12px Sarabun,sans-serif;color:var(--mute)}",
  ".axis{display:grid;grid-template-columns:minmax(0,13em) minmax(0,1fr) 4.6em;gap:10px;font-size:12px;color:var(--mute)}",
  ".axis div{display:flex;justify-content:space-between}",
  ".mixbar{display:flex;height:34px;border-radius:10px;overflow:hidden;margin:4px 0 10px}",
  ".mixbar span{display:grid;place-items:center;color:#fff;font:600 13px Prompt,sans-serif;min-width:0;overflow:hidden}",
  ".mixleg{display:grid;grid-template-columns:repeat(auto-fit,minmax(10.5em,1fr));gap:6px 12px;font-size:14px}.mixleg>span{white-space:nowrap}",
  "#byDim .hbar,#byDim .axis{grid-template-columns:minmax(0,12em) minmax(0,1fr) 7.6em}",
  ".mixleg i{display:inline-block;width:10px;height:10px;border-radius:3px;margin-right:6px}",
  ".tb{display:grid;grid-template-columns:1fr 1fr;gap:16px;margin-top:16px;padding-top:14px;border-top:1px solid var(--line)}",
  ".tb h5{margin:0 0 6px;font:600 15px Prompt,sans-serif}.tb div:first-child h5{color:#047857}.tb div:last-child h5{color:#b45309}",
  ".tb ol{margin:0;padding-left:20px;font-size:14px}.tb li{margin-bottom:5px}.tb li b{white-space:nowrap}",
  ".grp-row{display:grid;grid-template-columns:minmax(0,1fr) auto;gap:4px 10px;margin-bottom:10px;font-size:14px}",
  ".grp-row .t{grid-column:1/-1;height:8px;border-radius:9px;background:var(--line);overflow:hidden}.grp-row .t b{display:block;height:100%}",
  ".grp-row .m{color:var(--mute);white-space:nowrap}.grp-row .m b{color:var(--ink)}",
  "@media(max-width:600px){.hbar,.axis{grid-template-columns:minmax(0,8.5em) minmax(0,1fr) 3.8em}#byDim .hbar,#byDim .axis{grid-template-columns:minmax(0,8.5em) minmax(0,1fr) 6.6em}.hbar .lab{white-space:normal;line-height:1.25;font-size:13px}.kpi{grid-template-columns:1fr 1fr}.kpi strong{font-size:24px}.tb{grid-template-columns:1fr}}",
  ".kpi{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,200px),1fr));gap:12px}",
  ".kpi div{background:var(--card);border:1px solid var(--line);border-radius:16px;padding:14px 16px}",
  ".kpi span{font-size:13px;color:var(--mute)}.kpi strong{display:block;font:700 30px Prompt;color:var(--blue)}",
  ".kpi strong small{font-size:14px;font-weight:500;color:var(--mute)}",
  ".grid2{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,360px),1fr));gap:16px;margin-top:16px}",
  ".panel{background:var(--card);border:1px solid var(--line);border-radius:16px;padding:16px 18px}",
  ".panel h4{font-size:16px;margin-bottom:12px;display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap}",
  ".hb{margin-bottom:10px}.hb div{display:flex;justify-content:space-between;gap:8px;font-size:14px}.hb div span:last-child{color:var(--mute);white-space:nowrap}",
  ".hb i{display:block;height:8px;border-radius:9px;background:var(--line);margin-top:3px;overflow:hidden}.hb i b{display:block;height:100%;background:var(--blueFill)}",
  ".hb.t i b{background:var(--teal)}",
  ".scroll{overflow-x:auto}",
  "table{width:100%;border-collapse:collapse;font-size:14px}",
  "th,td{padding:9px 8px;border-bottom:1px solid var(--line);text-align:center;vertical-align:middle}",
  "th{font-size:13px;color:var(--mute);font-weight:600;background:var(--soft)}",
  "td.tx,th.tx{text-align:left}",
  "td.av{font:700 15px Prompt;color:var(--blue)}",
  ".dist{display:flex;height:10px;border-radius:9px;overflow:hidden;min-width:110px;background:var(--line)}",
  ".lv{font-size:13px;padding:2px 10px;border-radius:99px;white-space:nowrap;font-weight:600}",
  ".lv5{background:#d9f5ec;color:#04694a}.lv4{background:#dceafe;color:#1d4ed8}.lv3{background:#fff1d0;color:#8a5200}.lv2{background:#ffe4d0;color:#9a3d00}.lv1{background:#fde0e0;color:#a01818}",
  ".list{display:grid;gap:8px;max-height:360px;overflow-y:auto}",
  ".list>div{background:var(--bg);border-radius:12px;padding:10px 12px;font-size:14px}",
  ".list small{display:block;color:var(--mute);margin-top:4px;font-size:13px}",
  ".indiv{display:flex;justify-content:space-between;gap:10px;align-items:center}",
  ".mini{font-size:14px;padding:7px 12px;border-radius:10px;border:1px solid var(--line);background:var(--card);cursor:pointer;color:var(--blue);font-weight:600;text-decoration:none}",
  ".empty{color:var(--mute);text-align:center;padding:20px;font-size:14px}",
  ".legend{display:flex;gap:10px;flex-wrap:wrap;font-size:13px;color:var(--mute);font-weight:400}.legend i{display:inline-block;width:10px;height:10px;border-radius:3px;margin-right:4px;vertical-align:-1px}",
  "@media(max-width:600px){table{font-size:13px}th,td{padding:7px 4px}.hide-s{display:none}.card>header,.body,.q,.sum{padding-left:14px;padding-right:14px}}",
  ".dash{background:light-dark(#f2f5f9,#0b1420)}",
  ".dash>.head{background:linear-gradient(90deg,#003876,#004b93 55%,#0d9488)}",
  ".dash .wrap.in{display:grid;gap:0}",
  ".dhero{position:relative;overflow:hidden;border-radius:22px;color:#fff;padding:clamp(20px,3.4vw,34px);display:grid;grid-template-columns:minmax(0,1fr) auto;gap:22px 32px;align-items:center;",
  "  background:radial-gradient(circle at 92% 8%,rgba(45,212,191,.45),transparent 42%),radial-gradient(circle at 0% 100%,rgba(96,165,250,.35),transparent 45%),linear-gradient(125deg,#00264f,#003876 45%,#0b5a8f 75%,#0d7f86)}",
  ".dhero::before{content:\"\";position:absolute;inset:0;background-image:radial-gradient(rgba(255,255,255,.12) 1px,transparent 1px);background-size:18px 18px;pointer-events:none}",
  ".dhero>*{position:relative}",
  ".dpill{display:inline-block;background:rgba(255,255,255,.14);border:1px solid rgba(255,255,255,.25);border-radius:99px;padding:4px 12px;font-size:13px;color:#e6f1ff}",
  ".dhero h1{font:700 clamp(23px,3.2vw,34px)/1.2 Prompt,sans-serif;margin:12px 0 4px;color:#fff}",
  ".dsub{margin:0;color:#c6dbf3;font-size:14px}",
  ".dfind{margin:14px 0 0;font-size:16px;line-height:1.75;color:#eef5ff;max-width:44em}",
  ".dfind b{font-weight:600;color:#fff;background:rgba(255,255,255,.13);border-radius:6px;padding:0 5px}",
  ".dgauge{position:relative;width:200px;height:200px}",
  ".dgauge svg{position:absolute;inset:0;width:100%;height:100%}",
  ".dgauge .c{position:absolute;inset:0;display:grid;place-content:center;text-align:center}",
  ".dgauge .big{font:700 40px/1 Prompt,sans-serif;letter-spacing:-.02em}.dgauge .big small{font-size:19px}",
  ".dgauge .cap{font-size:13px;color:#c6dbf3;margin:4px 0 8px}",
  ".dgauge .lvl{justify-self:center;background:#fff;color:#003876;border-radius:99px;padding:2px 12px;font:600 14px Prompt,sans-serif}",
  ".dchips{grid-column:1/-1;display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:12px}",
  ".dchips>div{background:rgba(255,255,255,.1);border:1px solid rgba(255,255,255,.2);border-radius:16px;padding:12px 16px;min-width:0}",
  ".dchips>div>span{display:block;font-size:13px;color:#c6dbf3}",
  ".dchips strong{display:block;font:600 24px/1.3 Prompt,sans-serif;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;color:#fff}",
  ".dchips strong.sm{font-size:18px;white-space:normal;line-height:1.35}",
  ".dtable td.tx{min-width:14em}",
  ".dchips small{font:400 14px Sarabun,sans-serif;color:#c6dbf3}",
  ".dash .grid2{gap:20px;margin-top:20px}",
  ".dash .panel{border-radius:20px;padding:clamp(16px,2.4vw,24px);box-shadow:0 1px 2px rgba(0,30,70,.04),0 10px 28px -12px rgba(0,30,70,.16)}",
  ".dash .panel h4{font:600 17px Prompt,sans-serif;justify-content:flex-start;gap:10px;margin:0}",
  ".dash .panel h4 .ic{margin:0;width:32px;height:32px;border-radius:10px;display:grid;place-items:center;color:#fff;font-size:15px;flex:none}",
  ".dash .hint{display:block;margin:4px 0 16px;font:400 13px Sarabun,sans-serif;color:var(--mute)}",
  ".dash .hbar{grid-template-columns:minmax(0,13.5em) minmax(0,1fr) 5.4em;gap:12px;margin-bottom:12px}",
  ".dash #byDim .hbar{grid-template-columns:minmax(0,12em) minmax(0,1fr) 8.2em}",
  ".hbar .lab{display:flex;align-items:center;gap:8px;white-space:normal;line-height:1.3}",
  ".hbar .lab em{flex:none;width:24px;height:24px;border-radius:50%;display:grid;place-items:center;font:600 12px Prompt,sans-serif;font-style:normal;color:#fff}",
  ".dash .trk{height:14px;border-radius:99px;background:color-mix(in srgb,var(--ink) 7%,transparent)}",
  ".dash .trk>i{border-radius:99px}",
  ".dash .trk::after{top:-5px;bottom:-5px}",
  ".dash .hbar .v{font:600 17px Prompt,sans-serif;line-height:1.15}",
  ".dash .axis{display:none}",
  ".dash .mixbar{height:42px;border-radius:12px;gap:2px;margin:2px 0 14px}",
  ".dash .mixleg{gap:8px}",
  ".dash .mixleg>span{display:flex;align-items:center;gap:8px;background:color-mix(in srgb,var(--ink) 4%,transparent);border-radius:10px;padding:6px 10px}",
  ".dash .mixleg>span b{margin-left:auto;font-family:Prompt,sans-serif}",
  ".dash .mixleg i{margin:0}",
  ".dash .tb{border-top:0;padding-top:0;margin-top:18px;gap:14px}",
  ".dash .tb>div{border-radius:14px;padding:12px 14px}",
  ".dash .tb .good{background:color-mix(in srgb,#0f9d7a 11%,transparent)}.dash .tb .imp{background:color-mix(in srgb,#f2a516 14%,transparent)}",
  ".dash .tb .good h5{color:#0f9d7a}.dash .tb .imp h5{color:#b7791f}",
  ".dtable thead th{background:color-mix(in srgb,var(--ink) 4%,transparent)}",
  ".dtable tbody tr:nth-child(even) td{background:color-mix(in srgb,#2f6fd6 4%,transparent)}",
  ".actions2{display:flex;gap:8px;flex-wrap:wrap;margin-top:14px}",
  ".dash .share{margin-top:20px;background:linear-gradient(135deg,color-mix(in srgb,#2f6fd6 8%,var(--card)),var(--card))}",
  ".grp-row{background:color-mix(in srgb,var(--ink) 3%,transparent);border-radius:12px;padding:10px 12px}",
  ".grp-row .t{height:10px}",
  ".quotes{display:grid;gap:10px;max-height:420px;overflow-y:auto}",
  ".quotes>div{position:relative;background:color-mix(in srgb,#0d9488 8%,transparent);border-radius:14px;padding:12px 14px 10px 42px;font-size:15px;line-height:1.55}",
  ".quotes>div::before{content:\"“\";position:absolute;left:12px;top:0;font:700 36px Prompt,sans-serif;color:#0d9488;opacity:.6}",
  ".quotes small{display:block;color:var(--mute);font-size:13px;margin-top:4px}",
  "@media(max-width:640px){.dhero{grid-template-columns:1fr}.dgauge{width:170px;height:170px;margin:0 auto}.dash .hbar{grid-template-columns:minmax(0,8.5em) minmax(0,1fr) 4.4em;font-size:13.5px}.dash #byDim .hbar{grid-template-columns:minmax(0,8em) minmax(0,1fr) 7em}.dchips strong{font-size:20px}.dchips strong.sm{font-size:16px}}",
  "</style>",
  "</head>",
  "<body>",
  "",
  "<div class=\"top\">",
  "  <div class=\"wrap\">",
  "    <div><small>คณะแพทยศาสตร์ศิริราชพยาบาล ร่วมกับ โรงพยาบาลศรีสังวรสุโขทัย</small><b>ระบบประเมินความพึงพอใจโครงการอบรม</b></div>",
  "    <button type=\"button\" class=\"adm\" id=\"adminBtn\"><svg width=\"15\" height=\"15\" viewBox=\"0 0 24 24\" fill=\"currentColor\" aria-hidden=\"true\"><path d=\"M7 10V7a5 5 0 0 1 10 0v3h1a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2v-8a2 2 0 0 1 2-2zm2 0h6V7a3 3 0 0 0-6 0z\"/></svg><span>Admin Dashboard</span></button>",
  "  </div>",
  "  <div class=\"bar\"><i id=\"topBar\"></i></div>",
  "</div>",
  "<div class=\"demo\" id=\"demoNote\" hidden>หน้านี้เป็นหน้าพรีวิว ข้อมูลที่กรอกที่นี่จะไม่ถูกบันทึก <a href=\"https://script.google.com/macros/s/AKfycbw7f13W4dnwIIXrtbACrN2185ymWFM4cdN3DtzNLwzEDL3hGVqu2ECDzUBl8rFa-3rI/exec\" target=\"_blank\" rel=\"noopener\">เปิดแบบประเมินตัวจริง (บันทึกลง Google Sheet) →</a></div>",
  "",
  "<div class=\"wrap\">",
  "  <section class=\"event\">",
  "    <div class=\"band\">",
  "      <svg class=\"deco\" viewBox=\"0 0 100 100\" fill=\"#fff\" aria-hidden=\"true\"><g transform=\"rotate(-45 50 50)\"><rect x=\"8\" y=\"34\" width=\"84\" height=\"32\" rx=\"16\"/></g><g transform=\"rotate(-45 50 50)\" fill=\"#003876\"><rect x=\"49\" y=\"37\" width=\"3\" height=\"26\"/></g></svg>",
  "      <span class=\"tag\">แบบประเมินความพึงพอใจของผู้เข้าร่วมโครงการ</span>",
  "      <h1>การส่งเสริมการใช้ยาต้านจุลชีพอย่างสมเหตุผล</h1>",
  "      <p class=\"en\">(Siriraj Antimicrobial Stewardship Workshop at the Regional Hospitals)</p>",
  "      <p class=\"by\"><svg width=\"16\" height=\"16\" viewBox=\"0 0 24 24\" fill=\"currentColor\" aria-hidden=\"true\"><path d=\"M12 2 2 7v2h20V7zM4 11h3v7H4zm6.5 0h3v7h-3zM17 11h3v7h-3zM2 20h20v2H2z\"/></svg>โดย คณะแพทยศาสตร์ศิริราชพยาบาล มหาวิทยาลัยมหิดล</p>",
  "    </div>",
  "    <div class=\"meta\">",
  "      <div><span class=\"ic2 b\"><svg width=\"20\" height=\"20\" viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2\" stroke-linecap=\"round\" stroke-linejoin=\"round\" aria-hidden=\"true\"><rect x=\"3\" y=\"5\" width=\"18\" height=\"16\" rx=\"3\"/><path d=\"M3 10h18M8 3v4M16 3v4M9 15l2 2 4-4\"/></svg></span><p style=\"margin:0\"><span>วันและเวลาจัดอบรม</span><strong>วันพุธที่ 2 ธันวาคม พ.ศ. 2569</strong><em>เวลา 13.00 – 16.00 น.</em></p></div>",
  "      <div><span class=\"ic2 t\"><svg width=\"20\" height=\"20\" viewBox=\"0 0 24 24\" fill=\"currentColor\" aria-hidden=\"true\"><path d=\"M12 2a7 7 0 0 0-7 7c0 5.3 7 13 7 13s7-7.7 7-13a7 7 0 0 0-7-7zm0 9.5A2.5 2.5 0 1 1 12 6.5a2.5 2.5 0 0 1 0 5z\"/></svg></span><p style=\"margin:0\"><span>สถานที่จัดประชุม</span><strong>ห้องประชุมพงษ์ศักดิ์ เทียมสอาด</strong><em>อาคาร 50 ปีศรีสังวร โรงพยาบาลศรีสังวรสุโขทัย</em></p></div>",
  "    </div>",
  "    <div class=\"howto\"><span class=\"ii\">i</span><p style=\"margin:0\"><b>คำชี้แจง:</b> กรุณากรอกข้อมูลทั่วไปและเลือกคะแนนประเมินความพึงพอใจในแต่ละหัวข้อที่ตรงกับความรู้สึกของท่านมากที่สุด (5 = มากที่สุด, 1 = น้อยที่สุด)</p></div>",
  "    <button type=\"button\" class=\"down\" id=\"downBtn\" aria-label=\"ไปยังแบบประเมิน\"><svg width=\"18\" height=\"18\" viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2.2\" stroke-linecap=\"round\" stroke-linejoin=\"round\"><path d=\"M12 5v14M6 13l6 6 6-6\"/></svg></button>",
  "  </section>",
  "</div>",
  "",
  "",
  "<main class=\"wrap\">",
  "<form id=\"evaluationForm\" novalidate style=\"scroll-margin-top:90px\">",
  "  <section class=\"card\">",
  "    <header><h2><span class=\"num\">1</span>ข้อมูลทั่วไปของผู้เข้าร่วมอบรม</h2></header>",
  "    <div class=\"body fields\">",
  "      <div class=\"grp\" id=\"roleGrp\"><label class=\"l\" for=\"roleSel\">1. วิชาชีพ / ตำแหน่ง <em>*</em></label><div id=\"roleBox\"></div></div>",
  "      <div class=\"grp\" id=\"deptGrp\"><label class=\"l\" for=\"deptSel\">2. โรงพยาบาล / หน่วยงาน <em>*</em></label><div id=\"deptBox\"></div></div>",
  "    </div>",
  "  </section>",
  "",
  "  <section class=\"card\">",
  "    <header><h2><span class=\"num\">2</span>รายการประเมินความพึงพอใจ</h2><span class=\"chip\" id=\"counter\">ประเมินแล้ว 0 / 12 ข้อ</span></header>",
  "    <div class=\"scale\"><span>รายการประเมิน</span><div><span>มากที่สุด<br>5</span><span>มาก<br>4</span><span>ปานกลาง<br>3</span><span>น้อย<br>2</span><span>น้อยที่สุด<br>1</span></div></div>",
  "    <div id=\"questions\"></div>",
  "    <div class=\"sum\">",
  "      <span>สรุปคะแนนของท่าน (คำนวณอัตโนมัติ)</span>",
  "      <div class=\"k\">",
  "        <div><span>รวมคะแนน</span><strong id=\"total\">0</strong> / 60</div>",
  "        <div><span>คะแนนเฉลี่ย</span><strong class=\"t\" id=\"avg\">0.00</strong> <small id=\"interp\">รอการประเมิน</small></div>",
  "        <div><span>ร้อยละความพึงพอใจ</span><strong class=\"p\" id=\"pct\">0.0</strong><small> %</small></div>",
  "      </div>",
  "    </div>",
  "  </section>",
  "",
  "  <section class=\"card\">",
  "    <header><h2><span class=\"num\">3</span>ข้อเสนอแนะสำหรับการจัดโครงการครั้งต่อไป</h2></header>",
  "    <div class=\"body\"><textarea id=\"suggestion\" rows=\"4\" maxlength=\"2000\" placeholder=\"ความคิดเห็น สิ่งที่ควรปรับปรุง หรือหัวข้อที่สนใจในการอบรมครั้งต่อไป (ไม่บังคับ)\"></textarea></div>",
  "  </section>",
  "",
  "  <div class=\"actions\">",
  "    <button type=\"button\" class=\"btn line\" id=\"resetBtn\">ล้างข้อมูล</button>",
  "    <button type=\"button\" class=\"btn primary\" id=\"submitBtn\">ส่งแบบประเมิน</button>",
  "  </div>",
  "</form>",
  "</main>",
  "<footer>โครงการส่งเสริมการใช้ยาต้านจุลชีพอย่างสมเหตุผล · คณะแพทยศาสตร์ศิริราชพยาบาล ร่วมกับ โรงพยาบาลศรีสังวรสุโขทัย</footer>",
  "",
  "<div class=\"dock\"><div class=\"wrap\">",
  "  <div class=\"p\">ตอบแล้ว <b id=\"dockN\">0</b> / 12 ข้อ<div class=\"track\"><i id=\"dockBar\"></i></div></div>",
  "  <div class=\"avg\" id=\"dockAvg\">–</div>",
  "</div></div>",
  "",
  "<!-- กล่องข้อความ / ยืนยัน -->",
  "<div class=\"ov\" id=\"msgOv\" hidden><div class=\"box\" role=\"dialog\" aria-modal=\"true\">",
  "  <div class=\"ic\" id=\"msgIc\"></div><h3 id=\"msgT\"></h3><p id=\"msgP\"></p><div class=\"row\" id=\"msgAct\"></div>",
  "</div></div>",
  "",
  "<!-- ส่งสำเร็จ -->",
  "<div class=\"ov\" id=\"okOv\" hidden><div class=\"box\" role=\"dialog\" aria-modal=\"true\">",
  "  <div class=\"ic ok\">✓</div><h3>ขอขอบพระคุณในความคิดเห็น</h3>",
  "  <p>บันทึกผลการประเมินของท่านเรียบร้อยแล้ว</p>",
  "  <div class=\"res\"><div><span>คะแนนรวม</span><b id=\"okTotal\"></b></div><div><span>ค่าเฉลี่ย</span><b id=\"okAvg\"></b></div><div><span>ร้อยละความพึงพอใจ</span><b id=\"okPct\"></b></div></div>",
  "  <p class=\"cd\" id=\"okCount\">หน้าต่างจะปิดอัตโนมัติใน 5 วินาที</p>",
  "  <div class=\"row\"><button type=\"button\" class=\"btn primary\" id=\"okClose\">ปิดหน้าต่าง</button></div>",
  "</div></div>",
  "",
  "<!-- หน้าจบหลังส่งแบบประเมิน -->",
  "<div class=\"endv\" id=\"doneView\" hidden>",
  "  <div class=\"box\">",
  "    <div class=\"ic ok\">✓</div>",
  "    <h3>ส่งแบบประเมินเรียบร้อยแล้ว</h3>",
  "    <p>ขอขอบพระคุณที่ร่วมแสดงความคิดเห็น<br>ท่านสามารถปิดหน้านี้ได้ทันที</p>",
  "    <div class=\"res\" id=\"doneSum\"></div>",
  "    <button type=\"button\" class=\"again\" id=\"againBtn\">ทำแบบประเมินอีกชุด (สำหรับผู้อื่นที่ใช้เครื่องนี้)</button>",
  "  </div>",
  "</div>",
  "",
  "<!-- Admin login -->",
  "<div class=\"ov\" id=\"loginOv\" hidden><div class=\"box login\" role=\"dialog\" aria-modal=\"true\">",
  "  <h3>เข้าสู่ระบบผู้ดูแล</h3><p style=\"margin:0\">สำหรับดูรายงานสรุปผลการประเมิน</p>",
  "  <form id=\"loginForm\">",
  "    <label for=\"adminUser\">ชื่อผู้ใช้งาน</label><input type=\"text\" id=\"adminUser\" autocomplete=\"username\">",
  "    <label for=\"adminPass\">รหัสผ่าน</label><input type=\"password\" id=\"adminPass\" autocomplete=\"current-password\">",
  "    <div class=\"err\" id=\"loginErr\" hidden></div>",
  "    <div class=\"row\" style=\"margin-top:18px\"><button type=\"button\" class=\"btn line\" id=\"loginCancel\">ยกเลิก</button><button type=\"button\" class=\"btn primary\" id=\"loginGo\">เข้าสู่ระบบ</button></div>",
  "  </form>",
  "</div></div>",
  "",
  "<div class=\"ov\" id=\"qrOv\" hidden><div class=\"box qrbox\"><h3>สแกนเพื่อทำแบบประเมิน</h3><p>Siriraj AMS Workshop · 2 ธันวาคม 2569</p><div id=\"qrBig\"></div><div class=\"row\" style=\"margin-top:16px\"><button type=\"button\" class=\"btn primary\" id=\"qrClose\">ปิด</button></div></div></div>",
  "",
  "<!-- Dashboard -->",
  "<div class=\"dash\" id=\"dash\" hidden>",
  "  <div class=\"head\"><div class=\"wrap\">",
  "    <div><h2>Admin Dashboard</h2><small>Siriraj AMS Workshop · 2 ธันวาคม 2569</small></div>",
  "    <div style=\"display:flex;gap:8px\"><button type=\"button\" class=\"ghost\" id=\"refreshBtn\">↻ รีเฟรช</button><button type=\"button\" class=\"ghost\" id=\"closeDash\">ปิด</button></div>",
  "  </div></div>",
  "  <div class=\"wrap in\">",
  "    <div class=\"live\" id=\"liveStrip\"><i></i><span id=\"liveText\">กำลังโหลด…</span></div>",
  "",
  "    <section class=\"dhero\">",
  "      <div class=\"dhero-t\">",
  "        <span class=\"dpill\">รายงานสรุปผลการประเมิน</span>",
  "        <h1>สรุปผลการประเมินความพึงพอใจ</h1>",
  "        <p class=\"dsub\">การส่งเสริมการใช้ยาต้านจุลชีพอย่างสมเหตุผล · รพ.ศรีสังวรสุโขทัย</p>",
  "        <p class=\"dfind\" id=\"headline\">กำลังสรุปผล…</p>",
  "      </div>",
  "      <div class=\"dgauge\"><svg id=\"gauge\" viewBox=\"0 0 200 200\" aria-hidden=\"true\"></svg>",
  "        <div class=\"c\"><div class=\"big\"><span id=\"kPct\">0.0</span><small>%</small></div><div class=\"cap\">ร้อยละความพึงพอใจ</div><span class=\"lvl\" id=\"kLvl\">–</span></div>",
  "      </div>",
  "      <div class=\"dchips\">",
  "        <div><span>ผู้ตอบแบบประเมิน</span><strong id=\"kCount\">0 <small>คน</small></strong></div>",
  "        <div><span>คะแนนเฉลี่ยรวม</span><strong id=\"kAvg\">0.00 <small>/ 5.00</small></strong></div>",
  "        <div><span>คำตอบระดับ 4–5</span><strong id=\"kHi\">0.0<small>%</small></strong></div>",
  "        <div><span>ด้านที่ได้คะแนนสูงสุด</span><strong id=\"kBest\" class=\"sm\">–</strong></div>",
  "      </div>",
  "    </section>",
  "",
  "    <div class=\"grid2\">",
  "      <div class=\"panel\"><h4><span class=\"ic\" style=\"background:linear-gradient(135deg,#003876,#2f6fd6)\">▥</span>คะแนนรายด้าน</h4><p class=\"hint\">เส้นประ = เกณฑ์ระดับ “มากที่สุด” 4.50</p><div id=\"byDim\"></div></div>",
  "      <div class=\"panel\"><h4><span class=\"ic\" style=\"background:linear-gradient(135deg,#0d9488,#0f9d7a)\">◔</span>สัดส่วนคำตอบทั้งหมด</h4><p class=\"hint\">นับทุกคะแนนจากทั้ง 12 ข้อ</p><div id=\"mix\"></div>",
  "        <div class=\"tb\"><div class=\"good\"><h5>✓ จุดเด่น</h5><ol id=\"tops\"></ol></div><div class=\"imp\"><h5>↗ ควรพัฒนา</h5><ol id=\"bots\"></ol></div></div></div>",
  "    </div>",
  "",
  "    <div class=\"panel\" style=\"margin-top:20px\">",
  "      <h4><span class=\"ic\" style=\"background:linear-gradient(135deg,#f2a516,#ef6c2f)\">≡</span>คะแนนเฉลี่ยรายข้อ เรียงจากมากไปน้อย</h4>",
  "      <p class=\"hint\">สีตามระดับความพึงพอใจ · เส้นประ = 4.50</p>",
  "      <div id=\"qChart\"></div>",
  "    </div>",
  "",
  "    <div class=\"panel\" style=\"margin-top:20px\">",
  "      <h4><span class=\"ic\" style=\"background:linear-gradient(135deg,#475569,#64748b)\">▦</span>ตารางผลการประเมินรายข้อ",
  "        <span class=\"legend\" style=\"margin-left:auto\"><span><i style=\"background:#0f9d7a\"></i>5</span><span><i style=\"background:#2f6fd6\"></i>4</span><span><i style=\"background:#f2a516\"></i>3</span><span><i style=\"background:#ef6c2f\"></i>2</span><span><i style=\"background:#d93838\"></i>1</span></span></h4>",
  "      <div class=\"scroll\"><table class=\"dtable\">",
  "        <thead><tr><th>ข้อ</th><th class=\"tx\">รายการประเมิน</th><th class=\"hide-s\">5</th><th class=\"hide-s\">4</th><th class=\"hide-s\">3</th><th class=\"hide-s\">2</th><th class=\"hide-s\">1</th><th>การกระจาย</th><th>เฉลี่ย</th><th>S.D.</th><th>ร้อยละ</th><th>แปลผล</th></tr></thead>",
  "        <tbody id=\"qTable\"></tbody>",
  "      </table></div>",
  "      <div class=\"actions2\">",
  "        <button type=\"button\" class=\"mini\" id=\"copyBtn\">คัดลอกรายงานสรุป</button>",
  "        <button type=\"button\" class=\"mini\" id=\"csvBtn\">ดาวน์โหลด CSV (Excel)</button>",
  "        <a class=\"mini\" id=\"sheetLink\" target=\"_blank\" rel=\"noopener\" hidden>เปิด Google Sheet</a>",
  "      </div>",
  "    </div>",
  "",
  "    <div class=\"panel share\" id=\"sharePanel\" hidden>",
  "      <div id=\"qr\" aria-label=\"QR Code แบบประเมิน\"></div>",
  "      <div><h4>ลิงก์แบบประเมินสำหรับผู้เข้าอบรม</h4><p>ฉาย QR Code นี้บนจอให้ผู้เข้าอบรมสแกนด้วยกล้องมือถือ ไม่ต้องเข้าสู่ระบบ</p><code id=\"appUrl\"></code>",
  "      <div style=\"display:flex;gap:8px;flex-wrap:wrap;margin-top:10px\"><button type=\"button\" class=\"mini\" id=\"copyUrl\">คัดลอกลิงก์</button><button type=\"button\" class=\"mini\" id=\"bigQr\">ขยาย QR เต็มจอ</button></div></div>",
  "    </div>",
  "",
  "    <div class=\"grid2\">",
  "      <div class=\"panel\"><h4><span class=\"ic\" style=\"background:linear-gradient(135deg,#2f6fd6,#60a5fa)\">◉</span>จำแนกตามวิชาชีพ</h4><p class=\"hint\">จำนวนคน · คะแนนเฉลี่ยของแต่ละกลุ่ม</p><div id=\"byRole\"></div></div>",
  "      <div class=\"panel\"><h4><span class=\"ic\" style=\"background:linear-gradient(135deg,#0d9488,#2dd4bf)\">✚</span>จำแนกตามหน่วยงาน</h4><p class=\"hint\">จำนวนคน · คะแนนเฉลี่ยของแต่ละหน่วยงาน</p><div id=\"byDept\"></div></div>",
  "    </div>",
  "    <div class=\"grid2\">",
  "      <div class=\"panel\"><h4><span class=\"ic\" style=\"background:linear-gradient(135deg,#d97706,#f2a516)\">❝</span>ข้อเสนอแนะ</h4><div class=\"quotes\" id=\"suggList\"></div></div>",
  "      <div class=\"panel\"><h4><span class=\"ic\" style=\"background:linear-gradient(135deg,#64748b,#94a3b8)\">◷</span>ผู้ส่งรายบุคคล (ล่าสุดก่อน)</h4><div class=\"list\" id=\"indivList\"></div></div>",
  "    </div>",
  "  </div>",
  "</div>",
  "",
  "<script>",
  "{",
  "const QUESTIONS = [",
  "  \"การถ่ายทอดความรู้ของวิทยากรโดยภาพรวมมีความชัดเจน\",",
  "  \"เนื้อหาโดยภาพรวม ทันสมัย ครอบคลุม และเหมาะสมกับผู้เข้าอบรม\",",
  "  \"ความรู้สามารถนำไปใช้ปฏิบัติได้จริง\",",
  "  \"สื่อที่ใช้ในการถ่ายทอดความรู้ เข้าใจง่าย ชัดเจน\",",
  "  \"ความสามารถการตอบข้อซักถามในการฝึกอบรม\",",
  "  \"วิธีการและรูปแบบกิจกรรมที่ใช้ในการฝึกอบรม\",",
  "  \"ระยะเวลาในการอบรมเหมาะสม\",",
  "  \"สถานที่และบรรยากาศในการอบรม\",",
  "  \"อาหารและเครื่องดื่มเหมาะสม\",",
  "  \"ท่านมีส่วนร่วมในกิจกรรมการฝึกอบรม\",",
  "  \"ท่านสามารถนำความรู้และทักษะที่ได้รับจากการฝึกอบรมไปใช้ได้จริง\",",
  "  \"ท่านมีความพึงพอใจต่อภาพรวมในการอบรมครั้งนี้\"",
  "];",
  "const ROLES = [\"แพทย์\",\"เภสัชกร\",\"พยาบาล\",\"นักเทคนิคการแพทย์\",\"นักวิชาการสาธารณสุข\"];",
  "const DEPTS = [",
  "  {g:\"หน่วยงานในจังหวัดสุโขทัย\"},",
  "  \"รพ.ศรีสังวรสุโขทัย\",\"รพ.สุโขทัย\",\"รพ.สวรรคโลก\",\"รพ.ศรีสัชนาลัย\",\"รพ.คีรีมาศ\",\"รพ.ศรีนคร\",\"รพ.ทุ่งเสลี่ยม\",\"รพ.บ้านด่านลานหอย\",\"รพ.กงไกรลาศ\",\"สสจ.สุโขทัย\",",
  "  {g:\"หน่วยงานนอกจังหวัด\"},",
  "  \"รพ.สมเด็จพระยุพราชนครไทย\",\"รพ.อุตรดิตถ์\",\"รพ.กำแพงเพชร\",",
  "  {g:\"อื่น ๆ\"},",
  "  \"นักศึกษา / สถาบันการศึกษา\"",
  "];",
  "const QSHORT = [\"การถ่ายทอดของวิทยากร\",\"เนื้อหาทันสมัย ครอบคลุม\",\"นำไปปฏิบัติได้จริง\",\"สื่อเข้าใจง่าย ชัดเจน\",\"การตอบข้อซักถาม\",\"วิธีการ/รูปแบบกิจกรรม\",\"ระยะเวลาเหมาะสม\",\"สถานที่และบรรยากาศ\",\"อาหารและเครื่องดื่ม\",\"การมีส่วนร่วม\",\"นำความรู้/ทักษะไปใช้\",\"พึงพอใจภาพรวม\"];",
  "const DIMS = [[\"ด้านวิทยากร\",[1,5]],[\"ด้านเนื้อหาและการนำไปใช้\",[2,3,11]],[\"ด้านสื่อและรูปแบบกิจกรรม\",[4,6,10]],[\"ด้านการจัดการ สถานที่ อาหาร\",[7,8,9]],[\"ความพึงพอใจภาพรวม\",[12]]];",
  "const LEVELS = [[5,\"มากที่สุด\"],[4,\"มาก\"],[3,\"ปานกลาง\"],[2,\"น้อย\"],[1,\"น้อยที่สุด\"]];",
  "const N = QUESTIONS.length;",
  "const $ = id => document.getElementById(id);",
  "const esc = s => String(s ?? \"\").replace(/[&<>\"']/g, c => ({\"&\":\"&amp;\",\"<\":\"&lt;\",\">\":\"&gt;\",'\"':\"&quot;\",\"'\":\"&#39;\"}[c]));",
  "const interp = a => a >= 4.5 ? [5,\"มากที่สุด\"] : a >= 3.5 ? [4,\"มาก\"] : a >= 2.5 ? [3,\"ปานกลาง\"] : a >= 1.5 ? [2,\"น้อย\"] : [1,\"น้อยที่สุด\"];",
  "",
  "/* ---------- Backend: Apps Script จริง หรือโหมดตัวอย่าง ---------- */",
  "const GAS = typeof google !== \"undefined\" && google.script && google.script.run;",
  "const call = (fn, ...args) => new Promise((ok, fail) => google.script.run.withSuccessHandler(ok).withFailureHandler(e => fail(new Error(e && e.message || e)))[fn](...args));",
  "const demoRows = [",
  "  {role:\"เภสัชกร\",department:\"รพ.ศรีสังวรสุโขทัย\",timestamp:\"02/12/2569 15:45\",scores:{1:5,2:5,3:5,4:4,5:5,6:5,7:4,8:5,9:5,10:5,11:5,12:5},suggestion:\"เนื้อหานำไปปรับใช้กับระบบ AMS ของโรงพยาบาลได้จริง\"},",
  "  {role:\"แพทย์\",department:\"รพ.ศรีสังวรสุโขทัย\",timestamp:\"02/12/2569 15:50\",scores:{1:5,2:5,3:5,4:5,5:5,6:4,7:4,8:5,9:4,10:4,11:5,12:5},suggestion:\"อยากให้มี workshop กรณีศึกษาเชื้อดื้อยาในหอผู้ป่วยในเพิ่ม\"},",
  "  {role:\"พยาบาล\",department:\"รพ.สวรรคโลก\",timestamp:\"02/12/2569 15:58\",scores:{1:4,2:4,3:5,4:4,5:4,6:4,7:3,8:4,9:4,10:5,11:4,12:4},suggestion:\"\"}",
  "];",
  "/* ถ้านำหน้านี้ไปวางนอก Apps Script (เช่น Google Sites / เว็บโรงพยาบาล) ให้ใส่ URL ที่ลงท้าย /exec ตรงนี้ */",
  "const GAS_URL = \"\";",
  "const post = async (action, payload) => {",
  "  const r = await fetch(GAS_URL, {method:\"POST\", headers:{\"Content-Type\":\"text/plain;charset=utf-8\"}, body: JSON.stringify({action, ...payload})});",
  "  const j = await r.json();",
  "  if (!j.ok) throw new Error(j.error || \"เกิดข้อผิดพลาด\");",
  "  return j.data;",
  "};",
  "const MODE = GAS ? \"gas\" : GAS_URL ? \"url\" : \"demo\";",
  "const REAL_URL = \"https://script.google.com/macros/s/AKfycbw7f13W4dnwIIXrtbACrN2185ymWFM4cdN3DtzNLwzEDL3hGVqu2ECDzUBl8rFa-3rI/exec\";",
  "const api = {",
  "  submit: d => MODE === \"gas\" ? call(\"submitResponse\", d) : MODE === \"url\" ? post(\"submit\", {data:d}) : new Promise(ok => setTimeout(() => {",
  "    const t = Object.values(d.scores).reduce((a,b)=>a+b,0);",
  "    demoRows.push({...d, timestamp:new Date().toLocaleString(\"th-TH\",{dateStyle:\"short\",timeStyle:\"short\"})});",
  "    ok({total:t, avg:t/N});",
  "  }, 400)),",
  "  dashboard: (u,p) => MODE === \"gas\" ? call(\"getDashboard\", u, p) : MODE === \"url\" ? post(\"dashboard\", {user:u, password:p}) : Promise.resolve({responses: demoRows.slice(), sheetUrl: \"\", appUrl: \"\"})",
  "};",
  "if (MODE === \"demo\") $(\"demoNote\").hidden = false;",
  "",
  "/* ---------- ฟอร์ม ---------- */",
  "const resetters = [];",
  "function chooser(box, name, arr, first, ph, max){",
  "  let opts = \"\", open = false;",
  "  arr.forEach(x => {",
  "    if (x.g) { opts += (open ? \"</optgroup>\" : \"\") + `<optgroup label=\"${esc(x.g)}\">`; open = true; }",
  "    else opts += `<option value=\"${esc(x)}\">${esc(x)}</option>`;",
  "  });",
  "  opts += (open ? \"</optgroup>\" : \"\") + `<option value=\"__other\">อื่น ๆ (เลือกเพื่อพิมพ์ระบุ)</option>`;",
  "  box.innerHTML = `<select id=\"${name}Sel\"><option value=\"\">${first}</option>${opts}</select>",
  "    <div class=\"othRow\" id=\"${name}Row\" hidden><input type=\"text\" id=\"${name}Text\" placeholder=\"${ph}\" maxlength=\"${max}\" aria-label=\"โปรดระบุ\"><button type=\"button\" class=\"back\" id=\"${name}Back\" title=\"กลับไปเลือกจากรายการ\" aria-label=\"กลับไปเลือกจากรายการ\"><svg width=\"18\" height=\"18\" viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2.2\" stroke-linecap=\"round\"><path d=\"M8 6h13M8 12h13M8 18h13M3 6h.01M3 12h.01M3 18h.01\"/></svg></button></div>`;",
  "  const sel = $(name+\"Sel\"), row = $(name+\"Row\"), text = $(name+\"Text\");",
  "  const toList = () => { row.hidden = true; sel.hidden = false; sel.value = \"\"; text.value = \"\"; };",
  "  sel.addEventListener(\"change\", () => {",
  "    box.parentElement.classList.remove(\"miss\");",
  "    if (sel.value === \"__other\") { sel.hidden = true; row.hidden = false; text.focus(); }",
  "  });",
  "  text.addEventListener(\"input\", () => box.parentElement.classList.remove(\"miss\"));",
  "  $(name+\"Back\").onclick = () => { toList(); sel.focus(); };",
  "  resetters.push(toList);",
  "}",
  "chooser($(\"roleBox\"), \"role\", ROLES, \"-- เลือกวิชาชีพ / ตำแหน่ง --\", \"พิมพ์ระบุวิชาชีพ / ตำแหน่ง...\", 120);",
  "chooser($(\"deptBox\"), \"dept\", DEPTS, \"-- เลือกโรงพยาบาล / หน่วยงาน --\", \"พิมพ์ระบุชื่อโรงพยาบาล / หน่วยงาน...\", 160);",
  "const picked = name => $(name+\"Sel\").value === \"__other\" ? $(name+\"Text\").value.trim() : $(name+\"Sel\").value;",
  "const focusPick = name => ($(name+\"Sel\").value === \"__other\" ? $(name+\"Text\") : $(name+\"Sel\")).focus();",
  "",
  "$(\"questions\").innerHTML = QUESTIONS.map((t,i) => `",
  "  <div class=\"q\" id=\"q${i+1}\">",
  "    <p><span>${i+1}</span>${esc(t)}</p>",
  "    <fieldset class=\"rate\" aria-label=\"ข้อ ${i+1}\">",
  "      ${LEVELS.map(([v,l]) => `<input type=\"radio\" name=\"q${i+1}\" id=\"q${i+1}v${v}\" value=\"${v}\"><label for=\"q${i+1}v${v}\"><b>${v}</b><small>${l}</small></label>`).join(\"\")}",
  "    </fieldset>",
  "  </div>`).join(\"\");",
  "",
  "function answers(){ const a = {}; for (let i=1;i<=N;i++){ const c = document.querySelector(`input[name=q${i}]:checked`); if (c) a[i] = +c.value; } return a; }",
  "function update(){",
  "  const a = answers(), n = Object.keys(a).length, sum = Object.values(a).reduce((x,y)=>x+y,0);",
  "  const avg = n ? sum/n : 0, pct = Math.round(n/N*100);",
  "  $(\"counter\").textContent = `ประเมินแล้ว ${n} / ${N} ข้อ`;",
  "  $(\"topBar\").style.width = $(\"dockBar\").style.width = pct + \"%\";",
  "  $(\"dockN\").textContent = n; $(\"total\").textContent = sum;",
  "  $(\"avg\").textContent = avg.toFixed(2);",
  "  $(\"pct\").textContent = (avg/5*100).toFixed(1);",
  "  $(\"interp\").textContent = n ? interp(avg)[1] : \"รอการประเมิน\";",
  "  $(\"dockAvg\").textContent = n ? `${avg.toFixed(2)} · ${(avg/5*100).toFixed(1)}%` : \"–\";",
  "}",
  "$(\"questions\").addEventListener(\"change\", e => { const q = e.target.closest(\".q\"); if (q) { q.classList.remove(\"miss\"); q.classList.add(\"done\"); } update(); });",
  "",
  "/* ---------- กล่องข้อความ ---------- */",
  "function msg(title, text, kind = \"warn\", onYes){",
  "  $(\"msgT\").textContent = title; $(\"msgP\").textContent = text;",
  "  $(\"msgIc\").className = \"ic \" + kind; $(\"msgIc\").textContent = kind === \"ok\" ? \"✓\" : kind === \"q\" ? \"?\" : \"!\";",
  "  $(\"msgAct\").innerHTML = onYes ? `<button type=\"button\" class=\"btn line\" data-x>ยกเลิก</button><button type=\"button\" class=\"btn primary\" data-y>ยืนยัน</button>` : `<button type=\"button\" class=\"btn primary\" data-x>ตกลง</button>`;",
  "  $(\"msgAct\").querySelector(\"[data-x]\").onclick = () => $(\"msgOv\").hidden = true;",
  "  const y = $(\"msgAct\").querySelector(\"[data-y]\"); if (y) y.onclick = () => { $(\"msgOv\").hidden = true; onYes(); };",
  "  $(\"msgOv\").hidden = false;",
  "}",
  "",
  "function resetForm(){",
  "  $(\"evaluationForm\").reset(); resetters.forEach(f => f());",
  "  document.querySelectorAll(\".miss,.on,.done\").forEach(q => q.classList.remove(\"miss\",\"on\",\"done\"));",
  "  update(); window.scrollTo({top:0, behavior:\"smooth\"});",
  "}",
  "$(\"resetBtn\").onclick = () => Object.keys(answers()).length || $(\"suggestion\").value ? msg(\"ล้างข้อมูล?\", \"คำตอบทั้งหมดในหน้านี้จะถูกล้าง\", \"q\", resetForm) : resetForm();",
  "",
  "/* ไม่พึ่ง event submit ของฟอร์ม เพราะบางหน้าต่างพรีวิว/iframe บล็อกการ submit ฟอร์ม */",
  "$(\"evaluationForm\").addEventListener(\"submit\", e => e.preventDefault());",
  "$(\"submitBtn\").addEventListener(\"click\", async () => {",
  "  const role = picked(\"role\"), department = picked(\"dept\");",
  "  const need = (grp, t, m) => { $(grp).classList.add(\"miss\"); $(grp).scrollIntoView({behavior:\"smooth\", block:\"center\"}); msg(t, m); };",
  "  if (!role) return need(\"roleGrp\", \"กรุณาระบุวิชาชีพ\", \"เลือกวิชาชีพจากรายการ หรือเลือก “อื่น ๆ” แล้วพิมพ์ระบุ ในส่วนที่ 1\"), void focusPick(\"role\");",
  "  if (!department) return need(\"deptGrp\", \"กรุณาระบุหน่วยงาน\", \"เลือกโรงพยาบาลจากรายการ หรือเลือก “อื่น ๆ” แล้วพิมพ์ระบุ ในส่วนที่ 1\"), void focusPick(\"dept\");",
  "  const a = answers(), missing = QUESTIONS.map((_,i)=>i+1).filter(i => !a[i]);",
  "  if (missing.length) {",
  "    missing.forEach(i => $(\"q\"+i).classList.add(\"miss\"));",
  "    msg(\"ยังประเมินไม่ครบ\", `ยังขาดอีก ${missing.length} ข้อ (ข้อ ${missing.join(\", \")})`);",
  "    $(\"q\"+missing[0]).scrollIntoView({behavior:\"smooth\", block:\"center\"}); return;",
  "  }",
  "  if (MODE === \"demo\") { msg(\"นี่คือหน้าพรีวิว\", \"ข้อมูลในหน้านี้ไม่ถูกบันทึก กรุณาเปิดแบบประเมินตัวจริงจากปุ่มสีน้ำเงินด้านบน (\" + REAL_URL + \")\"); window.scrollTo({top:0, behavior:\"smooth\"}); return; }",
  "  const btn = $(\"submitBtn\"); btn.disabled = true; btn.textContent = \"กำลังบันทึก…\";",
  "  try {",
  "    const r = await api.submit({role, department, scores:a, suggestion:$(\"suggestion\").value.trim()});",
  "    $(\"okTotal\").textContent = `${r.total} / ${N*5}`;",
  "    $(\"okAvg\").textContent = `${(+r.avg).toFixed(2)} (${interp(r.avg)[1]})`;",
  "    $(\"okPct\").textContent = `${(r.total/(N*5)*100).toFixed(1)}%`;",
  "    $(\"doneSum\").innerHTML = $(\"okOv\").querySelector(\".res\").innerHTML;",
  "    $(\"okOv\").hidden = false;",
  "    startClose();",
  "  } catch (err) {",
  "    msg(\"ส่งไม่สำเร็จ\", (err.message || \"เกิดข้อผิดพลาด\") + \" — กรุณาตรวจสอบอินเทอร์เน็ตแล้วกดส่งอีกครั้ง คำตอบของท่านยังอยู่ในหน้านี้\");",
  "  } finally { btn.disabled = false; btn.textContent = \"ส่งแบบประเมิน\"; }",
  "});",
  "/* หลังส่ง: แสดงสรุปขอบคุณ 5 วินาที แล้วปิดหน้าต่าง",
  "   (เบราว์เซอร์ยอมให้ปิดเฉพาะแท็บที่เปิดด้วยสคริปต์ ถ้าปิดไม่ได้จะแสดงหน้าจบแทน และล้างฟอร์มกันส่งซ้ำ) */",
  "let closeTimer = null;",
  "function finish(){",
  "  clearInterval(closeTimer); closeTimer = null;",
  "  $(\"okOv\").hidden = true; resetForm();",
  "  $(\"doneView\").hidden = false; document.body.style.overflow = \"hidden\";",
  "  try { window.close(); } catch {}",
  "  try { if (window.top !== window) window.top.close(); } catch {}",
  "}",
  "function startClose(){",
  "  let n = 5; $(\"okCount\").textContent = `หน้าต่างจะปิดอัตโนมัติใน ${n} วินาที`;",
  "  clearInterval(closeTimer);",
  "  closeTimer = setInterval(() => { n--; if (n <= 0) finish(); else $(\"okCount\").textContent = `หน้าต่างจะปิดอัตโนมัติใน ${n} วินาที`; }, 1000);",
  "}",
  "$(\"okClose\").onclick = finish;",
  "$(\"againBtn\").onclick = () => { $(\"doneView\").hidden = true; document.body.style.overflow = \"\"; window.scrollTo({top:0}); };",
  "",
  "/* ---------- Admin ---------- */",
  "let cred = null, last = null;",
  "$(\"adminBtn\").onclick = () => { if (cred) return openDash(); $(\"loginErr\").hidden = true; $(\"adminPass\").value = \"\"; $(\"loginOv\").hidden = false; setTimeout(()=>$(\"adminUser\").focus(), 30); };",
  "$(\"loginCancel\").onclick = () => $(\"loginOv\").hidden = true;",
  "$(\"loginForm\").addEventListener(\"submit\", e => e.preventDefault());",
  "[\"adminUser\",\"adminPass\"].forEach(id => $(id).addEventListener(\"keydown\", e => { if (e.key === \"Enter\") { e.preventDefault(); doLogin(); } }));",
  "$(\"loginGo\").addEventListener(\"click\", () => doLogin());",
  "async function doLogin(){",
  "  if ($(\"loginGo\").disabled) return;",
  "  if (!$(\"adminUser\").value.trim() || !$(\"adminPass\").value) { $(\"loginErr\").textContent = \"กรุณากรอกชื่อผู้ใช้งานและรหัสผ่าน\"; $(\"loginErr\").hidden = false; return; }",
  "  $(\"loginGo\").disabled = true; $(\"loginErr\").hidden = true;",
  "  const c = [$(\"adminUser\").value, $(\"adminPass\").value];",
  "  try { last = await api.dashboard(...c); cred = c; $(\"loginOv\").hidden = true; render(last); openDash(); }",
  "  catch (err) { $(\"loginErr\").textContent = err.message; $(\"loginErr\").hidden = false; }",
  "  finally { $(\"loginGo\").disabled = false; }",
  "}",
  "let timer = null, loading = false;",
  "function stamp(ok, text){ const el = $(\"liveStrip\"); el.className = \"live\" + (MODE === \"demo\" ? \" demo\" : ok ? \"\" : \" err\"); $(\"liveText\").textContent = text; }",
  "async function refresh(){",
  "  if (loading) return; loading = true;",
  "  try {",
  "    last = await api.dashboard(...cred); render(last);",
  "    const t = new Date().toLocaleTimeString(\"th-TH\", {hour:\"2-digit\", minute:\"2-digit\", second:\"2-digit\"});",
  "    stamp(true, MODE === \"demo\" ? \"โหมดตัวอย่าง: แสดงข้อมูลสมมติ + คำตอบที่ส่งในหน้านี้\" : `ข้อมูลสดจาก Google Sheet · อัปเดตล่าสุด ${t} น. · รีเฟรชอัตโนมัติทุก 30 วินาที`);",
  "  } catch (err) { stamp(false, \"โหลดข้อมูลไม่สำเร็จ: \" + err.message + \" (จะลองใหม่อัตโนมัติ)\"); }",
  "  finally { loading = false; }",
  "}",
  "function openDash(){ $(\"dash\").hidden = false; document.body.style.overflow = \"hidden\"; refresh(); clearInterval(timer); timer = setInterval(() => { if (!document.hidden) refresh(); }, 30000); }",
  "$(\"refreshBtn\").onclick = refresh;",
  "$(\"closeDash\").onclick = () => { $(\"dash\").hidden = true; document.body.style.overflow = \"\"; clearInterval(timer); };",
  "",
  "const COLORS = {5:\"#0f9d7a\",4:\"#2f6fd6\",3:\"#f2a516\",2:\"#ef6c2f\",1:\"#d93838\"};",
  "const GRAD = k => `linear-gradient(90deg, color-mix(in srgb, ${COLORS[k]} 65%, white), ${COLORS[k]})`;",
  "function stats(rows){",
  "  return QUESTIONS.map((t,i) => {",
  "    const v = rows.map(r => +r.scores[i+1]).filter(x => x>=1 && x<=5), n = v.length;",
  "    const c = {5:0,4:0,3:0,2:0,1:0}; v.forEach(x => c[x]++);",
  "    const m = n ? v.reduce((a,b)=>a+b,0)/n : 0;",
  "    const sd = n > 1 ? Math.sqrt(v.reduce((a,x)=>a+(x-m)**2,0)/(n-1)) : 0;",
  "    return {i:i+1, t, c, n, m, sd};",
  "  });",
  "}",
  "const rowAvg = r => { const v = Object.values(r.scores).map(Number); return v.reduce((a,b)=>a+b,0)/N; };",
  "function bars(rows, key){",
  "  const m = {}; rows.forEach(r => { const g = m[r[key]] ||= {n:0, s:0}; g.n++; g.s += rowAvg(r); });",
  "  const e = Object.entries(m).sort((a,b)=>b[1].n-a[1].n);",
  "  return e.length ? e.map(([k,g]) => { const p = Math.round(g.n/rows.length*100), a = g.s/g.n, [lv, lt] = interp(a);",
  "    return `<div class=\"grp-row\"><span>${esc(k)}</span><span class=\"m\">${g.n} คน (${p}%) · เฉลี่ย <b>${a.toFixed(2)}</b> <span class=\"lv lv${lv}\">${lt}</span></span><span class=\"t\"><b style=\"width:${p}%;background:${COLORS[lv]}\"></b></span></div>`; }).join(\"\") : `<div class=\"empty\">ยังไม่มีข้อมูล</div>`;",
  "}",
  "const hbar = (label, m, sub, no) => { const [lv] = interp(m); return `<div class=\"hbar\"><span class=\"lab\">${no ? `<em style=\"background:${COLORS[lv]}\">${no}</em>` : \"\"}<span>${label}</span></span><span class=\"trk\"><i style=\"width:${m/5*100}%;background:${GRAD(lv)}\"></i></span><span class=\"v\">${m.toFixed(2)}<small>${sub}</small></span></div>`; };",
  "function drawGauge(pct){",
  "  const r = 86, C = 2*Math.PI*r, ticks = Array.from({length:40}, (_,k) => { const a = k/40*2*Math.PI; return `<line x1=\"${100+70*Math.sin(a)}\" y1=\"${100-70*Math.cos(a)}\" x2=\"${100+66*Math.sin(a)}\" y2=\"${100-66*Math.cos(a)}\" stroke=\"rgba(255,255,255,.25)\" stroke-width=\"1.5\"/>`; }).join(\"\");",
  "  $(\"gauge\").innerHTML = `<defs><linearGradient id=\"gG\" x1=\"0\" y1=\"0\" x2=\"1\" y2=\"1\"><stop offset=\"0\" stop-color=\"#5eead4\"/><stop offset=\"1\" stop-color=\"#facc15\"/></linearGradient></defs><circle cx=\"100\" cy=\"100\" r=\"${r}\" fill=\"none\" stroke=\"rgba(255,255,255,.15)\" stroke-width=\"13\"/>${ticks}<circle cx=\"100\" cy=\"100\" r=\"${r}\" fill=\"none\" stroke=\"url(#gG)\" stroke-width=\"13\" stroke-linecap=\"round\" stroke-dasharray=\"${C*pct/100} ${C}\" transform=\"rotate(-90 100 100)\"/>`;",
  "}",
  "const axis = () => `<div class=\"axis\"><span></span><div><span>0</span><span>1</span><span>2</span><span>3</span><span>4</span><span>5</span></div><span></span></div>`;",
  "function summarize(rows, S, ov){",
  "  const n = rows.length;",
  "  if (!n) { $(\"headline\").textContent = \"ยังไม่มีผู้ส่งแบบประเมิน เมื่อมีคนส่ง ผลสรุปจะขึ้นที่นี่อัตโนมัติ\"; $(\"kHi\").innerHTML = \"0.0<small>%</small>\"; $(\"kBest\").textContent = \"–\"; [\"byDim\",\"mix\",\"qChart\",\"tops\",\"bots\"].forEach(id => $(id).innerHTML = `<div class=\"empty\">ยังไม่มีข้อมูล</div>`); return; }",
  "  const dims = DIMS.map(([name, qs]) => { const v = rows.flatMap(r => qs.map(q => +r.scores[q])).filter(x => x>=1); return {name, qs, m: v.reduce((a,b)=>a+b,0)/v.length}; });",
  "  const sorted = [...S].sort((a,b) => b.m - a.m || a.i - b.i);",
  "  const best = sorted[0], worst = sorted[sorted.length-1], bestDim = [...dims].sort((a,b)=>b.m-a.m)[0];",
  "  const all = rows.flatMap(r => Object.values(r.scores).map(Number)), hi = all.filter(x => x >= 4).length / all.length * 100;",
  "  const aspects = dims.filter(d => d.qs.length > 1 || d.qs[0] !== 12), bestA = [...aspects].sort((a,b)=>b.m-a.m)[0];",
  "  $(\"headline\").innerHTML = `ผู้เข้าอบรม <b>${n} คน</b> พึงพอใจระดับ <b>${interp(ov)[1]}</b> คะแนนเฉลี่ย <b>${ov.toFixed(2)}</b> จาก 5 ด้านที่โดดเด่นที่สุดคือ<b>${esc(bestA.name.replace(/^ด้าน/,\"\"))}</b>` +",
  "    (worst.m < 4.5 ? ` และควรพัฒนา <b>ข้อ ${worst.i} ${esc(QSHORT[worst.i-1])}</b> (${worst.m.toFixed(2)})` : ` โดยทุกข้ออยู่ในระดับมากที่สุด (4.50 ขึ้นไป)`);",
  "  $(\"kHi\").innerHTML = `${hi.toFixed(1)}<small>%</small>`;",
  "  $(\"kBest\").textContent = bestA.name.replace(/^ด้าน/,\"\");",
  "  $(\"byDim\").innerHTML = dims.map(d => hbar(esc(d.name), d.m, `${(d.m/5*100).toFixed(1)}% · ข้อ ${d.qs.join(\", \")}`)).join(\"\");",
  "  $(\"qChart\").innerHTML = sorted.map(s => hbar(esc(QSHORT[s.i-1]), s.m, `${(s.m/5*100).toFixed(1)}%`, s.i)).join(\"\");",
  "  const c = {5:0,4:0,3:0,2:0,1:0}; all.forEach(x => c[x]++);",
  "  $(\"mix\").innerHTML = `<div class=\"mixbar\">${[5,4,3,2,1].filter(k=>c[k]).map(k => { const p = c[k]/all.length*100; return `<span style=\"width:${p}%;background:${COLORS[k]}\">${p >= 8 ? p.toFixed(0)+\"%\" : \"\"}</span>`; }).join(\"\")}</div>",
  "    <div class=\"mixleg\">${LEVELS.map(([k,l]) => `<span><i style=\"background:${COLORS[k]}\"></i>${l} <b>${(c[k]/all.length*100).toFixed(1)}%</b></span>`).join(\"\")}</div>`;",
  "  const li = s => `<li>${esc(QSHORT[s.i-1])} <b>${s.m.toFixed(2)}</b></li>`;",
  "  $(\"tops\").innerHTML = sorted.slice(0,3).map(li).join(\"\");",
  "  const weak = sorted.filter(s => s.m < 4.5).slice(-3).reverse();",
  "  $(\"bots\").innerHTML = weak.length ? weak.map(li).join(\"\") : \"<li>ทุกข้อได้ 4.50 ขึ้นไป</li>\";",
  "}",
  "function render(d){",
  "  const rows = d.responses || [], S = stats(rows), n = rows.length;",
  "  const all = rows.flatMap(r => Object.values(r.scores).map(Number));",
  "  const ov = all.length ? all.reduce((a,b)=>a+b,0)/all.length : 0;",
  "  $(\"kCount\").innerHTML = `${n} <small>คน</small>`;",
  "  $(\"kAvg\").innerHTML = `${ov.toFixed(2)} <small>/ 5.00</small>`;",
  "  $(\"kPct\").textContent = (ov/5*100).toFixed(1); drawGauge(n ? ov/5*100 : 0);",
  "  $(\"kLvl\").textContent = n ? interp(ov)[1] : \"–\";",
  "  summarize(rows, S, ov);",
  "  $(\"qTable\").innerHTML = n ? S.map(s => {",
  "    const [lv, lt] = interp(s.m);",
  "    const dist = [5,4,3,2,1].map(k => s.c[k] ? `<span title=\"${k}: ${s.c[k]} คน\" style=\"width:${s.c[k]/s.n*100}%;background:${COLORS[k]}\"></span>` : \"\").join(\"\");",
  "    return `<tr><td>${s.i}</td><td class=\"tx\">${esc(s.t)}</td>${[5,4,3,2,1].map(k=>`<td class=\"hide-s\">${s.c[k]}</td>`).join(\"\")}<td><div class=\"dist\">${dist}</div></td><td class=\"av\">${s.m.toFixed(2)}</td><td>${s.sd.toFixed(2)}</td><td>${(s.m/5*100).toFixed(1)}%</td><td><span class=\"lv lv${lv}\">${lt}</span></td></tr>`;",
  "  }).join(\"\") : `<tr><td colspan=\"12\" class=\"empty\">ยังไม่มีผู้ส่งแบบประเมิน</td></tr>`;",
  "  $(\"byRole\").innerHTML = bars(rows, \"role\");",
  "  $(\"byDept\").innerHTML = bars(rows, \"department\");",
  "  const sg = rows.filter(r => r.suggestion);",
  "  $(\"suggList\").innerHTML = sg.length ? sg.map(r => `<div>${esc(r.suggestion)}<small>${esc(r.role)} · ${esc(r.department)}</small></div>`).join(\"\") : `<div class=\"empty\">ยังไม่มีข้อเสนอแนะ</div>`;",
  "  $(\"indivList\").innerHTML = n ? [...rows].reverse().map(r => {",
  "    const v = Object.values(r.scores).map(Number), a = v.reduce((x,y)=>x+y,0)/N;",
  "    return `<div class=\"indiv\"><div><b>${esc(r.role)}</b> · ${esc(r.department)}<small>${esc(r.timestamp)}</small></div><span class=\"lv lv${interp(a)[0]}\">${a.toFixed(2)}</span></div>`;",
  "  }).join(\"\") : `<div class=\"empty\">ยังไม่มีข้อมูล</div>`;",
  "  const link = $(\"sheetLink\");",
  "  if (/^https:\\/\\//.test(d.sheetUrl || \"\")) { link.href = d.sheetUrl; link.hidden = false; } else link.hidden = true;",
  "  const url = GAS_URL || d.appUrl || \"\";",
  "  $(\"sharePanel\").hidden = !/^https:\\/\\//.test(url);",
  "  if (url && url !== shownUrl) { shownUrl = url; $(\"appUrl\").textContent = url; drawQr($(\"qr\"), url, 300); }",
  "}",
  "let shownUrl = \"\";",
  "function drawQr(el, url, size){",
  "  el.innerHTML = \"\";",
  "  if (typeof QRCode === \"undefined\") { el.textContent = \"โหลด QR ไม่ได้\"; return; }",
  "  new QRCode(el, {text:url, width:size, height:size, correctLevel:QRCode.CorrectLevel.M});",
  "}",
  "$(\"copyUrl\").onclick = async () => { try { await navigator.clipboard.writeText(shownUrl); msg(\"คัดลอกลิงก์แล้ว\", shownUrl, \"ok\"); } catch { msg(\"คัดลอกไม่ได้\", \"เลือกข้อความลิงก์แล้วคัดลอกเอง\"); } };",
  "$(\"bigQr\").onclick = () => { drawQr($(\"qrBig\"), shownUrl, 600); $(\"qrOv\").hidden = false; };",
  "$(\"qrClose\").onclick = () => $(\"qrOv\").hidden = true;",
  "$(\"csvBtn\").onclick = () => {",
  "  const rows = (last && last.responses) || [];",
  "  const q = v => `\"${String(v ?? \"\").replace(/\"/g,'\"\"')}\"`;",
  "  const head = [\"เวลาที่ส่ง\",\"วิชาชีพ/ตำแหน่ง\",\"โรงพยาบาล/หน่วยงาน\", ...QUESTIONS.map((_,i)=>\"ข้อ \"+(i+1)), \"รวม\",\"เฉลี่ย\",\"ร้อยละ\",\"ระดับ\",\"ข้อเสนอแนะ\"];",
  "  const lines = rows.map(r => { const v = QUESTIONS.map((_,i)=>+r.scores[i+1]); const t = v.reduce((a,b)=>a+b,0), a = t/N;",
  "    return [r.timestamp, r.role, r.department, ...v, t, a.toFixed(2), (a/5*100).toFixed(1), interp(a)[1], r.suggestion].map(q).join(\",\"); });",
  "  const blob = new Blob([\"\\ufeff\" + [head.map(q).join(\",\"), ...lines].join(\"\\r\\n\")], {type:\"text/csv;charset=utf-8\"});",
  "  const a = document.createElement(\"a\"); a.href = URL.createObjectURL(blob); a.download = \"ผลประเมิน-AMS-Workshop.csv\";",
  "  document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 2000);",
  "};",
  "",
  "$(\"copyBtn\").onclick = async () => {",
  "  if (!last) return;",
  "  const rows = last.responses || [], S = stats(rows);",
  "  const all = rows.flatMap(r => Object.values(r.scores).map(Number));",
  "  const ov = all.length ? all.reduce((a,b)=>a+b,0)/all.length : 0;",
  "  let t = \"รายงานสรุปผลการประเมินความพึงพอใจ\\nโครงการส่งเสริมการใช้ยาต้านจุลชีพอย่างสมเหตุผล (Siriraj Antimicrobial Stewardship Workshop)\\nวันที่ 2 ธันวาคม 2569 ณ ห้องประชุมพงษ์ศักดิ์ เทียมสอาด รพ.ศรีสังวรสุโขทัย\\n\\n\";",
  "  t += `จำนวนผู้ตอบ ${rows.length} คน\\nคะแนนเฉลี่ยภาพรวม ${ov.toFixed(2)} / 5.00 (ร้อยละ ${(ov/5*100).toFixed(1)}) ระดับ${rows.length?interp(ov)[1]:\"-\"}\\n\\nข้อ\\tรายการ\\tเฉลี่ย\\tS.D.\\tร้อยละ\\tแปลผล\\n`;",
  "  S.forEach(s => t += `${s.i}\\t${s.t}\\t${s.m.toFixed(2)}\\t${s.sd.toFixed(2)}\\t${(s.m/5*100).toFixed(1)}%\\t${interp(s.m)[1]}\\n`);",
  "  const sg = rows.filter(r => r.suggestion);",
  "  t += \"\\nคะแนนรายด้าน\\n\";",
  "  DIMS.forEach(([name, qs]) => { const v = rows.flatMap(r => qs.map(q => +r.scores[q])).filter(x => x>=1); const m = v.length ? v.reduce((a,b)=>a+b,0)/v.length : 0; t += `${name} (ข้อ ${qs.join(\", \")})\\t${m.toFixed(2)}\\t${(m/5*100).toFixed(1)}%\\t${interp(m)[1]}\\n`; });",
  "  if (sg.length) { t += \"\\nข้อเสนอแนะ\\n\"; sg.forEach(r => t += `- ${r.suggestion} (${r.role}, ${r.department})\\n`); }",
  "  try { await navigator.clipboard.writeText(t); msg(\"คัดลอกแล้ว\", \"วางลงใน Word หรือ Excel ได้ทันที (ตารางคั่นด้วย Tab)\", \"ok\"); }",
  "  catch { msg(\"คัดลอกไม่ได้\", \"เบราว์เซอร์นี้ไม่อนุญาตการคัดลอก — ใช้ปุ่ม เปิด Google Sheet แทน\"); }",
  "};",
  "document.addEventListener(\"keydown\", e => { if (e.key === \"Escape\") [\"msgOv\",\"loginOv\",\"qrOv\"].forEach(id => $(id).hidden = true); });",
  "$(\"downBtn\").onclick = () => $(\"evaluationForm\").scrollIntoView({behavior:\"smooth\", block:\"start\"});",
  "update();",
  "}",
  "</script>",
  "</body>",
  "</html>",
  ""
].join('\n');
