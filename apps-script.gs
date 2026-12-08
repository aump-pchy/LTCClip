/**
 * Google Apps Script — รับคะแนนจากหน้า index.html แล้วเก็บลง Google Sheet
 *
 * วิธีติดตั้ง
 * 1. สร้าง Google Sheet ใหม่ → เมนู ส่วนขยาย → Apps Script
 * 2. วางโค้ดนี้ทั้งหมด → บันทึก
 * 3. ทำให้ใช้งานได้ (Deploy) → การทำให้ใช้งานได้รายการใหม่ → ประเภท: เว็บแอป
 *      - ดำเนินการในฐานะ: ฉัน
 *      - ผู้ที่มีสิทธิ์เข้าถึง: ทุกคน
 * 4. คัดลอก URL ที่ลงท้ายด้วย /exec ไปใส่ CONFIG.sheetUrl ใน index.html
 *
 * ผลลัพธ์: ชีต "Scores" (คะแนนดิบ กรรมการ × คลิป) และ "Summary" (เฉลี่ย + อันดับ) อัปเดตทุกครั้งที่มีคนส่ง
 * กรรมการคนเดิมส่งซ้ำ = ทับแถวเดิม ไม่ซ้ำซ้อน
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const p = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName('Scores') || ss.insertSheet('Scores');
    const head = ['เวลา', 'กรรมการ', 'รหัส', 'ชื่อผลงาน', 'ทีม', ...p.criteria, 'รวม', 'ครบ', 'ความคิดเห็น'];
    if (sh.getLastRow() === 0) {
      sh.appendRow(head);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, head.length).setFontWeight('bold');
    }
    const data = sh.getDataRange().getValues();
    const now = new Date();
    p.rows.forEach((r) => {
      const row = [now, p.judge, r.code, r.title, r.team, ...r.scores, r.total, r.complete ? 'ครบ' : 'ไม่ครบ', r.note];
      const i = data.findIndex((d, k) => k > 0 && d[1] === p.judge && d[2] === r.code);
      if (i > 0) sh.getRange(i + 1, 1, 1, row.length).setValues([row]);
      else { sh.appendRow(row); data.push(row); }
    });
    buildSummary(ss, p.criteria.length);
    return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

/** สรุป: เฉลี่ยคะแนนรวมจากกรรมการที่ให้ "ครบ" แล้ว จัดอันดับมาก → น้อย */
function buildSummary(ss, nCrit) {
  const data = ss.getSheetByName('Scores').getDataRange().getValues();
  const totalCol = 5 + nCrit, doneCol = totalCol + 1;
  const map = {};
  data.slice(1).forEach((d) => {
    const k = d[2];
    map[k] = map[k] || { code: d[2], title: d[3], team: d[4], totals: [], judges: [] };
    if (d[doneCol] === 'ครบ') { map[k].totals.push(Number(d[totalCol])); map[k].judges.push(d[1]); }
  });
  const list = Object.values(map).map((x) => ({
    ...x, avg: x.totals.length ? x.totals.reduce((a, b) => a + b, 0) / x.totals.length : 0,
  })).sort((a, b) => b.avg - a.avg);

  const sum = ss.getSheetByName('Summary') || ss.insertSheet('Summary');
  sum.clear();
  const out = [['อันดับ', 'รหัส', 'ชื่อผลงาน', 'ทีม', 'คะแนนเฉลี่ย', 'จำนวนกรรมการ', 'กรรมการ']];
  let rank = 0, prev = null;
  list.forEach((x, i) => {
    const v = Math.round(x.avg * 100) / 100;
    if (v !== prev) { rank = i + 1; prev = v; }
    out.push([x.totals.length ? rank : '-', x.code, x.title, x.team, v, x.totals.length, x.judges.join(', ')]);
  });
  sum.getRange(1, 1, out.length, out[0].length).setValues(out);
  sum.getRange(1, 1, 1, out[0].length).setFontWeight('bold');
  sum.setFrozenRows(1);
}

function doGet() {
  return ContentService.createTextOutput('Clip score endpoint is running ✓');
}
