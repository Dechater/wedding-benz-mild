/**
 * รับคำตอบ RSVP จากเว็บการ์ดเชิญ แล้วบันทึกลง Google Sheet นี้
 * วิธีติดตั้งอยู่ใน README.md
 * ถ้าแขกคนเดิม (เครื่องเดิม) ส่งซ้ำ จะอัปเดตแถวเดิมแทนการเพิ่มแถวใหม่
 */
const SHEET_NAME = 'RSVP';
const HEADERS = ['ตอบเมื่อ', 'ชื่อ-นามสกุล', 'มาไหม', 'จำนวน', 'พักโรงแรม', 'อาหาร', 'โทร', 'ข้อความ', 'guestId'];
const STAY = { yes: 'พักที่โรงแรม', no: 'ไม่พัก', maybe: 'ยังไม่แน่ใจ' };

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const v = JSON.parse(e.postData.contents || '{}');
    const name = String(v.name || '').trim().slice(0, 120);
    if (!name || v.website) return json({ ok: false });
    const sheet = getSheet();
    const attending = v.attending === true;
    const row = [
      new Date(),
      clean(name),
      attending ? 'มา' : 'ไม่มา',
      attending ? Math.max(1, Math.min(10, Number(v.count) || 1)) : 0,
      attending ? (STAY[v.stay] || '') : '',
      clean(v.food),
      clean(v.phone),
      clean(v.note),
      clean(v.guestId),
    ];
    let target = 0;
    if (v.guestId) {
      const ids = sheet.getRange(2, 9, Math.max(sheet.getLastRow() - 1, 1), 1).getValues();
      const i = ids.findIndex(r => r[0] === String(v.guestId));
      if (i >= 0) target = i + 2;
    }
    if (!target) target = sheet.getLastRow() + 1;
    // เก็บเบอร์โทรและ guestId เป็นข้อความ เพื่อไม่ให้เลข 0 ข้างหน้าหายไป
    sheet.getRange(target, 7).setNumberFormat('@');
    sheet.getRange(target, 9).setNumberFormat('@');
    sheet.getRange(target, 1, 1, row.length).setValues([row]);
    return json({ ok: true });
  } catch (err) {
    return json({ ok: false });
  } finally {
    lock.releaseLock();
  }
}

function doGet() { return json({ ok: true, hello: 'RSVP endpoint is running' }); }

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  }
  return sh;
}

// กันสูตรแปลกปลอม (เช่นข้อความที่ขึ้นต้นด้วย =) และตัดความยาว
function clean(s) {
  s = String(s == null ? '' : s).slice(0, 1000);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
