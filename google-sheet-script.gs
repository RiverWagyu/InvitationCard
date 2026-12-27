// วางโค้ดนี้ใน Google Sheet: ส่วนขยาย (Extensions) > Apps Script
// แล้ว Deploy > New deployment > Web app > Execute as: Me > Who has access: Anyone
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const d = JSON.parse(e.postData.contents);
    let name = String(d.name || "").trim().slice(0, 60);
    const count = Math.floor(Number(d.count));
    const id = String(d.id || "").replace(/[^a-z0-9]/gi, "").slice(0, 40);
    if (!name || !id || !(count >= 1 && count <= 20)) return out({ ok: false });
    if (/^[=+\-@]/.test(name)) name = "'" + name;   // กันไม่ให้ชื่อกลายเป็นสูตร

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName("Guests");
    if (!sh) {
      sh = ss.insertSheet("Guests");
      sh.appendRow(["เวลา", "ชื่อ", "จำนวนคน (รวมตัวเอง)", "รหัส", "รวมทั้งหมด (คน)"]);
      sh.getRange("F1").setFormula("=SUM(C2:C)");
      sh.setFrozenRows(1);
    }
    // แขกคนเดิมแก้ไขคำตอบ = แก้แถวเดิม ไม่เพิ่มแถวใหม่
    const ids = sh.getRange(1, 4, sh.getLastRow(), 1).getValues().map(r => "" + r[0]);
    const at = ids.indexOf("g" + id);
    const row = at > 0 ? at + 1 : sh.getLastRow() + 1;
    sh.getRange(row, 1, 1, 4).setValues([[new Date(), name, count, "g" + id]]);
    SpreadsheetApp.flush();
    return out({ ok: true });
  } catch (err) {
    return out({ ok: false });
  } finally {
    lock.releaseLock();
  }
}
function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
