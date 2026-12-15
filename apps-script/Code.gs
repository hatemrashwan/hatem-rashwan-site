// موقع حاتم رشوان: يقرأ الكورسات من الشيت ويعدّ الزيارات
// يتنشر كـ Web app: Execute as = Me, Who has access = Anyone

const TZ = 'Africa/Cairo';

function doGet(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (e && e.parameter && e.parameter.visit === '1') logVisit_(ss);
  const out = { courses: readCourses_(ss), today: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd') };
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function readCourses_(ss) {
  const sh = ss.getSheetByName('الكورسات');
  const rows = sh.getDataRange().getValues().slice(1);
  return rows.filter(r => r[2] !== '' || r[3] !== '').map(r => ({
    show: r[0] === true,
    open: r[1] === true,
    lvl: String(r[2]).trim(),
    name: String(r[3]).trim(),
    type: String(r[4]).trim(),
    days: String(r[5]).trim(),
    time: String(r[6]).trim(),
    start: r[7] instanceof Date ? Utilities.formatDate(r[7], TZ, 'yyyy-MM-dd') : String(r[7]).trim(),
    seats: String(r[8]).trim(),
    hideAfter: Number(r[9]) || 10
  }));
}

function logVisit_(ss) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    const sh = ss.getSheetByName('الزيارات');
    const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
    const last = sh.getLastRow();
    if (last >= 4) {
      const v = sh.getRange(last, 1).getValue();
      const d = v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v);
      if (d === today) {
        const c = sh.getRange(last, 2);
        c.setValue((Number(c.getValue()) || 0) + 1);
        return;
      }
    }
    sh.appendRow([today, 1]);
  } finally {
    lock.releaseLock();
  }
}
