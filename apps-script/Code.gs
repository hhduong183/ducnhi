// Google Apps Script: gắn vào Google Sheet để lưu & đồng bộ check-in.
// Sheet "Checkin": danh sách khách đã đến (cột A = id, B = timestamp ms).
// Sheet "State": ô A1 = JSON danh sách khách phát sinh.
const CHECKIN = 'Checkin';
const STATE = 'State';
const HEADER = ['ID', 'Timestamp', 'Giờ check-in', 'Nhóm bàn', 'Số bàn', 'Quan hệ', 'Xưng danh', 'Tên khách', 'Số người', 'Phát sinh'];

function sheet_(name, header) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (header) sh.appendRow(header);
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function readState_() {
  const sh = sheet_(CHECKIN, HEADER);
  const last = sh.getLastRow();
  const arrived = {};
  if (last > 1) {
    sh.getRange(2, 1, last - 1, 2).getValues().forEach(r => { if (r[0]) arrived[r[0]] = Number(r[1]); });
  }
  const raw = sheet_(STATE).getRange('A1').getValue();
  let custom = [];
  try { custom = raw ? JSON.parse(raw) : []; } catch (e) {}
  return { arrived, custom };
}

function doGet() {
  return json_(readState_());
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const a = JSON.parse(e.postData.contents);
    const sh = sheet_(CHECKIN, HEADER);
    const ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => r[0]) : [];
    const idx = ids.indexOf(a.id);

    if (a.action === 'check') {
      if (idx === -1) {
        const r = a.row || {};
        sh.appendRow([a.id, a.ts, new Date(a.ts), r.group, r.tables, r.relation, r.title, r.name, r.count, r.isCustom ? 'x' : '']);
      }
    } else if (a.action === 'uncheck') {
      if (idx !== -1) sh.deleteRow(idx + 2);
    } else if (a.action === 'addCustom') {
      const st = readState_();
      if (!st.custom.some(c => c.id === a.guest.id)) st.custom.unshift(a.guest);
      sheet_(STATE).getRange('A1').setValue(JSON.stringify(st.custom));
    } else if (a.action === 'reset') {
      if (sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
      sheet_(STATE).getRange('A1').setValue('[]');
    }
    return json_(Object.assign({ ok: true }, readState_()));
  } finally {
    lock.releaseLock();
  }
}
