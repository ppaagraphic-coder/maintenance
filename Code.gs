// วางใน Extensions → Apps Script ของ Google Sheet แล้ว Deploy เป็น Web app (ดู README)
const TAB = 'items';
const KEY = ''; // รหัสแก้ไข: ตั้งเป็นข้อความอะไรก็ได้ (เว้นว่าง = ไม่ตรวจรหัส) แล้ว Deploy เวอร์ชันใหม่
const HEAD = ['id', 'เลขที่', 'ชื่อวัสดุ-อุปกรณ์', 'หมวด', 'สถานที่', 'ห้อง', 'ตำแหน่งละเอียด', 'หมายเหตุ', 'รูป', 'ผัง', 'x', 'y', 'แก้ไขล่าสุด', 'c', 'pl'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(TAB);
  if (!s) {
    s = ss.insertSheet(TAB);
    s.appendRow(HEAD);
    s.setFrozenRows(1);
    s.getRange(1, 1, 1, HEAD.length).setFontWeight('bold').setBackground('#e4ebe6');
    s.getRangeList(['A:B', 'F:F']).setNumberFormat('@'); // เก็บเป็นข้อความ กันเลขห้อง/เลขที่ถูกแปลง
  }
  return s;
}
const out_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const item_ = r => ({ id: String(r[0]), no: String(r[1]), name: r[2], cn: r[3], pn: r[4], rm: String(r[5]), d: r[6], note: r[7], img: r[8],
  pin: r[9] ? { p: r[9], x: +r[10], y: +r[11] } : null, t: +r[12], c: +r[13], pl: +r[14] });

function doGet(e) {
  if (e.parameter.a != 'get' && KEY && e.parameter.k != KEY) return out_({ err: 'auth' }); // ดึงทั้งรายการต้องมีรหัส; ดูทีละชิ้น (หน้า QR) ไม่ต้อง
  const rows = sheet_().getDataRange().getValues().slice(1).filter(r => r[0]);
  if (e.parameter.a == 'get') {
    const r = rows.find(r => String(r[0]) == e.parameter.id);
    return out_(r ? item_(r) : null);
  }
  const m = {};
  rows.forEach(r => m[r[0]] = item_(r));
  return out_(m);
}

function doPost(e) {
  const b = JSON.parse(e.postData.contents), lock = LockService.getScriptLock();
  if (KEY && b.key !== KEY) return out_({ err: 'auth' });
  lock.waitLock(20000);
  try {
    const s = sheet_(), id = String(b.a == 'del' ? b.id : b.item.id);
    const ids = s.getRange(1, 1, s.getLastRow(), 1).getValues().map(r => String(r[0]));
    const i = ids.indexOf(id), old = i > 0 ? s.getRange(i + 1, 1, 1, HEAD.length).getValues()[0] : null;
    if (b.a == 'del') {
      if (old) { trash_(old[8]); s.deleteRow(i + 1); }
      return out_({ ok: 1 });
    }
    const o = b.item;
    if (old && old[8] && old[8] != o.img) trash_(old[8]);
    const img = photo_(o);
    const row = [o.id, o.no, o.name, o.cn, o.pn, o.rm || '', o.d || '', o.note || '', img,
      o.pin ? o.pin.p : '', o.pin ? o.pin.x : '', o.pin ? o.pin.y : '', o.t, o.c, o.pl];
    if (old) s.getRange(i + 1, 1, 1, HEAD.length).setValues([row]); else s.appendRow(row);
    return out_({ ok: 1, img: img });
  } finally { lock.releaseLock(); }
}

// รูป base64 -> ไฟล์ใน Drive โฟลเดอร์ inventory-photos (ใครมีลิงก์ดูได้) แล้วเก็บ URL ลงชีต
function photo_(o) {
  if (!/^data:image/.test(o.img || '')) return o.img || '';
  const f = DriveApp.getFoldersByName('inventory-photos');
  const dir = f.hasNext() ? f.next() : DriveApp.createFolder('inventory-photos');
  const file = dir.createFile(Utilities.newBlob(Utilities.base64Decode(o.img.split(',')[1]), 'image/jpeg', o.id + '.jpg'));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w800';
}
function trash_(url) {
  const m = /id=([\w-]+)/.exec(url || '');
  if (m) try { DriveApp.getFileById(m[1]).setTrashed(true); } catch (e) {}
}
