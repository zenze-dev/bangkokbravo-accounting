/**
 * Bangkok Bravo บัญชี — ที่เก็บข้อมูล (Google Apps Script + Google Sheet)
 * ข้อมูลอยู่ในชีต "data" ของสเปรดชีตนี้: id | json | updated
 * เปลี่ยนรหัสผ่านได้ที่ PASSWORD แล้ว Deploy > Manage deployments > Edit > New version
 */
const PASSWORD = 'CHANGE-ME'; // ตั้งรหัสผ่านของโรงเรียนที่นี่ (ห้าม commit รหัสจริงขึ้น GitHub)

function doGet() { return out({ ok: true, app: 'Bangkok Bravo accounting API' }); }

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (x) { return out({ error: 'bad' }); }
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('fails') || 0);
  if (fails >= 50) return out({ error: 'locked' });
  if (String(b.pw) !== PASSWORD) { cache.put('fails', String(fails + 1), 3600); return out({ error: 'badpw' }); }
  const sh = sheet_();
  if (b.op === 'pull') {
    const since = Number(b.since) || 0;
    const docs = rows_(sh).filter(r => r[2] > since).map(r => ({ id: r[0], j: r[1] }));
    return out({ now: Date.now(), docs: docs });
  }
  if (b.op === 'push') {
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      const now = Date.now();
      const v = rows_(sh), idx = {};
      v.forEach((r, i) => idx[r[0]] = i);
      (b.docs || []).forEach(d => {
        const row = [String(d.id), d.j == null ? '' : String(d.j), now];
        if (row[0] in idx) v[idx[row[0]]] = row; else { idx[row[0]] = v.length; v.push(row); }
      });
      if (v.length) sh.getRange(2, 1, v.length, 3).setValues(v);
      return out({ now: now });
    } finally { lock.releaseLock(); }
  }
  return out({ error: 'op' });
}

function sheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('data');
  if (!sh) {
    sh = ss.insertSheet('data');
    sh.getRange(1, 1, 1, 3).setValues([['id', 'json', 'updated']]);
    sh.getRange('A:B').setNumberFormat('@');
    sh.setFrozenRows(1);
  }
  return sh;
}
function rows_(sh) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 3).getValues().map(r => [String(r[0]), String(r[1]), Number(r[2]) || 0]);
}
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
