// 應用文事件簿・排行榜（貼到 Google 試算表的「擴充功能 → Apps Script」）
const SHEET = '成績';
const HEAD = ['時間', '班級', '偵探', '分數', '答對率(%)', '用時(秒)', '紀錄ID'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(SHEET);
  if (!s) { s = ss.insertSheet(SHEET); s.appendRow(HEAD); s.setFrozenRows(1); }
  return s;
}
function clean_(v, n) {
  let t = String(v == null ? '' : v).replace(/[\r\n\t]/g, ' ').trim().slice(0, n);
  if (/^[=+\-@]/.test(t)) t = "'" + t;          // 避免被當成公式
  return t;
}
function num_(v, max) { const x = Math.round(Number(v) || 0); return Math.max(0, Math.min(max, x)); }

// 學生完成遊戲時寫入成績（同一筆紀錄ID只保留最高分）
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    const row = [new Date(), clean_(d.cls, 6), clean_(d.name, 16), num_(d.score, 99999), num_(d.acc, 100), num_(d.t, 36000), clean_(d.rid, 24)];
    if (!row[2] || !row[6]) return ContentService.createTextOutput('skip');
    const s = sheet_();
    const last = s.getLastRow();
    if (last > 1) {
      const ids = s.getRange(2, 7, last - 1, 1).getValues();
      for (let i = 0; i < ids.length; i++) {
        if (ids[i][0] === row[6]) {
          const old = s.getRange(i + 2, 4).getValue();
          if (row[3] >= old) s.getRange(i + 2, 1, 1, 7).setValues([row]);
          return ContentService.createTextOutput('updated');
        }
      }
    }
    s.appendRow(row);
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

// 網站讀取排行榜（?cls=904 只看某班；同班同名只留最高分）
function doGet(e) {
  const p = (e && e.parameter) || {};
  const cls = String(p.cls || '').trim();
  const s = sheet_();
  const last = s.getLastRow();
  const vals = last > 1 ? s.getRange(2, 1, last - 1, 7).getValues() : [];
  const best = {};
  vals.forEach(r => {
    const o = { cls: String(r[1]).replace(/^'/, ''), name: String(r[2]).replace(/^'/, ''), score: Number(r[3]) || 0, acc: Number(r[4]) || 0, t: Number(r[5]) || 0, rid: String(r[6]) };
    if (cls && o.cls !== cls) return;
    const k = o.cls + '|' + o.name;
    if (!best[k] || o.score > best[k].score) best[k] = o;
  });
  const rows = Object.keys(best).map(k => best[k])
    .sort((a, b) => (b.score - a.score) || (b.acc - a.acc) || (a.t - b.t))
    .slice(0, 50);
  const json = JSON.stringify({ rows: rows });
  const cb = String(p.callback || '');
  if (/^[A-Za-z_$][\w$]{0,40}$/.test(cb)) {
    return ContentService.createTextOutput(cb + '(' + json + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}
