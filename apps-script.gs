// ===== 教學影片庫 雲端同步程式 =====
// 1. 把下面這行的密碼改成你自己的（網頁連線時要輸入一樣的密碼）
const PASSWORD = '改成你的密碼';

const SHEET_NAME = '影片';
const HEAD = ['id', 'added', 'url', 'title', 'tags', 'note'];

function sheet_() {
  const ss = SpreadsheetApp.getActive();
  return ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
}
function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function safe_(s) {
  s = String(s == null ? '' : s);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

// 讀取清單
function doGet(e) {
  if (!e.parameter.token || e.parameter.token !== PASSWORD) return out_({ ok: false, error: '密碼錯誤' });
  const values = sheet_().getDataRange().getValues();
  const items = values.slice(1).filter(function (r) { return r[2]; }).map(function (r) {
    return {
      id: String(r[0]), added: Number(r[1]) || 0, url: String(r[2]), title: String(r[3]),
      tags: String(r[4]).split(/[,，、]/).map(function (s) { return s.trim(); }).filter(String),
      note: String(r[5])
    };
  });
  return out_({ ok: true, items: items });
}

// 儲存整份清單
function doPost(e) {
  const body = JSON.parse(e.postData.contents);
  if (!body.token || body.token !== PASSWORD) return out_({ ok: false, error: '密碼錯誤' });
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_();
    const rows = [HEAD].concat((body.items || []).map(function (i) {
      return [safe_(i.id), Number(i.added) || 0, safe_(i.url), safe_(i.title), safe_((i.tags || []).join(', ')), safe_(i.note)];
    }));
    sh.clearContents();
    sh.getRange(1, 1, rows.length, HEAD.length).setValues(rows);
    sh.setFrozenRows(1);
    return out_({ ok: true, count: rows.length - 1 });
  } finally {
    lock.releaseLock();
  }
}
