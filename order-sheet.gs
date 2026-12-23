/**
 * 聖誕卡片：收單到 Google 試算表
 * 貼進試算表的「擴充功能 → Apps Script」，再部署成網頁應用程式。步驟見 HANDOFF.md。
 * @OnlyCurrentDoc 授權時只要求這一份試算表的權限，不碰你其他的試算表
 */
const SHEET_NAME = '訂單';
const DEADLINE = new Date('2026-12-29T11:00:00+08:00');   // 和 index.html 的 DEADLINE 一起改
const HEADER = ['更新時間', '名字', '類別', '飲料', '甜度', '冰塊', '裝置代號'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    if (new Date() > DEADLINE) return reply({ ok: false, error: 'closed' });
    const o = JSON.parse(e.postData.contents);
    const id = clean(o.id, 60), drink = clean(o.drink, 20);
    if (!id || !drink) return reply({ ok: false, error: 'bad_request' });

    const sheet = getSheet();
    const row = [new Date(), clean(o.name, 20) || '沒有名字', clean(o.category, 10), drink, clean(o.sweet, 10), clean(o.ice, 10), id];
    // 同一台裝置重送時覆蓋原本那列，不會多一杯
    const last = sheet.getLastRow();
    const ids = last > 1 ? sheet.getRange(2, HEADER.length, last - 1, 1).getValues().map(r => String(r[0])) : [];
    const at = ids.indexOf(id);
    if (at >= 0) sheet.getRange(at + 2, 1, 1, HEADER.length).setValues([row]);
    else sheet.appendRow(row);
    return reply({ ok: true });
  } catch (err) {
    return reply({ ok: false, error: 'server' });
  } finally {
    lock.releaseLock();
  }
}

/** 用瀏覽器打開網頁應用程式網址時，看到 ok 就代表部署成功。這裡不會顯示任何訂單。 */
function doGet() { return reply({ ok: true }); }

function getSheet() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = book.getSheetByName(SHEET_NAME);
  if (!sheet) { sheet = book.insertSheet(SHEET_NAME); sheet.appendRow(HEADER); sheet.setFrozenRows(1); }
  return sheet;
}

/** 只留短文字，並避免內容被試算表當成公式 */
function clean(v, max) {
  const t = String(v == null ? '' : v).trim().slice(0, max);
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}

function reply(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
