/**
 * 聖誕卡片：收單到 Google 試算表
 * 貼進試算表的「擴充功能 → Apps Script」，再部署成網頁應用程式。步驟見 HANDOFF.md。
 * @OnlyCurrentDoc 授權時只要求這一份試算表的權限，不碰你其他的試算表
 */
const HEADER = ['更新時間', '名字', '類別', '飲料', '甜度', '冰塊', '金額', '裝置代號'];   // 裝置代號要放最後一欄
// 價目表：名稱要和該版 index.html 的 MENU 一致；查不到的金額留空
const prices = t => Object.fromEntries([...t.matchAll(/(\S+) (\d+)/g)].map(m => [m[1], +m[2]]));
// 每個版本收到各自的分頁。網頁沒帶 sheet 時（國泰版）照舊寫進「訂單」
// 結單時間要和各版本 index.html 的 DEADLINE 一起改
const BOOKS = {
  '': {
    name: '訂單',
    deadline: new Date('2026-12-29T11:00:00+08:00'),
    // 一沐日 台北吳興店 價目（2026-12-23 抄自官網門市頁）
    price: prices(
      '糯米香茶 45 島韻紅茶 40 炭焙烏龍 40 油切蕎麥茶 40 手採高山青 40 輕香烏龍綠 45 ' +
      '芭樂紅柚 65 牡丹紅柚 70 粉粿牡丹紅柚 85 牡丹高山青 60 牡丹蕎麥茶 60 粉粿牡丹檸檬 70 粉粿桂花檸檬 70 粉粿黑糖檸檬 70 ' +
      '酸梅湯烏龍綠 65 輕檸烏龍綠 65 糯香檸檬茶 65 檸檬高山青 60 檸檬紅茶 60 荔枝蘆薈 65 桂花蕎麥茶 60 荔枝烏龍 60 ' +
      '芭樂甘露 75 逮丸奶茶 75 粉粿黑糖奶茶 70 極黑芝麻奶茶 70 嫩仙草奶茶 65 糯香奶茶 60 烏龍綠奶茶 60 黃金蕎麥奶茶 55 島韻紅奶茶 55 烏龍奶茶 55 高山青奶茶 55 ' +
      '奶蓋糯香茶 75 奶蓋烏龍綠 75 奶蓋島韻紅 70 奶蓋高山青 70 奶蓋蕎麥茶 70 奶蓋烏龍茶 70 ' +
      '冬瓜仙草蜜 55 冬瓜檸檬 55 冬瓜紅茶 50 冬瓜青茶 50 冬瓜蕎麥茶 50 冬瓜烏龍茶 50 ' +
      '極黑芝麻鮮奶茶 85 糯香鮮奶茶 80 烏龍綠鮮奶茶 80 蕎麥鮮奶茶 75 烏龍鮮奶茶 75 島韻紅鮮奶茶 75 高山青鮮奶茶 75 粉粿黑糖鮮奶茶 85'),
  },
  amdesign: {
    name: '早設計訂單',
    deadline: new Date('2026-12-31T11:00:00+08:00'),
    // 大茗本位製茶堂 價目（2026-12-24 抄自「你訂」台北龍山寺店大杯，伊通店可能略有不同）
    price: prices(
      '玉露青茶 40 桂花青茶 45 炭燒青茶 40 紅玉紅茶 40 翡翠綠茶 40 熟成油切蕎麥 40 冷萃東方美人 59 冷萃半熟金萱 59 ' +
      '老奶奶的鳳梨田 70 蘋果玉露青 70 甘蔗玉露青 65 檸檬桂花青 69 柳橙翡翠青 70 ' +
      '御品冬瓜露 40 冬瓜玉露青 50 纖檸冬瓜露 55 ' +
      '酪梨奶蓋紅玉 70 酪梨奶蓋綠茶 70 酪梨奶蓋烏龍 70 酪梨奶蓋冬瓜露 70 緋紅絲絨可可奶蓋 85 ' +
      '玉露奶青 65 桂花奶青 65 懷舊經典奶茶 60 鐵觀音奶茶 60 翡翠奶綠 60 熟成蕎麥奶茶 65 珍珠奶茶 65 烤糖蕎麥凍奶青 75 珈琲粉粿蕎麥奶 75 ' +
      '紅茶拿鐵 70 翡翠拿鐵 70 鐵觀音拿鐵 70 珍珠粉粿牛奶 75 仙草嫩奶 70 絲絨可可歐蕾 85'),
  },
};

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const o = JSON.parse(e.postData.contents);
    const book = BOOKS[clean(o.sheet, 20)];
    if (!book) return reply({ ok: false, error: 'bad_request' });
    if (new Date() > book.deadline) return reply({ ok: false, error: 'closed' });
    const id = clean(o.id, 60), drink = clean(o.drink, 20);
    if (!id || !drink) return reply({ ok: false, error: 'bad_request' });

    const sheet = getSheet(book.name);
    const row = [new Date(), clean(o.name, 20) || '沒有名字', clean(o.category, 10), drink, clean(o.sweet, 10), clean(o.ice, 10), book.price[drink] || '', id];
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

function getSheet(name) {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = book.getSheetByName(name);
  if (!sheet) { sheet = book.insertSheet(name); sheet.appendRow(HEADER); sheet.setFrozenRows(1); }
  return sheet;
}

/** 只留短文字，並避免內容被試算表當成公式 */
function clean(v, max) {
  const t = String(v == null ? '' : v).trim().slice(0, max);
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}

function reply(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
