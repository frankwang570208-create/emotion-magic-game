/**
 * 心情魔法學校：闖關報告存進 Google 試算表
 * 用法：在試算表裡「擴充功能 > Apps Script」貼上這段，
 * 再「部署 > 新增部署作業 > 網頁應用程式」，把網址貼到網站的「大人引導」設定。
 */
var DETAIL = '作答明細';
var SUMMARY = '闖關摘要';

function doPost(e) {
  var data = JSON.parse(e.postData.contents);
  save_(data);
  return ContentService.createTextOutput(JSON.stringify({ ok: true }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  if (e && e.parameter && e.parameter.d) {
    save_(JSON.parse(e.parameter.d));
    return HtmlService.createHtmlOutput(
      '<div style="font-family:sans-serif;font-size:22px;padding:30px">' +
      '已經儲存到 Google 試算表！可以關閉這個分頁。</div>');
  }
  return ContentService.createTextOutput('心情魔法學校儲存服務已啟用');
}

function save_(d) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var now = new Date();

    var s1 = ss.getSheetByName(SUMMARY) || ss.insertSheet(SUMMARY);
    if (s1.getLastRow() === 0) {
      s1.appendRow(['儲存時間', '小朋友', '魔法徽章', '第一課答對率', '第二課答對率',
                    '第三課答對率', '第四課答對率', '開心小罐子', '心情簽到']);
      s1.setFrozenRows(1);
    }
    var rates = (d.rates || []).slice(0, 4);
    while (rates.length < 4) rates.push('');
    s1.appendRow([now, d.name || '', d.badges + ' / 4'].concat(rates).concat([d.jar || 0, d.checkin || '']));

    var s2 = ss.getSheetByName(DETAIL) || ss.insertSheet(DETAIL);
    if (s2.getLastRow() === 0) {
      s2.appendRow(['儲存時間', '小朋友', '課別', '環節', '項目', '題目或情境', '孩子的作答', '結果']);
      s2.setFrozenRows(1);
    }
    var rows = (d.rows || []).map(function (r) {
      return [now, d.name || ''].concat(r.slice(0, 6));
    });
    if (rows.length) {
      s2.getRange(s2.getLastRow() + 1, 1, rows.length, 8).setValues(rows);
    }
  } finally {
    lock.releaseLock();
  }
}
