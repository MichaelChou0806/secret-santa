/**
 * ZTest.gs — 只放在 Apps Script 編輯器用，不要部署（網站可以呼叫沒有底線結尾的函式）。
 * 部署新版本前先把這個檔清空，部署完再貼回來。
 */

/** 清除測試資料並填入正式名單（不抽籤、不開放、不寄信） */
function zResetForReal() {
  var props = PropertiesService.getScriptProperties();
  // 1. 停掉通知排程
  ScriptApp.getProjectTriggers().forEach(function (t) {
    var fn = t.getHandlerFunction();
    if (fn === 'processNotifications' || fn === 'processWishEmails') ScriptApp.deleteTrigger(t);
  });
  // 2. 狀態回「準備中」、刪除鎖定的環
  setSetting('狀態', STATUS.SETUP);
  props.deleteProperty('LOCKED_RING');
  // 3. 清空參加者 / 願望 / 避開 / 悄悄話（保留表頭與勾選框）
  var ppl = sheet_(SHEET.PEOPLE), n = Math.max(ppl.getMaxRows() - 1, 1);
  ppl.getRange(2, 1, n, 3).clearContent();
  ppl.getRange(2, 4, n, 1).uncheck();
  ppl.getRange(2, 5, n, PEOPLE_COLS.length - 4).clearContent();
  [SHEET.WISHES, SHEET.MESSAGES].forEach(function (name) {
    var sh = sheet_(name);
    if (sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
  });
  var r = sheet_(SHEET.RULES), rn = Math.max(r.getMaxRows() - 1, 1);
  r.getRange(2, 1, rn, 2).clearContent();
  r.getRange(2, 3, rn, 1).uncheck();
  // 4. 測試圖片移到垃圾桶（30 天內可復原）
  var files = imageFolder_().getFiles(), trashed = 0;
  while (files.hasNext()) { files.next().setTrashed(true); trashed++; }
  // 5. 正式名單
  // 正式名單只貼在編輯器裡，不要放進公開的 GitHub
  var real = [
    ['名字', 'email@example.com']
  ];
  ppl.getRange(2, 1, real.length, 2).setValues(real);
  Logger.log('完成。丟掉測試圖片 ' + trashed + ' 張；狀態：' + getSettings()['狀態'] +
    '；人數：' + getPeople().length + '；排程：' + ScriptApp.getProjectTriggers().length);
}
