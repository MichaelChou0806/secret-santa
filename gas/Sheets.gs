/**
 * Sheets.gs — 試算表與 Drive 存取
 *
 * 工作表（名稱與欄位都是中文，主持人直接看得懂）：
 *   設定     活動設定（項目 / 值）
 *   參加者   名單與狀態（主持人只需要填「名字」「Email」）
 *   願望     願望清單（一列一個願望）
 *   避開     不要配在一起的兩人（主持人私下用）
 *   悄悄話   匿名訊息
 */

var SHEET = {
  SETTINGS: '設定',
  PEOPLE: '參加者',
  WISHES: '願望',
  RULES: '避開',
  MESSAGES: '悄悄話'
};

// 狀態值（存在「設定」的「狀態」）
var STATUS = { SETUP: '準備中', DRAWN: '已抽籤', OPEN: '已開放' };

// 欄位（順序即試算表欄位順序）
var PEOPLE_COLS = ['名字', 'Email', 'Seed', '已登入', '願望數', '願望更新', '願望已通知', 'Token', '連結寄出', '交給驚喜'];
var WISH_COLS = ['Email', '順序', '名稱', '連結', '圖片', '備註', '更新時間'];
var RULE_COLS = ['A 的 Email', 'B 的 Email', '雙向'];
var MSG_COLS = ['時間', '寄件者', '收件者', '內容', '已讀', '已通知'];

// 設定預設值
var SETTING_DEFAULTS = [
  ['活動名稱', '實驗室聖誕交換禮物'],
  ['預算', 'NT$500'],
  ['交換日期', ''],
  ['人數上限', 30],
  ['狀態', STATUS.SETUP],      // 準備中 → 已抽籤 → 已開放
  ['主持人金鑰', ''],           // setup 時自動產生
  ['網站網址', 'https://michaelchou0806.github.io/secret-santa/'],
  ['聯絡人', '']
];

var ROOT_FOLDER_NAME = 'Lab Secret Santa';
var IMAGE_FOLDER_NAME = 'Wish Images';

// 試算表 ID：網頁或排程執行時沒有「目前的試算表」，用這個 ID 開啟
var DEFAULT_SPREADSHEET_ID = '1vGaF7h_KGao7THX-QLmPU7WGpmPiCc4s_it9jr3lURU';

function ss_() {
  var active = null;
  try { active = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) { /* 沒有 active */ }
  if (active) return active;
  var id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID') || DEFAULT_SPREADSHEET_ID;
  return SpreadsheetApp.openById(id);
}

function sheet_(name) {
  var sh = ss_().getSheetByName(name);
  if (!sh) throw new Error('找不到工作表「' + name + '」，請先執行 setup。');
  return sh;
}

/* ---------- 設定 ---------- */

function getSettings() {
  var values = sheet_(SHEET.SETTINGS).getDataRange().getValues();
  var s = {};
  values.slice(1).forEach(function (r) { if (r[0]) s[String(r[0]).trim()] = r[1]; });
  return s;
}

function setSetting(key, value) {
  var sh = sheet_(SHEET.SETTINGS);
  var values = sh.getDataRange().getValues();
  for (var r = 1; r < values.length; r++) {
    if (String(values[r][0]).trim() === key) { sh.getRange(r + 1, 2).setValue(value); return; }
  }
  sh.appendRow([key, value]);
}

function statusOf_(s) { return String(s['狀態'] || STATUS.SETUP).trim(); }

/** 給網頁看的活動資訊（不含任何秘密） */
function publicEventInfo_(s) {
  var date = s['交換日期'];
  if (date instanceof Date) date = Utilities.formatDate(date, Session.getScriptTimeZone(), 'M 月 d 日');
  // 試算表會把 NT$500 自動轉成數字 500，這裡補回幣別
  var budget = s['預算'];
  if (typeof budget === 'number') budget = 'NT$' + budget;
  return {
    name: String(s['活動名稱'] || '交換禮物'),
    budget: String(budget || ''),
    date: String(date || ''),
    contact: String(s['聯絡人'] || ''),
    status: statusOf_(s)
  };
}

function siteUrl_() {
  var u = String(getSettings()['網站網址'] || '').trim();
  if (!u) throw new Error('「設定」裡的「網站網址」是空的。');
  return u.replace(/\/?$/, '/');
}

/* ---------- 參加者 ---------- */

function getPeople() {
  var values = sheet_(SHEET.PEOPLE).getDataRange().getValues();
  var idx = {};
  values[0].forEach(function (h, i) { idx[String(h).trim()] = i; });
  var out = [];
  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    var email = String(row[idx['Email']] || '').trim().toLowerCase();
    var name = String(row[idx['名字']] || '').trim();
    if (!email && !name) continue;
    out.push({
      row: r + 1,
      name: name,
      email: email,
      seed: row[idx['Seed']],
      joined: row[idx['已登入']] === true,
      wishUpdated: row[idx['願望更新']],
      wishEmailed: row[idx['願望已通知']],
      token: String(row[idx['Token']] || ''),
      linkSent: row[idx['連結寄出']],
      wishCount: Number(row[idx['願望數']]) || 0,
      // 「交給驚喜」欄是活動中才加的；舊試算表沒有這欄時一律當作 false
      surprise: row[idx['交給驚喜']] === true
    });
  }
  return out;
}

/** 更新某位參加者的單一欄位 */
function setPersonField_(row, col, value) {
  var c = PEOPLE_COLS.indexOf(col);
  if (c < 0) throw new Error('Unknown column ' + col);
  var sh = sheet_(SHEET.PEOPLE);
  // 後來新增的欄位（例如「交給驚喜」）在舊試算表還沒有標題，第一次寫入時補上
  var head = sh.getRange(1, c + 1);
  if (String(head.getValue()).trim() !== col) head.setValue(col);
  sh.getRange(row, c + 1).setValue(value);
}

/** 用 token 找參加者；找不到回傳 null */
function personByToken_(token) {
  token = String(token || '');
  if (token.length < 20) return null;
  var people = getPeople();
  for (var i = 0; i < people.length; i++) {
    if (people[i].token === token) return people[i];
  }
  return null;
}

function personByEmail_(email) {
  var people = getPeople();
  for (var i = 0; i < people.length; i++) if (people[i].email === email) return people[i];
  return null;
}

/**
 * 把某人的 email 從 oldEmail 換成 newEmail：參加者、願望、悄悄話、避開名單，
 * 以及系統記住的配對（LOCKED_RING）與寄失敗紀錄（FAILED_ASSIGN）。只改有變的格子。
 */
function renameEmail_(oldEmail, newEmail) {
  oldEmail = String(oldEmail).toLowerCase();
  var p = personByEmail_(oldEmail);
  if (!p) throw new Error('找不到原本的 Email');
  setPersonField_(p.row, 'Email', newEmail);

  // [工作表, 要檢查的欄（從 0 開始）]
  [[SHEET.WISHES, [0]], [SHEET.MESSAGES, [1, 2]], [SHEET.RULES, [0, 1]]].forEach(function (item) {
    var sh = sheet_(item[0]);
    var values = sh.getDataRange().getValues();
    for (var r = 1; r < values.length; r++) {
      item[1].forEach(function (c) {
        if (String(values[r][c]).trim().toLowerCase() === oldEmail) sh.getRange(r + 1, c + 1).setValue(newEmail);
      });
    }
  });

  var props = PropertiesService.getScriptProperties();
  var ring = JSON.parse(props.getProperty('LOCKED_RING') || '{}'), moved = {};
  Object.keys(ring).forEach(function (g) {
    moved[g === oldEmail ? newEmail : g] = ring[g] === oldEmail ? newEmail : ring[g];
  });
  props.setProperty('LOCKED_RING', JSON.stringify(moved));
  var failed = JSON.parse(props.getProperty('FAILED_ASSIGN') || '[]');
  props.setProperty('FAILED_ASSIGN', JSON.stringify(failed.map(function (e) { return e === oldEmail ? newEmail : e; })));
}

/* ---------- 避開 ---------- */

function getRules() {
  var values = sheet_(SHEET.RULES).getDataRange().getValues();
  return values.slice(1)
    .filter(function (r) { return r[0] && r[1]; })
    .map(function (r) {
      return {
        a: String(r[0]).trim().toLowerCase(),
        b: String(r[1]).trim().toLowerCase(),
        both: r[2] !== false   // 空白也當雙向
      };
    });
}

/* ---------- 願望 ---------- */

function getWishes(email) {
  var values = sheet_(SHEET.WISHES).getDataRange().getValues();
  return values.slice(1)
    .filter(function (r) { return String(r[0]).toLowerCase() === email; })
    .sort(function (a, b) { return a[1] - b[1]; })
    .map(function (r) {
      return { title: String(r[2]), link: String(r[3] || ''), image: String(r[4] || ''), note: String(r[5] || '') };
    });
}

/** 刪掉某人的舊願望，寫入新的一組 */
function replaceWishes_(email, wishes) {
  var sh = sheet_(SHEET.WISHES);
  var values = sh.getDataRange().getValues();
  for (var r = values.length - 1; r >= 1; r--) {          // 由下往上刪，避免列號位移
    if (String(values[r][0]).toLowerCase() === email) sh.deleteRow(r + 1);
  }
  var now = new Date();
  if (wishes.length) {
    var rows = wishes.map(function (w, i) { return [email, i + 1, w.title, w.link, w.image, w.note, now]; });
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, WISH_COLS.length).setValues(rows);
  }
}

/* ---------- 悄悄話 ---------- */

/** 讀取全部訊息（列號從 2 開始） */
function getMessages_() {
  var values = sheet_(SHEET.MESSAGES).getDataRange().getValues();
  var out = [];
  for (var r = 1; r < values.length; r++) {
    var v = values[r];
    if (!v[1] || !v[2]) continue;
    out.push({
      row: r + 1, time: v[0], from: String(v[1]).toLowerCase(), to: String(v[2]).toLowerCase(),
      text: String(v[3] || ''), read: v[4] === true, emailed: v[5] === true
    });
  }
  return out;
}

function addMessage_(from, to, text) {
  sheet_(SHEET.MESSAGES).appendRow([new Date(), from, to, text, false, false]);
}

function setMessageFlag_(row, col, value) {
  sheet_(SHEET.MESSAGES).getRange(row, MSG_COLS.indexOf(col) + 1).setValue(value);
}

/* ---------- Drive 管理資料夾 ---------- */

/** 取得（或建立）Drive 上的「Lab Secret Santa」管理資料夾 */
function rootFolder_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('ROOT_FOLDER_ID');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (e) { /* 資料夾被刪掉就重建 */ }
  }
  var it = DriveApp.getFoldersByName(ROOT_FOLDER_NAME);
  var folder = it.hasNext() ? it.next() : DriveApp.createFolder(ROOT_FOLDER_NAME);
  props.setProperty('ROOT_FOLDER_ID', folder.getId());
  return folder;
}

/** 圖片資料夾：Lab Secret Santa / Wish Images / <試算表名稱>，每年分開放 */
function imageFolder_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('IMAGE_FOLDER_ID');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (e) { /* 重建 */ }
  }
  var images = getOrCreateSub_(rootFolder_(), IMAGE_FOLDER_NAME);
  var folder = getOrCreateSub_(images, ss_().getName());
  props.setProperty('IMAGE_FOLDER_ID', folder.getId());
  return folder;
}

function getOrCreateSub_(parent, name) {
  var it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

/** 把試算表搬進管理資料夾 */
function moveSpreadsheetIntoFolder_() {
  var file = DriveApp.getFileById(ss_().getId());
  var root = rootFolder_();
  var parents = file.getParents();
  while (parents.hasNext()) {
    if (parents.next().getId() === root.getId()) return;
  }
  file.moveTo(root);
}
