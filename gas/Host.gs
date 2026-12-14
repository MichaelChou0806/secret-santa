/**
 * Host.gs — 主持人功能
 *
 * 流程：setup → 填名單 → 抽籤頁按「抽籤」→ 主持人頁私下看環（可改 Seed）→ 按「開放」
 * 主持人頁與抽籤頁都在 GitHub Pages 上，網址帶 ?key=主持人金鑰。
 */

/* =================== Set up（在 Apps Script 編輯器執行） =================== */

/**
 * 建立工作表、產生主持人金鑰、把試算表與圖片集中到 Drive 管理資料夾。
 * 在編輯器選 setup 按「執行」，執行記錄會印出網址。
 */
function setup() {
  var ss = ss_();
  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', ss.getId());

  ensureSheet_(SHEET.SETTINGS, ['項目', '值'], function (sh) {
    sh.getRange(2, 1, SETTING_DEFAULTS.length, 2).setValues(SETTING_DEFAULTS);
    sh.setColumnWidth(1, 120).setColumnWidth(2, 320);
  });
  ensureSheet_(SHEET.PEOPLE, PEOPLE_COLS, function (sh) {
    sh.getRange(2, 4, 200, 1).insertCheckboxes();       // 已登入
  });
  ensureSheet_(SHEET.WISHES, WISH_COLS);
  ensureSheet_(SHEET.RULES, RULE_COLS, function (sh) {
    sh.getRange(2, 3, 100, 1).insertCheckboxes();       // 雙向（空白也當雙向）
  });
  ensureSheet_(SHEET.MESSAGES, MSG_COLS);

  if (!getSettings()['主持人金鑰']) setSetting('主持人金鑰', Utilities.getUuid().replace(/-/g, '').slice(0, 16));

  moveSpreadsheetIntoFolder_();
  imageFolder_();

  // 移除舊版排程（函式已改名）
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'processWishEmails') ScriptApp.deleteTrigger(t);
  });

  // 移除預設空白工作表與舊版英文工作表
  ['Sheet1', '工作表1', 'Settings', 'Participants', 'Wishes', 'Rules'].forEach(function (n) {
    var old = ss.getSheetByName(n);
    if (old && ss.getSheets().length > 1) ss.deleteSheet(old);
  });

  var links = hostLinks_();
  Logger.log('參加者網址：' + links.url);
  Logger.log('主持人頁：' + links.hostUrl);
  Logger.log('抽籤頁：' + links.drawUrl);
  return links;
}

function ensureSheet_(name, header, onCreate) {
  var ss = ss_();
  var sh = ss.getSheetByName(name);
  if (sh) return sh;
  sh = ss.insertSheet(name);
  sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold').setBackground('#F6E7D8');
  sh.setFrozenRows(1);
  if (onCreate) onCreate(sh);
  return sh;
}

function hostLinks_() {
  var site = siteUrl_();
  var key = String(getSettings()['主持人金鑰']);
  return { url: site, hostUrl: site + 'host.html#key=' + key, drawUrl: site + 'draw.html#key=' + key };
}

/* =================== 主持人頁 API =================== */

function requireHost_(key) {
  if (!key || String(key) !== String(getSettings()['主持人金鑰'])) throw new Error('主持人金鑰不正確');
}

/** 狀態、人數、環的預覽 */
function apiHostState(key) {
  requireHost_(key);
  var s = getSettings();
  var people = getPeople();
  var failed = JSON.parse(PropertiesService.getScriptProperties().getProperty('FAILED_ASSIGN') || '[]');
  return {
    info: publicEventInfo_(s),
    links: hostLinks_(),
    count: people.length,
    joined: people.filter(function (p) { return p.joined; }).length,
    withWishes: people.filter(function (p) { return p.wishUpdated instanceof Date; }).length,
    newcomers: people.filter(function (p) { return p.seed === '' || p.seed === null; }).length,
    messages: getMessages_().length,
    preview: previewRing_(),
    sheetUrl: ss_().getUrl(),
    // 備援：信件可能被擋，主持人可直接複製每個人的專屬連結私訊給對方
    people: people.map(function (p) {
      return {
        name: p.name,
        joined: p.joined,
        hasWishes: p.wishUpdated instanceof Date,
        failed: failed.indexOf(p.email) >= 0,
        link: p.token ? personLink_(p.token) : ''
      };
    })
  };
}

/** 主持人頁上的按鈕 */
function apiHostAction(key, op) {
  requireHost_(key);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (op === 'open') return openEvent_();
    if (op === 'unlock') {
      if (statusOf_(getSettings()) !== STATUS.OPEN) return '目前不是開放狀態';
      setSetting('狀態', STATUS.DRAWN);
      return '已暫停。網站會顯示「還沒開始」，改好後再按「開放」。';
    }
    if (op === 'seedNew') return seedNewPeople_();
    if (op === 'retryAssign') return retryFailedAssignments_();
    if (op === 'reset') return resetRound_(false);
    if (op === 'resetAll') return resetRound_(true);
    if (op === 'sendNow') {
      var n = sendWishEmails_(true) + sendMessageEmails_(true);
      return '已寄出 ' + n + ' 封通知信';
    }
    throw new Error('未知的動作');
  } finally {
    lock.releaseLock();
  }
}

/* =================== 抽籤 =================== */

/** 抽籤頁按下「抽籤」：產生新 seed 寫回試算表。只回傳名字讓畫面跑動畫，不回傳配對。 */
function apiDraw(key) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    requireHost_(key);
    var s = getSettings();
    if (statusOf_(s) === STATUS.OPEN) throw new Error('活動已經開放，不能重抽');

    var people = getPeople();
    var problem = validatePeople_(people, s);
    if (problem) throw new Error(problem);

    var result = drawSeeds(people, getRules());
    var sh = sheet_(SHEET.PEOPLE);
    var seedCol = PEOPLE_COLS.indexOf('Seed') + 1;
    people.forEach(function (p) { sh.getRange(p.row, seedCol).setValue(result.seeds[p.email]); });
    setSetting('狀態', STATUS.DRAWN);
    return { names: people.map(function (p) { return p.name; }) };
  } finally {
    lock.releaseLock();
  }
}

function validatePeople_(people, s) {
  var max = Number(s['人數上限'] || 0);
  if (people.length < 3) return '至少要 3 個人';
  if (max && people.length > max) return '人數超過上限（' + max + ' 人）';
  var seen = {};
  for (var i = 0; i < people.length; i++) {
    var p = people[i];
    if (!p.name) return '第 ' + p.row + ' 列沒有名字';
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(p.email)) return '第 ' + p.row + ' 列的 Email 格式不對';
    if (seen[p.email]) return 'Email 重複：' + p.email;
    seen[p.email] = true;
  }
  return '';
}

/**
 * 抽籤後才加入的人：只替沒有 seed 的人補上隨機 seed（插進環中隨機位置），
 * 其他人的 seed 不動。盡量避開「避開」名單。
 */
function seedNewPeople_() {
  var s = getSettings();
  if (statusOf_(s) === STATUS.OPEN) throw new Error('請先按「暫停」再加人');
  var people = getPeople();
  var problem = validatePeople_(people, s);
  if (problem) throw new Error(problem);
  var rules = getRules();
  var newcomers = people.filter(function (p) { return p.seed === '' || p.seed === null; });
  if (!newcomers.length) return '每個人都已經有 Seed 了';

  var sh = sheet_(SHEET.PEOPLE);
  var seedCol = PEOPLE_COLS.indexOf('Seed') + 1;
  var used = {};
  people.forEach(function (p) { if (p.seed !== '') used[p.seed] = true; });
  newcomers.forEach(function (p) {
    var best = null;
    for (var t = 0; t < 200; t++) {
      var v = SEED_MIN + Math.floor(Math.random() * (SEED_MAX - SEED_MIN + 1));
      if (used[v]) continue;
      p.seed = v;
      best = v;
      var withSeeds = people.filter(function (q) { return q.seed !== '' && q.seed !== null; });
      if (!findRuleViolations(buildRing(withSeeds), rules).length) break;
    }
    used[best] = true;
    sh.getRange(p.row, seedCol).setValue(best);
  });
  if (statusOf_(s) === STATUS.SETUP) setSetting('狀態', STATUS.DRAWN);
  return '已替 ' + newcomers.length + ' 位新朋友加入環中';
}

/* =================== 預覽（主持人私下看） =================== */

function previewRing_() {
  var people = getPeople();
  var seedProblems = checkSeeds(people);
  var ring = seedProblems.length ? [] : buildRing(people);
  var violations = ring.length ? findRuleViolations(ring, getRules()) : [];
  return {
    problems: seedProblems,
    violations: violations.map(function (v) { return v.giver.name + ' → ' + v.receiver.name; }),
    ring: ring.map(function (pair) {
      return { giver: pair.giver.name, seed: pair.giver.seed, receiver: pair.receiver.name };
    })
  };
}

/* =================== 重新開始一輪 =================== */

/**
 * 回到「準備中」：清掉 Seed、登入、願望、專屬連結、悄悄話、配對與通知排程，上傳的圖片移到垃圾桶。
 * clearList = true 時連名字和 Email 也清空；否則保留名單。避開名單與活動設定（含主持人金鑰）都保留。
 * 不會寄任何信。
 */
function resetRound_(clearList) {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    var fn = t.getHandlerFunction();
    if (fn === 'processNotifications' || fn === 'processWishEmails') ScriptApp.deleteTrigger(t);
  });
  var props = PropertiesService.getScriptProperties();
  props.deleteProperty('LOCKED_RING');
  props.deleteProperty('FAILED_ASSIGN');
  setSetting('狀態', STATUS.SETUP);

  var ppl = sheet_(SHEET.PEOPLE), n = Math.max(ppl.getLastRow() - 1, 0);
  if (n) {
    var seedCol = PEOPLE_COLS.indexOf('Seed') + 1, joinCol = PEOPLE_COLS.indexOf('已登入') + 1;
    if (clearList) ppl.getRange(2, 1, n, 2).clearContent();
    ppl.getRange(2, seedCol, n, 1).clearContent();
    ppl.getRange(2, joinCol, n, 1).uncheck();
    ppl.getRange(2, joinCol + 1, n, PEOPLE_COLS.length - joinCol).clearContent();
  }
  [SHEET.WISHES, SHEET.MESSAGES].forEach(function (name) {
    var sh = sheet_(name), rows = sh.getLastRow() - 1;
    if (rows > 0) sh.getRange(2, 1, rows, sh.getLastColumn()).clearContent();
  });
  var files = imageFolder_().getFiles(), trashed = 0;
  while (files.hasNext()) { files.next().setTrashed(true); trashed++; }

  return '已重新開始：狀態回到準備中' + (clearList ? '，名單已清空' : '，名單保留') +
    (trashed ? '，' + trashed + ' 張願望圖片移到垃圾桶' : '') + '。沒有寄任何信。';
}

/* =================== 開放 =================== */

/** 鎖定配對、產生專屬連結、寄出任務信、啟動通知排程 */
function openEvent_() {
  var s = getSettings();
  var people = getPeople();
  if (statusOf_(s) === STATUS.OPEN) throw new Error('活動已經開放了');
  if (statusOf_(s) === STATUS.SETUP) throw new Error('還沒抽籤');
  var problem = validatePeople_(people, s) || checkSeeds(people)[0];
  if (problem) throw new Error(problem);
  siteUrl_();   // 先確認有網站網址

  var ring = buildRing(people);
  // 記下上一次鎖定的配對；暫停後重新開放時，只寄給對象有變的人
  var props = PropertiesService.getScriptProperties();
  var previous = JSON.parse(props.getProperty('LOCKED_RING') || '{}');
  var locked = {};
  ring.forEach(function (pair) { locked[pair.giver.email] = pair.receiver.email; });
  props.setProperty('LOCKED_RING', JSON.stringify(locked));
  setSetting('狀態', STATUS.OPEN);
  ensureNotifyTrigger_();

  // 先替每個人產生專屬連結，就算之後寄信失敗，主持人頁也能複製連結
  ring.forEach(function (pair) { ensureToken_(pair.giver); });

  var info = publicEventInfo_(getSettings());
  // 對象有變的人，以及上次寄失敗的人，才寄任務信
  var failedBefore = JSON.parse(props.getProperty('FAILED_ASSIGN') || '[]');
  var todo = ring.filter(function (pair) {
    return previous[pair.giver.email] !== pair.receiver.email || failedBefore.indexOf(pair.giver.email) >= 0;
  });
  return sendAssignments_(todo, info, '活動已開放');
}

/**
 * 寄任務信：一封失敗不影響其他人。失敗的人記在 FAILED_ASSIGN，主持人頁會標出來並可補寄。
 */
function sendAssignments_(pairs, info, prefix) {
  var props = PropertiesService.getScriptProperties();
  var failed = JSON.parse(props.getProperty('FAILED_ASSIGN') || '[]');
  var sent = 0, bad = [];
  pairs.forEach(function (pair) {
    var g = pair.giver;
    failed = failed.filter(function (e) { return e !== g.email; });
    try {
      var token = ensureToken_(g);
      sendAssignmentEmail_(g, pair.receiver, info, personLink_(token));
      setPersonField_(g.row, '連結寄出', new Date());
      sent++;
    } catch (err) {
      failed.push(g.email);
      bad.push(g.name);
    }
  });
  props.setProperty('FAILED_ASSIGN', JSON.stringify(failed));
  return prefix + '，寄出 ' + sent + ' 封任務信' +
    (bad.length ? '；' + bad.join('、') + ' 寄送失敗，可按「補寄失敗的任務信」或複製連結用 LINE 傳' : '');
}

/** 補寄：重新寄任務信給上次寄失敗的人 */
function retryFailedAssignments_() {
  if (statusOf_(getSettings()) !== STATUS.OPEN) throw new Error('活動還沒開放');
  var failed = JSON.parse(PropertiesService.getScriptProperties().getProperty('FAILED_ASSIGN') || '[]');
  if (!failed.length) return '沒有需要補寄的信';
  var pairs = [];
  failed.forEach(function (email) {
    var g = personByEmail_(email), r = lockedReceiverOf_(email);
    if (g && r) pairs.push({ giver: g, receiver: r });
  });
  return sendAssignments_(pairs, publicEventInfo_(getSettings()), '補寄完成');
}

/** 鎖定的送禮對象（開放之後才有） */
function lockedReceiverOf_(email) {
  var locked = JSON.parse(PropertiesService.getScriptProperties().getProperty('LOCKED_RING') || '{}');
  return locked[email] ? personByEmail_(locked[email]) : null;
}

/** 反查：誰要送禮給這個人 */
function lockedGiverOf_(email) {
  var locked = JSON.parse(PropertiesService.getScriptProperties().getProperty('LOCKED_RING') || '{}');
  for (var g in locked) if (locked[g] === email) return personByEmail_(g);
  return null;
}
