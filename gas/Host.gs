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

  writeGuideSheet_();

  var links = hostLinks_();
  Logger.log('參加者網址：' + links.url);
  Logger.log('主持人頁：' + links.hostUrl);
  Logger.log('抽籤頁：' + links.drawUrl);
  return links;
}

/**
 * 「說明」分頁：主持人頁／抽籤頁網址（用公式從「設定」帶入，金鑰或網址改了會自動更新）、
 * 每年的操作步驟、系統放在哪裡。每次執行 setup 都會重寫，保持最新。
 */
var GUIDE_SHEET = '說明';
var GAS_PROJECT_URL = 'https://script.google.com/home/projects/1JqNlmkszI5cipL--alulhCGfXsO8eaD5kaHJEbwt3pMVotH80ET6BgzG/edit';
var GITHUB_REPO_URL = 'https://github.com/MichaelChou0806/secret-santa';

function writeGuideSheet_() {
  var ss = ss_();
  var sh = ss.getSheetByName(GUIDE_SHEET) || ss.insertSheet(GUIDE_SHEET);
  sh.clear();
  var site = "VLOOKUP(\"網站網址\",'設定'!A:B,2,FALSE)";
  var key = "VLOOKUP(\"主持人金鑰\",'設定'!A:B,2,FALSE)";
  var link = function (path, label) { return '=HYPERLINK(' + site + '&"' + path + '",' + (label ? '"' + label + '"' : site + '&"' + path + '"') + ')'; };
  var rows = [
    ['🎁 實驗室交換禮物：主持人說明', ''],
    ['', ''],
    ['📌 常用網址', '（從「設定」分頁的網站網址與主持人金鑰自動組出來）'],
    ['參加者網站', '=HYPERLINK(' + site + ',' + site + ')'],
    ['主持人頁', link('host.html#key="&' + key + '&"')],
    ['抽籤頁', link('draw.html#key="&' + key + '&"')],
    ['主持人金鑰', '=' + key],
    ['', '⚠ 主持人頁和抽籤頁的網址含金鑰，只給主持人，不要貼到群組'],
    ['', ''],
    ['🔁 每年怎麼辦一輪', ''],
    ['1. 重新開始', '打開主持人頁，最下面「🔄 重新開始一輪」→ 保留名單或清空名單（會確認兩次）。不要直接在試算表手動刪資料。'],
    ['2. 改名單', '「參加者」分頁只要填「名字」和「Email」，其他欄位系統會自己填。Email 請逐一核對（打錯一個字信就寄給別人）。'],
    ['3. 活動資訊', '「設定」分頁改活動名稱、預算、交換日期。'],
    ['4. 抽籤', '主持人頁 → 🎲 抽籤頁 → 按抽籤（可以投影給大家看）。抽籤不會寄信。'],
    ['5. 檢查配對', '主持人頁「誰送誰」只有你看得到。想錯開某兩人，就到「參加者」改他們的 Seed，再按重新整理（Seed 由小到大排成一圈）。也可以在「避開」分頁填不要配在一起的人。'],
    ['6. 開放', '主持人頁最上面「下一步」→ 按「🎁 開放」，才會寄任務信和專屬連結給每個人。'],
    ['7. 補救', '請大家看垃圾郵件。沒收到的人：主持人頁「📮 每個人的專屬連結」按「複製連結」用 LINE 私訊；寄失敗的人會標出來，可按「補寄」。'],
    ['8. 進行中', '願望與悄悄話的通知信每 10 分鐘自動寄。要改配對或加人：主持人頁「⏸ 暫停」→ 改好 → 再按開放（只有對象改變的人會收到新信）。'],
    ['', ''],
    ['🧰 系統放在哪裡（labckw@gmail.com 帳號）', ''],
    ['後端程式', '=HYPERLINK("' + GAS_PROJECT_URL + '","Apps Script 專案：Lab Secret Santa")'],
    ['網站原始碼', '=HYPERLINK("' + GITHUB_REPO_URL + '","GitHub：MichaelChou0806/secret-santa（docs/ 是網站，gas/ 是後端）")'],
    ['網站主機', 'GitHub Pages（推到 main 分支的 docs/ 就會自動更新網站）'],
    ['資料與圖片', 'Google 雲端硬碟「Lab Secret Santa」資料夾（願望圖片在 Wish Images）'],
    ['改後端程式後', 'Apps Script → 部署 → 管理部署作業 → 鉛筆（編輯）→ 版本選「建立新版本」→ 部署。千萬不要按旁邊的「封存」，網址會失效。'],
    ['ZTest.gs', '只放在 Apps Script 編輯器（含正式名單 Email），部署前先清空、部署後再貼回；不要放到 GitHub。'],
    ['寄信限制', 'Gmail 一天最多約 100 位收件人；部分信箱會把信丟進垃圾郵件，LINE 補傳最保險。']
  ];
  sh.getRange(1, 1, rows.length, 2).setValues(rows);
  sh.getRange(1, 1).setFontSize(16).setFontWeight('bold');
  [3, 10, 20].forEach(function (r) { sh.getRange(r, 1, 1, 2).setFontWeight('bold').setBackground('#F6E7D8'); });
  sh.getRange(1, 2, rows.length, 1).setWrap(true);
  sh.setColumnWidth(1, 180).setColumnWidth(2, 640);
  ss.setActiveSheet(sh);
  ss.moveActiveSheet(1);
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
        email: p.email,
        joined: p.joined,
        hasWishes: p.wishUpdated instanceof Date,
        wishCount: p.wishCount,
        surprise: p.surprise,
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
