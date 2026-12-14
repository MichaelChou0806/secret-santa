/**
 * Mail.gs — Email 通知（全部用中文）
 *
 * 1. 任務信：開放時寄給每個人，含「要幫誰準備」與專屬連結
 * 2. 專屬連結信：有人按「重寄我的連結」
 * 3. 願望更新：有人存了願望清單，排程每 10 分鐘把最新版寄給送禮的人
 * 4. 悄悄話：有新訊息且對方 5 分鐘內沒上線看，就寄通知（不透露小天使是誰）
 * 排程合併寄送，避免洗信箱，也不會超過 Gmail 每日 100 位收件人上限。
 */

var SENDER_NAME = '交換禮物小精靈';
var WISH_DELAY_MINUTES = 10;
var MESSAGE_DELAY_MINUTES = 5;

function mail_(to, subject, kind, data) {
  var t = HtmlService.createTemplateFromFile('MailTemplate');
  t.kind = kind;
  t.d = data;
  // 實測（2026-12-14，測試信箱 mochou0721）：
  //  - MailApp 寄的信，部分 Gmail 信箱會直接丟掉（收件匣、垃圾郵件、垃圾桶都找不到，也沒有退信）
  //  - 改用 GmailApp（跟在 Gmail 網頁上寄信同一條路）就收得到
  //  - GmailApp 會把表情符號弄成亂碼：主旨與純文字拿掉，HTML 改成 &#x...; 實體
  GmailApp.sendEmail(to, noEmoji_(subject), noEmoji_(mailText_(kind, data)), {
    htmlBody: emojiToEntities_(t.evaluate().getContent()),
    name: SENDER_NAME
  });
}

/** 去掉 BMP 以外的字元（表情符號），順便整理多餘空白 */
function noEmoji_(s) {
  return String(s).replace(/[\uD800-\uDBFF][\uDC00-\uDFFF]/g, '').replace(/[ \t]{2,}/g, ' ').replace(/^ +| +$/gm, '');
}

/** 表情符號改成 HTML 數字實體，信件裡照樣顯示 */
function emojiToEntities_(html) {
  return String(html).replace(/[\uD800-\uDBFF][\uDC00-\uDFFF]/g, function (c) {
    return '&#x' + c.codePointAt(0).toString(16).toUpperCase() + ';';
  });
}

/** 信件的純文字版本（內容與 HTML 版相同） */
function mailText_(kind, d) {
  var L = [d.info.name, ''];
  if (kind === 'assignment') {
    L.push(d.giverName + '，你要幫這位準備禮物：' + d.receiverName, '噓，要保密喔！');
  } else if (kind === 'wishlist') {
    L.push(d.giverName + '，' + d.receiverName + (d.surprise ? ' 說沒有特別想要的，交給你決定。' : ' 更新了願望清單。'));
  } else if (kind === 'link') {
    L.push(d.name + '，點下面的連結就能回到你的交換禮物頁面。');
  } else if (kind === 'message') {
    L.push(d.name + '，你有新的悄悄話：');
    d.items.forEach(function (m) { L.push('', '【' + m.from + '】', m.text); });
  }
  if (kind === 'assignment' || kind === 'wishlist') {
    L.push('');
    if (d.info.budget) L.push('預算：' + d.info.budget);
    if (d.info.date) L.push('交換日：' + d.info.date);
    L.push('', d.receiverName + ' 的願望：');
    if (d.wishes.length) L.push('（以下是對方的願望參考，挑一樣準備就好，也可以參考方向自己選。）');
    if (!d.wishes.length) L.push(d.surprise ? '交給驚喜：由你挑一份禮物。想打聽喜好，可以在網頁上傳悄悄話問問看。' : '還沒寫願望。等對方寫了，會再寄信通知你。');
    d.wishes.forEach(function (w, i) {
      L.push('選項 ' + (i + 1) + '：' + w.title);
      if (w.note) L.push('   ' + w.note);
      if (w.link) L.push('   ' + w.link);
    });
  }
  L.push('', (kind === 'message' ? '回覆悄悄話：' : '打開我的頁面：') + d.link);
  if (kind === 'assignment') L.push('也別忘了寫下自己的願望，還可以匿名傳悄悄話給對方。');
  L.push('', '這封信是實驗室交換禮物活動寄的，有問題直接問主持人就好。');
  return L.join('\n');
}

function sendAssignmentEmail_(giver, receiver, info, link) {
  mail_(giver.email, '🎁 ' + info.name + '：你的任務來了', 'assignment', {
    info: info, link: link, giverName: giver.name, receiverName: receiver.name, wishes: getWishes(receiver.email),
    surprise: !!receiver.surprise
  });
}

function sendLinkEmail_(p, token) {
  var info = publicEventInfo_(getSettings());
  mail_(p.email, '🔑 ' + info.name + '：回到你的交換禮物頁面', 'link', {
    info: info, link: personLink_(token), name: p.name
  });
}

/** 排程觸發（每 10 分鐘） */
function processNotifications() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    sendWishEmails_(false);
    sendMessageEmails_(false);
  } finally {
    lock.releaseLock();
  }
}

/**
 * 寄出還沒通知過的最新願望清單。
 * @param {boolean} force 主持人按「立即寄出」時為 true，不等 10 分鐘
 */
function sendWishEmails_(force) {
  var s = getSettings();
  if (statusOf_(s) !== STATUS.OPEN) return 0;
  var info = publicEventInfo_(s);
  var now = new Date();
  var sent = 0;
  getPeople().forEach(function (writer) {
    var updated = writer.wishUpdated;
    if (!(updated instanceof Date)) return;
    if (writer.wishEmailed instanceof Date && writer.wishEmailed >= updated) return;
    if (!force && now - updated < WISH_DELAY_MINUTES * 60000) return;   // 等他改完
    var giver = lockedGiverOf_(writer.email);
    if (!giver) return;
    var wishes = getWishes(writer.email);
    var surprise = writer.surprise && !wishes.length;
    mail_(giver.email, surprise ? '🎁 ' + writer.name + ' 說交給你決定' : '✨ ' + writer.name + ' 更新了願望清單', 'wishlist', {
      info: info, link: personLink_(ensureToken_(giver)), giverName: giver.name,
      receiverName: writer.name, wishes: wishes, surprise: surprise
    });
    setPersonField_(writer.row, '願望已通知', now);
    sent++;
  });
  return sent;
}

/** 悄悄話通知：每位收件者一封，合併多則訊息 */
function sendMessageEmails_(force) {
  var s = getSettings();
  if (statusOf_(s) !== STATUS.OPEN) return 0;
  var info = publicEventInfo_(s);
  var now = new Date();
  var byTo = {};
  getMessages_().forEach(function (m) {
    if (m.emailed) return;
    if (m.read) { setMessageFlag_(m.row, '已通知', true); return; }   // 已經看過就不寄
    if (!force && m.time instanceof Date && now - m.time < MESSAGE_DELAY_MINUTES * 60000) return;
    (byTo[m.to] = byTo[m.to] || []).push(m);
  });
  var sent = 0;
  Object.keys(byTo).forEach(function (to) {
    var person = personByEmail_(to);
    if (!person) return;
    var giver = lockedGiverOf_(to);
    var items = byTo[to].map(function (m) {
      var fromAngel = giver && m.from === giver.email;
      var sender = fromAngel ? null : personByEmail_(m.from);
      return { from: fromAngel ? '🎅 你的小天使' : (sender ? sender.name : '某人'), text: m.text };
    });
    mail_(to, '💌 你有 ' + items.length + ' 則新的悄悄話', 'message', {
      info: info, link: personLink_(ensureToken_(person)), name: person.name, items: items
    });
    byTo[to].forEach(function (m) { setMessageFlag_(m.row, '已通知', true); });
    sent++;
  });
  return sent;
}

/** 建立每 10 分鐘執行的排程（已存在就不重複），並移除舊版排程 */
function ensureNotifyTrigger_() {
  var exists = false;
  ScriptApp.getProjectTriggers().forEach(function (t) {
    var fn = t.getHandlerFunction();
    if (fn === 'processWishEmails') ScriptApp.deleteTrigger(t);
    if (fn === 'processNotifications') exists = true;
  });
  if (!exists) ScriptApp.newTrigger('processNotifications').timeBased().everyMinutes(10).create();
}
