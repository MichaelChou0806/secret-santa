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
  MailApp.sendEmail({ to: to, subject: subject, htmlBody: t.evaluate().getContent(), name: SENDER_NAME });
}

function sendAssignmentEmail_(giver, receiver, info, link) {
  mail_(giver.email, '🎁 ' + info.name + '：你的任務來了', 'assignment', {
    info: info, link: link, giverName: giver.name, receiverName: receiver.name, wishes: getWishes(receiver.email)
  });
}

function sendLinkEmail_(p, token) {
  var info = publicEventInfo_(getSettings());
  mail_(p.email, '🔑 ' + info.name + '：你的專屬連結', 'link', {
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
    mail_(giver.email, '✨ ' + writer.name + ' 更新了願望清單', 'wishlist', {
      info: info, link: personLink_(ensureToken_(giver)), giverName: giver.name,
      receiverName: writer.name, wishes: getWishes(writer.email)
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
