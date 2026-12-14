/**
 * Code.gs — 網站（GitHub Pages）呼叫的 JSON API
 *
 * 網頁用 fetch POST 純文字 JSON：{ action: 'home', ... }
 * 回傳：{ ok: true, data: ... } 或 { ok: false, error: '中文錯誤訊息' }
 * 這樣瀏覽器不會帶 Google 登入資訊，多帳號也不會打不開。
 */

var MAX_WISHES = 5;
var MAX_MESSAGE = 500;
var RESEND_MINUTES = 3;          // 同一人「重寄連結」的最短間隔

function doGet() {
  return json_({ ok: true, data: 'Secret Santa API' });
}

function doPost(e) {
  var req;
  try {
    req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    return json_({ ok: false, error: '資料格式錯誤' });
  }
  try {
    return json_({ ok: true, data: route_(req) });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function route_(q) {
  switch (q.action) {
    // 參加者
    case 'home': return apiHome(q.token);
    case 'resend': return apiResend(q.id);
    case 'saveWishes': return apiSaveWishes(q.token, q.wishes);
    case 'upload': return apiUploadImage(q.token, q.dataUrl);
    case 'send': return apiSendMessage(q.token, q.to, q.text);
    case 'setEmail': return apiSetEmail(q.token, q.email);
    case 'setSurprise': return apiSetSurprise(q.token, q.on);
    // 主持人
    case 'hostState': return apiHostState(q.key);
    case 'hostAction': return apiHostAction(q.key, q.op);
    case 'draw': return apiDraw(q.key);
  }
  throw new Error('未知的動作');
}

/* =================== 參加者 =================== */

/**
 * 首頁資料。
 * 帶有效 token：回傳自己的資料；沒有：回傳名字清單（給「重寄我的連結」用，不含 email）。
 */
function apiHome(token) {
  var s = getSettings();
  var info = publicEventInfo_(s);
  if (info.status !== STATUS.OPEN) return { info: info };

  var me = personByToken_(token);
  if (me) {
    if (!me.joined) setPersonField_(me.row, '已登入', true);
    return { info: info, me: myData_(me) };
  }
  var people = getPeople().map(function (p) { return { id: p.row, name: p.name }; })
    .sort(function (a, b) { return a.name.localeCompare(b.name, 'zh-Hant'); });
  return { info: info, people: people, badToken: !!token };
}

/** 重寄專屬連結：只寄到本人信箱，所以按別人的名字也沒用 */
function apiResend(id) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    requireOpen_();
    var p = personById_(id);
    var now = new Date();
    if (p.linkSent instanceof Date && now - p.linkSent < RESEND_MINUTES * 60000) {
      return { sentTo: p.email, again: true };
    }
    var token = ensureToken_(p);
    sendLinkEmail_(p, token);
    setPersonField_(p.row, '連結寄出', now);
    return { sentTo: p.email };
  } finally {
    lock.releaseLock();
  }
}

/** 儲存自己的願望清單（0–5 項） */
function apiSaveWishes(token, wishes) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    requireOpen_();
    var me = requireMe_(token);
    var clean = sanitizeWishes_(wishes);
    replaceWishes_(me.email, clean);
    setPersonField_(me.row, '願望數', clean.length);
    if (clean.length && me.surprise) setPersonField_(me.row, '交給驚喜', false);   // 寫了願望就不再是「交給驚喜」
    setPersonField_(me.row, '願望更新', new Date());   // 排程 10 分鐘內通知送禮的人
    return { wishes: clean };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 「交給驚喜」：沒有特別想要的，讓小天使自己挑。
 * 打開時排一封通知信給小天使（沿用願望通知的排程）；已經寫了願望的要先清空才能選。
 */
function apiSetSurprise(token, on) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    requireOpen_();
    var me = requireMe_(token);
    on = on === true;
    if (on && getWishes(me.email).length) throw new Error('你已經寫了願望，要交給驚喜請先把願望刪掉。');
    if (on !== me.surprise) {
      setPersonField_(me.row, '交給驚喜', on);
      if (on) setPersonField_(me.row, '願望更新', new Date());
    }
    return { surprise: on };
  } finally {
    lock.releaseLock();
  }
}

/** 上傳圖片到 Drive 管理資料夾，回傳可嵌入的網址 */
function apiUploadImage(token, dataUrl) {
  requireOpen_();
  var me = requireMe_(token);
  var m = /^data:(image\/(?:jpeg|png|webp|gif));base64,(.+)$/.exec(String(dataUrl || ''));
  if (!m) throw new Error('不支援這種圖片格式');
  var bytes = Utilities.base64Decode(m[2]);
  if (bytes.length > 2 * 1024 * 1024) throw new Error('圖片太大了（最多 2 MB）');

  var ext = m[1].split('/')[1].replace('jpeg', 'jpg');
  var name = me.name.replace(/[\\/:*?"<>|]/g, '') + ' - ' +
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss') + '.' + ext;
  var file = imageFolder_().createFile(Utilities.newBlob(bytes, m[1], name));
  // 知道連結的人才看得到（網頁與通知信要顯示）
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return { url: imageUrl_(file.getId()) };
}

function imageUrl_(id) {
  return 'https://lh3.googleusercontent.com/d/' + id + '=w1200';
}

/**
 * 悄悄話。to = 'mission'（傳給我要送禮的人，對方看到「小天使」）
 *          to = 'angel'  （回覆我的小天使，我看不到他是誰）
 */
function apiSendMessage(token, to, text) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    requireOpen_();
    var me = requireMe_(token);
    text = String(text || '').trim().slice(0, MAX_MESSAGE);
    if (!text) throw new Error('訊息是空的');
    var other = to === 'mission' ? lockedReceiverOf_(me.email)
      : to === 'angel' ? lockedGiverOf_(me.email) : null;
    if (!other) throw new Error('找不到對象，請重新整理');
    addMessage_(me.email, other.email, text);
    return { chats: chatsOf_(me.email, false) };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 參加者自己更新通知信箱。專屬連結就是身分證明，不需另外驗證；
 * 改完寄一封「回到你的交換禮物頁面」到新信箱，順便確認收得到。
 * 配對、願望、悄悄話、避開名單都用 email 對應，會一起搬到新信箱；專屬連結不變。
 */
function apiSetEmail(token, email) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    requireOpen_();
    var me = requireMe_(token);
    email = String(email || '').trim().toLowerCase();
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw new Error('Email 格式不對，再檢查一下');
    if (email === me.email) return { email: email, sent: false };
    if (personByEmail_(email)) throw new Error('這個 Email 已經有其他參加者在用');
    renameEmail_(me.email, email);
    me.email = email;
    var sent = true;
    try {
      sendLinkEmail_(me, ensureToken_(me));
      setPersonField_(me.row, '連結寄出', new Date());
    } catch (err) { sent = false; }
    return { email: email, sent: sent };
  } finally {
    lock.releaseLock();
  }
}

/* =================== 內部工具 =================== */

/** 登入後的資料：自己的願望、任務對象與對方願望、兩條悄悄話 */
function myData_(me) {
  var receiver = lockedReceiverOf_(me.email);
  return {
    name: me.name,
    email: me.email,
    wishes: getWishes(me.email),
    surprise: me.surprise,
    mission: receiver ? { name: receiver.name, wishes: getWishes(receiver.email), surprise: receiver.surprise } : null,
    chats: chatsOf_(me.email, true)
  };
}

/**
 * 兩條對話：mission（我 ↔ 我要送禮的人）、angel（我的小天使 ↔ 我）
 * @param {boolean} markRead 把寄給我的訊息標成已讀（已讀就不寄通知信）
 */
function chatsOf_(email, markRead) {
  var receiver = lockedReceiverOf_(email);
  var giver = lockedGiverOf_(email);
  var out = { mission: [], angel: [] };
  getMessages_().forEach(function (m) {
    var thread = null;
    if (receiver && ((m.from === email && m.to === receiver.email) || (m.from === receiver.email && m.to === email))) thread = 'mission';
    else if (giver && ((m.from === giver.email && m.to === email) || (m.from === email && m.to === giver.email))) thread = 'angel';
    if (!thread) return;
    out[thread].push({ mine: m.from === email, text: m.text, time: m.time instanceof Date ? m.time.toISOString() : '' });
    if (markRead && m.to === email && !m.read) setMessageFlag_(m.row, '已讀', true);
  });
  return out;
}

function requireMe_(token) {
  var me = personByToken_(token);
  if (!me) throw new Error('連結已失效，請用信裡的專屬連結重新打開');
  return me;
}

function ensureToken_(p) {
  if (p.token) return p.token;
  var token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
  setPersonField_(p.row, 'Token', token);
  p.token = token;
  return token;
}

function personLink_(token) {
  return siteUrl_() + '#t=' + token;
}

function personById_(id) {
  var people = getPeople();
  for (var i = 0; i < people.length; i++) {
    if (people[i].row === Number(id)) return people[i];
  }
  throw new Error('找不到這個人，請重新整理');
}

function requireOpen_() {
  if (statusOf_(getSettings()) !== STATUS.OPEN) throw new Error('活動還沒開始');
}

/** 遮住 email，只讓本人認得出是哪個信箱，例如 mi•••••06@gmail.com */
function maskEmail(email) {
  var at = email.indexOf('@');
  var local = email.slice(0, at), domain = email.slice(at);
  var keep = local.length >= 6 ? 2 : 1;
  if (local.length <= 2) return local[0] + '•' + domain;
  return local.slice(0, keep) + '•••••' + local.slice(-keep) + domain;
}

function sanitizeWishes_(wishes) {
  return (wishes || []).slice(0, MAX_WISHES).map(function (w) {
    return {
      title: String(w.title || '').trim().slice(0, 80),
      link: safeUrl_(w.link),
      image: safeUrl_(w.image),
      note: String(w.note || '').trim().slice(0, 200)
    };
  }).filter(function (w) { return w.title; });
}

function safeUrl_(u) {
  u = String(u || '').trim();
  if (!u) return '';
  if (!/^https?:\/\//i.test(u)) u = 'https://' + u;
  return u.slice(0, 500);
}

if (typeof module !== 'undefined') {
  module.exports = { maskEmail: maskEmail, sanitizeWishes_: sanitizeWishes_ };
}
