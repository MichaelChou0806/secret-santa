// 執行方式：node tests/flow.test.js
// 用假的 Google 服務（試算表、信箱、Drive）把整個流程跑一遍：
// setup → 填名單 → 抽籤 → 開放 → 專屬連結登入 → 存願望 → 悄悄話 → 通知信 → 重寄連結
const assert = require('assert');
const H = require('./harness');
const { G, call, ok, sheets, mails, props, makeSheet } = H;
/* ---------- 開始 ---------- */
// 舊版英文工作表會被刪掉
sheets['Settings'] = makeSheet('Settings');
H.pushTrigger({ getHandlerFunction: () => 'processWishEmails' });
G.setup();
assert.ok(!sheets['Settings'] && sheets['設定'] && sheets['悄悄話']);
assert.strictEqual(H.getTriggers().length, 0, '舊排程要移除');
const key = String(G.getSettings()['主持人金鑰']);
assert.strictEqual(key.length, 16);

// 沒開放時：首頁只回活動資訊
let home = ok({ action: 'home' });
assert.strictEqual(home.info.status, '準備中');
assert.strictEqual(home.info.budget, 'NT$500');
assert.ok(!home.people);

// 名單
const people = [['小明', 'a@x.com'], ['小華', 'b@x.com'], ['小美', 'c@x.com'], ['阿強', 'd@x.com']];
sheets['參加者'].getRange(2, 1, 4, 2).setValues(people);

// 主持人金鑰錯誤
assert.ok(!call({ action: 'hostState', key: 'nope' }).ok);
// 抽籤前不能開放
const early = call({ action: 'hostAction', key, op: 'open' });
assert.ok(/還沒抽籤/.test(early.error), early.error);

// 抽籤：只回名字
const drawn = ok({ action: 'draw', key });
assert.strictEqual(drawn.names.length, 4);
assert.ok(!JSON.stringify(drawn).includes('@'));
let st = ok({ action: 'hostState', key });
assert.strictEqual(st.info.status, '已抽籤');
assert.strictEqual(st.preview.ring.length, 4);
assert.ok(st.links.hostUrl.endsWith('host.html#key=' + key));

// 開放：每人一封任務信，含專屬連結
ok({ action: 'hostAction', key, op: 'open' });
// 主持人頁可拿到每個人的專屬連結（備援）
{
  const hs = ok({ action: 'hostState', key });
  assert.strictEqual(hs.people.length, hs.count);
  assert.ok(hs.people.every(p => /#t=\w{20,}$/.test(p.link)), '開放後每人都有專屬連結');
}
assert.strictEqual(mails.length, 4);
assert.strictEqual(H.getTriggers().length, 1);
const tokenOf = email => G.getPeople().find(p => p.email === email).token;
const ring = JSON.parse(props.LOCKED_RING);
mails.forEach(m => {
  assert.ok(m.htmlBody.includes('#t=' + tokenOf(m.to)), '信裡要有自己的連結');
  assert.ok(m.htmlBody.includes('你要幫這位準備禮物'));
  const receiver = G.personByEmail_(ring[m.to]);
  assert.ok(m.htmlBody.includes(receiver.name));
  assert.ok(m.body && m.body.includes('#t=' + tokenOf(m.to)) && m.body.includes(receiver.name), '一定要有純文字版（只有 HTML 會被 Gmail 丟掉）');
});

// 沒有 token：回名字清單（不含 email）
home = ok({ action: 'home' });
assert.strictEqual(home.people.length, 4);
assert.ok(!JSON.stringify(home).includes('@'));
assert.ok(ok({ action: 'home', token: 'x'.repeat(40) }).badToken);

// 用專屬連結登入
const A = 'a@x.com', tA = tokenOf(A);
home = ok({ action: 'home', token: tA });
assert.strictEqual(home.me.name, '小明');
const recvA = G.personByEmail_(ring[A]);
assert.strictEqual(home.me.mission.name, recvA.name);
assert.ok(G.getPeople().find(p => p.email === A).joined);

// 存願望
const saved = ok({ action: 'saveWishes', token: tA, wishes: [{ title: ' 毛襪 ', link: 'shopee.tw/x', note: 'M 號' }, { title: '' }] });
assert.strictEqual(saved.wishes.length, 1);
assert.strictEqual(saved.wishes[0].link, 'https://shopee.tw/x');
// 上傳圖片
const up = ok({ action: 'upload', token: tA, dataUrl: 'data:image/png;base64,iVBORw0KGgo=' });
assert.strictEqual(up.url, 'https://lh3.googleusercontent.com/d/IMG1=w1200');
assert.ok(!call({ action: 'upload', token: tA, dataUrl: 'data:text/html;base64,AAAA' }).ok);

// 悄悄話：小明 → 他要送禮的人（mission）
mails.length = 0;
let r = ok({ action: 'send', token: tA, to: 'mission', text: '你喜歡什麼顏色？' });
assert.strictEqual(r.chats.mission.length, 1);
assert.ok(r.chats.mission[0].mine);
// 對方看到在「angel」對話裡，而且看不到是誰
const tR = tokenOf(recvA.email);
let hr = ok({ action: 'home', token: tR });
assert.strictEqual(hr.me.chats.angel.length, 1);
assert.ok(!hr.me.chats.angel[0].mine);
assert.ok(!JSON.stringify(hr.me.chats).includes('小明') && !JSON.stringify(hr.me.chats).includes(A));
// 對方回覆小天使
ok({ action: 'send', token: tR, to: 'angel', text: '藍色！' });
home = ok({ action: 'home', token: tA });
assert.deepStrictEqual(home.me.chats.mission.map(m => m.text), ['你喜歡什麼顏色？', '藍色！']);
assert.ok(!call({ action: 'send', token: tA, to: 'mission', text: '   ' }).ok);
assert.ok(!call({ action: 'send', token: tA, to: 'other', text: 'hi' }).ok);

// 通知信：兩則都已讀（雙方都打開過頁面）→ 不寄悄悄話通知；願望通知立即寄給小明的小天使
const sentNow = ok({ action: 'hostAction', key, op: 'sendNow' });
assert.ok(/已寄出 1 封/.test(sentNow), sentNow);
assert.strictEqual(mails.length, 1);
const giverA = G.lockedGiverOf_(A);
assert.strictEqual(mails[0].to, giverA.email);
assert.ok(mails[0].htmlBody.includes('毛襪') && mails[0].htmlBody.includes('lh3') === false);

// 未讀的悄悄話 → 寄通知，標示「你的小天使」，不透露名字
mails.length = 0;
ok({ action: 'send', token: tA, to: 'mission', text: '收到！<b>不能說</b>' });
G.sendMessageEmails_(true);
assert.strictEqual(mails.length, 1);
assert.strictEqual(mails[0].to, recvA.email);
assert.ok(mails[0].htmlBody.includes('你的小天使'));
assert.ok(!mails[0].htmlBody.includes('小明'));
assert.ok(mails[0].htmlBody.includes('&lt;b&gt;'), '訊息要跳脫 HTML');
G.sendMessageEmails_(true);
assert.strictEqual(mails.length, 1, '不重複寄');

// 重寄連結：寄到本人，遮住 email；短時間內不重寄
mails.length = 0;
const idB = G.getPeople().find(p => p.email === 'b@x.com').row;
let rs = ok({ action: 'resend', id: idB });
assert.ok(rs.again, '剛開放時寄過任務信，3 分鐘內不重寄');
sheets['參加者'].getRange(idB, G.PEOPLE_COLS.indexOf('連結寄出') + 1).setValue(new Date(Date.now() - 600000));
rs = ok({ action: 'resend', id: idB });
assert.strictEqual(rs.sentTo, 'b@x.com');
assert.strictEqual(mails.length, 1);
assert.strictEqual(mails[0].to, 'b@x.com');
assert.ok(mails[0].htmlBody.includes('#t=' + tokenOf('b@x.com')));

// 暫停 → 網頁顯示還沒開始；不能操作
ok({ action: 'hostAction', key, op: 'unlock' });
assert.ok(!ok({ action: 'home', token: tA }).me);
assert.ok(!call({ action: 'send', token: tA, to: 'mission', text: 'hi' }).ok);
// 重新開放（配對沒變）→ 不寄任務信
mails.length = 0;
ok({ action: 'hostAction', key, op: 'open' });
assert.strictEqual(mails.length, 0);

console.log('flow test passed');
