// 執行方式：node tests/email.test.js
// 參加者在活動進行中自己改通知信箱：連結、配對、願望、悄悄話、避開名單都要跟著走
const assert = require('assert');
const H = require('./harness');
const { G, call, ok, sheets, mails, props } = H;

G.setup();
const key = String(G.getSettings()['主持人金鑰']);
sheets['參加者'].getRange(2, 1, 4, 2).setValues([['小明', 'a@x.com'], ['小華', 'b@x.com'], ['小美', 'c@x.com'], ['阿強', 'd@x.com']]);
sheets['避開'].getRange(2, 1, 1, 3).setValues([['a@x.com', 'c@x.com', true]]);
ok({ action: 'draw', key });
ok({ action: 'hostAction', key, op: 'open' });

const tokenA = G.getPeople().find(p => p.email === 'a@x.com').token;
const ring0 = JSON.parse(props.LOCKED_RING);
const recvA = ring0['a@x.com'];
const giverA = Object.keys(ring0).find(g => ring0[g] === 'a@x.com');
const tokenOf = e => G.getPeople().find(p => p.email === e).token;

// 改之前：A 寫願望、跟對象和小天使各有悄悄話
ok({ action: 'saveWishes', token: tokenA, wishes: [{ title: '毛襪' }] });
ok({ action: 'send', token: tokenA, to: 'mission', text: '你喜歡什麼？' });
ok({ action: 'send', token: tokenOf(giverA), to: 'mission', text: '嗨小明' });

// 頁面看得到自己的通知信箱
assert.strictEqual(ok({ action: 'home', token: tokenA }).me.email, 'a@x.com');

// 格式錯、跟別人重複都不行
assert.ok(/格式/.test(call({ action: 'setEmail', token: tokenA, email: 'nope' }).error));
assert.ok(/其他參加者/.test(call({ action: 'setEmail', token: tokenA, email: 'B@x.com' }).error));
assert.ok(!call({ action: 'setEmail', token: 'bad-token-xxxxxxxxxxxxxxxx', email: 'z@x.com' }).ok, '沒有有效連結不能改');

// 改成新信箱（大小寫、空白會整理）
const before = mails.length;
const r = ok({ action: 'setEmail', token: tokenA, email: '  New.A@Gmail.com ' });
assert.strictEqual(r.email, 'new.a@gmail.com');
assert.ok(r.sent);
assert.strictEqual(mails.length, before + 1, '寄一封確認信到新信箱');
assert.strictEqual(mails[mails.length - 1].to, 'new.a@gmail.com');
assert.ok(mails[mails.length - 1].body.includes('#t=' + tokenA), '確認信裡是同一條連結');

// 同一條連結照樣登入，資料都還在
const me = ok({ action: 'home', token: tokenA }).me;
assert.strictEqual(me.email, 'new.a@gmail.com');
assert.strictEqual(me.wishes.length, 1, '願望還在');
assert.strictEqual(me.mission.name, G.personByEmail_(recvA).name, '任務對象不變');
assert.strictEqual(me.chats.mission.length, 1, '跟對象的悄悄話還在');
assert.strictEqual(me.chats.angel.length, 1, '小天使的悄悄話還在');

// 配對：A 的送禮對象、送 A 禮物的人都不變
const ring1 = JSON.parse(props.LOCKED_RING);
assert.strictEqual(ring1['new.a@gmail.com'], recvA);
assert.ok(!ring1['a@x.com']);
assert.strictEqual(ring1[giverA], 'new.a@gmail.com');
const giverHome = ok({ action: 'home', token: tokenOf(giverA) }).me;
assert.strictEqual(giverHome.mission.name, '小明', '小天使那邊還看得到小明');
assert.strictEqual(giverHome.mission.wishes.length, 1, '小天使看得到小明的願望');

// 避開名單跟著換
assert.strictEqual(sheets['避開'].rows[1][0], 'new.a@gmail.com');

// 對方回悄悄話 → 通知寄到新信箱
ok({ action: 'send', token: tokenOf(recvA), to: 'angel', text: '我喜歡藍色' });
const n0 = mails.length;
ok({ action: 'hostAction', key, op: 'sendNow' });
assert.ok(mails.slice(n0).some(m => m.to === 'new.a@gmail.com'), '悄悄話通知寄到新信箱');
assert.ok(!mails.slice(n0).some(m => m.to === 'a@x.com'), '不會再寄到舊信箱');

// 主持人頁看得到新信箱
assert.ok(ok({ action: 'hostState', key }).people.some(p => p.name === '小明' && p.email === 'new.a@gmail.com'));

// 重寄連結 → 寄到新信箱（間隔 3 分鐘的限制：先把上次寄出時間往前調）
G.setPersonField_(G.personByEmail_('new.a@gmail.com').row, '連結寄出', new Date(Date.now() - 10 * 60000));
const rs = ok({ action: 'resend', id: G.personByEmail_('new.a@gmail.com').row });
assert.strictEqual(rs.sentTo, 'new.a@gmail.com');

// 暫停再開放：配對沒變，不會重寄任務信
const n1 = mails.length;
ok({ action: 'hostAction', key, op: 'unlock' });
ok({ action: 'hostAction', key, op: 'open' });
assert.strictEqual(mails.length, n1, '改信箱不會被當成配對改變');

console.log('email.test.js 全部通過');
