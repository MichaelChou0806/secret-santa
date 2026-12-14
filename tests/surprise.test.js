// 執行方式：node tests/surprise.test.js
// 「交給驚喜」：小天使要分得出「交給驚喜」和「還沒寫願望」；之後寫了願望就自動變回來
const assert = require('assert');
const H = require('./harness');
const { G, call, ok, sheets, mails, props } = H;

G.setup();
const key = String(G.getSettings()['主持人金鑰']);
sheets['參加者'].getRange(2, 1, 3, 2).setValues([['小明', 'a@x.com'], ['小華', 'b@x.com'], ['小美', 'c@x.com']]);
ok({ action: 'draw', key });
ok({ action: 'hostAction', key, op: 'open' });

const ring = JSON.parse(props.LOCKED_RING);
const tokenOf = e => G.getPeople().find(p => p.email === e).token;
const giverOf = e => Object.keys(ring).find(g => ring[g] === e);
const A = 'a@x.com', tA = tokenOf(A), tG = tokenOf(giverOf(A));
const missionOfGiver = () => ok({ action: 'home', token: tG }).me.mission;

// 一開始：沒寫願望、也沒選交給驚喜
assert.strictEqual(ok({ action: 'home', token: tA }).me.surprise, false);
assert.strictEqual(missionOfGiver().surprise, false);

// 選交給驚喜 → 小天使看得到，主持人頁也分得出來
assert.strictEqual(ok({ action: 'setSurprise', token: tA, on: true }).surprise, true);
assert.strictEqual(missionOfGiver().surprise, true);
assert.strictEqual(missionOfGiver().wishes.length, 0);
let hp = ok({ action: 'hostState', key }).people.find(p => p.email === A);
assert.ok(hp.surprise && hp.wishCount === 0);

// 排程寄一封給小天使，主旨／內容講交給驚喜
const before = mails.length;
ok({ action: 'hostAction', key, op: 'sendNow' });
const m = mails.slice(before).find(x => x.to === giverOf(A));
assert.ok(m, '小天使收到通知');
assert.ok(/交給你決定/.test(m.subject) && /交給驚喜/.test(m.body), m.subject);

// 已經寫了願望就不能選交給驚喜
const tB = tokenOf('b@x.com');
ok({ action: 'saveWishes', token: tB, wishes: [{ title: '杯子' }] });
assert.ok(/先把願望刪掉/.test(call({ action: 'setSurprise', token: tB, on: true }).error));

// 補寫願望 → 自動取消交給驚喜
ok({ action: 'saveWishes', token: tA, wishes: [{ title: '毛襪' }] });
assert.strictEqual(missionOfGiver().surprise, false);
assert.strictEqual(missionOfGiver().wishes.length, 1);
hp = ok({ action: 'hostState', key }).people.find(p => p.email === A);
assert.ok(!hp.surprise && hp.wishCount === 1);

// 再清空也不會自己變回交給驚喜；可以再選、也可以取消
ok({ action: 'saveWishes', token: tA, wishes: [] });
assert.strictEqual(missionOfGiver().surprise, false);
ok({ action: 'setSurprise', token: tA, on: true });
assert.strictEqual(ok({ action: 'setSurprise', token: tA, on: false }).surprise, false);
assert.strictEqual(missionOfGiver().surprise, false);

// 沒有有效連結不能改
assert.ok(!call({ action: 'setSurprise', token: 'bad-token-xxxxxxxxxxxxxxxx', on: true }).ok);

// 舊試算表（活動中才加欄位）：沒有「交給驚喜」標題也能讀，第一次寫入時補上標題
const sh = sheets['參加者'];
const col = G.PEOPLE_COLS ? G.PEOPLE_COLS.indexOf('交給驚喜') + 1 : 10;
sh.getRange(1, col).setValue('');
sh.getRange(2, col, 3, 1).setValues([[''], [''], ['']]);
assert.ok(G.getPeople().every(p => p.surprise === false));
ok({ action: 'setSurprise', token: tA, on: true });
assert.strictEqual(sh.getRange(1, col).getValue(), '交給驚喜');
assert.strictEqual(missionOfGiver().surprise, true);

console.log('surprise tests passed');
