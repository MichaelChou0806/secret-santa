// 執行方式：node tests/openfail.test.js
// 開放時某一封任務信寄失敗：其他人照常收到、每個人都有連結、主持人可補寄
const assert = require('assert');
const H = require('./harness');
const { G, call, ok, sheets, mails, props, failTo } = H;

G.setup();
const key = String(G.getSettings()['主持人金鑰']);
sheets['參加者'].getRange(2, 1, 4, 2).setValues([['小明', 'a@x.com'], ['小華', 'b@x.com'], ['小美', 'c@x.com'], ['阿強', 'd@x.com']]);
ok({ action: 'draw', key });

// 抽籤不寄信
assert.strictEqual(mails.length, 0, '抽籤不會寄信');

// 小華的信寄失敗
failTo.add('b@x.com');
const msg = ok({ action: 'hostAction', key, op: 'open' });
assert.ok(/寄出 3 封/.test(msg) && /小華/.test(msg), msg);
assert.deepStrictEqual(mails.map(m => m.to).sort(), ['a@x.com', 'c@x.com', 'd@x.com']);

let hs = ok({ action: 'hostState', key });
assert.strictEqual(hs.info.status, '已開放', '一封失敗不影響開放');
assert.ok(hs.people.every(p => /#t=\w{20,}$/.test(p.link)), '寄失敗的人也有連結可以複製');
assert.deepStrictEqual(hs.people.filter(p => p.failed).map(p => p.name), ['小華']);

// 還是失敗：補寄回報失敗，不會卡住
assert.ok(/小華/.test(ok({ action: 'hostAction', key, op: 'retryAssign' })));
assert.strictEqual(mails.length, 3);

// 修好後補寄：只寄給小華，連結和開放時一樣
failTo.clear();
const linkB = hs.people.find(p => p.name === '小華').link;
assert.ok(/寄出 1 封/.test(ok({ action: 'hostAction', key, op: 'retryAssign' })));
assert.strictEqual(mails.length, 4);
assert.strictEqual(mails[3].to, 'b@x.com');
assert.ok(mails[3].body.includes(linkB));
const ring = JSON.parse(props.LOCKED_RING);
assert.ok(mails[3].body.includes(G.personByEmail_(ring['b@x.com']).name), '補寄的是正確的任務');
hs = ok({ action: 'hostState', key });
assert.ok(!hs.people.some(p => p.failed));
assert.ok(/沒有需要補寄/.test(ok({ action: 'hostAction', key, op: 'retryAssign' })));

// 暫停再開放：配對沒變就不重寄
ok({ action: 'hostAction', key, op: 'unlock' });
ok({ action: 'hostAction', key, op: 'open' });
assert.strictEqual(mails.length, 4);

// 暫停期間有人寄失敗 → 重新開放會補寄給他
ok({ action: 'hostAction', key, op: 'unlock' });
props.FAILED_ASSIGN = JSON.stringify(['c@x.com']);
ok({ action: 'hostAction', key, op: 'open' });
assert.strictEqual(mails.length, 5);
assert.strictEqual(mails[4].to, 'c@x.com');

console.log('openfail.test.js 全部通過');
