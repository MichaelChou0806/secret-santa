// 執行方式：node tests/reset.test.js
// 「重新開始一輪」：清掉一輪的所有資料回到準備中，不寄信；可保留或清空名單
const assert = require('assert');
const H = require('./harness');
const { G, ok, sheets, mails, props, files } = H;

G.setup();
const key = String(G.getSettings()['主持人金鑰']);
sheets['參加者'].getRange(2, 1, 4, 2).setValues([['小明', 'a@x.com'], ['小華', 'b@x.com'], ['小美', 'c@x.com'], ['阿強', 'd@x.com']]);

// 跑完一整輪：抽籤、開放、寫願望（含圖片）、悄悄話
ok({ action: 'draw', key });
ok({ action: 'hostAction', key, op: 'open' });
const t = e => G.getPeople().find(p => p.email === e).token;
const img = ok({ action: 'upload', token: t('a@x.com'), dataUrl: 'data:image/png;base64,iVBORw0KGgo=' });
ok({ action: 'saveWishes', token: t('a@x.com'), wishes: [{ title: '毛襪', image: img.url || img }] });
ok({ action: 'send', token: t('a@x.com'), to: 'mission', text: '嗨' });
assert.ok(files.length >= 1, '有上傳圖片');
const before = mails.length;

// 重來（保留名單）
const msg = ok({ action: 'hostAction', key, op: 'reset' });
assert.ok(/準備中/.test(msg) && /名單保留/.test(msg), msg);
assert.strictEqual(mails.length, before, '重來不寄信');
const st = ok({ action: 'hostState', key });
assert.strictEqual(st.info.status, '準備中');
assert.strictEqual(st.count, 4, '名單保留');
assert.strictEqual(st.joined, 0);
assert.strictEqual(st.withWishes, 0);
assert.strictEqual(st.messages, 0);
assert.strictEqual(st.newcomers, 4, 'Seed 全部清掉');
assert.ok(st.people.every(p => !p.link), 'Token 清掉');
assert.ok(!props.LOCKED_RING && !props.FAILED_ASSIGN, '系統記住的配對也清掉');
assert.strictEqual(H.getTriggers().length, 0, '通知排程移除');
assert.ok(files.every(f => f.trashed), '圖片移到垃圾桶');
assert.strictEqual(G.getWishes('a@x.com').length, 0);

// 舊連結失效
assert.ok(!ok({ action: 'home' }).people, '準備中首頁不給名單');

// 重來後可以完整再跑一輪，每個人都會收到新的任務信
ok({ action: 'draw', key });
ok({ action: 'hostAction', key, op: 'open' });
assert.strictEqual(mails.length, before + 4, '新一輪每人一封任務信');

// 重來並清空名單
ok({ action: 'hostAction', key, op: 'resetAll' });
const st2 = ok({ action: 'hostState', key });
assert.strictEqual(st2.count, 0, '名單清空');
assert.strictEqual(st2.info.status, '準備中');
assert.ok(G.getSettings()['主持人金鑰'] === key, '主持人金鑰保留');

console.log('reset.test.js 全部通過');
