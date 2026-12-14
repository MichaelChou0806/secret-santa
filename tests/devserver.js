// 本機預覽：node tests/devserver.js → http://localhost:8787
// 用假資料跑後端，網頁跟正式版一模一樣，只是 API 改指向本機
const http = require('http'), fs = require('fs'), path = require('path');
const H = require('./harness');
const { G, ok, sheets } = H;

G.setup();
sheets['參加者'].getRange(2, 1, 5, 2).setValues([['忠憲', 'a@x.com'], ['小白老師', 'b@x.com'], ['花生', 'c@x.com'], ['宜臻', 'd@x.com'], ['嘉恩', 'e@x.com']]);
const key = String(G.getSettings()['主持人金鑰']);
G.setSetting('交換日期', '12 月 24 日');  // 真實試算表會是日期格式
if (process.argv[2] !== 'setup') {
  ok({ action: 'draw', key });
  if (process.argv[2] === 'fail') H.failTo.add('c@x.com');   // 模擬花生的任務信寄失敗
  if (process.argv[2] !== 'drawn') {
    ok({ action: 'hostAction', key, op: 'open' });
    const t = e => G.getPeople().find(p => p.email === e).token;
    const ring = JSON.parse(H.props.LOCKED_RING);
    const recv = ring['a@x.com'];
    ok({ action: 'saveWishes', token: t(recv), wishes: [
      { title: '保溫杯', link: 'https://example.com/cup', image: 'https://picsum.photos/id/30/400/400', note: '想要淺色的，容量 500ml 左右' },
      { title: '一本好看的小說', note: '推理或科幻都可以' }] });
    ok({ action: 'saveWishes', token: t('a@x.com'), wishes: [{ title: '毛襪', link: 'https://example.com/socks', note: 'M 號' }] });
    ok({ action: 'send', token: t('a@x.com'), to: 'mission', text: '嗨～你比較喜歡什麼顏色呀？' });
    ok({ action: 'send', token: t(recv), to: 'angel', text: '藍色或綠色都很喜歡！謝謝小天使 🥰' });
    const giver = Object.keys(ring).find(g => ring[g] === 'a@x.com');
    ok({ action: 'send', token: t(giver), to: 'mission', text: '襪子想要什麼圖案呢？' });
    console.log('TOKEN_A=' + t('a@x.com'));
  }
}
console.log('KEY=' + key);

const types = { '.html': 'text/html; charset=utf-8', '.css': 'text/css', '.js': 'application/javascript' };
http.createServer((req, res) => {
  if (req.method === 'POST' && req.url === '/api') {
    let body = '';
    req.on('data', c => body += c);
    req.on('end', () => {
      const out = G.doPost({ postData: { contents: body } }).s;
      res.writeHead(200, { 'Content-Type': 'application/json' });
      res.end(out);
    });
    return;
  }
  let p = req.url.split('?')[0].split('#')[0];
  if (p === '/') p = '/index.html';
  if (p === '/config.js') { res.writeHead(200, { 'Content-Type': types['.js'] }); return res.end("window.API_URL='/api';"); }
  const f = path.join(__dirname, '..', 'docs', path.normalize(p));
  fs.readFile(f, (err, data) => {
    if (err) { res.writeHead(404); return res.end('not found'); }
    res.writeHead(200, { 'Content-Type': types[path.extname(f)] || 'application/octet-stream' });
    res.end(data);
  });
}).listen(Number(process.env.PORT || 8787));
