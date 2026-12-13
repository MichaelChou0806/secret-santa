/* 共用工具：呼叫後端、提示訊息、飄雪、跳脫 HTML */

/** 呼叫 Apps Script。用純文字 POST，避免 CORS 預檢；不帶 Google 登入資訊。 */
async function api(action, data) {
  const body = JSON.stringify(Object.assign({ action: action }, data || {}));
  let res;
  try {
    res = await fetch(window.API_URL, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: body,
      credentials: 'omit',
      redirect: 'follow'
    });
  } catch (e) {
    throw new Error('連不上伺服器，請檢查網路再試一次');
  }
  let json;
  try { json = await res.json(); } catch (e) { throw new Error('伺服器忙線中，請稍後再試'); }
  if (!json.ok) throw new Error(json.error || '發生錯誤');
  return json.data;
}

function esc(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

function toast(msg, bad) {
  const t = document.createElement('div');
  t.className = 'toast' + (bad ? ' bad' : '');
  t.textContent = msg;
  document.body.appendChild(t);
  setTimeout(() => t.remove(), 2600);
}

/** 讀取網址 #key=value（不會送到伺服器，也不會留在紀錄裡） */
function hashParam(name) {
  const m = new RegExp('[#&]' + name + '=([^&]+)').exec(location.hash);
  return m ? decodeURIComponent(m[1]) : '';
}

function clearHash() {
  history.replaceState(null, '', location.pathname + location.search);
}

function snow() {
  const box = document.createElement('div');
  box.className = 'snow';
  for (let i = 0; i < 24; i++) {
    const f = document.createElement('i');
    f.textContent = ['❄', '✻', '❅'][i % 3];
    f.style.left = Math.random() * 100 + 'vw';
    f.style.fontSize = (10 + Math.random() * 16) + 'px';
    f.style.animationDuration = (8 + Math.random() * 10) + 's';
    f.style.animationDelay = (-Math.random() * 18) + 's';
    box.appendChild(f);
  }
  document.body.prepend(box);
}

const GIFT_SVG = '<svg class="gift" viewBox="0 0 80 80" aria-hidden="true">' +
  '<ellipse cx="40" cy="73" rx="24" ry="4" fill="#F1E4D8"/>' +
  '<rect x="14" y="34" width="52" height="36" rx="7" fill="#C8504B"/>' +
  '<rect x="10" y="24" width="60" height="14" rx="6" fill="#D96A62"/>' +
  '<rect x="35" y="24" width="10" height="46" fill="#E8B04B"/>' +
  '<path d="M40 24 C30 10 16 14 22 22 C26 27 36 25 40 24 Z" fill="#E8B04B"/>' +
  '<path d="M40 24 C50 10 64 14 58 22 C54 27 44 25 40 24 Z" fill="#E8B04B"/>' +
  '<circle cx="40" cy="24" r="4" fill="#D49A36"/>' +
  '<circle cx="24" cy="50" r="2.2" fill="#fff" opacity=".7"/>' +
  '<circle cx="56" cy="58" r="2.2" fill="#fff" opacity=".7"/></svg>';

/** 活動標題與預算、日期小標籤 */
function heroHtml(info) {
  const chips = [];
  if (info && info.budget) chips.push('<span class="chip">💰 ' + esc(info.budget) + '</span>');
  if (info && info.date) chips.push('<span class="chip">📅 ' + esc(info.date) + '</span>');
  return GIFT_SVG + '<h1>' + esc(info ? info.name : '交換禮物') + '</h1>' +
    (chips.length ? '<div class="chips">' + chips.join('') + '</div>' : '');
}

const LOADING = '<div class="loading"><span></span><span></span><span></span></div>';
