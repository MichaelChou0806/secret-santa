/**
 * Ring.gs — 抽籤核心邏輯（純函式，不碰試算表，方便在本機用 Node 測試）
 *
 * 規則：依 seed 由小到大排序，第 i 位送禮給第 i+1 位，最後一位送給第一位，形成一個環。
 * 只要人數 ≥ 3：每人剛好送一份、收一份，不會抽到自己，也不會有 A↔B 互抽。
 */

var SEED_MIN = 1;
var SEED_MAX = 9999;
var MAX_DRAW_TRIES = 5000;

/**
 * 依 seed 建立送禮環。
 * @param {Array<{email:string, name:string, seed:number}>} people
 * @return {Array<{giver:Object, receiver:Object}>} 依環的順序排列
 */
function buildRing(people) {
  var order = people.slice().sort(function (a, b) { return Number(a.seed) - Number(b.seed); });
  var n = order.length;
  return order.map(function (giver, i) {
    return { giver: giver, receiver: order[(i + 1) % n] };
  });
}

/**
 * 檢查 seed 是否合法：每人都要有數字 seed，且不可重複（否則排序不唯一）。
 * @return {string[]} 問題清單（顯示在主持人頁）；空陣列代表沒問題
 */
function checkSeeds(people) {
  var problems = [];
  var seen = {};
  people.forEach(function (p) {
    var s = p.seed;
    if (s === '' || s === null || s === undefined || isNaN(Number(s))) {
      problems.push(p.name + ' 還沒有 Seed');
      return;
    }
    if (seen[s]) problems.push('Seed ' + s + ' 重複：' + seen[s] + ' 和 ' + p.name);
    seen[s] = p.name;
  });
  return problems;
}

/**
 * 找出違反 Rules（不要配在一起）的配對。
 * @param {Array} ring buildRing 的結果
 * @param {Array<{a:string, b:string, both:boolean}>} rules a、b 為 email（小寫）
 * @return {Array<{giver:string, receiver:string}>} 違規的 giver → receiver（名字）
 */
function findRuleViolations(ring, rules) {
  var banned = rulesToBannedSet(rules);
  return ring
    .filter(function (pair) { return banned[pair.giver.email + '>' + pair.receiver.email]; })
    .map(function (pair) { return { giver: pair.giver.name, receiver: pair.receiver.name }; });
}

/** 把 Rules 轉成「giver>receiver」的禁止集合，雙向規則會加兩筆 */
function rulesToBannedSet(rules) {
  var banned = {};
  (rules || []).forEach(function (r) {
    if (!r.a || !r.b) return;
    banned[r.a + '>' + r.b] = true;
    if (r.both) banned[r.b + '>' + r.a] = true;
  });
  return banned;
}

/**
 * 產生一組新的 seed：洗牌後依序配上遞增的隨機數字。
 * 會暗中避開 Rules；試 MAX_DRAW_TRIES 次都避不開時，回傳最後一次結果並標記 ok=false。
 * @param {Array<{email:string, name:string}>} people
 * @param {Array} rules
 * @param {function():number} [rand] 亂數來源（測試時可替換），預設 Math.random
 * @return {{seeds:Object<string,number>, ok:boolean, tries:number}} seeds 以 email 為 key
 */
function drawSeeds(people, rules, rand) {
  rand = rand || Math.random;
  var banned = rulesToBannedSet(rules);
  var n = people.length;
  var order, ok = false, tries = 0;

  while (tries < MAX_DRAW_TRIES) {
    tries++;
    order = shuffle(people.slice(), rand);
    ok = true;
    for (var i = 0; i < n; i++) {
      if (banned[order[i].email + '>' + order[(i + 1) % n].email]) { ok = false; break; }
    }
    if (ok) break;
  }

  // 產生 n 個不重複的隨機整數，排序後依洗牌順序分配，看起來就是一般亂數
  var values = uniqueRandomInts(n, SEED_MIN, SEED_MAX, rand).sort(function (a, b) { return a - b; });
  var seeds = {};
  order.forEach(function (p, i) { seeds[p.email] = values[i]; });
  return { seeds: seeds, ok: ok, tries: tries };
}

/** Fisher–Yates 洗牌 */
function shuffle(arr, rand) {
  for (var i = arr.length - 1; i > 0; i--) {
    var j = Math.floor(rand() * (i + 1));
    var t = arr[i]; arr[i] = arr[j]; arr[j] = t;
  }
  return arr;
}

/** 在 [min, max] 之間取 n 個不重複整數 */
function uniqueRandomInts(n, min, max, rand) {
  var picked = {};
  var out = [];
  while (out.length < n) {
    var v = min + Math.floor(rand() * (max - min + 1));
    if (!picked[v]) { picked[v] = true; out.push(v); }
  }
  return out;
}

// 讓 Node 測試可以 require 這個檔案；在 Apps Script 裡 module 不存在，這段不會執行
if (typeof module !== 'undefined') {
  module.exports = {
    buildRing: buildRing, checkSeeds: checkSeeds, findRuleViolations: findRuleViolations,
    drawSeeds: drawSeeds, shuffle: shuffle, uniqueRandomInts: uniqueRandomInts
  };
}
