// 假的 Google 服務：在 Node 裡執行 gas/ 的程式（測試與本機預覽共用）
const fs = require('fs'), vm = require('vm'), path = require('path'), assert = require('assert');
const dir = path.join(__dirname, '..', 'gas');

/* ---------- 假試算表 ---------- */
function makeSheet(name) {
  const rows = [];   // rows[r][c]，從 0 開始
  const sh = {
    name,
    rows,
    getName: () => name,
    getLastRow: () => { for (let r = rows.length - 1; r >= 0; r--) if ((rows[r] || []).some(v => v !== '' && v !== undefined && v !== false)) return r + 1; return 0; },
    getMaxRows: () => Math.max(rows.length, 1000),
    getLastColumn: () => Math.max(1, ...rows.map(r => (r || []).length)),
    getDataRange() {
      const n = sh.getLastRow(), w = Math.max(1, ...rows.slice(0, n).map(r => (r || []).length));
      return { getValues: () => rows.slice(0, n).map(r => Array.from({ length: w }, (_, c) => (r && r[c] !== undefined ? r[c] : ''))) };
    },
    getRange(r, c, nr = 1, nc = 1) {
      const rg = {
        getValue() { const row = rows[r - 1]; return row && row[c - 1] !== undefined ? row[c - 1] : ""; },
        setValue(v) { (rows[r - 1] = rows[r - 1] || [])[c - 1] = v; return rg; },
        setValues(vs) { vs.forEach((row, i) => row.forEach((v, j) => { (rows[r - 1 + i] = rows[r - 1 + i] || [])[c - 1 + j] = v; })); return rg; },
        clearContent() { for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) if (rows[r - 1 + i]) rows[r - 1 + i][c - 1 + j] = ''; return rg; },
        uncheck() { for (let i = 0; i < nr; i++) (rows[r - 1 + i] = rows[r - 1 + i] || [])[c - 1] = false; return rg; },
        insertCheckboxes() { return rg; }, setFontWeight() { return rg; }, setBackground() { return rg; }, setFontSize() { return rg; }, setWrap() { return rg; }
      };
      return rg;
    },
    appendRow(v) { rows[sh.getLastRow()] = v.slice(); },
    deleteRow(r) { rows.splice(r - 1, 1); },
    setFrozenRows() {}, setColumnWidth() { return sh; }, clear() { rows.length = 0; return sh; }
  };
  return sh;
}
const sheets = {};
const ss = {
  getId: () => 'SHEET_ID', getName: () => 'Secret Santa 2026', getUrl: () => 'https://sheet',
  getSheetByName: n => sheets[n] || null,
  insertSheet: n => (sheets[n] = makeSheet(n)),
  getSheets: () => Object.values(sheets),
  deleteSheet: s => { delete sheets[s.name]; },
  setActiveSheet: s => s, moveActiveSheet() {}
};

/* ---------- 其他假服務 ---------- */
const mails = [];
const failTo = new Set();   // 測試用：寄到這些信箱會失敗
const props = {};
let triggers = [];
let uuid = 0;
const ctx = {
  console,
  SpreadsheetApp: { getActiveSpreadsheet: () => null, openById: () => ss },
  PropertiesService: { getScriptProperties: () => ({ getProperty: k => props[k] || null, setProperty: (k, v) => { props[k] = v; }, deleteProperty: k => { delete props[k]; } }) },
  LockService: { getScriptLock: () => ({ waitLock() {}, tryLock: () => true, releaseLock() {} }) },
  Utilities: {
    getUuid: () => 'u' + String(++uuid).padStart(7, '0') + '-aaaa-bbbb-cccc-' + String(uuid).padStart(12, '0'),
    formatDate: () => '12 月 24 日', base64Decode: s => Buffer.from(s, 'base64'), newBlob: (b, t, n) => ({ b, t, n })
  },
  Session: { getScriptTimeZone: () => 'Asia/Taipei' },
  Logger: { log() {} },
  MailApp: { sendEmail: () => { throw new Error('請用 GmailApp 寄信（MailApp 的信會被部分 Gmail 丟掉）'); } },
  GmailApp: { sendEmail: (to, subject, body, opt) => {
    if (failTo.has(to)) throw new Error('模擬寄信失敗：' + to);
    if (!body) throw new Error('信件缺少純文字版 body');
    if (/[\uD800-\uDFFF]/.test(subject + body + opt.htmlBody)) throw new Error('信件裡不能有原始表情符號（GmailApp 會變亂碼）');
    mails.push({ to, subject, body, htmlBody: opt.htmlBody, name: opt.name });
  } },
  ScriptApp: {
    getProjectTriggers: () => triggers,
    deleteTrigger: t => { triggers = triggers.filter(x => x !== t); },
    newTrigger: fn => ({ timeBased: () => ({ everyMinutes: () => ({ create: () => triggers.push({ getHandlerFunction: () => fn }) }) }) })
  },
  DriveApp: {
    getFolderById: () => folder, getFoldersByName: () => ({ hasNext: () => false }), createFolder: () => folder,
    getFileById: () => ({ getParents: () => ({ hasNext: () => false }), moveTo() {} }),
    Access: {}, Permission: {}
  },
  ContentService: { createTextOutput: s => ({ s, setMimeType() { return this; } }), MimeType: {} },
  HtmlService: { createTemplateFromFile: name => makeTemplate(fs.readFileSync(path.join(dir, name + '.html'), 'utf8')) }
};
const folder = {
  getId: () => 'F', getFoldersByName: () => ({ hasNext: () => false }), createFolder: () => folder,
  createFile: () => { const f = { trashed: false, setSharing() {}, getId: () => 'IMG1', setTrashed(v) { f.trashed = v; } }; files.push(f); return f; },
  getFiles: () => { const live = files.filter(f => !f.trashed); let i = 0; return { hasNext: () => i < live.length, next: () => live[i++] }; }
};
const files = [];   // 測試用：上傳到 Drive 的圖片

/** 簡易版 GAS 範本引擎：<? 程式 ?>、<?= 跳脫輸出 ?>、<?!= 原樣輸出 ?> */
function makeTemplate(src) {
  const t = {
    evaluate() {
      let code = 'let __o="";const __e=s=>String(s).replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",\'"\':"&quot;"}[c]));';
      src.split(/(<\?(?:!=|=)?[\s\S]*?\?>)/).forEach(part => {
        let m;
        if ((m = /^<\?!=([\s\S]*?)\?>$/.exec(part))) code += '__o+=(' + m[1].replace(/;\s*$/, '') + ');';
        else if ((m = /^<\?=([\s\S]*?)\?>$/.exec(part))) code += '__o+=__e(' + m[1].replace(/;\s*$/, '') + ');';
        else if ((m = /^<\?([\s\S]*?)\?>$/.exec(part))) code += m[1];
        else code += '__o+=' + JSON.stringify(part) + ';';
      });
      code += 'return __o;';
      const keys = Object.keys(t).filter(k => k !== 'evaluate');
      const out = new Function(...keys, code)(...keys.map(k => t[k]));
      return { getContent: () => out };
    }
  };
  return t;
}

vm.createContext(ctx);
['Ring.gs', 'Sheets.gs', 'Code.gs', 'Host.gs', 'Mail.gs'].forEach(f => {
  vm.runInContext(fs.readFileSync(path.join(dir, f), 'utf8').replace(/if \(typeof module[\s\S]*$/, ''), ctx, { filename: f });
});
const G = ctx;
const call = q => JSON.parse(G.doPost({ postData: { contents: JSON.stringify(q) } }).s);
const ok = q => { const r = call(q); assert.ok(r.ok, q.action + ': ' + r.error); return r.data; };


module.exports = { G, call, ok, sheets, mails, props, makeSheet, failTo, files, getTriggers: () => triggers, pushTrigger: t => triggers.push(t) };
