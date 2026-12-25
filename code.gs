/**
 * 특수교육 A2Z — 질문하기 · 정보교류 저장소
 * 구글 스프레드시트 > 확장 프로그램 > Apps Script 에 붙여 넣고 웹 앱으로 배포합니다.
 * 관리자 비밀번호: 프로젝트 설정 > 스크립트 속성에 ADMIN 이라는 이름으로 넣습니다. (이 파일에 적지 마세요)
 */
var COL = ['id','k','pid','cat','gu','nick','t','x','at','st','ans','ansAt','pub','key'];

function doGet() { return out_({ ok: true, items: pub_(rows_()) }); }

function doPost(e) {
  var q;
  try { q = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, err: 'bad' }); }
  if (q && q.a === 'tr') { try { return out_(tr_(q)); } catch (err) { return out_({ ok: false, err: 'server' }); } }
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return out_({ ok: false, err: 'busy' });
  try { return out_(run_(q)); }
  catch (err) { return out_({ ok: false, err: 'server' }); }
  finally { lock.releaseLock(); }
}

function run_(q) {
  if (q.a === 'mine') {
    var ks = (Array.isArray(q.keys) ? q.keys : []).filter(function (k) { return typeof k === 'string' && k.length >= 20; });
    return { ok: true, items: rows_().filter(function (r) { return r.k !== 'r' && ks.indexOf(r.key) >= 0; }).map(strip_) };
  }
  if (q.a === 'add') return add_(q.item || {});
  if (/^(all|set|del)$/.test(q.a)) {
    if (!admin_(q.pw)) return { ok: false, err: 'auth' };
    if (q.a === 'all') return { ok: true, items: rows_().map(strip_) };
    var sh = sheet_(), all = rows_(), i = -1;
    for (var n = 0; n < all.length; n++) if (all[n].id === String(q.id)) i = n;
    if (i < 0) return { ok: false, err: 'none' };
    if (q.a === 'del') { sh.deleteRow(i + 2); return { ok: true }; }
    var p = q.patch || {}, r = all[i];
    if (/^(new|ok|no)$/.test(p.st)) r.st = p.st;
    if (typeof p.ans === 'string') { r.ans = p.ans.slice(0, 5000); r.ansAt = String(Date.now()); }
    sh.getRange(i + 2, 1, 1, COL.length).setNumberFormat('@').setValues([line_(r)]);
    return { ok: true };
  }
  return { ok: false, err: 'bad' };
}

function add_(o) {
  var c = CacheService.getScriptCache(), n = +(c.get('n') || 0);
  if (n >= 40) return { ok: false, err: 'many' };
  var s = function (v, m) { return typeof v === 'string' ? v.trim().slice(0, m) : ''; };
  var r = { id: Utilities.getUuid(), k: s(o.k, 1), pid: s(o.pid, 40), cat: s(o.cat, 20), gu: s(o.gu, 10), nick: s(o.nick, 20) || '익명',
    t: s(o.t, 100), x: s(o.x, 3000), at: String(Date.now()), st: 'new', ans: '', ansAt: '', pub: o.pub ? '1' : '', key: s(o.key, 60) };
  if (!/^[qpcr]$/.test(r.k) || !r.x || r.key.length < 20) return { ok: false, err: 'bad' };
  if (/[qp]/.test(r.k) && !r.t) return { ok: false, err: 'bad' };
  if (/\d{6}\s*-?\s*[1-8]\d{6}/.test(r.t + ' ' + r.x)) return { ok: false, err: 'id' };
  if (/[cr]/.test(r.k) && !rows_().some(function (p) { return p.id === r.pid; })) return { ok: false, err: 'none' };
  c.put('n', String(n + 1), 600);
  var sh = sheet_(), at = sh.getLastRow() + 1;
  sh.getRange(at, 1, 1, COL.length).setNumberFormat('@').setValues([line_(r)]);
  try {
    var to = Session.getEffectiveUser().getEmail(), kind = { q: '질문', p: '정보교류 글', c: '댓글', r: '신고' }[r.k];
    if (to && MailApp.getRemainingDailyQuota() > 5) MailApp.sendEmail(to, '[특수교육 A2Z] 새 ' + kind + '이 왔습니다', '사이트의 관리자 화면에서 확인해 주세요.');
  } catch (err) {}
  return { ok: true, item: strip_(r) };
}

function admin_(pw) {
  var real = PropertiesService.getScriptProperties().getProperty('ADMIN'), c = CacheService.getScriptCache(), n = +(c.get('f') || 0);
  if (!real || real.length < 8 || n >= 10) return false;
  if (typeof pw === 'string' && pw === real) return true;
  c.put('f', String(n + 1), 600);
  return false;
}

function pub_(a) { var live = {}; a.forEach(function (r) { if (r.k === 'p' && r.st === 'ok') live[r.id] = 1; }); return a.filter(function (r) { return r.st === 'ok' && (r.k !== 'c' || live[r.pid]) && (r.k === 'p' || r.k === 'c' || (r.k === 'q' && r.pub === '1' && r.ans)); }).map(strip_); }
function strip_(r) { var o = {}; COL.forEach(function (c) { if (c !== 'key') o[c] = r[c]; }); return o; }
function line_(r) { return COL.map(function (c) { return String(r[c] === undefined ? '' : r[c]); }); }
function rows_() {
  var sh = sheet_(), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, COL.length).getDisplayValues().map(function (v) { var o = {}; COL.forEach(function (c, i) { o[c] = v[i]; }); return o; });
}
function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName('글');
  if (!sh) { sh = ss.insertSheet('글'); sh.getRange(1, 1, 1, COL.length).setValues([COL]); sh.setFrozenRows(1); }
  return sh;
}
/* 사이트 안내글 번역: 한 번 번역한 글은 '번역' 시트에 모아 두고 다시 씁니다. 시트에서 고치면 사이트에도 다음 날부터 고친 글이 나옵니다 */
function tr_(q) {
  var to = { en: 'en', zh: 'zh-CN', ja: 'ja', vi: 'vi' }[q.l], t = Array.isArray(q.t) ? q.t.slice(0, 60) : [], len = 0;
  if (!to || !t.length) return { ok: false, err: 'bad' };
  t = t.map(function (x) { x = typeof x === 'string' ? x.trim() : ''; len += x.length; return x.length <= 600 && /[가-힣]/.test(x) && x.indexOf('\n') < 0 ? x : ''; });
  if (len > 6000) return { ok: false, err: 'bad' };
  var sh = trSheet_(), n = sh.getLastRow() - 1, map = {};
  if (n > 0) sh.getRange(2, 1, n, 3).getDisplayValues().forEach(function (r) { if (r[0] === q.l) map['_' + r[1]] = r[2]; });
  var miss = t.filter(function (x, i) { return x && !map['_' + x] && t.indexOf(x) === i; });
  if (miss.length) {
    var c = CacheService.getScriptCache(), day = 'tr' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyyMMdd'), used = +(c.get(day) || 0), size = miss.join('').length;
    if (used + size <= 400000 && n < 20000) {
      c.put(day, String(used + size), 21600);
      var got = LanguageApp.translate(miss.join('\n'), 'ko', to).split('\n');
      if (got.length !== miss.length) got = miss.map(function (x) { return LanguageApp.translate(x, 'ko', to); });
      var rows = [];
      miss.forEach(function (x, i) { var v = String(got[i] || '').trim(); if (v) { map['_' + x] = v; rows.push([q.l, x, v]); } });
      var lock = LockService.getScriptLock();
      if (rows.length && lock.tryLock(10000)) {
        try { sh.getRange(sh.getLastRow() + 1, 1, rows.length, 3).setNumberFormat('@').setValues(rows); } finally { lock.releaseLock(); }
      }
    }
  }
  return { ok: true, items: t.map(function (x) { return map['_' + x] || ''; }) };
}
function trSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName('번역');
  if (!sh) { sh = ss.insertSheet('번역'); sh.getRange(1, 1, 1, 3).setValues([['언어', '한국어', '번역']]); sh.setFrozenRows(1); }
  return sh;
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
