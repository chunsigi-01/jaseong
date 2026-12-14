/**
 * 자성자 명단 앱 — 서버 (Google Apps Script)
 *
 * '자성자 명단 앱 저장소' 구글시트의 [확장 프로그램 → Apps Script]에 이 내용을 통째로 붙여 넣고
 * 웹 앱으로 배포합니다. (실행 사용자: 나 / 액세스 권한: 모든 사용자)
 *
 * 시트 탭
 *  - 설정  : 구글 로그인 클라이언트 ID, 관리자·선사 이메일, 종합화면 표시 이름
 *  - 명단  : 선무 목록 (키, 이름, 이메일, 사용 O/X, 비고)
 *  - 저장소: 선무별·월별 입력 자료 (경로, 내용 JSON, 저장시각, 저장자)
 *
 * 권한
 *  - 관리자: 종합 화면, 모든 선무 입력화면, 선무 관리
 *  - 선사  : 종합 화면, 모든 선무 입력화면 (선무 관리 포함)
 *  - 선무  : 명단에 이메일이 연결된 본인 입력화면만
 *  - 그 밖 : 들어올 수 없음
 */

var SESSION_DAYS = 30;
var MAX_JSON = 45000;

function doGet() {
  return out_({ ok: true, msg: '자성자 명단 서버가 동작 중입니다.' });
}

function doPost(e) {
  var req;
  try {
    req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (x) {
    return out_({ ok: false, error: 'bad_request' });
  }
  try {
    return out_(handle_(req));
  } catch (x) {
    return out_({ ok: false, error: String((x && x.message) || x) });
  }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function tab_(name) {
  var s = ss_().getSheetByName(name);
  if (!s) throw new Error('시트에 \'' + name + '\' 탭이 없습니다.');
  return s;
}
function emails_(s) {
  return String(s || '').split(/[,;\s]+/).map(function (x) { return x.trim().toLowerCase(); }).filter(String);
}

/* ───────── 설정 ───────── */
function cfg_() {
  var v = tab_('설정').getRange('A2:B30').getValues(), m = {};
  v.forEach(function (r) { if (r[0]) m[String(r[0]).trim()] = String(r[1] == null ? '' : r[1]).trim(); });
  return {
    clientId: m['구글 로그인 클라이언트 ID'] || '',
    admins: emails_(m['관리자 이메일']),
    seonsas: emails_(m['선사 이메일']),
    seonsaName: m['종합화면 표시 이름'] || '선사 임광남'
  };
}

/* ───────── 명단 ───────── */
function roster_() {
  var s = tab_('명단'), n = s.getLastRow(), list = [];
  if (n >= 2) {
    s.getRange(2, 1, n - 1, 6).getValues().forEach(function (r) {
      var key = String(r[0] || '').trim(), name = String(r[1] || '').trim();
      if (!key && !name) return;
      var em = String(r[2] || '').trim().toLowerCase();
      var extra = String(r[5] || '').split(/[,\s]+/).map(function (x) { return x.trim(); }).filter(String);
      list.push({ key: key || em, uid: em || null, name: name, active: String(r[3]).trim().toUpperCase() !== 'X', memo: String(r[4] || ''), extra: extra });
    });
  }
  return list;
}
function writeRoster_(list, seonsaName) {
  var s = tab_('명단'), old = {};
  roster_().forEach(function (m) { old[m.key] = m.memo; });
  var rows = list.map(function (m) {
    var uid = m.uid ? String(m.uid).toLowerCase() : '';
    var extra = (m.extra || []).map(String).filter(function (k) { return k && k !== m.key; });
    return [String(m.key || uid), String(m.name || ''), uid, m.active === false ? 'X' : 'O', old[m.key] || '', extra.join(', ')];
  });
  if (!String(s.getRange(1, 6).getValue()).trim()) s.getRange(1, 6).setValue('추가권한(입력 가능한 다른 선무 키)');
  var last = s.getLastRow();
  if (last >= 2) s.getRange(2, 1, last - 1, 6).clearContent();
  if (rows.length) s.getRange(2, 1, rows.length, 6).setNumberFormat('@').setValues(rows);
  if (seonsaName) setCfg_('종합화면 표시 이름', seonsaName);
}
function setCfg_(label, value) {
  var s = tab_('설정'), v = s.getRange('A2:A30').getValues();
  for (var i = 0; i < v.length; i++) if (String(v[i][0]).trim() === label) { s.getRange(i + 2, 2).setValue(value); return; }
}

/* ───────── 로그인 ───────── */
function verifyIdToken_(t, clientId) {
  if (!clientId) throw new Error('설정 탭에 구글 로그인 클라이언트 ID가 없습니다.');
  var r = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(t || ''), { muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) throw new Error('구글 로그인을 확인하지 못했습니다. 다시 로그인해 주세요.');
  var p = JSON.parse(r.getContentText());
  if (p.aud !== clientId) throw new Error('이 앱용 구글 로그인이 아닙니다.');
  if (String(p.email_verified) !== 'true') throw new Error('확인되지 않은 구글 이메일입니다.');
  if (Number(p.exp) * 1000 < Date.now()) throw new Error('로그인이 만료되었습니다. 다시 로그인해 주세요.');
  return { email: String(p.email).toLowerCase(), name: p.name || '' };
}
function newSession_(email) {
  var props = PropertiesService.getScriptProperties(), all = props.getProperties(), now = Date.now();
  Object.keys(all).forEach(function (k) {
    if (k.indexOf('s_') !== 0) return;
    try { if (JSON.parse(all[k]).exp < now) props.deleteProperty(k); } catch (x) { props.deleteProperty(k); }
  });
  var tok = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  props.setProperty('s_' + tok, JSON.stringify({ email: email, exp: now + SESSION_DAYS * 864e5 }));
  return tok;
}
function sessionEmail_(tok) {
  if (!tok || !/^[0-9a-f]{64}$/.test(tok)) return '';
  var v = PropertiesService.getScriptProperties().getProperty('s_' + tok);
  if (!v) return '';
  try { var o = JSON.parse(v); return o.exp > Date.now() ? o.email : ''; } catch (x) { return ''; }
}
function whoami_(email, c, list) {
  var role = '', name = '', key = '', all = list || roster_(), extra = [];
  var mine = all.filter(function (m) { return m.uid === email && m.active !== false; })[0];
  if (mine) {
    name = mine.name; key = mine.key;
    extra = all.filter(function (m) { return m.active !== false && m.key !== mine.key && mine.extra.indexOf(m.key) >= 0; })
               .map(function (m) { return { key: m.key, name: m.name }; });
  }
  if (c.admins.indexOf(email) >= 0) role = '관리자';
  else if (c.seonsas.indexOf(email) >= 0) role = '선사';
  else if (mine) role = '선무';
  return { email: email, role: role, name: name, key: key, extra: extra, seonsa: c.seonsaName };
}

/* ───────── 저장소 ───────── */
function findRow_(s, path) {
  var f = s.getRange('A:A').createTextFinder(path).matchEntireCell(true).matchCase(true).findNext();
  return f ? f.getRow() : 0;
}
function getStored_(path) {
  var s = tab_('저장소'), r = findRow_(s, path);
  if (!r) return null;
  try { return JSON.parse(s.getRange(r, 2).getValue()); } catch (x) { return null; }
}
function putStored_(path, data, who) {
  var s = tab_('저장소'), r = findRow_(s, path);
  var json = JSON.stringify(data);
  if (json.length > MAX_JSON) throw new Error('저장할 내용이 너무 깁니다.');
  var row = [path, json, Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm'), who];
  if (!r) r = s.getLastRow() + 1;
  s.getRange(r, 1, 1, 4).setNumberFormat('@').setValues([row]);
}
function delStored_(path) {
  var s = tab_('저장소'), r = findRow_(s, path);
  if (r) s.deleteRow(r);
}
function listStored_(prefix) {
  var s = tab_('저장소'), n = s.getLastRow(), out = [];
  if (n < 2) return out;
  s.getRange(2, 1, n - 1, 2).getValues().forEach(function (r) {
    var p = String(r[0]);
    if (p.indexOf(prefix + '/') === 0 && p.slice(prefix.length + 1).indexOf('/') < 0) {
      try { out.push({ id: p.slice(prefix.length + 1), data: JSON.parse(r[1]) }); } catch (x) {}
    }
  });
  return out;
}

/* ───────── 권한 ───────── */
var SHEET_DOC = /^sheets\/([^\/]+)\/m\/(\d{4}-\d{2})$/;
var SHEET_COL = /^sheets\/([^\/]+)\/m$/;
function isAdmin_(me) { return me.role === '관리자' || me.role === '선사'; }
function canSheet_(me, key) {
  if (isAdmin_(me)) return true;
  if (me.role !== '선무') return false;
  if (key === me.email || key === me.key) return true;
  return (me.extra || []).some(function (x) { return x.key === key; });
}

function readDoc_(path, me, c, list) {
  var m;
  if (path === 'roster/main') {
    if (!isAdmin_(me)) throw new Error('권한이 없습니다.');
    return { list: list.map(function (x) { return { key: x.key, uid: x.uid, name: x.name, active: x.active, extra: x.extra }; }), seonsa: c.seonsaName };
  }
  if ((m = /^grants\/(.+)$/.exec(path))) {
    var who = m[1].toLowerCase();
    if (!isAdmin_(me) && who !== me.email) throw new Error('권한이 없습니다.');
    var g = list.filter(function (x) { return x.uid === who; })[0];
    if (!g) return null;
    var gx = list.filter(function (m) { return m.active !== false && m.key !== g.key && g.extra.indexOf(m.key) >= 0; })
                 .map(function (m) { return { key: m.key, name: m.name }; });
    return { name: g.name, active: g.active !== false, seonsa: c.seonsaName, extra: gx };
  }
  if ((m = SHEET_DOC.exec(path))) {
    if (!canSheet_(me, m[1])) throw new Error('권한이 없습니다.');
    return getStored_(path);
  }
  throw new Error('알 수 없는 경로입니다.');
}

function handle_(req) {
  var c = cfg_();
  if (req.action === 'config') return { ok: true, clientId: c.clientId };

  if (req.action === 'login') {
    var p = verifyIdToken_(req.idToken, c.clientId);
    var me0 = whoami_(p.email, c);
    if (!me0.name) me0.name = p.name;
    return { ok: true, session: newSession_(p.email), me: me0 };
  }

  var email = sessionEmail_(req.session);
  if (!email) return { ok: false, error: 'login_required' };
  if (req.action === 'logout') {
    PropertiesService.getScriptProperties().deleteProperty('s_' + req.session);
    return { ok: true };
  }
  var list = roster_(), me = whoami_(email, c, list);
  if (req.action === 'me') return { ok: true, me: me };
  if (!me.role) return { ok: false, error: 'no_access', me: me };

  var path = String(req.path || ''), m;
  switch (req.action) {
    case 'batchGet':
      var docs = {};
      (req.paths || []).slice(0, 60).forEach(function (pth) {
        try { docs[pth] = { ok: true, data: readDoc_(String(pth), me, c, list) }; }
        catch (x) { docs[pth] = { ok: false, error: String(x.message || x) }; }
      });
      return { ok: true, docs: docs };

    case 'get':
      return { ok: true, data: readDoc_(path, me, c, list) };

    case 'list':
      if (!(m = SHEET_COL.exec(path)) || !canSheet_(me, m[1])) throw new Error('권한이 없습니다.');
      return { ok: true, docs: listStored_(path) };

    case 'set':
    case 'delete':
      var lock = LockService.getScriptLock();
      lock.waitLock(20000);
      try {
        if (path === 'roster/main') {
          if (!isAdmin_(me)) throw new Error('권한이 없습니다.');
          if (req.action === 'set') writeRoster_((req.data && req.data.list) || [], req.data && req.data.seonsa);
          return { ok: true };
        }
        if (/^grants\//.test(path)) {
          if (!isAdmin_(me)) throw new Error('권한이 없습니다.');
          return { ok: true }; // 명단에서 자동으로 계산하므로 따로 저장하지 않음
        }
        if ((m = SHEET_DOC.exec(path))) {
          if (!canSheet_(me, m[1])) throw new Error('권한이 없습니다.');
          if (req.action === 'delete') delStored_(path);
          else putStored_(path, req.data || {}, me.name ? me.name + ' (' + me.email + ')' : me.email);
          return { ok: true };
        }
        throw new Error('알 수 없는 경로입니다.');
      } finally {
        lock.releaseLock();
      }
  }
  throw new Error('알 수 없는 요청입니다.');
}

/** 배포 전에 한 번 실행해 권한을 허용하는 용도 (편집기에서 이 함수를 골라 [실행]) */
function 권한_허용용_실행() {
  var c = cfg_();
  UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=x', { muteHttpExceptions: true });
  Logger.log('설정 확인: 관리자 ' + c.admins.join(', ') + ' / 클라이언트 ID ' + (c.clientId ? '있음' : '없음'));
}
