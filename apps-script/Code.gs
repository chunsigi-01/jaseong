/**
 * 자성자 명단 앱 — 서버 (Google Apps Script)
 *
 * '자성자 명단 앱 저장소' 구글시트의 [확장 프로그램 → Apps Script]에 이 내용을 통째로 붙여 넣고
 * 웹 앱으로 배포합니다. (실행 사용자: 나 / 액세스 권한: 모든 사용자)
 *
 * 시트 탭
 *  - 설정  : 구글 로그인 클라이언트 ID, 관리자·선사 이메일, 종합화면 표시 이름
 *  - 명단  : 선무 목록 (키, 이름, 이메일, 사용 O/X, 비고)
 *  - 저장소: 선무별·월별 입력 자료와 달마다의 성날 (경로, 내용 JSON, 저장시각, 저장자)
 *
 * 권한
 *  - 관리자: 종합 화면, 모든 선무 입력화면, 선무 관리
 *  - 선사  : 종합 화면, 모든 선무 입력화면 (선무 관리 포함)
 *  - 선무  : 명단에 이메일이 연결된 본인 입력화면만. 금액기준(s1·s2)은 입력할 수 없고, 선사가 확정한 뒤에만 볼 수 있음
 *  - 그 밖 : 들어올 수 없음
 *
 * 비밀번호 4자리·화면보호
 *  - 구글 로그인 뒤 비밀번호 4자리를 넣어야 자료를 읽고 쓸 수 있음 (비밀번호는 알아볼 수 없게 바꿔 스크립트 속성에 보관)
 *  - 잊었을 때: 선무는 선사·관리자가 [비밀번호 초기화], 선사는 관리자가 초기화, 관리자는 편집기에서 '관리자_비밀번호_초기화' 실행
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
    seonsaName: m['종합화면 표시 이름'] || '선사 임광남',
    // 확정 알림: 비우면 '선사 이메일'로 보냄. '확정 알림'에 X를 쓰면 보내지 않음
    notifyTo: emails_(m['확정 알림 이메일']).length ? emails_(m['확정 알림 이메일']) : emails_(m['선사 이메일']),
    notifyOn: String(m['확정 알림'] || 'O').trim().toUpperCase() !== 'X'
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

/* ───────── 비밀번호 4자리·화면보호 ───────── */
var LOCK_MINS = [1, 3, 5, 10, 15, 20, 30, 60];
var PIN_TRIES = 5;
function props_() { return PropertiesService.getScriptProperties(); }
function hmac_(text, key) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(text, key)); }
function pinKey_() {
  var k = props_().getProperty('k_pin');
  if (!k) { k = Utilities.getUuid() + Utilities.getUuid(); props_().setProperty('k_pin', k); }
  return k;
}
function pinRec_(email) {
  var v = props_().getProperty('p_' + email);
  try { return v ? JSON.parse(v) : null; } catch (x) { return null; }
}
function pinHash_(email, salt, pin) { return hmac_(email + '|' + salt + '|' + pin, pinKey_()); }
function lockMin_(v) { v = +v; return LOCK_MINS.indexOf(v) >= 0 ? v : 5; }
function pinInfo_(email) { return { set: !!pinRec_(email), lockMin: lockMin_(props_().getProperty('l_' + email)) }; }
/* 비밀번호를 맞힌 화면에만 주는 열쇠. 비밀번호가 바뀌거나 초기화되면 저절로 못 쓰게 됨 */
function unlockKey_(session, rec) { return hmac_('u|' + session + '|' + rec.h, pinKey_()); }
/* 맞으면 null, 틀리면 화면에 돌려줄 오류. 5번 틀리면 5분 → 15분 → 45분 → 60분 막음 */
function pinTry_(email, rec, pin) {
  var now = Date.now(), k = 'p_' + email;
  if (rec.u && rec.u > now) return { ok: false, error: 'pin_wait', wait: Math.ceil((rec.u - now) / 1000) };
  if (pinHash_(email, rec.s, String(pin || '')) === rec.h) {
    if (rec.f || rec.b || rec.u) props_().setProperty(k, JSON.stringify({ s: rec.s, h: rec.h }));
    return null;
  }
  rec.f = (rec.f || 0) + 1;
  var out = { ok: false, error: 'pin_wrong', left: PIN_TRIES - rec.f };
  if (rec.f >= PIN_TRIES) {
    rec.b = (rec.b || 0) + 1; rec.f = 0;
    var min = Math.min(60, 5 * Math.pow(3, rec.b - 1));
    rec.u = now + min * 60000;
    out = { ok: false, error: 'pin_wait', wait: min * 60 };
  }
  props_().setProperty(k, JSON.stringify(rec));
  return out;
}
function handlePin_(req, me, c, list) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var rec = pinRec_(me.email), bad;
    if (req.action === 'pinCheck') {
      if (!rec) return { ok: false, error: 'pin_unset' };
      if ((bad = pinTry_(me.email, rec, req.pin))) return bad;
      return { ok: true, unlock: unlockKey_(req.session, rec), pin: pinInfo_(me.email) };
    }
    if (req.action === 'pinSet') {
      if (!/^\d{4}$/.test(String(req.pin || ''))) throw new Error('비밀번호는 숫자 4자리로 정해 주세요.');
      if (rec && (bad = pinTry_(me.email, rec, req.old))) return bad;   // 이미 있으면 지금 비밀번호를 맞혀야 바꿀 수 있음
      var salt = Utilities.getUuid();
      rec = { s: salt, h: pinHash_(me.email, salt, String(req.pin)) };
      props_().setProperty('p_' + me.email, JSON.stringify(rec));
      return { ok: true, unlock: unlockKey_(req.session, rec), pin: pinInfo_(me.email) };
    }
    // 아래는 비밀번호를 넣은 뒤에만 (handle_에서 먼저 확인)
    var who = me.email;
    if (req.key) {
      if (!isAdmin_(me)) throw new Error('권한이 없습니다.');
      if (req.key === '선사') {
        if (me.role !== '관리자') throw new Error('권한이 없습니다.');
        c.seonsas.forEach(function (e) { props_().deleteProperty('p_' + e); });
        return { ok: true };
      }
      var t = list.filter(function (x) { return x.key === req.key; })[0];
      if (!t || !t.uid) throw new Error('계정이 연결된 선무가 아닙니다.');
      if (me.role !== '관리자' && c.admins.indexOf(t.uid) >= 0 && t.uid !== me.email) throw new Error('관리자의 비밀번호와 화면보호 시간은 바꿀 수 없습니다.');
      who = t.uid;
    }
    if (req.action === 'lockMin') {
      if (LOCK_MINS.indexOf(+req.min) < 0) throw new Error('화면보호 시간을 목록에서 골라 주세요.');
      props_().setProperty('l_' + who, String(+req.min));
      return { ok: true, lockMin: +req.min };
    }
    if (req.action === 'pinReset') {
      if (!req.key) throw new Error('초기화할 선무를 골라 주세요.');
      props_().deleteProperty('p_' + who);
      return { ok: true };
    }
    throw new Error('알 수 없는 요청입니다.');
  } finally {
    lock.releaseLock();
  }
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

/* 금액기준 묶음: 선사 권한(관리자·선사)만 입력. 선무는 확정된 뒤에만 읽을 수 있음 */
var NJ = ['s1n', 's1a', 's1u', 's1ok', 's1memo', 's1x', 's2n', 's2a', 's2u', 's2ok', 's2names'];
function njOk_(d) { return !!(d && d.s1ok && (d.s2ok || !(+d.s2n || 0))); }
function forView_(me, d) {
  if (!d || isAdmin_(me) || njOk_(d)) return d;
  NJ.forEach(function (f) { delete d[f]; });
  return d;
}
function keepNj_(me, ym, before, after) {
  if (isAdmin_(me) || ym === '0000-00') return after;
  NJ.forEach(function (f) { if (before && before[f] !== undefined) after[f] = before[f]; else delete after[f]; });
  return after;
}

/* 성날: 달마다 하나 (경로 sungnal/년-월, 내용 {d:'2026-12-25'} 양력).
   성날 다음 날 0시(한국 시간)부터 그 달의 성날과 입력 자료는 관리자·선사도 바꿀 수 없음.
   꼭 풀어야 할 때는 시트 주인이 '저장소' 탭에서 그 달의 sungnal 줄을 지우면 됨 */
var SUNGNAL = /^sungnal\/(\d{4}-\d{2})$/;
var SN_MSG = 'sungnal_locked';
function snLocked_(ym) {
  if (ym === '0000-00') return false;               // 수반명단은 달과 상관없음
  var s = getStored_('sungnal/' + ym);
  return !!(s && s.d && Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd') > s.d);
}
function setSungnal_(path, ym, me, req) {
  if (!isAdmin_(me)) throw new Error('성날은 선사와 관리자만 입력할 수 있습니다.');
  if (snLocked_(ym)) throw new Error(SN_MSG);
  var d = req.action === 'set' ? String((req.data && req.data.d) || '') : '';
  if (!d) { delStored_(path); return; }
  var t = /^20\d{2}-\d{2}-\d{2}$/.test(d) ? new Date(d + 'T00:00:00Z') : null;
  if (!t || isNaN(t.getTime()) || t.toISOString().slice(0, 10) !== d) throw new Error('성날 날짜가 올바르지 않습니다.');
  putStored_(path, { d: d }, me.name ? me.name + ' (' + me.email + ')' : me.email);
}
/* 성날이 지난 달: 비어 있던 '10월성 총호수'를 처음 넣는 것만 허용 (나중에 추가된 선무의 총호수 계산에 필요). 나머지는 저장된 값 그대로 */
function lockedData_(before, data) {
  var had = before && before.baseH != null && before.baseH !== '';
  if (had || !data || data.baseH == null || data.baseH === '' || !(+data.baseH >= 0)) throw new Error(SN_MSG);
  var o = {}; for (var k in (before || {})) o[k] = before[k];
  o.baseH = +data.baseH; o.bh = +data.baseH;
  return o;
}

function readDoc_(path, me, c, list) {
  var m;
  if (SUNGNAL.test(path)) return getStored_(path);   // 성날은 들어올 수 있는 사람 모두 볼 수 있음
  if (path === 'roster/main') {
    if (!isAdmin_(me)) throw new Error('권한이 없습니다.');
    var P = props_().getProperties();
    return { list: list.map(function (x) {
      var o = { key: x.key, uid: x.uid, name: x.name, active: x.active, extra: x.extra };
      if (x.uid) { o.pin = !!P['p_' + x.uid]; o.lockMin = lockMin_(P['l_' + x.uid]); }
      return o;
    }), seonsa: c.seonsaName };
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
    return forView_(me, getStored_(path));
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
    me0.pin = pinInfo_(p.email);
    return { ok: true, session: newSession_(p.email), me: me0 };
  }

  var email = sessionEmail_(req.session);
  if (!email) return { ok: false, error: 'login_required' };
  if (req.action === 'logout') {
    PropertiesService.getScriptProperties().deleteProperty('s_' + req.session);
    return { ok: true };
  }
  var list = roster_(), me = whoami_(email, c, list);
  if (req.action === 'me') { me.pin = pinInfo_(email); return { ok: true, me: me }; }
  if (!me.role) return { ok: false, error: 'no_access', me: me };

  if (req.action === 'pinCheck' || req.action === 'pinSet') return handlePin_(req, me, c, list);
  // 비밀번호를 정한 사람은 비밀번호를 넣은 화면에서만 자료를 읽고 쓸 수 있음
  var rec = pinRec_(email);
  if (rec && req.unlock !== unlockKey_(req.session, rec)) return { ok: false, error: 'pin_required' };
  if (req.action === 'lockMin' || req.action === 'pinReset') return handlePin_(req, me, c, list);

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
      return { ok: true, docs: listStored_(path).map(function (x) { return { id: x.id, data: forView_(me, x.data) }; }) };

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
        if ((m = SUNGNAL.exec(path))) { setSungnal_(path, m[1], me, req); return { ok: true }; }
        if ((m = SHEET_DOC.exec(path))) {
          if (!canSheet_(me, m[1])) throw new Error('권한이 없습니다.');
          var lk = snLocked_(m[2]);
          if (req.action === 'delete') {
            if (!isAdmin_(me)) throw new Error('권한이 없습니다.');
            if (lk) throw new Error(SN_MSG);
            delStored_(path);
          }
          else {
            var before = getStored_(path);
            var data = lk ? lockedData_(before, req.data) : keepNj_(me, m[2], before, req.data || {});
            putStored_(path, data, me.name ? me.name + ' (' + me.email + ')' : me.email);
            try { notifyConfirm_(c, list, m[1], m[2], before, data); } catch (x) { console.error('확정 알림 실패: ' + x); }
          }
          return { ok: true };
        }
        throw new Error('알 수 없는 경로입니다.');
      } finally {
        lock.releaseLock();
      }
  }
  throw new Error('알 수 없는 요청입니다.');
}

/* ───────── 확정 알림 (Gmail로 무료 발송 · 하루 100통 한도) ───────── */
function calc_(d) {
  var rows = (d && d.rows) || [], h = 0, js = 0, jg = 0, ot = 0, un = 0;
  rows.forEach(function (r) {
    if (!String(r.n || '').trim() || r.k === '성금(2)') return;
    h++; var a = +r.a || 0;
    if (r.k === '성금(1)') ot += a; else { js++; jg += a; }
    if (!r.ok) un++;
  });
  if (d && !d.sgok) un++;   // 선무가 할 확정: 자성자 명단 + 성금 (금액기준은 선사가 따로 확정)
  var s1n = +(d && d.s1n) || 0, s1a = +(d && d.s1a) || 0, s2n = +(d && d.s2n) || 0, s2a = +(d && d.s2a) || 0;
  h += s1n + s2n;
  // 총호수 = 기준 총호수(지난달까지) + 이번달 포덕수. 명단에 입력된 인원은 쓰지 않음 (앱 화면 calc와 같은 규칙)
  var pd = +(d && d.pd) || 0, base = d ? (d.baseH != null && d.baseH !== '' ? d.baseH : d.bh) : null;
  h = base == null || base === '' ? null : +base + pd;
  var sg = d && d.sgm != null && d.sgm !== '' ? (+d.sgm || 0) : 0;
  return { pd: +(d && d.pd) || 0, h: h, js: js, jg: jg, sg: sg, ws: jg + ot + s1a + s2a, un: un, nj: njOk_(d), ok: !!d && un === 0 };
}
function hzYm_(ym) {
  var y = +ym.slice(0, 4), mo = +ym.slice(5, 7);
  var ST = '甲乙丙丁戊己庚辛壬癸', BR = '子丑寅卯辰巳午未申酉戌亥';
  var MO = ['正月', '二月', '三月', '四月', '五月', '六月', '七月', '八月', '九月', '十月', '十一月', '十二月'];
  return ST.charAt(((y - 4) % 10 + 10) % 10) + BR.charAt(((y - 4) % 12 + 12) % 12) + '年 ' + MO[mo - 1] + '誠';
}
function hT_(h) { return h == null ? '미정' : won_(h); }
function won_(n) { return Math.round(+n || 0).toString().replace(/\B(?=(\d{3})+(?!\d))/g, ','); }
function esc_(v) { return String(v == null ? '' : v).replace(/[&<>"]/g, function (ch) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[ch]; }); }
var APP_URL = 'https://chunsigi-01.github.io/jaseong/app/';

function notifyConfirm_(c, list, key, ym, before, after) {
  if (!c.notifyOn || !c.notifyTo.length) return;
  var b = calc_(before), a = calc_(after);
  if (!a.ok || b.ok) return;                       // 미확정 → 확정으로 바뀐 순간에만 보냄
  var act = list.filter(function (x) { return x.active; });
  var me = act.filter(function (x) { return x.key === key; })[0] || { name: key };
  var rows = act.map(function (x) {
    var d = x.key === key ? after : getStored_('sheets/' + x.key + '/m/' + ym);
    return { name: x.name, c: calc_(d), self: x.key === key };
  });
  var done = rows.filter(function (r) { return r.c.ok; }).length, all = done === rows.length && rows.length > 0;
  var hz = hzYm_(ym);
  var T = { pd: 0, h: 0, js: 0, jg: 0, ws: 0, sg: 0 };
  rows.forEach(function (r) { for (var k in T) T[k] += r.c[k]; });
  var wait = rows.filter(function (r) { return !r.c.nj; }).map(function (r) { return r.name; });   // 선사가 금액기준을 확정해야 할 선무
  var td = 'padding:6px 8px;border-bottom:1px solid #e3e3e6;text-align:right';
  var tbl = '<table style="border-collapse:collapse;font-size:13px;min-width:420px">'
    + '<tr style="color:#666"><th style="' + td + ';text-align:left">선무</th><th style="' + td + '">총호수(자성수)</th><th style="' + td + '">월성금(자성금)</th><th style="' + td + '">성금</th><th style="' + td + '">확정</th></tr>'
    + rows.map(function (r) {
        return '<tr' + (r.self ? ' style="background:#f6f8fd"' : '') + '><td style="' + td + ';text-align:left">' + esc_(r.name) + '</td><td style="' + td + '">' + hT_(r.c.h) + ' <span style="color:#2a3fa8">(' + won_(r.c.js) + ')</span></td><td style="' + td + '">' + (r.c.nj ? won_(r.c.ws) : '미정') + ' <span style="color:#2a3fa8">(' + won_(r.c.jg) + ')</span></td><td style="' + td + '">' + won_(r.c.sg) + '</td><td style="' + td + ';color:' + (r.c.ok ? '#1f9e7e' : '#e2711d') + '">' + (r.c.ok ? '확정' : '미확정') + '</td></tr>';
      }).join('')
    + '<tr style="font-weight:700"><td style="' + td + ';text-align:left">합계</td><td style="' + td + '">' + won_(T.h) + ' <span style="color:#2a3fa8">(' + won_(T.js) + ')</span></td><td style="' + td + '">' + (wait.length ? '미정' : won_(T.ws)) + ' <span style="color:#2a3fa8">(' + won_(T.jg) + ')</span></td><td style="' + td + '">' + won_(T.sg) + '</td><td style="' + td + '">' + done + '/' + rows.length + '</td></tr></table>';
  var head = all
    ? '<p style="font-size:16px"><b>' + hz + ' 자성자 명단, 선무 ' + rows.length + '명 모두 확정되었습니다.</b></p>'
    : '<p style="font-size:16px"><b>' + esc_(me.name) + ' 선무</b>가 ' + hz + ' 자성자 명단을 확정했습니다. (확정 ' + done + '/' + rows.length + '명)</p>'
      + '<p style="font-size:14px">포덕수 ' + won_(a.pd) + '호 · 총호수 ' + (a.h == null ? '미정' : won_(a.h) + '호') + '(자성 ' + won_(a.js) + ') · 월성금 ' + (a.nj ? won_(a.ws) + '원' : '미정') + '(자성금 ' + won_(a.jg) + ') · 성금 ' + won_(a.sg) + '원</p>';
  var html = '<div style="font-family:sans-serif;color:#1a1a1a">' + head + tbl
    + (wait.length ? '<p style="font-size:14px"><b>금액기준 확정이 남은 선무:</b> ' + esc_(wait.join(', ')) + '</p>' : '')
    + '<p style="margin-top:16px"><a href="' + APP_URL + '" style="background:#b42318;color:#fff;padding:9px 16px;border-radius:6px;text-decoration:none">자성자 명단 앱 열기</a></p>'
    + '<p style="color:#888;font-size:12px">자성자 명단 앱에서 자동으로 보낸 알림입니다.</p></div>';
  var subj = all ? '[자성자 명단] ' + hz + ' 선무 전원 확정' : '[자성자 명단] ' + me.name + ' 선무 확정 (' + done + '/' + rows.length + ') · ' + hz;
  MailApp.sendEmail({ to: c.notifyTo.join(','), subject: subj, htmlBody: html, name: '자성자 명단' });
}

/** 확정 알림 메일이 잘 가는지 시험 (편집기에서 이 함수를 골라 [실행]) */
function 확정알림_시험() {
  var c = cfg_();
  MailApp.sendEmail({ to: c.notifyTo.join(','), subject: '[자성자 명단] 확정 알림 시험', htmlBody: '<p>자성자 명단 앱의 확정 알림이 이 주소로 옵니다.</p><p>남은 하루 발송량: ' + MailApp.getRemainingDailyQuota() + '통</p>', name: '자성자 명단' });
  Logger.log('보낸 곳: ' + c.notifyTo.join(', '));
}

/** 관리자가 자기 비밀번호 4자리를 잊었을 때 (편집기에서 이 함수를 골라 [실행]) */
function 관리자_비밀번호_초기화() {
  cfg_().admins.forEach(function (e) { props_().deleteProperty('p_' + e); });
  Logger.log('초기화했습니다. 앱을 다시 열고 새 비밀번호를 정하세요.');
}

/** 배포 전에 한 번 실행해 권한을 허용하는 용도 (편집기에서 이 함수를 골라 [실행]) */
function 권한_허용용_실행() {
  var c = cfg_();
  UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=x', { muteHttpExceptions: true });
  MailApp.getRemainingDailyQuota();
  Logger.log('설정 확인: 관리자 ' + c.admins.join(', ') + ' / 클라이언트 ID ' + (c.clientId ? '있음' : '없음'));
}
