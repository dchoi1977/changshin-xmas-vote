/**
 * 2026 창신교회 복면성탄가왕 — QR 모바일 투표 시스템 (Google Apps Script 서버)
 *
 *  관객·콘솔·관리자 화면은 GitHub Pages(dchoi1977.github.io/changshin-xmas-vote)에서 제공하고
 *  이 스크립트는 doPost(JSON) API로 인증·집계·추첨을 처리합니다.
 *  (doGet 페이지는 예비용으로 유지)
 *
 *  저장 구조
 *   - 투표번호: 스크립트 속성 C_<번호> = '0'(미사용) | 투표 JSON {t,p,g}(사용)
 *   - 행운권:   스크립트 속성 LUCKY = {id, round, min, at, codes:[{c,r,k,cl}]}
 *   - 시트(팀·투표번호·투표·행운권)는 팀 정보 원본과 기록 백업용
 */

var PHASES = ['PREP', 'READY', 'OPEN', 'CLOSED', 'REVEAL', 'RESULT'];
var VIEWS = ['', 'LUCKY', 'INTRO', 'TITLE', 'GUIDE'];
var CODE_ALPHABET = '23456789ABCDEFGHJKMNPQRSTUVWXYZ';
var MAX_GUESS = 60;
var NICKS = ['선생님', '선배님', '선배', '형님', '언니', '누나', '오빠', '어린이', '청년', '학생', '친구', '씨', '쌤', '형'];
var TITLES = ['안수집사님', '안수집사', '목사님', '전도사님', '전도사', '강도사님', '강도사', '목사', '장로님', '장로', '권사님', '권사',
  '집사님', '집사', '선생님', '선생', '교사', '쌤', '형제', '자매', '님'];

/* ───────────── 초기 설정 ───────────── */
function setup() {
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('SHEET_ID')) {
    var ss = SpreadsheetApp.create('2026 복면성탄가왕 투표 데이터 (관리자 전용)');
    var teams = ss.getSheets()[0].setName('팀');
    teams.appendRow(['팀코드', '코드명', '곡', '힌트', '부', '정체(정답·관리자만)', '사용']);
    var seed = [
      ['A', '루돌프', '곡 미정', '힌트를 입력하세요', 1, '', 'Y'],
      ['B', '눈사람', '곡 미정', '힌트를 입력하세요', 1, '', 'Y'],
      ['C', '진저브레드', '곡 미정', '힌트를 입력하세요', 1, '', 'Y'],
      ['D', '동방박사', '곡 미정', '힌트를 입력하세요', 2, '', 'Y'],
      ['E', '목동', '곡 미정', '힌트를 입력하세요', 2, '', 'Y'],
      ['F', '천사', '곡 미정', '힌트를 입력하세요', 2, '', 'Y']
    ];
    teams.getRange(2, 1, seed.length, 7).setValues(seed);
    teams.setFrozenRows(1);
    ss.insertSheet('투표번호').appendRow(['투표번호', '발급시각']);
    ss.insertSheet('투표').appendRow(['제출시각', '투표번호', '선택팀코드', '선택팀코드명', '추측(JSON)', '정체 맞힌 팀 수']);
    props.setProperty('SHEET_ID', ss.getId());
  }
  if (!props.getProperty('ADMIN_KEY')) props.setProperty('ADMIN_KEY', randomCode_(10));
  if (!props.getProperty('PHASE')) props.setProperty('PHASE', 'READY');
  if (!props.getProperty('TITLE')) props.setProperty('TITLE', '2026 창신교회 복면성탄가왕');
  ensureSheets_();
  var url = publicUrl_() || '(웹앱 배포 후 주소가 생깁니다)';
  var key = props.getProperty('ADMIN_KEY');
  Logger.log('SHEET: https://docs.google.com/spreadsheets/d/' + props.getProperty('SHEET_ID'));
  Logger.log('ADMIN_KEY: ' + key);
  Logger.log('VOTE: ' + url);
}

function ensureSheets_() {
  var ss = SpreadsheetApp.openById(prop_('SHEET_ID'));
  if (!ss.getSheetByName('행운권')) ss.insertSheet('행운권').appendRow(['추첨시각', '회차', '투표번호', '정체 맞힌 팀 수', '최소 정답 기준']);
  var v = ss.getSheetByName('투표');
  if (v && v.getRange(1, 6).getValue() === '') v.getRange(1, 6).setValue('정체 맞힌 팀 수');
}

/* ───────────── 라우팅 (예비용 Apps Script 페이지) ───────────── */
function doGet(e) {
  var p = (e && e.parameter) || {};
  var page = p.page || 'vote';
  var boot = { url: voteUrl_(), title: prop_('TITLE') };
  var html, title;
  if (page === 'vote') {
    boot.prefill = normCode_(p.code || '');
    html = VOTE_HTML; title = '복면성탄가왕 투표';
  } else {
    if (!isAdmin_(p.key)) return HtmlService.createHtmlOutput('<p style="font:16px sans-serif;padding:24px">접근 권한이 없습니다.</p>');
    boot.key = p.key;
    if (page === 'console') { html = CONSOLE_HTML; title = '복면성탄가왕 메인 콘솔'; }
    else if (page === 'admin') { html = ADMIN_HTML; title = '복면성탄가왕 관리자'; }
    else if (page === 'cards') { html = CARDS_HTML; title = '투표번호 카드'; }
    else return HtmlService.createHtmlOutput('없는 페이지입니다.');
  }
  return HtmlService.createHtmlOutput(html.replace('__BOOT__', function () { return JSON.stringify(boot).replace(/</g, '\\x3c'); }))
    .setTitle(title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ───────────── JSON API (GitHub Pages → fetch) ───────────── */
function doPost(e) {
  var out;
  try {
    var req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var fns = {
      // 공개
      getPublicState: getPublicState, verifyCode: verifyCode, submitVote: submitVote, myStatus: myStatus,
      // 관리 키 필요
      getConsoleState: getConsoleState, setPhase: setPhase, setFocus: setFocus, setView: setView,
      getAdminData: getAdminData, saveTeams: saveTeams, setTitle: setTitle, generateCodes: generateCodes, getCodes: getCodes,
      resetVotes: resetVotes, exportVotes: exportVotes,
      setLuckyConfig: setLuckyConfig, drawLucky: drawLucky, resetLucky: resetLucky, setLuckyClaim: setLuckyClaim,
      setKeyLock: setKeyLock, setSound: setSound, setTimer: setTimer, setStage: setStage, getThumb: getThumb, setReveal: setReveal, setResultStep: setResultStep,
      saveTeamImage: saveTeamImage, deleteTeamImage: deleteTeamImage, getTeamImage: getTeamImage, saveMemberNames: saveMemberNames
    };
    if (!fns[req.fn]) throw new Error('bad fn');
    out = { result: fns[req.fn].apply(null, req.args || []) };
  } catch (err) {
    out = { error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ───────────── 공개 API (모바일) ───────────── */
function getPublicState() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get('pub');
  if (hit) { var h = JSON.parse(hit); h.now = Date.now(); return h; }
  var lucky = getLucky_(), vers = imgVers_(), th = {};
  Object.keys(vers).forEach(function (c) { var o = {}; if (vers[c].pre_t) o.pre_t = vers[c].pre_t; if (vers[c].post_t) o.post_t = vers[c].post_t; if (o.pre_t || o.post_t) th[c] = o; });
  var out = { phase: prop_('PHASE'), title: prop_('TITLE'), teams: publicTeams_(), timer: timer_(), stage: stage_(), thumbs: th, epoch: prop_('EPOCH') || '',
    lucky: lucky ? { key: lucky.id + ':' + lucky.round, codes: lucky.codes.map(function (x) { return x.c; }), place: luckyCfg_().place } : null };
  cache.put('pub', JSON.stringify(out), 5);
  out.now = Date.now();
  return out;
}

/** v>=2: 이미 투표한 번호도 ok(voted:true)로 돌려 완료 화면·당첨 확인에 씀 */
function verifyCode(code, v) {
  code = normCode_(code);
  var raw = codeStatus_(code);
  if (raw === null) return { ok: false, reason: 'invalid' };
  markScan_(code);
  if (raw !== '0') {
    if (!(v >= 2)) return { ok: false, reason: 'used' };
    var vote = parseVote_(raw), team = vote && teamByCode_(vote.p);
    return { ok: true, code: code, voted: true, team: team ? team.name : '', phase: prop_('PHASE'), teams: publicTeams_(), epoch: prop_('EPOCH') || '' };
  }
  return { ok: true, code: code, phase: prop_('PHASE'), teams: publicTeams_(), epoch: prop_('EPOCH') || '' };
}

function submitVote(code, pick, guesses) {
  code = normCode_(code);
  if (prop_('PHASE') !== 'OPEN') return { ok: false, reason: 'closed' };
  var teams = activeTeams_();
  var picked = teams.filter(function (t) { return t.code === pick; })[0];
  if (!picked) return { ok: false, reason: 'badpick' };
  var clean = {};
  teams.forEach(function (t) {
    var g = guesses && guesses[t.code];
    if (!g) return;
    var list = (Object.prototype.toString.call(g) === '[object Array]' ? g : String(g).split(/[·,\/;]+/))
      .map(cleanName_).filter(function (x) { return x; });
    var seen = {}; list = list.filter(function (x) { if (seen[x]) return false; seen[x] = 1; return true; }).slice(0, Math.max(1, t.members || 1) + 2);
    var j = list.join('·').slice(0, MAX_GUESS);
    if (j) clean[t.code] = j;
  });
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { ok: false, reason: 'busy' };
  try {
    var props = PropertiesService.getScriptProperties();
    var raw = props.getProperty('C_' + code);
    if (raw === null) return { ok: false, reason: 'invalid' };
    if (raw !== '0') {
      // 응답이 끊겨 다시 보낸 같은 투표는 성공으로 처리(멱등)
      var prev = parseVote_(raw);
      if (prev && prev.p === picked.code) return { ok: true, team: picked.name, again: true };
      return { ok: false, reason: 'used' };
    }
    if (props.getProperty('PHASE') !== 'OPEN') return { ok: false, reason: 'closed' };
    props.setProperty('C_' + code, JSON.stringify({ t: Date.now(), p: picked.code, g: clean }));
    if (props.getProperty('S_' + code) === null) props.setProperty('S_' + code, '1');
  } finally {
    lock.releaseLock();
  }
  return { ok: true, team: picked.name };
}

/** 완료 화면용: 내 투표 상태·정답 수·당첨 여부 */
function myStatus(code) {
  code = normCode_(code);
  var raw = codeStatus_(code);
  if (raw === null) return { ok: false, reason: 'invalid' };
  var phase = prop_('PHASE'), lucky = getLucky_();
  var out = { ok: true, code: code, phase: phase, voted: raw !== '0', team: '', win: false,
    luckyKey: lucky ? lucky.id + ':' + lucky.round : '', drawn: !!lucky, place: luckyCfg_().place };
  if (!out.voted) return out;
  var vote = parseVote_(raw), team = vote && teamByCode_(vote.p);
  out.team = team ? team.name : '';
  if (lucky) {
    var mine = lucky.codes.filter(function (x) { return x.c === code; })[0];
    out.win = !!mine; if (mine) out.round = mine.r;
  }
  if (phase === 'RESULT' || lucky) {
    var r = cachedResults_();
    out.correct = r.voterCorrect[code] || 0;
    out.answered = r.answeredTeams;
    var lm = luckyMin_(luckyCfg_(), lucky); out.luckyAll = lm === 0; out.eligible = out.correct >= lm;
  }
  return out;
}

/* ───────────── 콘솔 API ───────────── */
function getConsoleState(key) {
  requireAdmin_(key);
  var cache = CacheService.getScriptCache();
  var phase = prop_('PHASE'), view = prop_('VIEW') || '';
  var cacheKey = 'console_' + phase + '_' + view;
  var hit = cache.get(cacheKey);
  if (hit) return JSON.parse(hit);
  var out = {
    phase: phase, view: view,
    title: prop_('TITLE'),
    teams: publicTeams_(),
    issued: Math.max(0, sheet_('투표번호').getLastRow() - 1),
    focus: prop_('FOCUS') || '',
    keyLock: prop_('KEY_LOCK') === '1',
    sound: sound_(),
    epoch: prop_('EPOCH') || '',
    timer: timer_(),
    imgs: imgVers_(),
    stage: stage_(),
    revealed: revealed_(),
    rstep: Number(prop_('RSTEP') || 0),
    scanned: countScanned_(),
    now: Date.now(),
    openedAt: Number(prop_('OPENED_AT') || 0)
  };
  if (phase === 'PREP' || phase === 'READY' || phase === 'OPEN') out.voted = countVoted_();
  else {
    var r = cachedResults_();
    out.voted = r.valid; out.valid = r.valid;
    if (phase === 'REVEAL' || phase === 'RESULT') out.guessBoard = r.guessBoard.map(function (g) {
      return { code: g.code, name: g.name, top: g.top, totalGuess: g.totalGuess, answer: g.answer, names: g.names, correct: g.correct };
    });
    if (phase === 'RESULT') { out.winners = r.winners; out.runners = r.runners; }
    if (view === 'LUCKY') {
      var cfg = luckyCfg_(), lucky = getLucky_();
      var min = luckyMin_(cfg, lucky);
      out.luckyMin = min; out.luckyAll = min === 0;
      out.luckyEmpty = lucky ? null : luckyEmpty_();
      var won = {}; (lucky ? lucky.codes : []).forEach(function (x) { won[x.c] = 1; });
      var pool = r.voters.filter(function (v) { return v.k >= min; }).map(function (v) { return v.c; });
      out.luckyCfg = cfg;
      out.lucky = lucky;
      out.eligible = pool.length;
      out.remaining = pool.filter(function (c) { return !won[c]; }).length;
      out.pool = pool.slice(0, 400);
      out.answeredTeams = r.answeredTeams; out.teamCount = r.guessBoard.length;
    }
  }
  cache.put(cacheKey, JSON.stringify(out), 2);
  return out;
}

function setPhase(key, phase) {
  requireAdmin_(key);
  if (PHASES.indexOf(phase) < 0) throw new Error('bad phase');
  var props = PropertiesService.getScriptProperties();
  var before = props.getProperty('PHASE');
  if (phase === 'OPEN' && before !== 'OPEN') {
    props.setProperty('OPENED_AT', String(Date.now()));
    var t = timer_(); t.base = 0; t.run = true; t.at = Date.now(); props.setProperty('TIMER', JSON.stringify(t));
    var st = stage_(), ch = false; Object.keys(st).forEach(function (c) { if (st[c] === 1 || st[c] === 2) { st[c] = 3; ch = true; } }); if (ch) props.setProperty('STAGE', JSON.stringify(st));
  }
  if (before === 'OPEN' && phase !== 'OPEN') {
    var t2 = timer_(); if (t2.run) { t2.base += (Date.now() - t2.at) / 1000; t2.run = false; props.setProperty('TIMER', JSON.stringify(t2)); }
  }
  props.setProperty('PHASE', phase);
  props.setProperty('VIEW', '');
  if (phase === 'REVEAL' && before !== 'REVEAL') { props.setProperty('REVEALED', '[]'); props.setProperty('FOCUS', ''); }
  if (phase === 'RESULT' && before !== 'RESULT') props.setProperty('RSTEP', '0');
  clearCache_();
  // 마감 직후 시트에 투표 기록 백업(실패해도 진행에는 영향 없음)
  if (before === 'OPEN' && phase !== 'OPEN') { try { exportVotes_(); } catch (e) {} }
  return phase;
}

function setFocus(key, teamCode) {
  requireAdmin_(key);
  PropertiesService.getScriptProperties().setProperty('FOCUS', teamCode || '');
  clearCache_();
  return teamCode;
}

/* ───────────── 투표 타이머 ───────────── */
function timer_() {
  var t = {};
  try { t = JSON.parse(prop_('TIMER') || '{}'); } catch (e) {}
  return { len: Number(t.len) || 180, run: !!t.run, base: Number(t.base) || 0, at: Number(t.at) || 0 };
}
/** action: len(투표 시간 변경) | start | pause | reset(처음으로·정지) | restart(처음부터 다시 시작) */
function setTimer(key, action, len) {
  requireAdmin_(key);
  var t = timer_(), now = Date.now();
  if (action === 'len') t.len = Math.min(Math.max(parseInt(len, 10) || 180, 10), 3600);
  else if (action === 'start') { if (!t.run) { t.run = true; t.at = now; } }
  else if (action === 'pause') { if (t.run) { t.base += (now - t.at) / 1000; t.run = false; } }
  else if (action === 'reset') { t.base = 0; t.run = false; t.at = 0; }
  else if (action === 'restart') { t.base = 0; t.run = true; t.at = now; }
  else throw new Error('bad action');
  PropertiesService.getScriptProperties().setProperty('TIMER', JSON.stringify(t));
  clearCache_();
  t.now = now;
  return t;
}

/* ───────────── 팀 이미지 (시트 '이미지'에 나눠 저장) ───────────── */
var IMG_SLOTS = ['pre', 'post', 'face', 'pre_t', 'post_t'], IMG_CHUNK = 45000;
/** 정체 사진: face(1번 구성원), face2 ~ face10(2~10번 구성원) */
function okSlot_(s) { return IMG_SLOTS.indexOf(s) >= 0 || /^face([2-9]|10)$/.test(String(s)); }
function imgVers_() { try { return JSON.parse(prop_('IMGVER') || '{}'); } catch (e) { return {}; } }
function imgSheet_() {
  var ss = SpreadsheetApp.openById(prop_('SHEET_ID'));
  return ss.getSheetByName('이미지') || ss.insertSheet('이미지');
}
function imgRow_(sh, code, slot) {
  var n = sh.getLastRow(); if (n < 1) return 0;
  var v = sh.getRange(1, 1, n, 2).getValues();
  for (var i = 0; i < v.length; i++) if (String(v[i][0]) === code && String(v[i][1]) === slot) return i + 1;
  return 0;
}
function saveTeamImage(key, code, slot, dataUrl, thumb) {
  requireAdmin_(key);
  if (thumb && (slot === 'pre' || slot === 'post')) saveImg_(code, slot + '_t', thumb);
  return saveImg_(code, slot, dataUrl);
}
function saveImg_(code, slot, dataUrl) {
  code = String(code || '').trim().toUpperCase();
  if (!okSlot_(slot)) throw new Error('bad slot');
  dataUrl = String(dataUrl || '');
  if (!/^data:image\/(jpeg|png|webp);base64,/.test(dataUrl)) throw new Error('이미지 형식이 아닙니다');
  if (dataUrl.length > 1600000) throw new Error('이미지가 너무 큽니다');
  var chunks = [];
  for (var i = 0; i < dataUrl.length; i += IMG_CHUNK) chunks.push(dataUrl.slice(i, i + IMG_CHUNK));
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = imgSheet_(), need = 4 + chunks.length;
    if (sh.getMaxColumns() < need) sh.insertColumnsAfter(sh.getMaxColumns(), need - sh.getMaxColumns());
    var row = imgRow_(sh, code, slot) || sh.getLastRow() + 1;
    if (sh.getLastColumn() > 0) sh.getRange(row, 1, 1, Math.max(sh.getLastColumn(), 1)).clearContent();
    var ver = Date.now();
    sh.getRange(row, 1, 1, need).setValues([[code, slot, ver, chunks.length].concat(chunks)]);
    var vers = imgVers_(); vers[code] = vers[code] || {}; vers[code][slot] = ver;
    PropertiesService.getScriptProperties().setProperty('IMGVER', JSON.stringify(vers));
  } finally { lock.releaseLock(); }
  clearCache_();
  return { code: code, slot: slot, bytes: dataUrl.length };
}
function deleteTeamImage(key, code, slot) {
  requireAdmin_(key);
  if (slot === 'pre' || slot === 'post') delImg_(code, slot + '_t');
  return delImg_(code, slot);
}
function delImg_(code, slot) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = imgSheet_(), row = imgRow_(sh, code, slot);
    if (row) sh.deleteRow(row);
    var vers = imgVers_(); if (vers[code]) { delete vers[code][slot]; if (!Object.keys(vers[code]).length) delete vers[code]; }
    PropertiesService.getScriptProperties().setProperty('IMGVER', JSON.stringify(vers));
  } finally { lock.releaseLock(); }
  clearCache_();
  return true;
}
function getTeamImage(key, code, slot) {
  requireAdmin_(key);
  return readImg_(code, slot);
}
/** 공개: 휴대폰용 작은 이미지(무대 전/후)만 */
function getThumb(code, slot) {
  if (slot !== 'pre_t' && slot !== 'post_t') throw new Error('bad slot');
  var ver = ((imgVers_()[code]) || {})[slot]; if (!ver) return null;
  var cache = CacheService.getScriptCache(), ck = 'th_' + code + '_' + slot + '_' + ver, hit = cache.get(ck);
  if (hit) return { code: code, slot: slot, ver: ver, data: hit };
  var r = readImg_(code, slot);
  if (r && r.data.length < 95000) { try { cache.put(ck, r.data, 21600); } catch (e) {} }
  return r;
}
function readImg_(code, slot) {
  var sh = imgSheet_(), row = imgRow_(sh, code, slot);
  if (!row) return null;
  var n = Number(sh.getRange(row, 4).getValue()) || 0;
  var v = sh.getRange(row, 1, 1, 4 + n).getValues()[0];
  return { code: code, slot: slot, ver: Number(v[2]), data: v.slice(4).join('') };
}

/* ───────────── 팀별 무대 진행 (0 무대 전 · 1 소개 · 2 공연 중 · 3 공연 완료) ───────────── */
function stage_() { try { return JSON.parse(prop_('STAGE') || '{}'); } catch (e) { return {}; } }
/** action: set(code,state) | next | reset */
function setStage(key, action, code, state) {
  requireAdmin_(key);
  var st = stage_(), teams = activeTeams_(), cur = null;
  if (action === 'set') { st[code] = Math.max(0, Math.min(3, parseInt(state, 10) || 0)); if (st[code] === 1 || st[code] === 2) cur = code; }
  else if (action === 'next') {
    var intro = teams.filter(function (t) { return st[t.code] === 1; })[0], live = teams.filter(function (t) { return st[t.code] === 2; })[0];
    if (intro) { st[intro.code] = 2; cur = intro.code; }
    else if (live) { st[live.code] = 3; }
    else { var nx = teams.filter(function (t) { return !st[t.code]; })[0]; if (!nx) throw new Error('모든 팀의 공연이 끝났습니다.'); st[nx.code] = 1; cur = nx.code; }
  } else if (action === 'reset') st = {};
  else throw new Error('bad action');
  // 동시에 소개·공연 중인 팀은 하나만
  if (cur) teams.forEach(function (t) { if (t.code !== cur && (st[t.code] === 1 || st[t.code] === 2)) st[t.code] = 3; });
  PropertiesService.getScriptProperties().setProperty('STAGE', JSON.stringify(st));
  clearCache_();
  return st;
}

/* ───────────── 한 팀씩 정체 공개 ───────────── */
function revealed_() { try { return JSON.parse(prop_('REVEALED') || '[]'); } catch (e) { return []; } }
/** action: focus(code) | reveal(code) | hide(code) | next | board | reset */
function setReveal(key, action, code) {
  requireAdmin_(key);
  if (prop_('PHASE') !== 'REVEAL') throw new Error('복면 공개 단계에서만 쓸 수 있습니다.');
  var props = PropertiesService.getScriptProperties(), rv = revealed_(), focus = prop_('FOCUS') || '';
  var codes = activeTeams_().map(function (t) { return t.code; });
  if (action === 'focus') focus = code || '';
  else if (action === 'reveal') { if (rv.indexOf(code) < 0) rv.push(code); focus = code; }
  else if (action === 'hide') { rv = rv.filter(function (c) { return c !== code; }); }
  else if (action === 'board') focus = '';
  else if (action === 'reset') { rv = []; focus = ''; }
  else if (action === 'next') {
    if (focus && rv.indexOf(focus) < 0) rv.push(focus);
    else { var nx = codes.filter(function (c) { return rv.indexOf(c) < 0; })[0]; focus = nx || ''; }
  } else throw new Error('bad action');
  props.setProperty('REVEALED', JSON.stringify(rv)); props.setProperty('FOCUS', focus);
  clearCache_();
  return { revealed: rv, focus: focus };
}
/** 결과 발표 세부 단계: 0 개표 · 1 준우승 발표 · 2 우승 발표 */
function setResultStep(key, step) {
  requireAdmin_(key);
  if (prop_('PHASE') !== 'RESULT') throw new Error('결과 발표 단계에서만 쓸 수 있습니다.');
  step = Math.max(0, Math.min(2, parseInt(step, 10) || 0));
  PropertiesService.getScriptProperties().setProperty('RSTEP', String(step));
  PropertiesService.getScriptProperties().setProperty('VIEW', '');
  clearCache_();
  return step;
}
/* 접속(스캔) 기록: 행사 시작(초기화) 이후 웹앱에 들어온 투표번호 */
function markScan_(code) { var p = PropertiesService.getScriptProperties(); if (p.getProperty('S_' + code) === null) p.setProperty('S_' + code, '1'); }
function countScanned_() { var all = PropertiesService.getScriptProperties().getProperties(), n = 0; Object.keys(all).forEach(function (k) { if (k.indexOf('S_') === 0) n++; }); return n; }

/** 콘솔 효과음 켜기/끄기 (관리자 화면에서) */
function sound_() { try { return JSON.parse(prop_('SOUND') || 'null'); } catch (e) { return null; } }
function setSound(key, on) {
  requireAdmin_(key);
  var v = { on: !!on, t: Date.now() };
  PropertiesService.getScriptProperties().setProperty('SOUND', JSON.stringify(v));
  clearCache_();
  return v;
}

/** 콘솔의 진행 단축키(1~6·Enter·+·r) 잠금 */
function setKeyLock(key, locked) {
  requireAdmin_(key);
  PropertiesService.getScriptProperties().setProperty('KEY_LOCK', locked ? '1' : '0');
  clearCache_();
  return !!locked;
}

function setView(key, view) {
  requireAdmin_(key);
  view = view || '';
  if (VIEWS.indexOf(view) < 0) throw new Error('bad view');
  if (view === 'LUCKY' && ['PREP', 'READY', 'OPEN'].indexOf(prop_('PHASE')) >= 0) throw new Error('투표를 마감한 뒤에 행운권 화면을 열 수 있습니다.');
  if (view === 'INTRO' && prop_('PHASE') === 'OPEN') throw new Error('투표 진행 중에는 참가자 소개를 열 수 없습니다.');
  // TITLE·GUIDE 는 어느 단계에서든 열 수 있음
  PropertiesService.getScriptProperties().setProperty('VIEW', view);
  clearCache_();
  return view;
}

/* ───────────── 행운권 추첨 ───────────── */
function luckyCfg_() {
  var c = {};
  try { c = JSON.parse(prop_('LUCKY_CFG') || '{}'); } catch (e) {}
  return { n: Number(c.n) || 10, min: Number(c.min) || 1, place: c.place || '무대 앞 지원석', all: !!c.all };
}
/** 추첨 기준: 이미 추첨했으면 그때 기준, 아니면 설정(전체 추첨이면 0팀 이상 = 유효 투표자 전원) */
function luckyMin_(cfg, cur) { return cur ? (Number(cur.min) || 0) : (cfg.all ? 0 : cfg.min); }
function luckyEmpty_() { try { return JSON.parse(prop_('LUCKY_EMPTY') || 'null'); } catch (e) { return null; }
}

function setLuckyConfig(key, cfg) {
  requireAdmin_(key);
  cfg = cfg || {};
  var c = { n: Math.min(Math.max(parseInt(cfg.n, 10) || 10, 1), 100),
            min: Math.min(Math.max(parseInt(cfg.min, 10) || 1, 1), 20),
            place: String(cfg.place || '무대 앞 지원석').slice(0, 40), all: !!cfg.all };
  PropertiesService.getScriptProperties().setProperty('LUCKY_CFG', JSON.stringify(c));
  PropertiesService.getScriptProperties().deleteProperty('LUCKY_EMPTY');
  clearCache_();
  return c;
}

/** mode: 'new'(첫 추첨, 설정 인원) | 'add'(추가 추첨, n명) */
function drawLucky(key, mode, n) {
  requireAdmin_(key);
  if (['CLOSED', 'REVEAL', 'RESULT'].indexOf(prop_('PHASE')) < 0) throw new Error('투표를 마감한 뒤에 추첨할 수 있습니다.');
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) throw new Error('잠시 후 다시 눌러 주세요.');
  try {
    var cur = getLucky_(), cfg = luckyCfg_();
    if (mode !== 'add' && cur) return { lucky: cur, added: [], already: true };
    if (mode === 'add' && !cur) throw new Error('먼저 첫 추첨을 해 주세요.');
    var min = luckyMin_(cfg, cur);
    var count = mode === 'add' ? Math.min(Math.max(parseInt(n, 10) || 1, 1), 50) : cfg.n;
    var won = {}; (cur ? cur.codes : []).forEach(function (x) { won[x.c] = 1; });
    var r = computeResults_();
    var pool = r.voters.filter(function (v) { return v.k >= min && !won[v.c]; });
    if (!pool.length) {
      if (cur) throw new Error('추가로 뽑을 추첨 대상이 남아 있지 않습니다.');
      // 대상 0명: 기록은 남기지 않고(설정을 바꿔 다시 추첨 가능), 콘솔에 '대상 없음' 결과를 띄움
      var em = { at: Date.now(), min: min, all: min === 0 };
      PropertiesService.getScriptProperties().setProperty('LUCKY_EMPTY', JSON.stringify(em));
      clearCache_();
      return { lucky: null, added: [], empty: true, luckyEmpty: em };
    }
    for (var i = pool.length - 1; i > 0; i--) { var j = Math.floor(Math.random() * (i + 1)); var tmp = pool[i]; pool[i] = pool[j]; pool[j] = tmp; }
    var round = cur ? cur.round + 1 : 1;
    var picked = pool.slice(0, count).map(function (v) { return { c: v.c, r: round, k: v.k }; });
    PropertiesService.getScriptProperties().deleteProperty('LUCKY_EMPTY');
    var lucky = { id: cur ? cur.id : randomCode_(6), round: round, min: min, all: min === 0, at: Date.now(),
      codes: (cur ? cur.codes : []).concat(picked) };
    PropertiesService.getScriptProperties().setProperty('LUCKY', JSON.stringify(lucky));
    clearCache_();
    try {
      var sh = sheet_('행운권'), now = new Date();
      if (sh) sh.getRange(sh.getLastRow() + 1, 1, picked.length, 5).setValues(picked.map(function (x) { return [now, round, x.c, x.k, min]; }));
    } catch (e) {}
    return { lucky: lucky, added: picked.map(function (x) { return x.c; }), short: picked.length < count };
  } finally {
    lock.releaseLock();
  }
}

function resetLucky(key, confirmText) {
  requireAdmin_(key);
  if (confirmText !== '추첨취소') throw new Error('확인 문구가 다릅니다.');
  PropertiesService.getScriptProperties().deleteProperty('LUCKY');
  PropertiesService.getScriptProperties().deleteProperty('LUCKY_EMPTY');
  clearCache_();
  return true;
}

function setLuckyClaim(key, code, claimed) {
  requireAdmin_(key);
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var lucky = getLucky_();
    if (!lucky) throw new Error('추첨 기록이 없습니다.');
    lucky.codes.forEach(function (x) { if (x.c === code) x.cl = claimed ? 1 : 0; });
    PropertiesService.getScriptProperties().setProperty('LUCKY', JSON.stringify(lucky));
  } finally { lock.releaseLock(); }
  clearCache_();
  return true;
}

/* ───────────── 관리자 API ───────────── */
function getAdminData(key) {
  requireAdmin_(key);
  var r = computeResults_();
  var cfg = luckyCfg_(), lucky = getLucky_();
  var dist = {};
  r.voters.forEach(function (v) { dist[v.k] = (dist[v.k] || 0) + 1; });
  return {
    phase: prop_('PHASE'),
    view: prop_('VIEW') || '',
    keyLock: prop_('KEY_LOCK') === '1',
    sound: sound_(),
    timer: timer_(),
    now: Date.now(),
    imgs: imgVers_(),
    stage: stage_(),
    revealed: revealed_(),
    focus: prop_('FOCUS') || '',
    rstep: Number(prop_('RSTEP') || 0),
    scanned: countScanned_(),
    runners: r.runners,
    title: prop_('TITLE'),
    teams: allTeams_(),
    issued: Math.max(0, sheet_('투표번호').getLastRow() - 1),
    voted: r.valid,
    tally: r.tally,
    winners: r.winners,
    guessBoard: r.guessBoard,
    correctDist: dist,
    answeredTeams: r.answeredTeams,
    luckyCfg: cfg,
    lucky: lucky,
    luckyEmpty: lucky ? null : luckyEmpty_(),
    propBytes: propBytes_(),
    sheetUrl: 'https://docs.google.com/spreadsheets/d/' + prop_('SHEET_ID')
  };
}

function saveTeams(key, rows) {
  requireAdmin_(key);
  if (prop_('PHASE') === 'OPEN') throw new Error('투표 진행 중에는 팀을 바꿀 수 없습니다.');
  var sh = sheet_('팀');
  var old = {}; allTeams_().forEach(function (t) { old[t.code] = t.names || ''; });
  var vals = rows.map(function (t) {
    var code = String(t.code).trim().toUpperCase();
    return [code, String(t.name || '').trim(), t.song || '', t.hint || '', Number(t.part) || 1, String(t.answer || '').trim(), t.active ? 'Y' : 'N', Math.max(1, Math.min(10, parseInt(t.members, 10) || 1)),
            t.names != null ? cleanNames_(t.names) : (old[code] || '')];
  }).filter(function (r) { return r[0] && r[1]; });
  if (sh.getRange(1, 8).getValue() === '') sh.getRange(1, 8).setValue('인원');
  if (sh.getRange(1, 9).getValue() === '') sh.getRange(1, 9).setValue('구성원 이름(공개용)');
  var seen = {};
  vals.forEach(function (r) { if (seen[r[0]]) throw new Error('팀 코드가 겹칩니다: ' + r[0]); seen[r[0]] = 1; });
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 9).clearContent();
  if (vals.length) sh.getRange(2, 1, vals.length, 9).setValues(vals);
  clearCache_();
  return allTeams_();
}

/** 구성원 이름(공개용) 저장: 복면 공개 때 사진과 함께 표시되는 이름들 */
function cleanNames_(v) {
  var a = Array.isArray(v) ? v : String(v || '').split(/[·,\/;\n]+/);
  return a.map(function (x) { return String(x || '').trim().slice(0, 20); }).filter(function (x) { return x; }).slice(0, 10).join('·');
}
function saveMemberNames(key, code, names) {
  requireAdmin_(key);
  code = String(code || '').trim().toUpperCase();
  var sh = sheet_('팀'), n = sh.getLastRow(); if (n < 2) throw new Error('팀이 없습니다');
  var codes = sh.getRange(2, 1, n - 1, 1).getValues();
  for (var i = 0; i < codes.length; i++) if (String(codes[i][0]).trim().toUpperCase() === code) {
    if (sh.getRange(1, 9).getValue() === '') sh.getRange(1, 9).setValue('구성원 이름(공개용)');
    var v = cleanNames_(names);
    sh.getRange(i + 2, 9).setValue(v);
    clearCache_();
    return v;
  }
  throw new Error('팀을 찾지 못했습니다: ' + code);
}
/** 공개용 구성원 이름 목록: '구성원 이름' 칸 → 없으면 정체 칸 첫 항목(·로 구분) */
function displayNames_(t) {
  var src = t.names || String(t.answer || '').split(/[,\/;\n]+/)[0] || '';
  return src.split(/[·,]+/).map(function (x) { return x.trim(); }).filter(function (x) { return x; }).slice(0, 10);
}

function setTitle(key, title) {
  requireAdmin_(key);
  PropertiesService.getScriptProperties().setProperty('TITLE', String(title).slice(0, 60));
  clearCache_();
}

function generateCodes(key, n) {
  requireAdmin_(key);
  n = Math.min(Math.max(Number(n) || 0, 1), 1000);
  var props = PropertiesService.getScriptProperties();
  var existing = props.getProperties();
  var fresh = {}, rows = [], now = new Date();
  while (rows.length < n) {
    var c = randomCode_(5);
    if (existing['C_' + c] !== undefined || fresh['C_' + c] !== undefined) continue;
    fresh['C_' + c] = '0';
    rows.push([c, now]);
  }
  props.setProperties(fresh, false);
  var sh = sheet_('투표번호');
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, 2).setValues(rows);
  clearCache_();
  return { added: rows.length, total: sh.getLastRow() - 1 };
}

function getCodes(key, onlyUnused) {
  requireAdmin_(key);
  var sh = sheet_('투표번호');
  if (sh.getLastRow() < 2) return [];
  var all = PropertiesService.getScriptProperties().getProperties();
  return sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]); })
    .filter(function (c) { return !onlyUnused || all['C_' + c] === '0'; });
}

function exportVotes(key) {
  requireAdmin_(key);
  return exportVotes_();
}

function exportVotes_() {
  var r = computeResults_();
  var sh = sheet_('투표');
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(6, sh.getLastColumn())).clearContent();
  var names = {}; activeTeams_().forEach(function (t) { names[t.code] = t.name; });
  var rows = r.votes.map(function (v) { return [new Date(v.t), v.c, v.p, names[v.p] || '', JSON.stringify(v.g || {}), r.voterCorrect[v.c] || 0]; });
  if (rows.length) sh.getRange(2, 1, rows.length, 6).setValues(rows);
  return { rows: rows.length };
}

function resetVotes(key, confirmText) {
  requireAdmin_(key);
  if (confirmText !== '초기화') throw new Error('확인 문구가 다릅니다.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var props = PropertiesService.getScriptProperties();
    var all = props.getProperties(), keep = {};
    Object.keys(all).forEach(function (k) {
      if (k.indexOf('S_') === 0) return;                       // 접속 기록 삭제
      keep[k] = k.indexOf('C_') === 0 ? '0' : all[k];           // 번호별 투표·추측 삭제
    });
    delete keep.LUCKY; delete keep.LUCKY_EMPTY; delete keep.REVEALED; delete keep.RSTEP;
    props.setProperties(keep, true);
    props.setProperty('PHASE', 'PREP');
    props.setProperty('FOCUS', '');
    props.setProperty('VIEW', '');
    props.deleteProperty('OPENED_AT');
    // 리허설 흔적 전부 정리: 타이머·무대 진행 상태, 그리고 각 기기에 남은 임시 기록을 지우라는 신호(EPOCH)
    var tm = timer_(); props.setProperty('TIMER', JSON.stringify({ len: tm.len, run: false, base: 0, at: 0 }));
    props.deleteProperty('STAGE');
    props.setProperty('EPOCH', randomCode_(8));
    ['투표', '행운권'].forEach(function (n) {
      var sh = sheet_(n);
      if (sh && sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
    });
  } finally { lock.releaseLock(); }
  clearCache_();
  return true;
}

/* ───────────── 집계 ───────────── */
function computeResults_() {
  var teams = activeTeams_();
  var all = PropertiesService.getScriptProperties().getProperties();
  var votes = [];
  Object.keys(all).forEach(function (k) {
    if (k.indexOf('C_') !== 0) return;
    var v = parseVote_(all[k]);
    if (v) { v.c = k.slice(2); votes.push(v); }
  });
  votes.sort(function (a, b) { return a.t - b.t; });
  var answers = {}, answered = 0;
  teams.forEach(function (t) { answers[t.code] = splitAnswers_(t.answer + ',' + (t.names || '')); if (answers[t.code].length) answered++; });
  var tally = {}, guesses = {};
  teams.forEach(function (t) { tally[t.code] = 0; guesses[t.code] = {}; });
  var valid = 0, voters = [], voterCorrect = {}, validVotes = [], gVoters = {}, gCorrect = {};
  votes.forEach(function (v) {
    if (tally[v.p] === undefined) return;
    tally[v.p]++; valid++; validVotes.push(v);
    var g = v.g || {}, k = 0;
    teams.forEach(function (t) {
      var raw = String(g[t.code] || '').trim();
      if (!raw) return;
      var names = raw.split(/[·,\/;]+/).map(function (x) { return x.trim(); }).filter(function (x) { return x; });
      if (!names.length) return;
      gVoters[t.code] = (gVoters[t.code] || 0) + 1;
      var any = false;
      names.forEach(function (nm) {
        var norm = cleanName_(nm) || nm.replace(/\s+/g, '');
        var ok = isCorrect_(nm, answers[t.code]);
        if (ok) any = true;
        var b = guesses[t.code][norm] || (guesses[t.code][norm] = { text: norm, n: 0, ok: ok });
        b.n++;
      });
      if (any) { k++; gCorrect[t.code] = (gCorrect[t.code] || 0) + 1; }
    });
    voters.push({ c: v.c, k: k });
    voterCorrect[v.c] = k;
  });
  var max = 0;
  teams.forEach(function (t) { max = Math.max(max, tally[t.code]); });
  var winners = max > 0 ? teams.filter(function (t) { return tally[t.code] === max; })
    .map(function (t) { return { code: t.code, name: t.name, song: t.song }; }) : [];
  var second = 0;
  teams.forEach(function (t) { if (tally[t.code] < max) second = Math.max(second, tally[t.code]); });
  var runners = second > 0 ? teams.filter(function (t) { return tally[t.code] === second; })
    .map(function (t) { return { code: t.code, name: t.name, song: t.song }; }) : [];
  var guessBoard = teams.map(function (t) {
    var list = Object.keys(guesses[t.code]).map(function (k) { return guesses[t.code][k]; })
      .sort(function (a, b) { return b.n - a.n; });
    var correct = gCorrect[t.code] || 0, totalGuess = gVoters[t.code] || 0;
    return { code: t.code, name: t.name,
      top: list.slice(0, 5).map(function (g) { return { text: g.text, n: g.n }; }),
      all: list.slice(0, 40), distinct: list.length, totalGuess: totalGuess,
      answer: displayNames_(t).join('·'), names: displayNames_(t), answerAll: t.answer || '', correct: answers[t.code].length ? correct : null };
  });
  return { tally: tally, valid: valid, winners: winners, runners: runners, guessBoard: guessBoard, voters: voters,
           voterCorrect: voterCorrect, answeredTeams: answered, votes: validVotes };
}

/** 마감 이후에는 결과가 바뀌지 않으므로 15초 캐시(정답 수정·추첨 시 clearCache_) */
function cachedResults_() {
  var phase = prop_('PHASE');
  var cache = CacheService.getScriptCache();
  if (phase !== 'OPEN' && phase !== 'READY' && phase !== 'PREP') {
    var hit = cache.get('res');
    if (hit) return JSON.parse(hit);
  }
  var r = computeResults_();
  var slim = { valid: r.valid, winners: r.winners, runners: r.runners, voters: r.voters, voterCorrect: r.voterCorrect,
    answeredTeams: r.answeredTeams, guessBoard: r.guessBoard.map(function (g) {
      return { code: g.code, name: g.name, top: g.top, totalGuess: g.totalGuess, answer: g.answer, names: g.names, correct: g.correct }; }) };
  if (phase !== 'OPEN' && phase !== 'READY' && phase !== 'PREP') { try { cache.put('res', JSON.stringify(slim), 15); } catch (e) {} }
  return slim;
}

/* ───────────── 정체 판정 ───────────── */
/** 추측 이름 정리: 호칭·별칭 꼬리(집사님 등)·공백·기호 제거 */
function cleanName_(s) {
  s = String(s || '').replace(/[^0-9A-Za-z가-힣]/g, '');
  var out = s, all = TITLES.concat(NICKS);
  for (var i = 0; i < 3; i++) all.forEach(function (t) {
    if (out.length > t.length + 1 && out.slice(-t.length) === t) out = out.slice(0, -t.length);
    if (out.length > t.length + 1 && out.slice(0, t.length) === t) out = out.slice(t.length);
  });
  return out.slice(0, 20);
}
function splitAnswers_(s) {
  return String(s || '').split(/[,\/·;\n]+/).map(normName_).filter(function (a) { return a.length >= 2; });
}
function normName_(s) {
  s = String(s || '').toLowerCase().replace(/[^0-9a-z가-힣]/g, '');
  var stripped = s;
  TITLES.forEach(function (t) { stripped = stripped.split(t).join(''); });
  return stripped.length >= 2 ? stripped : s;
}
/** 정답 별칭 중 하나와 같거나, 이름을 포함(짧은 덧붙임 허용)하거나, 2자 이상으로 거의 다 맞힌 경우 */
function isCorrect_(guess, answers) {
  if (!answers || !answers.length) return false;
  var g = normName_(guess);
  if (g.length < 2) return false;
  return answers.some(function (a) {
    if (g === a) return true;
    if (g.indexOf(a) >= 0 && g.length <= a.length * 2 + 1) return true;
    if (a.indexOf(g) >= 0 && g.length >= Math.max(2, a.length - 1)) return true;
    return false;
  });
}

/* ───────────── 내부 유틸 ───────────── */
function voteUrl_() { return prop_('VOTE_URL') || publicUrl_(); }
function publicUrl_() { return String(ScriptApp.getService().getUrl() || '').replace(/\/a\/macros\/[^\/]+\/s\//, '/macros/s/').replace(/\/a\/[^\/]+\/macros\//, '/macros/'); }
function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k); }
function sheet_(name) { return SpreadsheetApp.openById(prop_('SHEET_ID')).getSheetByName(name); }
function isAdmin_(key) { var k = prop_('ADMIN_KEY'); return !!k && key === k; }
function requireAdmin_(key) { if (!isAdmin_(key)) throw new Error('권한 없음'); }
function codeStatus_(code) { if (!code) return null; return PropertiesService.getScriptProperties().getProperty('C_' + code); }
function normCode_(c) { return String(c || '').toUpperCase().replace(/[^0-9A-Z]/g, '').slice(0, 8); }
function parseVote_(raw) {
  if (!raw || raw === '0' || raw.charAt(0) !== '{') return null;
  try { var v = JSON.parse(raw); return v && v.p ? v : null; } catch (e) { return null; }
}
function countVoted_() {
  var all = PropertiesService.getScriptProperties().getProperties(), n = 0;
  Object.keys(all).forEach(function (k) { if (k.indexOf('C_') === 0 && all[k] !== '0') n++; });
  return n;
}
function propBytes_() {
  var all = PropertiesService.getScriptProperties().getProperties(), n = 0;
  Object.keys(all).forEach(function (k) { n += k.length + String(all[k]).length * 2; });
  return n;
}
function getLucky_() {
  var raw = prop_('LUCKY');
  if (!raw) return null;
  try { var l = JSON.parse(raw); return l && l.codes ? l : null; } catch (e) { return null; }
}
function clearCache_() {
  var keys = ['stats', 'teams', 'pub', 'res'];
  PHASES.forEach(function (p) { VIEWS.forEach(function (v) { keys.push('console_' + p + '_' + v); }); keys.push('console_' + p); });
  CacheService.getScriptCache().removeAll(keys);
}
function randomCode_(len) {
  var s = '';
  for (var i = 0; i < len; i++) s += CODE_ALPHABET.charAt(Math.floor(Math.random() * CODE_ALPHABET.length));
  return s;
}
function allTeams_() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get('teams');
  if (hit) return JSON.parse(hit);
  var sh = sheet_('팀');
  var rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues() : [];
  var teams = rows.filter(function (r) { return r[0] && r[1]; }).map(function (r) {
    return { code: String(r[0]).trim().toUpperCase(), name: String(r[1]), song: String(r[2] || ''), hint: String(r[3] || ''),
             part: Number(r[4]) || 1, answer: String(r[5] || ''), active: String(r[6]).toUpperCase() !== 'N', members: Math.max(1, parseInt(r[7], 10) || 1), names: String(r[8] || '').trim() };
  });
  cache.put('teams', JSON.stringify(teams), 30);
  return teams;
}
function activeTeams_() { return allTeams_().filter(function (t) { return t.active; }); }
function teamByCode_(c) { return activeTeams_().filter(function (t) { return t.code === c; })[0]; }
function publicTeams_() {
  return activeTeams_().map(function (t) { return { code: t.code, name: t.name, song: t.song, hint: t.hint, part: t.part, members: t.members }; });
}


/* ───────────── 화면 (HTML) ───────────── */
var VOTE_HTML = "<!DOCTYPE html>\n<html lang=\"ko\"><head><base target=\"_top\"><meta charset=\"utf-8\">\n<link rel=\"stylesheet\" href=\"https://cdn.jsdelivr.net/gh/orioncactus/pretendard@v1.3.9/dist/web/static/pretendard.min.css\">\n<style>\n:root{--bg:#0d1b2a;--bg2:#13263b;--card:#182f48;--line:#2a4766;--gold:#f2c35b;--gold2:#ffdf8e;--red:#d64545;--green:#2fa36b;--ink:#f5f1e8;--mute:#9fb3c8}\n*{box-sizing:border-box;margin:0;padding:0}\nhtml,body{background:var(--bg);color:var(--ink);font-family:Pretendard,-apple-system,\"Apple SD Gothic Neo\",sans-serif;-webkit-font-smoothing:antialiased}\nbody{min-height:100vh;background:radial-gradient(ellipse at top,#1d3a5c 0%,var(--bg) 60%) fixed}\n#snow{position:fixed;inset:0;pointer-events:none;z-index:0}\nmain{position:relative;z-index:1;max-width:560px;margin:0 auto;padding:20px 18px 140px}\n.brand{text-align:center;padding:18px 0 10px}\n.brand .mask{font-size:44px;line-height:1}\n.brand h1{font-size:24px;font-weight:800;letter-spacing:-.5px;margin-top:8px}\n.brand h1 b{color:var(--gold)}\n.brand p{color:var(--mute);font-size:15px;margin-top:6px}\n.panel{background:var(--bg2);border:1px solid var(--line);border-radius:20px;padding:22px 18px;margin-top:18px}\nlabel.lbl{display:block;font-size:16px;font-weight:700;margin-bottom:10px}\n.code-in{width:100%;font-size:34px;letter-spacing:10px;text-align:center;font-weight:800;padding:16px 8px;border-radius:14px;border:2px solid var(--line);background:#0b1726;color:var(--gold2);text-transform:uppercase;outline:none}\n.code-in:focus{border-color:var(--gold)}\n.help{color:var(--mute);font-size:14px;margin-top:10px;line-height:1.5}\n.btn{display:block;width:100%;border:0;border-radius:14px;padding:17px;font-size:18px;font-weight:800;font-family:inherit;cursor:pointer;margin-top:16px}\n.btn.gold{background:linear-gradient(180deg,var(--gold2),var(--gold));color:#2b1c00}\n.btn.ghost{background:transparent;color:var(--ink);border:1.5px solid var(--line)}\n.btn:disabled{opacity:.45;cursor:not-allowed}\n.err{color:#ff8f8f;font-size:15px;font-weight:600;margin-top:12px;min-height:20px;text-align:center}\n.notice{border-radius:14px;padding:12px 14px;font-size:14.5px;line-height:1.5;margin-top:14px;background:rgba(242,195,91,.1);border:1px solid rgba(242,195,91,.35);color:var(--gold2)}\n.part{font-size:13px;font-weight:800;color:var(--gold);letter-spacing:2px;margin:26px 4px 10px}\n.team{background:var(--card);border:2px solid var(--line);border-radius:20px;padding:16px;margin-bottom:12px;transition:border-color .2s,transform .2s,box-shadow .2s}\n.team.on{border-color:var(--gold);box-shadow:0 0 0 4px rgba(242,195,91,.18);transform:scale(1.01)}\n.team .top{display:flex;align-items:center;gap:12px}\n.badge{flex:0 0 52px;height:52px;border-radius:50%;display:grid;place-items:center;font-size:22px;font-weight:900;background:#0b1726;color:var(--gold);border:2px solid var(--gold)}\n.team h3{font-size:20px;font-weight:800}\n.team .song{color:var(--mute);font-size:14.5px;margin-top:2px}\n.hint{margin-top:10px;font-size:14.5px;line-height:1.5;color:#d9e4ef;background:#0f2135;border-radius:10px;padding:9px 12px}\n.hint::before{content:\"💡 힌트  \";color:var(--gold);font-weight:700}\n.guess{margin-top:10px;width:100%;font-size:17px;padding:13px 14px;border-radius:12px;border:1.5px solid var(--line);background:#0b1726;color:var(--ink);font-family:inherit;outline:none}\n.guess:focus{border-color:var(--gold)}\n.pick{margin-top:10px;width:100%;padding:13px;border-radius:12px;font-size:16.5px;font-weight:800;font-family:inherit;border:1.5px solid var(--gold);background:transparent;color:var(--gold);cursor:pointer}\n.team.on .pick{background:var(--gold);color:#2b1c00}\n.dock{position:fixed;left:0;right:0;bottom:0;z-index:5;background:rgba(9,19,31,.96);border-top:1px solid var(--line);padding:12px 18px calc(12px + env(safe-area-inset-bottom));backdrop-filter:blur(8px)}\n.dock .in{max-width:560px;margin:0 auto}\n.dock .sel{font-size:15px;color:var(--mute)}\n.dock .sel b{color:var(--gold2);font-size:17px}\n.dock .btn{margin-top:8px}\n.review .big{text-align:center;padding:10px 0 4px}\n.review .big .badge{margin:0 auto 10px;width:76px;height:76px;font-size:32px}\n.review .big h2{font-size:26px;font-weight:900}\n.review .big p{color:var(--mute);margin-top:4px}\n.glist{margin-top:16px;border-top:1px solid var(--line)}\n.glist div{display:flex;justify-content:space-between;gap:12px;padding:11px 2px;border-bottom:1px solid var(--line);font-size:16px}\n.glist span:last-child{color:var(--gold2);font-weight:700;text-align:right}\n.glist span.none{color:var(--mute);font-weight:400}\n.done{text-align:center;padding:40px 10px}\n.done .ico{font-size:72px}\n.done h2{font-size:28px;font-weight:900;margin-top:12px}\n.done p{color:var(--mute);font-size:16px;line-height:1.6;margin-top:10px}\n.hide{display:none!important}\n.spin{display:inline-block;width:18px;height:18px;border:3px solid rgba(0,0,0,.25);border-top-color:#2b1c00;border-radius:50%;animation:sp .8s linear infinite;vertical-align:-3px}\n@keyframes sp{to{transform:rotate(360deg)}}\n</style></head>\n<body>\n<canvas id=\"snow\"></canvas>\n<main>\n  <div class=\"brand\"><div class=\"mask\">🎭</div><h1 id=\"title\">복면<b>성탄가왕</b></h1><p>예수님의 생일 파티 · 관객 투표</p></div>\n\n  <!-- 1. 번호 인증 -->\n  <section id=\"s-code\" class=\"panel\">\n    <label class=\"lbl\" for=\"code\">입장할 때 받은 <span style=\"color:var(--gold)\">투표번호</span>를 입력하세요</label>\n    <input id=\"code\" class=\"code-in\" maxlength=\"8\" autocomplete=\"off\" autocapitalize=\"characters\" inputmode=\"text\" placeholder=\"•••••\">\n    <p class=\"help\">번호 카드 1장으로 한 번만 투표할 수 있어요. 이름이나 전화번호는 받지 않습니다.</p>\n    <button id=\"go\" class=\"btn gold\">입장하기</button>\n    <div id=\"code-err\" class=\"err\"></div>\n  </section>\n\n  <!-- 2. 투표지 -->\n  <section id=\"s-ballot\" class=\"hide\">\n    <div id=\"phase-note\" class=\"notice\"></div>\n    <div id=\"teams\"></div>\n  </section>\n\n  <!-- 3. 확인 -->\n  <section id=\"s-review\" class=\"panel review hide\">\n    <div class=\"big\"><div class=\"badge\" id=\"rv-badge\"></div><h2 id=\"rv-name\"></h2><p id=\"rv-song\"></p></div>\n    <p class=\"help\" style=\"text-align:center\">오늘 가장 큰 감동을 준 팀으로 선택하셨어요</p>\n    <div class=\"glist\" id=\"rv-guess\"></div>\n    <div class=\"notice\">최종 확정하면 바꿀 수 없어요. 마지막으로 한 번 더 확인해 주세요!</div>\n    <button id=\"confirm\" class=\"btn gold\">🎁 이대로 최종 확정</button>\n    <button id=\"back\" class=\"btn ghost\">다시 고칠래요</button>\n    <div id=\"rv-err\" class=\"err\"></div>\n  </section>\n\n  <!-- 4. 완료 -->\n  <section id=\"s-done\" class=\"done hide\">\n    <div class=\"ico\">🎄</div>\n    <h2>투표 완료!</h2>\n    <p id=\"done-msg\"></p>\n    <p>‘오늘의 성탄가왕’은 잠시 후<br>무대 화면에서 발표됩니다.</p>\n  </section>\n</main>\n\n<div id=\"dock\" class=\"dock hide\"><div class=\"in\">\n  <div class=\"sel\" id=\"dock-sel\">아직 선택한 팀이 없어요</div>\n  <button id=\"toreview\" class=\"btn gold\" disabled>투표 확정하러 가기</button>\n</div></div>\n\n<script>\nvar BOOT = __BOOT__;\nvar S = { code:'', teams:[], phase:'READY', pick:'', guesses:{} };\nvar $ = function(id){ return document.getElementById(id); };\nfunction show(id){ ['s-code','s-ballot','s-review','s-done'].forEach(function(s){ $(s).classList.toggle('hide', s!==id); }); $('dock').classList.toggle('hide', id!=='s-ballot'); window.scrollTo(0,0); }\nfunction esc(s){ return String(s||'').replace(/[&<>\"']/g,function(c){return{'&':'&amp;','<':'&lt;','>':'&gt;','\"':'&quot;',\"'\":'&#39;'}[c];}); }\nfunction saveDraft(){ try{ localStorage.setItem('mvote_'+S.code, JSON.stringify({pick:S.pick, guesses:S.guesses})); }catch(e){} }\nfunction loadDraft(){ try{ var d=JSON.parse(localStorage.getItem('mvote_'+S.code)||'null'); if(d){ S.pick=d.pick||''; S.guesses=d.guesses||{}; } }catch(e){} }\nfunction markDone(){ try{ localStorage.setItem('mvote_done_'+S.code,'1'); }catch(e){} }\n\n/* 번호 인증 */\n$('code').value = BOOT.prefill || '';\n$('code').addEventListener('input', function(){ this.value=this.value.toUpperCase().replace(/[^0-9A-Z]/g,''); $('code-err').textContent=''; });\n$('code').addEventListener('keydown', function(e){ if(e.key==='Enter') verify(); });\n$('go').onclick = verify;\nfunction verify(){\n  var c = $('code').value.trim();\n  if (c.length < 4){ $('code-err').textContent='투표번호를 정확히 입력해 주세요.'; return; }\n  $('go').disabled=true; $('go').innerHTML='<span class=\"spin\"></span> 확인 중';\n  google.script.run.withSuccessHandler(function(r){\n    $('go').disabled=false; $('go').textContent='입장하기';\n    if(!r.ok){ $('code-err').textContent = r.reason==='used' ? '이미 투표를 마친 번호예요.' : '등록되지 않은 번호예요. 카드를 다시 확인해 주세요.'; return; }\n    S.code=r.code; S.teams=r.teams; S.phase=r.phase; loadDraft(); renderBallot(); show('s-ballot'); poll();\n  }).withFailureHandler(function(){ $('go').disabled=false; $('go').textContent='입장하기'; $('code-err').textContent='연결이 불안정해요. 잠시 후 다시 눌러 주세요.'; }).verifyCode(c);\n}\n\n/* 투표지 */\nfunction renderBallot(){\n  var parts = {}; S.teams.forEach(function(t){ (parts[t.part]=parts[t.part]||[]).push(t); });\n  var html='';\n  Object.keys(parts).sort().forEach(function(p){\n    html += '<div class=\"part\">'+p+'부 경연</div>';\n    parts[p].forEach(function(t){\n      html += '<div class=\"team'+(S.pick===t.code?' on':'')+'\" data-c=\"'+esc(t.code)+'\">'+\n        '<div class=\"top\"><div class=\"badge\">'+esc(t.code)+'</div><div><h3>'+esc(t.name)+'</h3><div class=\"song\">♪ '+esc(t.song)+'</div></div></div>'+\n        (t.hint?'<div class=\"hint\">'+esc(t.hint)+'</div>':'')+\n        '<input class=\"guess\" maxlength=\"30\" placeholder=\"복면 속 주인공은 누구일까요? (선택)\" value=\"'+esc(S.guesses[t.code]||'')+'\">'+\n        '<button class=\"pick\">'+(S.pick===t.code?'⭐ 지금까지 최고의 무대!':'☆ 이 팀이 최고예요')+'</button></div>';\n    });\n  });\n  $('teams').innerHTML = html;\n  Array.prototype.forEach.call(document.querySelectorAll('.team'), function(el){\n    var c = el.getAttribute('data-c');\n    el.querySelector('.guess').addEventListener('input', function(){ S.guesses[c]=this.value; saveDraft(); });\n    el.querySelector('.pick').addEventListener('click', function(){ S.pick = (S.pick===c?'':c); saveDraft(); renderBallot(); });\n  });\n  renderPhase();\n}\nfunction teamBy(c){ return S.teams.filter(function(t){return t.code===c;})[0]; }\nfunction renderPhase(){\n  var t = teamBy(S.pick);\n  $('dock-sel').innerHTML = t ? '현재 선택: <b>'+esc(t.code)+' · '+esc(t.name)+'</b>' : '아직 선택한 팀이 없어요';\n  var open = S.phase==='OPEN';\n  $('toreview').disabled = !t || !(open || S.phase==='READY');\n  $('toreview').textContent = open ? '투표 확정하러 가기' : (S.phase==='READY' ? '경연이 끝나면 확정할 수 있어요' : '투표가 마감되었어요');\n  var note = {\n    READY:'🎤 공연을 보면서 팀마다 정체를 추측하고, 지금까지 가장 잘한 팀을 골라 두세요. 언제든 바꿀 수 있어요. <b>최종 확정</b>은 모든 경연이 끝난 뒤 열립니다.',\n    OPEN:'🗳️ <b>지금 투표 확정이 열렸어요!</b> 최고의 팀을 고른 뒤 아래 버튼으로 확정해 주세요.',\n    CLOSED:'🔒 투표가 마감되었습니다. 참여해 주셔서 감사합니다.',\n    REVEAL:'🔒 투표가 마감되었습니다. 이제 복면이 벗겨집니다!',\n    RESULT:'🔒 투표가 마감되었습니다. 결과는 무대 화면에서 확인해 주세요!'\n  }[S.phase] || '';\n  $('phase-note').innerHTML = note;\n}\nvar pollTimer;\nfunction poll(){\n  clearTimeout(pollTimer);\n  pollTimer = setTimeout(function(){\n    google.script.run.withSuccessHandler(function(st){\n      var changed = st.phase!==S.phase || JSON.stringify(st.teams)!==JSON.stringify(S.teams);\n      S.phase=st.phase;\n      if (JSON.stringify(st.teams)!==JSON.stringify(S.teams)){ S.teams=st.teams; if(!$('s-ballot').classList.contains('hide')) renderBallot(); }\n      if (changed) renderPhase();\n      poll();\n    }).withFailureHandler(poll).getPublicState();\n  }, S.phase==='READY' ? 20000 + Math.random()*15000 : 60000);\n}\n\n/* 확인 → 확정 */\n$('toreview').onclick = function(){\n  var t = teamBy(S.pick); if(!t) return;\n  if (S.phase!=='OPEN'){ var b=this; b.disabled=true; b.textContent='확인 중…';\n    google.script.run.withSuccessHandler(function(st){ S.phase=st.phase; renderPhase(); if(st.phase==='OPEN') $('toreview').onclick(); })\n      .withFailureHandler(function(){ renderPhase(); }).getPublicState(); return; }\n  $('rv-badge').textContent=t.code; $('rv-name').textContent=t.name; $('rv-song').textContent='♪ '+t.song;\n  $('rv-guess').innerHTML = S.teams.map(function(x){\n    var g=(S.guesses[x.code]||'').trim();\n    return '<div><span>'+esc(x.code)+' · '+esc(x.name)+'</span><span'+(g?'':' class=\"none\"')+'>'+(g?esc(g):'추측 안 함')+'</span></div>';\n  }).join('');\n  $('rv-err').textContent=''; show('s-review');\n};\n$('back').onclick = function(){ show('s-ballot'); };\n$('confirm').onclick = function(){\n  var btn=this; btn.disabled=true; btn.innerHTML='<span class=\"spin\"></span> 확정 중';\n  google.script.run.withSuccessHandler(function(r){\n    btn.disabled=false; btn.textContent='🎁 이대로 최종 확정';\n    if(r.ok){ markDone(); clearTimeout(pollTimer); $('done-msg').innerHTML='<b style=\"color:var(--gold2)\">'+esc(r.team)+'</b>에게 소중한 한 표가 전달되었어요.'; show('s-done'); burst(); return; }\n    $('rv-err').textContent = {closed:'투표 확정 시간이 아니에요. 진행자 안내를 기다려 주세요.', used:'이미 투표를 마친 번호예요.', invalid:'등록되지 않은 번호예요.', busy:'접속이 몰려 있어요. 다시 한 번 눌러 주세요.', badpick:'팀 정보가 바뀌었어요. 다시 골라 주세요.'}[r.reason] || '다시 시도해 주세요.';\n  }).withFailureHandler(function(){ btn.disabled=false; btn.textContent='🎁 이대로 최종 확정'; $('rv-err').textContent='연결이 불안정해요. 다시 한 번 눌러 주세요.'; })\n    .submitVote(S.code, S.pick, S.guesses);\n};\n\nif (BOOT.prefill && BOOT.prefill.length>=4) verify();\n\n/* 눈 내리는 배경 & 축하 */\nvar cv=$('snow'), cx=cv.getContext('2d'), flakes=[], party=[];\nfunction rs(){ cv.width=innerWidth; cv.height=innerHeight; } rs(); addEventListener('resize',rs);\nfor(var i=0;i<45;i++) flakes.push({x:Math.random()*innerWidth,y:Math.random()*innerHeight,r:Math.random()*2+1,s:Math.random()*.6+.3,d:Math.random()*Math.PI*2});\nfunction burst(){ var cols=['#f2c35b','#d64545','#2fa36b','#ffffff','#ffdf8e']; for(var i=0;i<140;i++) party.push({x:innerWidth/2,y:innerHeight*.3,vx:(Math.random()-.5)*12,vy:Math.random()*-12-3,c:cols[i%5],r:Math.random()*5+3,l:120}); }\n(function loop(){ cx.clearRect(0,0,cv.width,cv.height); cx.fillStyle='rgba(255,255,255,.7)';\n  flakes.forEach(function(f){ f.y+=f.s; f.d+=.01; f.x+=Math.sin(f.d)*.3; if(f.y>cv.height){f.y=-5;f.x=Math.random()*cv.width;} cx.beginPath(); cx.arc(f.x,f.y,f.r,0,7); cx.fill(); });\n  party=party.filter(function(p){ return p.l-->0; }); party.forEach(function(p){ p.x+=p.vx; p.y+=p.vy; p.vy+=.35; cx.fillStyle=p.c; cx.fillRect(p.x,p.y,p.r,p.r*1.6); });\n  requestAnimationFrame(loop); })();\n</script>\n</body></html>\n";
var CONSOLE_HTML = "<!DOCTYPE html>\n<html lang=\"ko\"><head><base target=\"_top\"><meta charset=\"utf-8\">\n<link rel=\"stylesheet\" href=\"https://cdn.jsdelivr.net/gh/orioncactus/pretendard@v1.3.9/dist/web/static/pretendard.min.css\">\n<script src=\"https://cdn.jsdelivr.net/npm/qrcode-generator@1.4.4/qrcode.min.js\"></script>\n<style>\n:root{--bg:#07111d;--gold:#f2c35b;--gold2:#ffe39a;--red:#c8323a;--green:#2fa36b;--ink:#f7f2e6;--mute:#8fa6bd;--line:rgba(255,255,255,.12)}\n*{box-sizing:border-box;margin:0;padding:0}\nhtml,body{width:100%;height:100%;overflow:hidden;background:var(--bg);color:var(--ink);font-family:Pretendard,sans-serif;-webkit-font-smoothing:antialiased}\nbody{background:radial-gradient(ellipse 80% 60% at 50% -10%,#24476e 0%,transparent 70%),radial-gradient(ellipse 60% 50% at 10% 110%,#3a1420 0%,transparent 70%),radial-gradient(ellipse 60% 50% at 90% 110%,#0f3a2a 0%,transparent 70%),var(--bg)}\n#fx{position:fixed;inset:0;pointer-events:none;z-index:1}\n.stage{position:fixed;inset:0;z-index:2;display:flex;flex-direction:column;padding:3.2vh 4vw}\nheader{display:flex;align-items:center;justify-content:space-between}\n.logo{display:flex;align-items:center;gap:1.2vw;font-weight:900;font-size:3.1vh;letter-spacing:-.5px}\n.logo .m{font-size:5vh}\n.logo b{color:var(--gold)}\n.pill{font-size:2.2vh;font-weight:800;padding:1vh 2vw;border-radius:99px;border:2px solid var(--line);color:var(--mute);letter-spacing:1px}\n.pill.live{border-color:var(--red);color:#fff;background:var(--red);animation:pulse 1.4s infinite}\n@keyframes pulse{50%{box-shadow:0 0 0 1.2vh rgba(200,50,58,.25)}}\n.view{flex:1;display:none;min-height:0}\n.view.on{display:flex}\n/* 대기·투표 */\n.split{flex:1;display:grid;grid-template-columns:1.05fr .95fr;gap:4vw;align-items:center}\n.qrbox{background:#fff;border-radius:3vh;padding:3vh;justify-self:center;box-shadow:0 0 0 1vh rgba(242,195,91,.35),0 4vh 10vh rgba(0,0,0,.5)}\n#qr,#qr2{width:52vh;height:52vh;display:block;image-rendering:pixelated}\n.qrcap{text-align:center;color:#13263b;font-weight:800;font-size:2.4vh;margin-top:1.6vh}\n.headline{font-size:8vh;font-weight:900;line-height:1.15;letter-spacing:-2px}\n.headline b{color:var(--gold);display:block}\n.sub{font-size:3vh;color:var(--mute);margin-top:2.4vh;line-height:1.5}\n.steps{margin-top:4vh;display:grid;gap:1.6vh}\n.steps div{display:flex;align-items:center;gap:1.4vw;font-size:2.8vh;font-weight:700}\n.steps i{font-style:normal;flex:0 0 5vh;height:5vh;border-radius:50%;display:grid;place-items:center;background:var(--gold);color:#2b1c00;font-weight:900}\n.lineup{display:flex;gap:1vw;flex-wrap:wrap;margin-top:4vh}\n.lineup span{font-size:2.3vh;font-weight:800;padding:1vh 1.4vw;border-radius:1.4vh;background:rgba(255,255,255,.06);border:1px solid var(--line)}\n.lineup span b{color:var(--gold);margin-right:.6vw}\n.counter{margin-top:4vh;display:flex;align-items:flex-end;gap:2vw}\n.counter .num{font-size:16vh;font-weight:900;line-height:.9;color:var(--gold2);font-variant-numeric:tabular-nums;text-shadow:0 0 6vh rgba(242,195,91,.45)}\n.counter .unit{font-size:3.4vh;font-weight:800;color:var(--mute);padding-bottom:1.6vh}\n.bar{height:2vh;border-radius:99px;background:rgba(255,255,255,.08);margin-top:3vh;overflow:hidden}\n.bar i{display:block;height:100%;width:0;background:linear-gradient(90deg,var(--gold),var(--gold2));border-radius:99px;transition:width .8s}\n.timer{font-size:4vh;font-weight:900;color:#fff;margin-top:2vh;font-variant-numeric:tabular-nums}\n.timer small{font-size:2.4vh;color:var(--mute);font-weight:700;margin-left:1vw}\n/* 마감 */\n.center{flex:1;display:flex;flex-direction:column;align-items:center;justify-content:center;text-align:center}\n.bigmask{font-size:22vh;animation:bob 2.2s ease-in-out infinite}\n@keyframes bob{50%{transform:translateY(-2vh) rotate(-6deg)}}\n.center h2{font-size:9vh;font-weight:900;letter-spacing:-2px;margin-top:2vh}\n.center p{font-size:3.4vh;color:var(--mute);margin-top:2vh}\n/* 정체 공개 보드 */\n.board{flex:1;display:grid;gap:2vh 1.6vw;grid-template-columns:repeat(4,1fr);align-content:center;margin-top:2vh}\n.gcard{background:rgba(255,255,255,.05);border:1px solid var(--line);border-radius:2.4vh;padding:2.2vh 1.4vw;min-height:30vh}\n.gcard h4{font-size:3vh;font-weight:900;display:flex;align-items:center;gap:.8vw}\n.gcard h4 b{flex:0 0 5vh;height:5vh;border-radius:50%;display:grid;place-items:center;border:2px solid var(--gold);color:var(--gold);font-size:2.6vh}\n.gcard ol{list-style:none;margin-top:1.6vh}\n.gcard li{display:flex;justify-content:space-between;font-size:2.4vh;padding:.7vh 0;border-bottom:1px dashed var(--line)}\n.gcard li em{font-style:normal;color:var(--gold2);font-weight:800}\n.gcard .none{color:var(--mute);font-size:2.2vh;margin-top:1.6vh}\n.focus{flex:1;display:grid;grid-template-columns:1fr 1fr;gap:4vw;align-items:center}\n.focus .who{text-align:center}\n.focus .who .b{width:22vh;height:22vh;margin:0 auto;border-radius:50%;display:grid;place-items:center;font-size:11vh;font-weight:900;color:var(--gold);border:.8vh solid var(--gold);box-shadow:0 0 8vh rgba(242,195,91,.35)}\n.focus .who h2{font-size:8vh;font-weight:900;margin-top:3vh}\n.focus .who .ans{margin-top:3vh;font-size:4vh;font-weight:800;min-height:12vh}\n.focus .who .ans .q{color:var(--mute)}\n.focus .who .ans .a{display:inline-block;color:#2b1c00;background:linear-gradient(180deg,var(--gold2),var(--gold));padding:1.6vh 3vw;border-radius:2vh;font-size:6vh;font-weight:900;animation:pop .7s cubic-bezier(.2,1.6,.4,1)}\n.focus .who .ans small{display:block;font-size:2.8vh;color:var(--mute);margin-top:2vh}\n@keyframes pop{from{transform:scale(.3);opacity:0}}\n.gbars{display:grid;gap:2.2vh}\n.gbars .row{display:grid;grid-template-columns:1fr auto;gap:1vw;font-size:3.6vh;font-weight:800}\n.gbars .track{grid-column:1/-1;height:2.4vh;border-radius:99px;background:rgba(255,255,255,.08);overflow:hidden}\n.gbars .track i{display:block;height:100%;background:linear-gradient(90deg,#4f86c6,#9cc5f0);border-radius:99px;width:0;transition:width 1s .2s}\n.gbars .title{font-size:2.8vh;color:var(--mute);font-weight:700;margin-bottom:1vh}\n/* 결과 */\n.drum h2{font-size:10vh}\n.drum .dots span{animation:blink 1s infinite;display:inline-block}\n.drum .dots span:nth-child(2){animation-delay:.2s}.drum .dots span:nth-child(3){animation-delay:.4s}\n@keyframes blink{50%{opacity:.15}}\n.crown{font-size:16vh;animation:pop .9s cubic-bezier(.2,1.6,.4,1)}\n.wlabel{font-size:4vh;font-weight:800;color:var(--gold);letter-spacing:.6vw;margin-top:1vh}\n.winners{display:flex;gap:4vw;justify-content:center;margin-top:3vh}\n.wcard{padding:4vh 5vw;border-radius:4vh;background:linear-gradient(160deg,rgba(242,195,91,.22),rgba(242,195,91,.04));border:.4vh solid var(--gold);box-shadow:0 0 12vh rgba(242,195,91,.35);animation:pop 1s cubic-bezier(.2,1.6,.4,1)}\n.wcard .b{font-size:6vh;font-weight:900;color:var(--gold)}\n.wcard h3{font-size:12vh;font-weight:900;letter-spacing:-3px;line-height:1.1}\n.wcard p{font-size:3.4vh;color:var(--ink);opacity:.85;margin-top:1vh}\n.thanks{font-size:3vh;color:var(--mute);margin-top:4vh}\n/* 운영 바 */\n#ctl{position:fixed;left:50%;bottom:1.6vh;transform:translateX(-50%);z-index:9;display:flex;gap:.6vw;padding:1vh;border-radius:99px;background:rgba(0,0,0,.65);border:1px solid var(--line);opacity:0;transition:opacity .3s}\n#ctl:hover,body.showctl #ctl{opacity:1}\n#ctl button{white-space:nowrap;font-family:inherit;font-size:1.8vh;font-weight:800;color:#fff;background:rgba(255,255,255,.08);border:1px solid var(--line);padding:1vh 1.4vw;border-radius:99px;cursor:pointer}\n#ctl button.on{background:var(--gold);color:#2b1c00}\n#ctl .sep{width:1px;background:var(--line)}\n#toast{position:fixed;top:2vh;left:50%;transform:translateX(-50%);z-index:10;background:#000c;padding:1vh 2vw;border-radius:99px;font-size:2vh;display:none}\n</style></head>\n<body>\n<canvas id=\"fx\"></canvas>\n<div class=\"stage\">\n  <header>\n    <div class=\"logo\"><span class=\"m\">🎭</span><span id=\"ttl\">2026 창신교회 <b>복면성탄가왕</b></span></div>\n    <div id=\"pill\" class=\"pill\">READY</div>\n  </header>\n\n  <!-- READY / OPEN -->\n  <section class=\"view\" id=\"v-vote\"><div class=\"split\">\n    <div>\n      <div class=\"headline\" id=\"vh\"></div>\n      <div class=\"sub\" id=\"vs\"></div>\n      <div id=\"vready\" class=\"steps\">\n        <div><i>1</i>휴대폰 카메라로 QR을 비추세요</div>\n        <div><i>2</i>입장 때 받은 투표번호를 입력하세요</div>\n        <div><i>3</i>복면 속 주인공을 추측하고, 최고의 팀을 골라 두세요</div>\n      </div>\n      <div id=\"vopen\" style=\"display:none\">\n        <div class=\"counter\"><div class=\"num\" id=\"cnt\">0</div><div class=\"unit\">명 투표 완료</div></div>\n        <div class=\"bar\"><i id=\"bar\"></i></div>\n        <div class=\"timer\" id=\"timer\"></div>\n      </div>\n      <div class=\"lineup\" id=\"lineup\"></div>\n    </div>\n    <div><div class=\"qrbox\"><canvas id=\"qr\"></canvas><div class=\"qrcap\">카메라로 찍고 투표 참여!</div></div></div>\n  </div></section>\n\n  <!-- CLOSED -->\n  <section class=\"view\" id=\"v-closed\"><div class=\"center\">\n    <div class=\"bigmask\">🎭</div><h2>투표 마감!</h2>\n    <p><b id=\"ccnt\" style=\"color:var(--gold2)\">0</b>분이 소중한 한 표를 보내 주셨습니다</p>\n  </div></section>\n\n  <!-- REVEAL -->\n  <section class=\"view\" id=\"v-reveal\" style=\"flex-direction:column\">\n    <div style=\"font-size:5vh;font-weight:900;margin-top:2vh\">🎭 여러분이 추측한 <span style=\"color:var(--gold)\">복면 속 주인공</span></div>\n    <div class=\"board\" id=\"board\"></div>\n    <div class=\"focus\" id=\"focus\" style=\"display:none\"></div>\n  </section>\n\n  <!-- RESULT -->\n  <section class=\"view\" id=\"v-result\"><div class=\"center\" id=\"result\"></div></section>\n</div>\n\n<div id=\"ctl\">\n  <button data-p=\"READY\">1 대기</button><button data-p=\"OPEN\">2 투표 시작</button><button data-p=\"CLOSED\">3 마감</button><button data-p=\"REVEAL\">4 복면 공개</button><button data-p=\"RESULT\">5 결과 발표</button>\n  <span class=\"sep\"></span><button id=\"prev\">◀ 팀</button><button id=\"next\">팀 ▶</button><button id=\"all\">전체</button><button id=\"fs\">⛶ 전체화면</button>\n</div>\n<div id=\"toast\"></div>\n\n<script>\nvar BOOT = __BOOT__;\nvar $ = function(id){ return document.getElementById(id); };\nfunction esc(s){ return String(s||'').replace(/[&<>\"']/g,function(c){return{'&':'&amp;','<':'&lt;','>':'&gt;','\"':'&quot;',\"'\":'&#39;'}[c];}); }\nvar ST = null, VOTE_LEN = 180, shownResult = false, revealAns = {}, lastFocus = null;\n\n/* QR */\nfunction drawQR(cv, text){\n  try{ var q=qrcode(0,'M'); q.addData(text); q.make(); var n=q.getModuleCount(), s=Math.floor(1200/(n+8)), sz=s*(n+8);\n    cv.width=cv.height=sz; var c=cv.getContext('2d'); c.fillStyle='#fff'; c.fillRect(0,0,sz,sz); c.fillStyle='#0d1b2a';\n    for(var r=0;r<n;r++) for(var k=0;k<n;k++) if(q.isDark(r,k)) c.fillRect((k+4)*s,(r+4)*s,s,s);\n  }catch(e){ cv.outerHTML='<div style=\"width:52vh;color:#000;font-size:2vh;word-break:break-all\">'+esc(text)+'</div>'; }\n}\ndrawQR($('qr'), BOOT.url);\n\n/* 렌더 */\nfunction views(id){ ['v-vote','v-closed','v-reveal','v-result'].forEach(function(v){ $(v).classList.toggle('on', v===id); }); }\nfunction render(){\n  var s=ST, p=s.phase;\n  $('ttl').innerHTML = esc(s.title).replace('복면성탄가왕','<b>복면성탄가왕</b>');\n  $('pill').textContent = {READY:'투표 준비',OPEN:'● 투표 진행 중',CLOSED:'투표 마감',REVEAL:'복면 공개',RESULT:'결과 발표'}[p];\n  $('pill').className = 'pill'+(p==='OPEN'?' live':'');\n  Array.prototype.forEach.call(document.querySelectorAll('#ctl [data-p]'), function(b){ b.classList.toggle('on', b.getAttribute('data-p')===p); });\n  $('lineup').innerHTML = s.teams.map(function(t){ return '<span><b>'+esc(t.code)+'</b>'+esc(t.name)+'</span>'; }).join('');\n  if (p!=='RESULT') shownResult=false;\n  if (p==='READY' || p==='OPEN'){\n    views('v-vote');\n    $('vh').innerHTML = p==='READY' ? '예수님의 생일 파티,<b>관객 투표 준비!</b>' : '지금 바로<b>투표하세요!</b>';\n    $('vs').textContent = p==='READY' ? '공연을 보며 미리 골라 두세요. 최종 확정은 모든 경연이 끝난 뒤 열립니다.' : '최고의 무대를 고르고 [최종 확정]을 눌러 주세요. 1인 1표입니다.';\n    $('vready').style.display = p==='READY'?'grid':'none';\n    $('vopen').style.display = p==='OPEN'?'block':'none';\n    countTo($('cnt'), s.voted);\n    $('bar').style.width = (s.issued? Math.min(100, s.voted/s.issued*100):0)+'%';\n  } else if (p==='CLOSED'){ views('v-closed'); countTo($('ccnt'), s.voted); }\n  else if (p==='REVEAL'){ views('v-reveal'); renderReveal(); }\n  else if (p==='RESULT'){ views('v-result'); if(!shownResult){ shownResult=true; playResult(); } }\n}\nfunction renderReveal(){\n  var gb = ST.guessBoard||[], f = ST.focus;\n  if (!f){\n    $('board').style.display='grid'; $('focus').style.display='none';\n    $('board').style.gridTemplateColumns = 'repeat('+Math.min(4, Math.max(1,gb.length))+',1fr)';\n    $('board').innerHTML = gb.map(function(g){\n      return '<div class=\"gcard\"><h4><b>'+esc(g.code)+'</b>'+esc(g.name)+'</h4>'+\n        (g.top.length ? '<ol>'+g.top.slice(0,3).map(function(t){ return '<li><span>'+esc(t.text)+'</span><em>'+t.n+'표</em></li>'; }).join('')+'</ol>' : '<div class=\"none\">아직 추측이 없어요</div>')+'</div>';\n    }).join('');\n    return;\n  }\n  var g = gb.filter(function(x){return x.code===f;})[0]; if(!g) return;\n  $('board').style.display='none'; $('focus').style.display='grid';\n  var max = g.top.length ? g.top[0].n : 1;\n  var ans = revealAns[f] ? '<span class=\"a\">'+esc(g.answer||'?')+'</span>'+(g.correct!=null?'<small>정답을 맞힌 관객 <b style=\"color:var(--gold2)\">'+g.correct+'</b>명</small>':'') : '<span class=\"q\">과연 정체는…? <small>(Space 키로 공개)</small></span>';\n  var key = f+'|'+(revealAns[f]?1:0);\n  if (key===lastFocus) return; lastFocus=key;\n  $('focus').innerHTML = '<div class=\"who\"><div class=\"b\">'+esc(g.code)+'</div><h2>'+esc(g.name)+'</h2><div class=\"ans\">'+ans+'</div></div>'+\n    '<div class=\"gbars\"><div class=\"title\">관객 추측 TOP 5 · 총 '+g.totalGuess+'명 참여</div>'+\n    (g.top.length? g.top.map(function(t){ return '<div class=\"row\"><span>'+esc(t.text)+'</span><span style=\"color:var(--gold2)\">'+t.n+'</span><div class=\"track\"><i data-w=\"'+(t.n/max*100)+'\"></i></div></div>'; }).join('') : '<div class=\"title\">추측이 없었어요</div>')+'</div>';\n  setTimeout(function(){ Array.prototype.forEach.call(document.querySelectorAll('.gbars i'), function(i){ i.style.width=i.getAttribute('data-w')+'%'; }); }, 50);\n  if (revealAns[f]) burst(120);\n}\nfunction playResult(){\n  $('result').innerHTML = '<div class=\"drum\"><div class=\"bigmask\">🥁</div><h2>오늘의 성탄가왕은<span class=\"dots\"><span>.</span><span>.</span><span>.</span></span></h2></div>';\n  setTimeout(function(){\n    var w = ST.winners||[];\n    if (!w.length){ $('result').innerHTML='<div class=\"bigmask\">🎄</div><h2 style=\"font-size:9vh;font-weight:900;margin-top:2vh\">모든 팀에게 감사의 박수를!</h2><p>멋진 무대를 선물해 준 출연팀 모두가 주인공입니다</p>'; return; }\n    $('result').innerHTML = '<div class=\"crown\">👑</div><div class=\"wlabel\">'+(w.length>1?'공동 선정 · ':'')+'오늘의 성탄가왕</div>'+\n      '<div class=\"winners\">'+w.map(function(t){ return '<div class=\"wcard\"><div class=\"b\">'+esc(t.code)+'</div><h3>'+esc(t.name)+'</h3><p>♪ '+esc(t.song)+'</p></div>'; }).join('')+'</div>'+\n      '<div class=\"thanks\">총 '+(ST.valid||0)+'분의 투표로 선정되었습니다 · 모든 출연팀에게 큰 박수를! 👏</div>';\n    burst(400); setTimeout(function(){burst(300);},900); setTimeout(function(){burst(300);},1800);\n  }, 4200);\n}\nfunction countTo(el, n){\n  var from = Number(el.getAttribute('data-v')||0); el.setAttribute('data-v', n);\n  if (from===n){ el.textContent=n; return; }\n  var t0=performance.now(); (function step(t){ var k=Math.min(1,(t-t0)/700); el.textContent=Math.round(from+(n-from)*k); if(k<1) requestAnimationFrame(step); })(t0);\n}\n/* 타이머 (투표 시작 후 3:00 카운트다운, 표시용) */\nsetInterval(function(){\n  if (!ST || ST.phase!=='OPEN' || !ST.openedAt){ $('timer').textContent=''; return; }\n  var skew = ST.now - ST._recv, el = (Date.now()+skew - ST.openedAt)/1000, left = Math.max(0, VOTE_LEN-el);\n  var m=Math.floor(left/60), s=Math.floor(left%60);\n  $('timer').innerHTML = left>0 ? '⏱ '+m+':'+('0'+s).slice(-2)+'<small>남음</small>' : '⏱ 곧 마감합니다<small>아직 확정 전이라면 서둘러 주세요!</small>';\n}, 500);\n\n/* 폴링 */\nfunction poll(){\n  google.script.run.withSuccessHandler(function(s){ s._recv=Date.now(); ST=s; render(); setTimeout(poll, s.phase==='OPEN'?2000:3500); })\n    .withFailureHandler(function(){ setTimeout(poll, 4000); }).getConsoleState(BOOT.key);\n}\npoll();\n\n/* 운영 조작 */\nfunction toast(t){ $('toast').textContent=t; $('toast').style.display='block'; clearTimeout(toast.t); toast.t=setTimeout(function(){$('toast').style.display='none';},1600); }\nfunction go(p){\n  if (p==='RESULT' && !confirm('결과를 발표할까요? (투표가 마감된 상태여야 합니다)')) return;\n  if (p==='OPEN' && ST && ST.phase!=='READY' && ST.phase!=='CLOSED' && !confirm('투표 확정을 다시 열까요?')) return;\n  toast('전환 중…'); google.script.run.withSuccessHandler(function(){ toast('전환 완료'); }).withFailureHandler(function(e){ toast('실패: '+e.message); }).setPhase(BOOT.key, p);\n}\nfunction focusMove(d){\n  if(!ST||ST.phase!=='REVEAL') return; var codes=ST.teams.map(function(t){return t.code;});\n  var i=codes.indexOf(ST.focus); var n = d===0? '' : codes[(i+d+codes.length)%codes.length] || codes[0];\n  if (d===1 && i<0) n=codes[0];\n  ST.focus=n; lastFocus=null; renderReveal(); google.script.run.setFocus(BOOT.key, n);\n}\nArray.prototype.forEach.call(document.querySelectorAll('#ctl [data-p]'), function(b){ b.onclick=function(){ go(b.getAttribute('data-p')); }; });\n$('prev').onclick=function(){focusMove(-1);}; $('next').onclick=function(){focusMove(1);}; $('all').onclick=function(){focusMove(0);};\n$('fs').onclick=function(){ var d=document.documentElement; (d.requestFullscreen||d.webkitRequestFullscreen).call(d); };\ndocument.addEventListener('keydown', function(e){\n  var map={'1':'READY','2':'OPEN','3':'CLOSED','4':'REVEAL','5':'RESULT'};\n  if (map[e.key]) go(map[e.key]);\n  else if (e.key==='ArrowRight') focusMove(1);\n  else if (e.key==='ArrowLeft') focusMove(-1);\n  else if (e.key==='Escape' || e.key==='0') focusMove(0);\n  else if (e.key===' ' && ST && ST.phase==='REVEAL' && ST.focus){ e.preventDefault(); revealAns[ST.focus]=!revealAns[ST.focus]; lastFocus=null; renderReveal(); }\n  else if (e.key==='r' && ST && ST.phase==='RESULT'){ playResult(); }\n  else if (e.key==='h'){ document.body.classList.toggle('showctl'); }\n  else if (e.key==='f'){ $('fs').onclick(); }\n});\n\n/* 효과: 눈 + 꽃가루 */\nvar cv=$('fx'), cx=cv.getContext('2d'), flakes=[], party=[];\nfunction rs(){ cv.width=innerWidth; cv.height=innerHeight; } rs(); addEventListener('resize',rs);\nfor(var i=0;i<90;i++) flakes.push({x:Math.random()*innerWidth,y:Math.random()*innerHeight,r:Math.random()*2.6+.8,s:Math.random()*.7+.25,d:Math.random()*7});\nfunction burst(n){ var cols=['#f2c35b','#ffe39a','#c8323a','#2fa36b','#ffffff']; for(var i=0;i<n;i++) party.push({x:innerWidth*(.2+Math.random()*.6),y:innerHeight*.45,vx:(Math.random()-.5)*22,vy:-Math.random()*22-6,c:cols[i%5],r:Math.random()*8+5,a:Math.random()*6,va:(Math.random()-.5)*.3,l:200}); }\n(function loop(){ cx.clearRect(0,0,cv.width,cv.height); cx.fillStyle='rgba(255,255,255,.75)';\n  flakes.forEach(function(f){ f.y+=f.s; f.d+=.01; f.x+=Math.sin(f.d)*.35; if(f.y>cv.height){f.y=-6;f.x=Math.random()*cv.width;} cx.beginPath(); cx.arc(f.x,f.y,f.r,0,7); cx.fill(); });\n  party=party.filter(function(p){return p.l-->0 && p.y<cv.height+40;});\n  party.forEach(function(p){ p.x+=p.vx; p.y+=p.vy; p.vy+=.45; p.vx*=.99; p.a+=p.va; cx.save(); cx.translate(p.x,p.y); cx.rotate(p.a); cx.fillStyle=p.c; cx.fillRect(-p.r/2,-p.r,p.r,p.r*2); cx.restore(); });\n  requestAnimationFrame(loop); })();\n</script>\n</body></html>\n";
var ADMIN_HTML = "<!DOCTYPE html>\n<html lang=\"ko\"><head><base target=\"_top\"><meta charset=\"utf-8\">\n<link rel=\"stylesheet\" href=\"https://cdn.jsdelivr.net/gh/orioncactus/pretendard@v1.3.9/dist/web/static/pretendard.min.css\">\n<style>\n:root{--bg:#f5f3ee;--ink:#14212f;--mute:#6b7a8a;--line:#dcd6ca;--gold:#c99a2e;--navy:#13263b;--red:#b93838;--green:#23885a}\n*{box-sizing:border-box;margin:0;padding:0}\nbody{background:var(--bg);color:var(--ink);font-family:Pretendard,sans-serif;font-size:15px}\n.wrap{max-width:1080px;margin:0 auto;padding:24px 18px 60px}\nh1{font-size:24px;font-weight:900}h1 span{color:var(--gold)}\n.sub{color:var(--mute);margin-top:4px}\n.card{background:#fff;border:1px solid var(--line);border-radius:16px;padding:20px;margin-top:18px}\n.card h2{font-size:17px;font-weight:800;margin-bottom:12px;display:flex;justify-content:space-between;align-items:center}\n.links{display:grid;gap:8px}\n.links div{display:flex;gap:10px;align-items:center}\n.links b{flex:0 0 86px;font-size:13px;color:var(--mute)}\n.links input{flex:1;font:13px monospace;padding:8px;border:1px solid var(--line);border-radius:8px;background:#faf9f6}\nbutton{font-family:inherit;font-weight:700;font-size:14px;padding:9px 14px;border-radius:10px;border:1px solid var(--line);background:#fff;cursor:pointer}\nbutton.pri{background:var(--navy);color:#fff;border-color:var(--navy)}\nbutton.dan{color:var(--red);border-color:#e7b9b9}\nbutton.on{background:var(--gold);color:#fff;border-color:var(--gold)}\n.phases{display:flex;flex-wrap:wrap;gap:8px}\n.stats{display:grid;grid-template-columns:repeat(4,1fr);gap:12px}\n.stat{background:#faf9f6;border-radius:12px;padding:14px}\n.stat b{display:block;font-size:28px;font-weight:900}\n.stat span{color:var(--mute);font-size:13px}\ntable{width:100%;border-collapse:collapse}\nth{font-size:12px;color:var(--mute);text-align:left;padding:6px 4px;border-bottom:1px solid var(--line)}\ntd{padding:4px;border-bottom:1px solid #eee8dc}\ntd input{width:100%;padding:7px;border:1px solid var(--line);border-radius:7px;font-family:inherit;font-size:14px}\ntd.c input{text-align:center}\n.tally td{padding:10px 6px;font-size:15px}\n.tally .bar{height:10px;border-radius:9px;background:var(--gold)}\n.row{display:flex;gap:8px;align-items:center;flex-wrap:wrap}\n.row input[type=number]{width:100px;padding:8px;border:1px solid var(--line);border-radius:8px;font-size:15px}\n.note{color:var(--mute);font-size:13px;margin-top:8px;line-height:1.5}\n#msg{position:fixed;top:14px;left:50%;transform:translateX(-50%);background:var(--navy);color:#fff;padding:10px 18px;border-radius:99px;display:none;z-index:9}\n.secret{filter:blur(6px);transition:filter .2s;cursor:pointer}.secret.show{filter:none}\n</style></head>\n<body><div class=\"wrap\">\n<h1>🎭 복면성탄가왕 <span>관리자</span></h1>\n<p class=\"sub\">이 페이지 주소에는 관리 키가 들어 있습니다. 총괄·무대감독·투표 담당 외에는 공유하지 마세요.</p>\n\n<div class=\"card\"><h2>바로가기</h2><div class=\"links\">\n  <div><b>투표(QR)</b><input id=\"l-vote\" readonly><button onclick=\"cp('l-vote')\">복사</button></div>\n  <div><b>메인 콘솔</b><input id=\"l-console\" readonly><button onclick=\"cp('l-console')\">복사</button><button onclick=\"open_('l-console')\">열기</button></div>\n  <div><b>카드 인쇄</b><input id=\"l-cards\" readonly><button onclick=\"open_('l-cards')\">열기</button></div>\n  <div><b>원본 시트</b><input id=\"l-sheet\" readonly><button onclick=\"open_('l-sheet')\">열기</button></div>\n</div></div>\n\n<div class=\"card\"><h2>진행 단계 <span class=\"note\" style=\"margin:0\">콘솔에서 1~5 키로도 바꿀 수 있습니다</span></h2>\n  <div class=\"phases\" id=\"phases\"></div>\n  <p class=\"note\">대기: 투표지 미리 작성 가능 · 투표 시작: 최종 확정 접수 · 마감: 접수 잠금 · 복면 공개: 추측 보드 · 결과 발표: 성탄가왕 발표</p>\n</div>\n\n<div class=\"card\"><h2>현황 <button onclick=\"load()\">새로고침</button></h2>\n  <div class=\"stats\">\n    <div class=\"stat\"><b id=\"s-issued\">0</b><span>발급한 투표번호</span></div>\n    <div class=\"stat\"><b id=\"s-voted\">0</b><span>유효표(확정)</span></div>\n    <div class=\"stat\"><b id=\"s-rate\">0%</b><span>참여율</span></div>\n    <div class=\"stat\"><b id=\"s-phase\">-</b><span>현재 단계</span></div>\n  </div>\n</div>\n\n<div class=\"card\"><h2>팀별 득표 (검산용·비공개) <button onclick=\"document.getElementById('tally').classList.toggle('show')\">보기/가리기</button></h2>\n  <div id=\"tally\" class=\"secret\"></div>\n  <p class=\"note\">무대에는 최다 득표팀(동률이면 공동)만 발표됩니다. 담당 2인이 유효표 합계와 팀별 합계를 교차 확인하세요. 같은 번호는 최초 1건만 집계됩니다.</p>\n</div>\n\n<div class=\"card\"><h2>경연팀 <button class=\"pri\" onclick=\"saveTeams()\">저장</button></h2>\n  <table><thead><tr><th style=\"width:56px\">팀</th><th style=\"width:130px\">코드명</th><th>곡</th><th>힌트(얼굴·사적 정보 제외)</th><th style=\"width:52px\">부</th><th style=\"width:150px\">정체(정답·비공개)</th><th style=\"width:44px\">사용</th><th style=\"width:36px\"></th></tr></thead><tbody id=\"teams\"></tbody></table>\n  <div class=\"row\" style=\"margin-top:10px\"><button onclick=\"addTeam()\">+ 팀 추가</button><span class=\"note\" style=\"margin:0\">정체는 콘솔 ‘복면 공개’에서 Space 키를 눌렀을 때만 표시되고, 맞힌 관객 수 계산에 쓰입니다. 여러 명이면 쉼표로 구분.</span></div>\n</div>\n\n<div class=\"card\"><h2>투표번호 발급</h2>\n  <div class=\"row\"><input type=\"number\" id=\"n\" value=\"300\" min=\"1\" max=\"1500\"><button class=\"pri\" onclick=\"gen()\">번호 추가 발급</button><button onclick=\"open_('l-cards')\">카드 인쇄 화면</button></div>\n  <p class=\"note\">무작위 5자리 일회용 번호입니다(헷갈리는 0·O·1·I·L 제외). 예상 관람 인원보다 넉넉히 발급하고, 입장 시 1인 1장 나눠 주세요. 카드의 QR을 찍으면 번호가 자동 입력됩니다.</p>\n</div>\n\n<div class=\"card\"><h2>제목</h2><div class=\"row\"><input id=\"title\" style=\"flex:1;padding:9px;border:1px solid var(--line);border-radius:8px;font-size:15px\"><button onclick=\"saveTitle()\">저장</button></div></div>\n\n<div class=\"card\"><h2>리허설 후 초기화</h2>\n  <div class=\"row\"><input id=\"rc\" placeholder=\"초기화 라고 입력\" style=\"padding:9px;border:1px solid var(--line);border-radius:8px\"><button class=\"dan\" onclick=\"reset()\">투표 기록 전체 삭제</button></div>\n  <p class=\"note\">모든 투표 기록을 지우고 사용된 번호를 다시 쓸 수 있게 되돌린 뒤 ‘대기’ 단계로 돌아갑니다. 리허설 직후에 사용하세요. 되돌릴 수 없습니다.</p>\n</div>\n</div>\n<div id=\"msg\"></div>\n<script>\nvar BOOT=__BOOT__, D=null;\nvar $=function(id){return document.getElementById(id);};\nfunction esc(s){ return String(s==null?'':s).replace(/[&<>\"']/g,function(c){return{'&':'&amp;','<':'&lt;','>':'&gt;','\"':'&quot;',\"'\":'&#39;'}[c];}); }\nfunction msg(t){ $('msg').textContent=t; $('msg').style.display='block'; clearTimeout(msg.t); msg.t=setTimeout(function(){$('msg').style.display='none';},2200); }\nfunction fail(e){ msg('오류: '+(e&&e.message||e)); }\nfunction cp(id){ $(id).select(); document.execCommand('copy'); msg('복사했습니다'); }\nfunction open_(id){ window.open($(id).value,'_blank'); }\n$('l-vote').value=BOOT.url; $('l-console').value=BOOT.url+'?page=console&key='+BOOT.key; $('l-cards').value=BOOT.url+'?page=cards&key='+BOOT.key;\nvar PH=[['READY','1 대기'],['OPEN','2 투표 시작'],['CLOSED','3 마감'],['REVEAL','4 복면 공개'],['RESULT','5 결과 발표']];\nfunction load(){ google.script.run.withSuccessHandler(function(d){ D=d; render(); }).withFailureHandler(fail).getAdminData(BOOT.key); }\nfunction render(){\n  $('l-sheet').value=D.sheetUrl; $('title').value=D.title;\n  $('phases').innerHTML=PH.map(function(p){ return '<button class=\"'+(D.phase===p[0]?'on':'')+'\" onclick=\"phase(\\''+p[0]+'\\')\">'+p[1]+'</button>'; }).join('');\n  $('s-issued').textContent=D.issued; $('s-voted').textContent=D.voted; $('s-rate').textContent=(D.issued?Math.round(D.voted/D.issued*100):0)+'%';\n  $('s-phase').textContent={READY:'대기',OPEN:'투표 중',CLOSED:'마감',REVEAL:'복면 공개',RESULT:'결과 발표'}[D.phase];\n  var max=1; D.teams.forEach(function(t){ max=Math.max(max, D.tally[t.code]||0); });\n  var sum=0; D.teams.forEach(function(t){ sum+=D.tally[t.code]||0; });\n  $('tally').innerHTML='<table class=\"tally\">'+D.teams.filter(function(t){return t.active;}).map(function(t){ var n=D.tally[t.code]||0;\n    return '<tr><td style=\"width:180px\"><b>'+esc(t.code)+'</b> '+esc(t.name)+'</td><td><div class=\"bar\" style=\"width:'+(n/max*100)+'%\"></div></td><td style=\"width:70px;text-align:right\"><b>'+n+'</b>표</td></tr>'; }).join('')+\n    '<tr><td><b>합계</b></td><td class=\"note\">유효표 '+D.voted+'표와 일치해야 합니다</td><td style=\"text-align:right\"><b>'+sum+'</b>표</td></tr></table>'+\n    '<p style=\"margin-top:8px\">현재 최다 득표: <b>'+(D.winners.map(function(w){return w.code+' '+esc(w.name);}).join(', ')||'-')+'</b></p>';\n  $('teams').innerHTML=D.teams.map(rowHtml).join('');\n}\nfunction rowHtml(t){ return '<tr><td class=\"c\"><input value=\"'+esc(t.code)+'\" maxlength=\"2\"></td><td><input value=\"'+esc(t.name)+'\"></td><td><input value=\"'+esc(t.song)+'\"></td><td><input value=\"'+esc(t.hint)+'\"></td><td class=\"c\"><input value=\"'+esc(t.part)+'\"></td><td><input value=\"'+esc(t.answer)+'\"></td><td class=\"c\"><input type=\"checkbox\" '+(t.active?'checked':'')+'></td><td><button onclick=\"this.closest(\\'tr\\').remove()\">✕</button></td></tr>'; }\nfunction addTeam(){ $('teams').insertAdjacentHTML('beforeend', rowHtml({code:'',name:'',song:'',hint:'',part:2,answer:'',active:true})); }\nfunction saveTeams(){\n  var rows=Array.prototype.map.call(document.querySelectorAll('#teams tr'), function(tr){ var i=tr.querySelectorAll('input');\n    return {code:i[0].value,name:i[1].value,song:i[2].value,hint:i[3].value,part:i[4].value,answer:i[5].value,active:i[6].checked}; });\n  google.script.run.withSuccessHandler(function(){ msg('팀 정보를 저장했습니다'); load(); }).withFailureHandler(fail).saveTeams(BOOT.key, rows);\n}\nfunction phase(p){ if(p==='RESULT'&&!confirm('결과를 발표할까요?'))return; google.script.run.withSuccessHandler(function(){ msg('단계 전환 완료'); load(); }).withFailureHandler(fail).setPhase(BOOT.key,p); }\nfunction gen(){ var n=$('n').value; google.script.run.withSuccessHandler(function(r){ msg(r.added+'개 발급 · 총 '+r.total+'개'); load(); }).withFailureHandler(fail).generateCodes(BOOT.key,n); }\nfunction saveTitle(){ google.script.run.withSuccessHandler(function(){ msg('저장했습니다'); }).withFailureHandler(fail).setTitle(BOOT.key,$('title').value); }\nfunction reset(){ if(!confirm('정말 모든 투표 기록을 삭제할까요?'))return; google.script.run.withSuccessHandler(function(){ msg('초기화 완료'); $('rc').value=''; load(); }).withFailureHandler(fail).resetVotes(BOOT.key,$('rc').value.trim()); }\nload(); setInterval(function(){ if(D && D.phase==='OPEN') load(); }, 10000);\n</script></body></html>\n";
var CARDS_HTML = "<!DOCTYPE html>\n<html lang=\"ko\"><head><base target=\"_top\"><meta charset=\"utf-8\">\n<link rel=\"stylesheet\" href=\"https://cdn.jsdelivr.net/gh/orioncactus/pretendard@v1.3.9/dist/web/static/pretendard.min.css\">\n<script src=\"https://cdn.jsdelivr.net/npm/qrcode-generator@1.4.4/qrcode.min.js\"></script>\n<style>\n*{box-sizing:border-box;margin:0;padding:0}\nbody{font-family:Pretendard,sans-serif;background:#eee;color:#13263b}\n.bar{position:sticky;top:0;background:#13263b;color:#fff;padding:12px 18px;display:flex;gap:12px;align-items:center;z-index:2}\n.bar button{font:inherit;font-weight:700;padding:8px 14px;border-radius:8px;border:0;cursor:pointer}\n.bar label{font-size:14px}\n.sheet{width:210mm;margin:12px auto;background:#fff;padding:8mm 7mm;display:grid;grid-template-columns:repeat(3,1fr);gap:0;page-break-after:always}\n.c{height:46mm;border:1px dashed #b9b2a3;padding:3.5mm;display:flex;gap:3mm;align-items:center;position:relative;overflow:hidden}\n.c::before{content:\"\";position:absolute;right:-8mm;top:-8mm;width:22mm;height:22mm;border-radius:50%;background:#f7e7bd}\n.c .qr{flex:0 0 27mm;height:27mm;position:relative}.c .qr svg{width:100%;height:100%;display:block}\n.c .t{position:relative}\n.c .k{font-size:8pt;font-weight:800;color:#a07818;letter-spacing:.5px}\n.c .h{font-size:10.5pt;font-weight:900;line-height:1.25;margin-top:1mm}\n.c .code{font-size:19pt;font-weight:900;letter-spacing:2px;margin-top:2mm;font-family:Pretendard,monospace}\n.c .s{font-size:7pt;color:#5b6876;margin-top:1mm;line-height:1.35}\n@media print{body{background:#fff}.bar{display:none}.sheet{margin:0;box-shadow:none}@page{size:A4;margin:0}}\n</style></head><body>\n<div class=\"bar\"><b>🎭 투표번호 카드</b><label><input type=\"checkbox\" id=\"unused\" checked> 아직 안 쓴 번호만</label><button onclick=\"load()\">다시 불러오기</button><button onclick=\"print()\" style=\"background:#f2c35b\">인쇄</button><span id=\"info\"></span></div>\n<div id=\"out\"></div>\n<script>\nvar BOOT=__BOOT__;\nfunction card(c){\n  var q=qrcode(0,'M'); q.addData(BOOT.url+'?code='+c); q.make();\n  return '<div class=\"c\"><div class=\"qr\">'+q.createSvgTag({cellSize:2,margin:0,scalable:true})+'</div><div class=\"t\"><div class=\"k\">2026 창신교회 복면성탄가왕</div><div class=\"h\">관객 투표 카드</div><div class=\"code\">'+c+'</div><div class=\"s\">QR을 찍거나 화면 QR 접속 후<br>번호 입력 · 1인 1표 · 1회만 사용</div></div></div>';\n}\nfunction load(){\n  document.getElementById('info').textContent='불러오는 중…';\n  google.script.run.withSuccessHandler(function(codes){\n    var html='', per=18;\n    for(var i=0;i<codes.length;i+=per) html+='<div class=\"sheet\">'+codes.slice(i,i+per).map(card).join('')+'</div>';\n    document.getElementById('out').innerHTML=html;\n    document.getElementById('info').textContent=codes.length+'장 · A4 '+Math.ceil(codes.length/per)+'쪽';\n  }).getCodes(BOOT.key, document.getElementById('unused').checked);\n}\nload();\n</script></body></html>\n";
