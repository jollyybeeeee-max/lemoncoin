/**
 * 레몬코인 출석 도장 · 오늘의 퀴즈 서버
 * '레몬코인 홈페이지 데이터' 구글 시트 > 확장 프로그램 > Apps Script 에 그대로 붙여 넣고
 * 웹 앱(액세스: 모든 사용자)으로 배포하세요.
 *
 * 시트 탭 (없으면 자동으로 만들어져요)
 *  - stamps  : 출석 도장 기록 (날짜, 이름, 골드, 시각)
 *  - quiz    : 퀴즈 문제 은행 (문제, 보기1~4, 정답 번호 1~4, 해설)
 *  - answers : 퀴즈 응답 기록
 */
const TZ = 'Asia/Seoul';

function ymd_(d) { return Number(Utilities.formatDate(d || new Date(), TZ, 'yyyyMMdd')); }
function dayNum_() { return Math.floor((Date.now() + 9 * 3600000) / 86400000); }
function monday_() {
  const now = new Date();
  const dow = Number(Utilities.formatDate(now, TZ, 'u')); // 1=월 … 7=일
  return ymd_(new Date(now.getTime() - (dow - 1) * 86400000));
}
function tab_(name, head) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.appendRow(head); s.setFrozenRows(1); }
  return s;
}
function rows_(s, cols) { const n = s.getLastRow(); return n < 2 ? [] : s.getRange(2, 1, n - 1, cols).getValues(); }
function members_() {
  try { return JSON.parse(SpreadsheetApp.getActive().getSheetByName('public').getRange('A1').getValue()).members.map(m => m.n); }
  catch (e) { return []; }
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doGet(e) {
  const p = (e && e.parameter) || {};
  const a = p.a || 'state';
  const name = String(p.name || '').trim();
  const valid = name && members_().indexOf(name) >= 0;
  const lock = LockService.getScriptLock();
  try {
    if ((a === 'stamp' || a === 'answer' || a === 'retry' || a === 'sanswer' || a === 'sretry') && !valid) return out_({ ok: false, err: 'name' });
    if (a === 'stamp') { lock.waitLock(10000); stamp_(name, false); }
    let res = null;
    if (a === 'answer') { lock.waitLock(10000); res = answer_(name, Number(p.qi || 0), Number(p.choice)); } // 'c'는 구글 예약어라 choice 사용
    if (a === 'retry') { lock.waitLock(10000); res = retry_(name); }
    if (a === 'sanswer') { lock.waitLock(10000); res = sAnswer_(name, Number(p.qi || 0), Number(p.choice)); }
    if (a === 'sretry') { lock.waitLock(10000); res = sRetry_(name); }
    return out_(Object.assign({ ok: true }, state_(valid ? name : null), res ? { result: res } : {}));
  } catch (err) {
    return out_({ ok: false, err: String(err) });
  } finally { try { lock.releaseLock(); } catch (e2) {} }
}

/* ---------- 출석 도장 ---------- */
function stampTab_() { return tab_('stamps', ['날짜', '이름', '골드', '시각']); }
function stamp_(name, gold) {
  const s = stampTab_(), t = ymd_(), rows = rows_(s, 3);
  for (let i = 0; i < rows.length; i++) {
    if (Number(rows[i][0]) === t && rows[i][1] === name) {
      if (gold && !rows[i][2]) s.getRange(i + 2, 3).setValue(1);
      return;
    }
  }
  s.appendRow([t, name, gold ? 1 : 0, new Date()]);
}
function state_(name) {
  const mon = monday_();
  const stamps = name ? rows_(stampTab_(), 3)
    .filter(r => r[1] === name && Number(r[0]) >= mon)
    .map(r => ({ d: Number(r[0]), g: !!r[2] })) : [];
  let sq = null; try { sq = sqState_(name); } catch (e) { sq = null; }
  return { today: ymd_(), monday: mon, stamps: stamps, quiz: quizState_(name), sq: sq };
}

/* ---------- 이번 주 퀴즈 (매주 화요일 오픈 · 그 주 학습 내용 3문제) ---------- */
// quiz 탭 H열 '주차(월요일 날짜)'에 그 주 월요일 날짜를 적으면 (예: 2026-11-23)
// 그 주에 해당 문제들 중 3문제가 랜덤으로 나와요. 그 주 문제가 없으면 퀴즈도 쉬어요.
// 문제 수는 시트 'settings' 탭 B2칸에서 읽어요 (비어 있으면 3문제). 스크립트를 다시 배포하지 않아도 바뀌어요.
function quizCount_() {
  try {
    const s = SpreadsheetApp.getActive().getSheetByName('settings');
    const v = Math.floor(Number(s && s.getRange('B2').getValue()));
    return v >= 1 && v <= 10 ? v : 3;
  } catch (e) { return 3; }
}
const QUIZ_OPEN_DOW = 2; // 1=월 2=화 … 화요일부터 일요일까지 열려요
function rnd_(n) { let x = (n * 2654435761) % 4294967296; x = (x ^ (x >>> 15)) * 2246822519 % 4294967296; return (x ^ (x >>> 13)) >>> 0; }
function weekOf_(v) {
  if (v && typeof v.getTime === 'function') return ymd_(v); // 날짜 칸으로 저장된 경우
  const m = String(v || '').match(/(\d{4})\D*(\d{1,2})\D*(\d{1,2})/);
  return m ? Number(m[1]) * 10000 + Number(m[2]) * 100 + Number(m[3]) : 0;
}
function bank_() {
  const s = tab_('quiz', ['문제', '보기1', '보기2', '보기3', '보기4', '정답(1~4)', '해설', '주차(월요일 날짜)', '필수(O)']);
  if (s.getLastColumn() < 8 || !s.getRange(1, 8).getValue()) s.getRange(1, 8).setValue('주차(월요일 날짜)');
  if (s.getLastColumn() < 9 || !s.getRange(1, 9).getValue()) s.getRange(1, 9).setValue('필수(O)');
  return rows_(s, 9).map((r, i) => ({
    row: i + 2, q: String(r[0]).trim(),
    opts: [r[1], r[2], r[3], r[4]].map(String).map(x => x.trim()).filter(Boolean),
    ans: Number(r[5]), ex: String(r[6] || '').trim(), wk: weekOf_(r[7]),
    must: /^(o|y|1|필수|true|✓|v)$/i.test(String(r[8] || '').trim()),
    tag: (r[7] && typeof r[7].getTime === 'function') ? '' : String(r[7] || '').trim()
  })).filter(x => x.q && x.opts.length >= 2 && x.ans >= 1 && x.ans <= x.opts.length);
}
function weekBank_() {
  if (Number(Utilities.formatDate(new Date(), TZ, 'u')) < QUIZ_OPEN_DOW) return null; // 월요일은 쉬고 화요일에 열려요
  const mon = monday_();
  const b = bank_().filter(x => x.wk === mon);
  return b.length ? b : null;
}
// 사람마다 그 주 문제 은행에서 랜덤으로 3문제 (한 주 동안은 같은 사람에게 같은 3문제)
function todayQuiz_(name) {
  const b = weekBank_();
  if (!b) return null;
  const mon = monday_();
  const order = b.map((x, i) => i);
  let seed = mon % 2147483648;
  const key = String(name || '');
  for (let i = 0; i < key.length; i++) seed = (seed * 31 + key.charCodeAt(i)) % 2147483648;
  for (let i = order.length - 1; i > 0; i--) {
    seed = (seed * 1103515245 + 12345) % 2147483648;
    const j = seed % (i + 1); const t = order[i]; order[i] = order[j]; order[j] = t;
  }
  // I열 '필수(O)'에 O가 있는 문제는 모든 사람에게 꼭 나오고, 나머지 칸을 랜덤 문제로 채워요
  // 이미 푼 문제는 그 사람 세트에 그대로 남겨요 (주 중간에 필수 문제를 넣어도 다 푼 사람은 안 바뀌어요)
  const done = {};
  if (key) rows_(answerTab_(), 3).forEach(r => { if (Number(r[0]) >= mon && r[1] === key) done[Number(r[2])] = 1; });
  // 어떤 문제가 나올지는 사람마다 랜덤, 나오는 순서도 랜덤(필수 문제도 섞여서 나와요). 답을 해도 순서는 그대로예요
  const base = order.filter(i => b[i].must).concat(order.filter(i => !b[i].must));
  const pos = {}; order.forEach((i, k) => { pos[i] = k; });
  const had = base.filter(i => done[b[i].row]);
  const must = base.filter(i => b[i].must && !done[b[i].row]), rest = base.filter(i => !b[i].must && !done[b[i].row]);
  const n = Math.min(quizCount_(), b.length);
  const pick = had.length >= n ? had : had.concat(must).concat(rest).slice(0, Math.max(n, had.length + must.length));
  return pick.sort((x, y) => pos[x] - pos[y]).map(i => b[i]);
}
// 보기 순서도 사람마다·문제마다 랜덤 (한 주 동안 같은 사람에겐 같은 순서) · p[화면 순서] = 원래 순서(0부터)
function wPerm_(q, name, mon, att) { return sOrder_(q.opts.length, name, 'week' + mon + (att > 1 ? '#' + att : ''), q.row); }
function answerTab_() {
  const s = tab_('answers', ['날짜', '이름', '문제 행', '고른 답', '정답 여부', '시각', '시도']);
  if (s.getLastColumn() < 7 || !s.getRange(1, 7).getValue()) s.getRange(1, 7).setValue('시도');
  return s;
}
/* 재도전: 정답이 (문제 수 − 2)개 이하면 다시 풀 수 있어요 (5문제면 3개 이하).
 * 코인(골드 도장)은 첫 도전 만점만. 다시 풀 때는 문제·보기 순서가 새로 섞여요.
 * answers G열 '시도'(비어 있으면 1), C열 'start'는 재도전 시작 표시 */
const RETRY_GAP = 2;
function wMine_(rows, name, mon) { // 이번 주 내 기록: 현재 시도 번호와 그 시도의 답
  const mine = rows.filter(r => Number(r[0]) >= mon && r[1] === name);
  let att = 1; mine.forEach(r => { att = Math.max(att, Number(r[6]) || 1); });
  const ans = {}; mine.forEach(r => { if ((Number(r[6]) || 1) === att && String(r[2]) !== 'start') ans[Number(r[2])] = r; });
  return { att: att, ans: ans };
}
function wOrd_(n, name, mon, att) { if (att <= 1) { const o = []; for (let i = 0; i < n; i++) o.push(i); return o; } return sOrder_(n, name, 'wk' + mon, att); }
function quizState_(name) {
  const qs = todayQuiz_(name);
  if (!qs) return null;
  const mon = monday_(), rowsSet = qs.map(q => q.row), weekRows = weekBank_().map(q => q.row);
  const all = rows_(answerTab_(), 7);
  const today = all.filter(r => Number(r[0]) >= mon && weekRows.indexOf(Number(r[2])) >= 0 && (Number(r[6]) || 1) === 1); // 통계는 첫 도전 기준
  const people = {};
  today.forEach(r => { const p = people[r[1]] || (people[r[1]] = { n: 0, ok: 0 }); p.n++; if (Number(r[4]) > 0) p.ok++; });
  const fin = Object.keys(people).filter(k => people[k].n >= qs.length);
  const stats = { n: fin.length, perfect: fin.filter(k => people[k].ok >= qs.length).length };
  const m = name ? wMine_(all, name, mon) : { att: 1, ans: {} };
  const ord = name ? wOrd_(qs.length, name, mon, m.att) : qs.map((x, i) => i);
  const out = {
    id: mon + '-' + rowsSet.join('-'), stats: stats, attempt: m.att,
    qs: ord.map(i => {
      const q = qs[i], mine = m.ans[q.row];
      const pm = name ? wPerm_(q, name, mon, m.att) : q.opts.map((x, j) => j);
      const o = { q: q.q, opts: pm.map(j => q.opts[j]) };
      if (mine) o.done = { c: pm.indexOf(Number(mine[3]) - 1) + 1, ok: Number(mine[4]) > 0, ans: pm.indexOf(q.ans - 1) + 1, ex: q.ex };
      return o;
    })
  };
  if (name && people[name] && people[name].n >= qs.length) out.first = people[name].ok; // 첫 도전 점수
  const curOk = out.qs.filter(o => o.done && o.done.ok).length, curFin = out.qs.every(o => o.done);
  out.canRetry = !!name && curFin && curOk <= qs.length - RETRY_GAP;
  return out;
}
function answer_(name, qi, c) {
  const qs = todayQuiz_(name);
  if (!qs || !qs[qi]) return { err: 'noquiz' };
  const t = ymd_(), s = answerTab_(), mon = monday_();
  const m = wMine_(rows_(s, 7), name, mon), ord = wOrd_(qs.length, name, mon, m.att);
  const q = qs[ord[qi]]; if (!q) return { err: 'noquiz' };
  if (m.ans[q.row]) return { already: true };
  if (!(c >= 1 && c <= q.opts.length)) return { err: 'choice' };
  c = wPerm_(q, name, mon, m.att)[c - 1] + 1; // 화면 번호 → 시트 원래 번호로 기록
  const ok = c === q.ans;
  s.appendRow([t, name, q.row, c, ok ? 1 : 0, new Date(), m.att]);
  const rowsSet = qs.map(x => x.row);
  const mine = Object.keys(m.ans).map(k => m.ans[k]).filter(r => rowsSet.indexOf(Number(r[2])) >= 0).concat([[t, name, q.row, c, ok ? 1 : 0]]);
  const allOk = m.att === 1 && mine.length >= qs.length && mine.every(r => Number(r[4]) > 0);
  stamp_(name, allOk); // 퀴즈를 풀면 출석 도장, 첫 도전에 모두 맞히면 골드 도장(코인)
  return { ok: ok };
}
function retry_(name) {
  const qs = todayQuiz_(name); if (!qs) return { err: 'noquiz' };
  const s = answerTab_(), mon = monday_(), m = wMine_(rows_(s, 7), name, mon);
  const rowsSet = qs.map(x => x.row), done = rowsSet.filter(r => m.ans[r]);
  if (done.length < qs.length) return { err: 'unfinished' };
  const ok = done.filter(r => Number(m.ans[r][4]) > 0).length;
  if (ok > qs.length - RETRY_GAP) return { err: 'noretry' };
  s.appendRow([ymd_(), name, 'start', '', '', new Date(), m.att + 1]);
  return { retry: m.att + 1 };
}

/* ---------- 특별 퀴즈 (예: 알리페이) ----------
 * settings 탭에 '특별 퀴즈 이름 / 특별 퀴즈 시작 / 특별 퀴즈 끝'을 적으면 그 기간에만 열려요.
 * quiz 탭 H열(주차)에 특별 퀴즈 이름을 적은 문제가 모두 나와요. 순서는 사람·시도마다 섞여요.
 * 다 풀고 나면 다시 풀 수 있어요(재도전). 기록은 sanswers 탭에 남아요. */
function setting_(label) {
  const s = SpreadsheetApp.getActive().getSheetByName('settings');
  if (!s || s.getLastRow() < 1) return '';
  const v = s.getRange(1, 1, s.getLastRow(), 2).getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]).trim() === label) return v[i][1];
  return '';
}
function sqConf_() {
  const key = String(setting_('특별 퀴즈 이름') || '').trim();
  if (!key) return null;
  const st = weekOf_(setting_('특별 퀴즈 시작')), en = weekOf_(setting_('특별 퀴즈 끝')), t = ymd_();
  if (!st || !en || t < st || t > en) return null;
  const qs = bank_().filter(x => x.tag === key);
  return qs.length ? { key: key, start: st, end: en, bank: qs } : null;
}
function sAnswerTab_() { return tab_('sanswers', ['날짜', '이름', '퀴즈', '시도', '문제 행', '고른 답', '정답 여부', '시각']); }
function sRows_(key) { return rows_(sAnswerTab_(), 7).filter(r => String(r[2]) === key); }
function sOrder_(n, name, key, att) {
  let seed = 7;
  const k = name + '|' + key + '|' + att;
  for (let i = 0; i < k.length; i++) seed = (seed * 31 + k.charCodeAt(i)) % 2147483648;
  const o = []; for (let i = 0; i < n; i++) o.push(i);
  for (let i = n - 1; i > 0; i--) { seed = (seed * 1103515245 + 12345) % 2147483648; const j = seed % (i + 1); const t = o[i]; o[i] = o[j]; o[j] = t; }
  return o;
}
function sPerm_(q, name, key, att) { // 보기 순서: 사람·시도·문제마다 다르게 · p[화면 순서] = 원래 순서(0부터)
  return sOrder_(q.opts.length, name, key, att + '|' + q.row);
}
function sMine_(rows, name) {
  const mine = rows.filter(r => r[1] === name);
  let att = 1; mine.forEach(r => { att = Math.max(att, Number(r[3]) || 1); });
  const ans = {}; mine.forEach(r => { if (Number(r[3]) === att && String(r[4]) !== 'start') ans[Number(r[4])] = r; });
  return { mine: mine, att: att, ans: ans };
}
function sScores_(rows, n) { // 이름별 완료한 시도의 최고 점수
  const per = {};
  rows.forEach(r => { if (String(r[4]) === 'start') return; const k = r[1] + '#' + r[3]; const o = per[k] || (per[k] = { name: r[1], n: 0, ok: 0 }); o.n++; if (Number(r[6]) > 0) o.ok++; });
  const best = {};
  Object.keys(per).forEach(k => { const o = per[k]; if (o.n >= n) best[o.name] = Math.max(best[o.name] == null ? -1 : best[o.name], o.ok); });
  return best;
}
function sqState_(name) {
  const cf = sqConf_(); if (!cf) return null;
  const rows = sRows_(cf.key), n = cf.bank.length, best = sScores_(rows, n);
  const names = Object.keys(best);
  const out = { key: cf.key, end: cf.end, n: n, stats: { n: names.length, perfect: names.filter(k => best[k] >= n).length } };
  if (!name) { out.qs = cf.bank.map(q => ({ q: q.q, opts: q.opts })); return out; }
  const m = sMine_(rows, name), ord = sOrder_(n, name, cf.key, m.att);
  out.attempt = m.att; out.best = best[name] == null ? null : best[name];
  out.qs = ord.map(i => { const q = cf.bank[i], r = m.ans[q.row], pm = sPerm_(q, name, cf.key, m.att);
    const o = { q: q.q, opts: pm.map(j => q.opts[j]) };
    if (r) o.done = { c: pm.indexOf(Number(r[5]) - 1) + 1, ok: Number(r[6]) > 0, ans: pm.indexOf(q.ans - 1) + 1, ex: q.ex }; return o; });
  return out;
}
function sAnswer_(name, qi, c) {
  const cf = sqConf_(); if (!cf) return { err: 'closed' };
  const rows = sRows_(cf.key), m = sMine_(rows, name), ord = sOrder_(cf.bank.length, name, cf.key, m.att);
  const q = cf.bank[ord[qi]]; if (!q) return { err: 'noquiz' };
  if (m.ans[q.row]) return { already: true };
  if (!(c >= 1 && c <= q.opts.length)) return { err: 'choice' };
  c = sPerm_(q, name, cf.key, m.att)[c - 1] + 1; // 화면 번호 → 시트 원래 번호로 기록
  const ok = c === q.ans;
  sAnswerTab_().appendRow([ymd_(), name, cf.key, m.att, q.row, c, ok ? 1 : 0, new Date()]);
  return { ok: ok };
}
function sRetry_(name) {
  const cf = sqConf_(); if (!cf) return { err: 'closed' };
  const m = sMine_(sRows_(cf.key), name);
  if (Object.keys(m.ans).length < cf.bank.length) return { err: 'unfinished' };
  sAnswerTab_().appendRow([ymd_(), name, cf.key, m.att + 1, 'start', '', '', new Date()]);
  return { retry: m.att + 1 };
}
