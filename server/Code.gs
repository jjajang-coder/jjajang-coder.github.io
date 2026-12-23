/**
 * PNB PLUS 교육 접수 서버 (Google Apps Script)
 * 구글 시트에 붙여 쓰는 코드예요. 설치 순서는 안내서를 보세요.
 *  - setup      : 처음 한 번 실행. 시트와 관리자 암호 2개를 만들어요.
 *  - showCodes  : 관리자 암호를 다시 보여줘요. (실행 로그)
 *  - resetCodes : 관리자 암호를 새로 만들어요. 예전 암호는 바로 막혀요.
 *  - mailOn / mailOff : 새 접수 요약 메일(하루 한 번)을 켜고 꺼요.
 * 암호와 개인정보는 이 코드에 적지 마세요.
 */
const MAIL_TO = '';            // 요약 메일을 받을 주소. 비워 두면 안 보내요.
const VER = '1.0.1';
const TZ = 'Asia/Seoul';
const SH = { app: '접수', cancel: '취소', log: '기록', cfg: '설정(수정금지)' };
const COLS = ['접수번호', '접수일시', '교육', '차수', '이름', '연락처', '이메일', '비밀번호', '본인 학교', '선발 학교', '비고',
  '추가 교육', '교육비', '추가 금액', '합계', '입금 상태', '접수 상태', '변경 이력', '동의 일시', '교육ID', '차수ID', '추가ID', '이력'];
const C = { id: 0, at: 1, cname: 2, label: 3, name: 4, tel: 5, email: 6, pw: 7, school: 8, sel: 9, memo: 10, addn: 11, fee: 12, amt: 13,
  sum: 14, paid: 15, st: 16, histt: 17, agree: 18, course: 19, sess: 20, add: 21, hist: 22 };
const NUM = [C.fee, C.amt, C.sum];

/* ===== 설치와 관리 (편집기에서 직접 실행) ===== */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('구글 시트의 "확장 프로그램 > Apps Script"에서 열어 실행해 주세요.');
  prop_().setProperty('SS_ID', ss.getId());
  ss.setSpreadsheetTimeZone(TZ);
  [SH.app, SH.cancel].forEach(function (n) {
    const extra = n === SH.cancel ? ['취소 일시', '취소한 사람', '환불'] : [];
    const s = sheet_(ss, n, COLS.concat(extra));
    s.hideColumns(C.course + 1, 4);
  });
  sheet_(ss, SH.log, ['일시', '누가', '한 일', '대상']);
  const cs = ss.getSheetByName(SH.cfg) || ss.insertSheet(SH.cfg);
  cs.hideSheet();
  if (!prop_().getProperty('REV')) writeCfg_({ courses: [seedCourse_()], closed: {} }, 1);
  if (!prop_().getProperty('CODE_OWNER')) makeCodes_();
  showCodes();
}
function showCodes() {
  Logger.log('제작자 암호  : ' + prop_().getProperty('CODE_OWNER'));
  Logger.log('대표님 암호  : ' + prop_().getProperty('CODE_PARTNER'));
  Logger.log('암호는 필요한 사람에게만 알려 주세요.');
}
function resetCodes() { makeCodes_(); showCodes(); }
function mailOn() {
  if (!MAIL_TO) throw new Error('코드 맨 위 MAIL_TO에 받을 주소를 먼저 적어 주세요.');
  mailOff();
  prop_().setProperty('MAIL_SEQ', prop_().getProperty('SEQ') || '0');
  ScriptApp.newTrigger('dailyMail').timeBased().atHour(18).everyDays(1).inTimezone(TZ).create();
  Logger.log('매일 저녁 6시쯤 새 접수가 있을 때만 메일을 보내요.');
}
function mailOff() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'dailyMail') ScriptApp.deleteTrigger(t); });
}
function dailyMail() {
  if (!MAIL_TO) return;
  const last = +(prop_().getProperty('MAIL_SEQ') || 0), seq = +(prop_().getProperty('SEQ') || 0);
  const n = {}; let k = 0;
  rows_().forEach(function (a) { if (+a.id.slice(2) > last) { const x = a.cname + ' / ' + a.label; n[x] = (n[x] || 0) + 1; k++; } });
  if (k) MailApp.sendEmail(MAIL_TO, '[PNB PLUS] 새 접수 ' + k + '건',
    Object.keys(n).map(function (x) { return x + ' : ' + n[x] + '건'; }).join('\n') + '\n\n자세한 내용은 앱의 관리자 화면에서 확인해 주세요.');
  prop_().setProperty('MAIL_SEQ', String(seq));
}

/* ===== 앱에서 오는 요청 ===== */
function doGet() { return out_({ ok: true, app: 'PNB PLUS 접수 서버', ver: VER, msg: '연결 정상' }); }
function doPost(e) {
  try {
    const raw = e && e.postData && e.postData.contents || '';
    if (raw.length > 300000) return out_(no_('보낸 내용이 너무 커요.'));
    const q = JSON.parse(raw), f = ACT[q.act];
    if (!Object.prototype.hasOwnProperty.call(ACT, q.act)) return out_(no_('알 수 없는 요청이에요.'));
    return out_(f(q));
  } catch (err) {
    console.error(err && err.stack || err);
    return out_({ ok: false, code: 'server', msg: '서버에서 문제가 생겼어요. 잠시 뒤에 다시 시도해 주세요.' });
  }
}
const ACT = {
  config: function () { // 30초 동안은 시트를 다시 읽지 않아요 (신청할 때는 항상 새로 확인)
    const ca = CacheService.getScriptCache(), t = ca.get('PUB');
    if (t) return JSON.parse(t);
    const o = pub_(readCfg_(), rows_());
    try { ca.put('PUB', JSON.stringify(o), 30); } catch (e) { /* 너무 크면 저장하지 않음 */ }
    return o;
  },
  apply: function (q) { return lock_(function () { return apply_(q); }); },
  login: function (q) {
    const a = auth_(q); if (!a.ok) return a;
    return Object.assign(pub_(readCfg_(), a.all), { apps: a.mine.map(view_) });
  },
  change: function (q) { return lock_(function () { return change_(q); }); },
  cancel: function (q) {
    return lock_(function () {
      const a = auth_(q); if (!a.ok) return a;
      const x = a.mine.filter(function (y) { return y.id === q.id; })[0]; if (!x) return no_('신청 내역을 찾지 못했어요.');
      if (begun_(x)) return no_(BEGUN);
      drop_(x, '학생');
      return mine_(q);
    });
  },
  admin: function (q) { const w = who_(q); return w ? adm_(w) : bad_(); },
  saveCfg: function (q) { const w = who_(q); return w ? lock_(function () { return saveCfg_(q, w); }) : bad_(); },
  setApp: function (q) {
    const w = who_(q); if (!w) return bad_();
    return lock_(function () {
      const a = find_(q.id); if (!a) return no_('접수를 찾지 못했어요. 새로고침해 주세요.');
      if (q.k === 'paid') { a.paid = !!q.v; cell_(a, C.paid, a.paid ? '입금확인' : '미확인'); log_(w, a.paid ? '입금확인' : '입금확인 해제', a.id); }
      else if (q.k === 'st') { a.st = q.v === '승인 대기' ? '승인 대기' : '확정'; cell_(a, C.st, a.st); log_(w, a.st, a.id); }
      else return no_('바꿀 수 없는 항목이에요.');
      return { ok: true };
    });
  },
  refund: function (q) {
    const w = who_(q); if (!w) return bad_();
    return lock_(function () {
      const s = sh_(SH.cancel), a = cancels_().filter(function (x) { return x.id === q.id; })[0]; if (!a || !a.refund) return no_('취소 내역을 찾지 못했어요.');
      s.getRange(a.row, COLS.length + 3).setNumberFormat('@').setValue(q.v ? '처리 완료' : '확인 필요');
      log_(w, q.v ? '환불 처리 완료' : '환불 처리 되돌림', a.id);
      return { ok: true };
    });
  },
  admCancel: function (q) {
    const w = who_(q); if (!w) return bad_();
    return lock_(function () { const a = find_(q.id); if (!a) return no_('접수를 찾지 못했어요. 새로고침해 주세요.'); drop_(a, w); return adm_(w); });
  }
};

const BEGUN = '교육이 시작된 뒤에는 직접 바꾸거나 취소할 수 없어요. 운영자에게 문의해 주세요.';
function begun_(a) { const d = (a.label.match(/\d{4}-\d\d-\d\d/) || [''])[0]; return !!d && d <= now_().slice(0, 10); }

function apply_(q) {
  const cfg = readCfg_(), all = rows_();
  const c = cfg.courses.filter(function (x) { return x.id === q.course; })[0];
  if (!c || c.on === false || c.mode === 'info') return no_('지금은 신청을 받지 않는 교육이에요.');
  if (!c.org || !c.keep) return no_('아직 신청 준비 중인 교육이에요.');
  const s = c.sessions.filter(function (x) { return x.id === +q.sess; })[0];
  if (!s) return no_('차수를 다시 선택해 주세요.', 'full');
  const f = c.fields || {}, on = function (k) { return f[k] !== false; };
  const tel = dig_(q.tel), pw = String(q.pw || ''), name = txt_(q.name, 40);
  const email = on('email') ? txt_(q.email, 100) : '', school = on('school') ? txt_(q.school, 60) : '', sel = on('sel') ? txt_(q.sel, 60) : '';
  if (!name) return no_('이름을 입력해 주세요.');
  if (!/^010\d{8}$/.test(tel)) return no_('휴대폰 번호 11자리를 확인해 주세요. (010으로 시작)');
  if (!/^\d{4}$/.test(pw)) return no_('비밀번호는 숫자 4자리로 입력해 주세요.');
  if (on('email') && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return no_('이메일 형식을 확인해 주세요.');
  if (on('school') && !school) return no_('본인 소속 학교를 입력해 주세요.');
  if (q.age !== true) return no_('만 14세 이상만 직접 신청할 수 있어요. 만 14세 미만은 운영자에게 문의해 주세요.');
  if (q.agree !== true) return no_('개인정보 수집·이용에 동의해 주세요.');
  if (all.some(function (a) { return a.course === c.id && dig_(a.tel) === tel; })) return no_('이미 신청된 연락처예요. "내 신청"에서 로그인하면 차수를 바꾸거나 취소할 수 있어요.', 'dup');
  const rq = c.req && cfg.courses.filter(function (x) { return x.id === c.req; })[0];
  if (c.req && !rq) return no_('지금은 신청을 받을 수 없어요. 운영자에게 문의해 주세요.');
  if (rq && !all.some(function (a) { return a.course === rq.id && dig_(a.tel) === tel; })) return no_('이 교육은 "' + rq.name + '" 신청자만 신청할 수 있어요. 그 교육에 신청한 연락처로 입력해 주세요.');
  if (shut_(cfg, s, all)) return Object.assign(pub_(cfg, all), no_('방금 마감된 차수예요. 다른 차수를 선택해 주세요.', 'full'));
  const adds = c.add && c.add.on ? (c.addons || []).filter(function (x) { return x.on !== false && (q.add || []).indexOf(x.id) >= 0; }) : [];
  const amt = adds.reduce(function (m, x) { return m + (+x.price || 0); }, 0), fee = c.payOn === false ? 0 : +(c.pay && c.pay.fee) || 0;
  const seq = +(prop_().getProperty('SEQ') || 0) + 1, t = now_();
  prop_().setProperty('SEQ', String(seq));
  const a = { id: 'A-' + ('00' + seq).slice(-Math.max(3, String(seq).length)), at: t, cname: c.name, label: s.label + ' ' + s.date, name: name, tel: fmtTel_(tel), email: email, pw: pw,
    school: school, sel: sel, memo: on('memo') ? txt_(q.memo, 200) : '', addn: adds.map(function (x) { return x.name; }).join(', '), fee: fee, amt: amt, sum: fee + amt,
    paid: '미확인', st: c.mode === 'approve' ? '승인 대기' : '확정', histt: '', agree: t, course: c.id, sess: s.id, add: adds.map(function (x) { return x.id; }).join(','), hist: '[]' };
  const sh = sh_(SH.app);
  put_(sh, sh.getLastRow() + 1, Object.keys(C).map(function (k) { return a[k]; }));
  SpreadsheetApp.flush();
  const r = rows_();
  return Object.assign(pub_(cfg, r), { id: a.id, apps: r.filter(function (x) { return dig_(x.tel) === tel && x.pw === pw; }).map(view_) });
}
function change_(q) {
  const a = auth_(q); if (!a.ok) return a;
  const x = a.mine.filter(function (y) { return y.id === q.id; })[0]; if (!x) return no_('신청 내역을 찾지 못했어요.');
  if (begun_(x)) return no_(BEGUN);
  const cfg = readCfg_(), c = cfg.courses.filter(function (y) { return y.id === x.course; })[0];
  const s = c && c.sessions.filter(function (y) { return y.id === +q.sess; })[0];
  if (!s || s.id === x.sess) return no_('변경할 차수를 다시 선택해 주세요.');
  if (shut_(cfg, s, a.all)) return no_('이 차수는 마감됐어요.', 'full');
  const to = s.label + ' ' + s.date, h = x.hist.concat([{ at: now_(), from: x.label, to: to }]);
  cell_(x, C.label, to); cell_(x, C.sess, String(s.id)); cell_(x, C.hist, JSON.stringify(h));
  cell_(x, C.histt, h.map(function (y) { return y.at + ' ' + y.from + ' → ' + y.to; }).join('\n'));
  SpreadsheetApp.flush();
  return mine_(q);
}
function mine_(q) {
  const all = rows_(), t = dig_(q.tel), p = String(q.pw);
  return Object.assign(pub_(readCfg_(), all), { apps: all.filter(function (a) { return dig_(a.tel) === t && a.pw === p; }).map(view_) });
}
function saveCfg_(q, w) {
  const cur = readCfg_();
  if (+q.rev !== cur.rev) return Object.assign(adm_(w), { ok: false, code: 'conflict', msg: '다른 관리자가 먼저 고쳤어요. 최신 내용을 불러왔으니 다시 수정해 주세요.' });
  const next = cleanCfg_(q), all = rows_(), byS = {};
  if (!next) return no_('저장할 내용이 올바르지 않아요.');
  next.courses.forEach(function (c) { c.sessions.forEach(function (s) { byS[c.id + '/' + s.id] = { c: c, s: s }; }); });
  if (all.some(function (a) { return !byS[a.course + '/' + a.sess]; })) return Object.assign(adm_(w), { ok: false, code: 'conflict', msg: '방금 접수가 들어온 차수라 삭제할 수 없어요. 최신 내용을 불러왔어요.' });
  const back = function (m) { return Object.assign(adm_(w), { ok: false, code: 'conflict', msg: m }); };
  for (const c of next.courses) {
    if (c.req && !next.courses.some(function (x) { return x.id === c.req; })) return back('"' + c.name + '"의 신청 대상으로 정한 교육이 없어서 저장하지 않았어요.');
    for (const s of c.sessions) {
      const k = all.filter(function (a) { return a.sess === s.id; }).length;
      if (s.cap < k) return back(c.name + ' ' + s.label + '은(는) 이미 ' + k + '명이 신청해서 정원을 ' + s.cap + '명으로 줄일 수 없어요.');
    }
  }
  writeCfg_(next, cur.rev + 1);
  all.forEach(function (a) {
    const x = byS[a.course + '/' + a.sess], l = x.s.label + ' ' + x.s.date;
    if (a.label !== l) cell_(a, C.label, l);
    if (a.cname !== x.c.name) cell_(a, C.cname, x.c.name);
  });
  log_(w, '설정 저장', '');
  SpreadsheetApp.flush();
  return { ok: true, rev: cur.rev + 1 };
}

/* ===== 권한 ===== */
function who_(q) {
  const k = String(q.code || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
  if (k.length >= 8) {
    if (k === plain_(prop_().getProperty('CODE_OWNER'))) return '제작자';
    if (k === plain_(prop_().getProperty('CODE_PARTNER'))) return '대표님';
  }
  Utilities.sleep(700);
  return '';
}
function plain_(s) { return String(s || '').replace(/-/g, ''); }
function makeCodes_() {
  const A = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789';
  ['CODE_OWNER', 'CODE_PARTNER'].forEach(function (k) {
    const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid());
    let s = ''; for (let i = 0; i < 10; i++) s += (i === 5 ? '-' : '') + A[(b[i] + 256) % 256 % A.length];
    prop_().setProperty(k, s);
  });
}
function auth_(q) {
  const t = dig_(q.tel), p = String(q.pw || ''), ca = CacheService.getScriptCache(), key = 'L' + t, n = +(ca.get(key) || 0);
  if (n >= 5) return no_('비밀번호를 여러 번 틀려 잠겼어요. 10분 뒤에 다시 시도해 주세요.', 'lock');
  const all = rows_(), mine = all.filter(function (a) { return t && p && dig_(a.tel) === t && a.pw === p; });
  if (mine.length) { if (n) ca.remove(key); return { ok: true, all: all, mine: mine }; }
  ca.put(key, String(n + 1), 600);
  return no_(n + 1 >= 5 ? '5번 틀려 10분간 잠겼어요.' : '연락처 또는 비밀번호가 맞지 않아요. (' + (n + 1) + '/5)', 'auth');
}

/* ===== 시트 읽고 쓰기 ===== */
function prop_() { return PropertiesService.getScriptProperties(); }
let SS_ = null;
function sh_(n) {
  if (!SS_) { const id = prop_().getProperty('SS_ID'); if (!id) throw new Error('setup을 먼저 실행해 주세요.'); SS_ = SpreadsheetApp.openById(id); }
  const s = SS_.getSheetByName(n); if (!s) throw new Error('시트가 없어요: ' + n); return s;
}
function sheet_(ss, n, head) {
  let s = ss.getSheetByName(n);
  if (!s) s = ss.insertSheet(n);
  s.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#E8EBF5'); s.setFrozenRows(1);
  return s;
}
function lock_(f) {
  const l = LockService.getScriptLock();
  if (!l.tryLock(15000)) return no_('지금 신청이 몰리고 있어요. 잠시 뒤에 다시 눌러 주세요.', 'busy');
  try { return f(); } finally { SpreadsheetApp.flush(); CacheService.getScriptCache().remove('PUB'); l.releaseLock(); }
}
function safe_(v) { return typeof v === 'string' && /^[=+\-@']/.test(v) ? "'" + v : v; } // 수식으로 실행되지 않게
function room_(sh, row) { const m = sh.getMaxRows(); if (row > m) sh.insertRowsAfter(m, Math.max(200, row - m)); }
function put_(sh, row, vals) {
  room_(sh, row);
  const r = sh.getRange(row, 1, 1, vals.length);
  r.setNumberFormats([vals.map(function (v, i) { return NUM.indexOf(i) >= 0 ? '#,##0' : '@'; })]);
  r.setValues([vals.map(function (v, i) { return NUM.indexOf(i) >= 0 ? v : safe_(String(v)); })]);
}
function cell_(a, col, v) { sh_(SH.app).getRange(a.row, col + 1).setNumberFormat('@').setValue(safe_(String(v))); }
function rows_() {
  const s = sh_(SH.app), n = s.getLastRow() - 1; if (n < 1) return [];
  return s.getRange(2, 1, n, COLS.length).getDisplayValues().map(function (r, i) {
    const a = { row: i + 2 }; Object.keys(C).forEach(function (k) { a[k] = r[C[k]]; });
    NUM.forEach(function (j) { const k = Object.keys(C)[j]; a[k] = +String(a[k]).replace(/[^\d.-]/g, '') || 0; });
    a.sess = +a.sess; a.paid = a.paid === '입금확인'; a.pw = ('000' + a.pw).slice(-4); a.add = a.add ? a.add.split(',') : [];
    try { a.hist = JSON.parse(a.hist || '[]'); } catch (e) { a.hist = []; }
    return a;
  }).filter(function (a) { return /^A-\d+$/.test(a.id); });
}
function find_(id) { return rows_().filter(function (a) { return a.id === id; })[0]; }
function drop_(a, w) {
  const s = sh_(SH.app), v = s.getRange(a.row, 1, 1, COLS.length).getDisplayValues()[0];
  NUM.forEach(function (j) { v[j] = +String(v[j]).replace(/[^\d.-]/g, '') || 0; });
  const cs = sh_(SH.cancel); put_(cs, cs.getLastRow() + 1, v.concat([now_(), w, a.paid ? '확인 필요' : '']));
  s.deleteRow(a.row); log_(w, '신청 취소', a.id); SpreadsheetApp.flush();
}
function cancels_() {
  const s = sh_(SH.cancel), n = s.getLastRow() - 1, L = COLS.length; if (n < 1) return [];
  return s.getRange(2, 1, n, L + 3).getDisplayValues().map(function (r, i) {
    return { row: i + 2, id: r[C.id], course: r[C.course], cname: r[C.cname], label: r[C.label], name: r[C.name], tel: r[C.tel], sum: +String(r[C.sum]).replace(/[^\d.-]/g, '') || 0, at: r[L], by: r[L + 1], refund: r[L + 2] };
  }).filter(function (a) { return /^A-\d+$/.test(a.id); });
}
function log_(w, what, id) { const s = sh_(SH.log); room_(s, s.getLastRow() + 1); s.getRange(s.getLastRow() + 1, 1, 1, 4).setNumberFormat('@').setValues([[now_(), w, what, id]]); }

/* ===== 설정(교육, 차수, 공지, 할인, 입금) ===== */
function readCfg_() {
  for (let i = 0; ; i++) {
    try {
      const s = sh_(SH.cfg), t = s.getRange(1, 1, Math.max(1, s.getLastRow()), 1).getDisplayValues().map(function (r) { return r[0].slice(1); }).join('');
      return JSON.parse(t);
    } catch (e) { if (i >= 2) throw e; Utilities.sleep(300); }
  }
}
function writeCfg_(cfg, rev) {
  const t = JSON.stringify({ rev: rev, courses: cfg.courses, closed: cfg.closed }), s = prop_().getProperty('SS_ID') && sh_(SH.cfg), a = [];
  for (let i = 0; i < t.length; i += 30000) a.push(['#' + t.slice(i, i + 30000)]);
  while (a.length < s.getLastRow()) a.push(['']);
  room_(s, a.length);
  s.getRange(1, 1, a.length, 1).setNumberFormat('@').setValues(a);
  prop_().setProperty('REV', String(rev));
}
function cleanCfg_(q) {
  if (!Array.isArray(q.courses) || !q.courses.length || q.courses.length > 50) return null;
  const idOk = /^[A-Za-z0-9]{1,30}$/, seen = {}; let bad = false;
  const n = function (v) { return Math.max(0, Math.floor(+v || 0)); };
  const cs = q.courses.map(function (c) {
    if (!idOk.test(c.id) || seen['c' + c.id]) bad = true; seen['c' + c.id] = 1;
    const p = c.pay || {}, nt = c.notice || {}, f = c.fields || {};
    return { id: String(c.id), name: txt_(c.name, 60) || '교육', on: c.on !== false, payOn: c.payOn !== false, req: idOk.test(c.req || '') ? c.req : '',
      mode: ['apply', 'approve', 'info'].indexOf(c.mode) >= 0 ? c.mode : 'apply', info: txt_(c.info, 500), keep: txt_(c.keep, 100), org: txt_(c.org, 100),
      sessions: (c.sessions || []).slice(0, 200).map(function (s) {
        if (!(n(s.id) > 0) || seen['s' + n(s.id)] || !/^\d{4}-\d\d-\d\d \(.\)(~\d\d-\d\d \(.\))?$/.test(s.date)) bad = true; seen['s' + n(s.id)] = 1;
        return { id: n(s.id), label: txt_(s.label, 40), date: String(s.date), time: txt_(s.time, 60), cap: Math.max(1, n(s.cap)) };
      }),
      notice: { title: txt_(nt.title, 100), lines: (nt.lines || []).slice(0, 30).map(function (l) { return [txt_(l[0], 30), txt_(l[1], 500)]; }), at: nt.at ? txt_(nt.at, 20) : null },
      pay: { bank: txt_(p.bank, 30), acct: txt_(p.acct, 40).replace(/['"\\<>]/g, ''), holder: txt_(p.holder, 40), fee: n(p.fee), note: txt_(p.note, 300) },
      add: { on: !!(c.add && c.add.on) },
      addons: (c.addons || []).slice(0, 30).map(function (x) { if (!idOk.test(x.id)) bad = true; return { id: String(x.id), name: txt_(x.name, 60).replace(/[<>&"]/g, ''), list: n(x.list), price: n(x.price), on: x.on !== false }; }),
      fields: { school: f.school !== false, email: f.email !== false, sel: f.sel !== false, memo: f.memo !== false } };
  });
  const closed = {}; Object.keys(q.closed || {}).forEach(function (k) { if (q.closed[k] && seen['s' + k]) closed[k] = true; });
  return bad ? null : { courses: cs, closed: closed };
}
function seedCourse_() {
  const D = ['2027-01-02 (토)~01-03 (일)', '2027-01-09 (토)~01-10 (일)', '2027-01-16 (토)~01-17 (일)', '2027-01-23 (토)~01-24 (일)', '2027-01-30 (토)~01-31 (일)', '2027-02-13 (토)~02-14 (일)', '2027-02-20 (토)~02-21 (일)', '2027-02-27 (토)~02-28 (일)'];
  return { id: 'gtc', name: 'GTC 교육', on: false, payOn: false, req: '', mode: 'apply', info: '', keep: '', org: '',
    sessions: D.map(function (d, i) { return { id: 103 + i, label: (i + 3) + '차', date: d, time: '1박 2일', cap: 20 }; }),
    notice: { title: 'GTC 교육 신청 안내', lines: [['일정', '주말(토~일) 1박 2일'], ['정원', '차수당 20명'], ['신청', '아래에서 차수를 고르고 신청 정보를 입력해 주세요']], at: null },
    pay: { bank: '', acct: '', holder: '', fee: 0, note: '입금자명은 "이름+연락처 뒤 4자리"로 해 주세요. (예: 홍길동5678)' }, add: { on: false }, addons: [],
    fields: { school: true, email: true, sel: true, memo: true } };
}

/* ===== 작은 도구 ===== */
function pub_(cfg, all) { const n = {}; all.forEach(function (a) { n[a.sess] = (n[a.sess] || 0) + 1; }); return { ok: true, courses: cfg.courses, closed: cfg.closed, rev: cfg.rev, counts: n, today: now_().slice(0, 10) }; }
function adm_(w) { const cfg = readCfg_(), all = rows_(); return Object.assign(pub_(cfg, all), { who: w, apps: all.map(view_), cancels: cancels_().reverse().filter(function (a, i) { return i < 200 || a.refund === '확인 필요'; }) }); }
function view_(a) { return { id: a.id, at: a.at, sess: a.sess, label: a.label, name: a.name, tel: a.tel, pw: a.pw, school: a.school, email: a.email, sel: a.sel, memo: a.memo, add: a.add, addn: a.addn, amt: a.amt, fee: a.fee, paid: a.paid, course: a.course, st: a.st, hist: a.hist }; }
function shut_(cfg, s, all) { return !!cfg.closed[s.id] || s.date.slice(0, 10) < now_().slice(0, 10) || all.filter(function (a) { return a.sess === s.id; }).length >= s.cap; }
function no_(m, code) { return { ok: false, code: code || 'input', msg: m }; }
function bad_() { return no_('관리자 암호가 맞지 않아요.', 'admin'); }
function dig_(t) { return String(t || '').replace(/\D/g, ''); }
function fmtTel_(t) { return t.length === 11 ? t.replace(/(\d{3})(\d{4})(\d{4})/, '$1-$2-$3') : t.length === 10 && t.slice(0, 2) !== '02' ? t.replace(/(\d{3})(\d{3})(\d{4})/, '$1-$2-$3') : t; }
function txt_(v, n) { return String(v === undefined || v === null ? '' : v).replace(/[\u0000-\u001f\u007f]/g, ' ').trim().slice(0, n); }
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
