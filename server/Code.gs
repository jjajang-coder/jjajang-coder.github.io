/**
 * PNB PLUS 교육 접수 서버 (Google Apps Script)
 * 구글 시트에 붙여 쓰는 코드예요. 설치 순서는 안내서를 보세요.
 *  - setup      : 처음 한 번, 그리고 이 코드를 새로 붙여 넣었을 때마다 실행. 쌓인 접수와 암호는 그대로예요.
 *  - showCodes  : 관리자 암호를 다시 보여줘요. (실행 로그)
 *  - resetCodes : 관리자 암호를 새로 만들어요. 예전 암호는 바로 막혀요.
 *  - mailOn / mailOff : 새 접수 요약 메일(하루 한 번)을 켜고 꺼요.
 * 암호와 개인정보는 이 코드에 적지 마세요.
 */
const MAIL_TO = '';            // 요약 메일을 받을 주소. 비워 두면 안 보내요.
const VER = '1.2.4';
const TZ = 'Asia/Seoul';
const SH = { app: '접수', cancel: '취소', log: '기록', cfg: '설정(수정금지)', bank: '입금내역' };
const LOGH = ['일시', '누가', '한 일', '대상', '전', '후'];
const SAID = '입금 알림'; // 학생이 "입금했어요"를 누른 상태. 확정은 운영자가 해요.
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
  sheet_(ss, SH.log, LOGH);
  bankSetup_(ss);
  const cs = ss.getSheetByName(SH.cfg) || ss.insertSheet(SH.cfg);
  cs.hideSheet();
  if (!prop_().getProperty('REV')) writeCfg_({ courses: [seedCourse_()], closed: {} }, 1);
  if (!prop_().getProperty('CODE_OWNER')) makeCodes_();
  [SH.app, SH.cancel, SH.log, SH.cfg].forEach(function (n) { warn_(ss.getSheetByName(n), null, '앱이 쓰는 원본이에요. 직접 고치지 말아 주세요.'); });
  ScriptApp.getProjectTriggers().forEach(function (t) { if (['onSheetEdit', 'onSheetOpen', 'syncTabs'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('onSheetEdit').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('onSheetOpen').forSpreadsheet(ss).onOpen().create();
  ScriptApp.newTrigger('syncTabs').timeBased().everyMinutes(1).create();
  dropBlank_();
  dirty_('*'); lock_(function () { sync_(true); });
  showCodes();
}
function dropBlank_() { // 시험하다 만든 빈 "새 교육"을 한 번만 정리 (비공개이고 접수가 없을 때만)
  if (prop_().getProperty('CLEAN1')) return;
  lock_(function () {
    const cfg = readCfg_(), all = rows_(), out = cfg.courses.filter(function (c) { return c.name === '새 교육' && c.on === false && !all.some(function (a) { return a.course === c.id; }) && !cfg.courses.some(function (x) { return x.req === c.id; }); });
    if (out.length && out.length < cfg.courses.length) {
      cfg.courses = cfg.courses.filter(function (c) { return out.indexOf(c) < 0; }); writeCfg_(cfg, cfg.rev + 1);
      logs_(out.map(function (c) { return ['제작자 (setup)', '교육 삭제', c.name, c.name, '']; }));
    }
    prop_().setProperty('CLEAN1', '1');
  });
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
  said: function (q) { // 학생이 누르는 "입금했어요". 입금확인은 아니에요.
    return lock_(function () {
      const a = auth_(q); if (!a.ok) return a;
      const x = a.mine.filter(function (y) { return y.id === q.id; })[0]; if (!x) return no_('신청 내역을 찾지 못했어요.');
      const c = readCfg_().courses.filter(function (y) { return y.id === x.course; })[0];
      if (!c || c.payOn === false) return no_('입금이 필요 없는 교육이에요.');
      if (!x.paid && x.said !== !!q.v) setPay_(x, q.v ? SAID : '미확인', '학생');
      return mine_(q);
    });
  },
  admin: function (q) { const w = who_(q); return w ? adm_(w) : bad_(); },
  poll: function (q) { // 관리자 화면이 켜져 있을 때 몇 초마다 물어봐요. 바뀐 게 없으면 시트를 읽지 않아요.
    const w = who_(q); if (!w) return bad_();
    return stamp_() === String(q.stamp) ? { ok: true, same: true } : adm_(w);
  },
  saveCfg: function (q) { const w = who_(q); return w ? lock_(function () { return saveCfg_(q, w); }) : bad_(); },
  setApp: function (q) {
    const w = who_(q); if (!w) return bad_();
    return lock_(function () {
      const a = find_(q.id); if (!a) return no_('접수를 찾지 못했어요. 새로고침해 주세요.');
      if (q.k === 'paid') { if (a.paid !== !!q.v) setPay_(a, q.v ? '입금확인' : '미확인', w); }
      else if (q.k === 'st') { const b = a.st; a.st = q.v === '승인 대기' ? '승인 대기' : '확정'; cell_(a, C.st, a.st); log_(w, '접수 상태', a.id, b, a.st); dirty_(a.course); patch_(a); }
      else return no_('바꿀 수 없는 항목이에요.');
      return { ok: true };
    });
  },
  refund: function (q) {
    const w = who_(q); if (!w) return bad_();
    return lock_(function () {
      const s = sh_(SH.cancel), a = cancels_().filter(function (x) { return x.id === q.id; })[0]; if (!a || !a.refund) return no_('취소 내역을 찾지 못했어요.');
      s.getRange(a.row, COLS.length + 3).setNumberFormat('@').setValue(q.v ? '처리 완료' : '확인 필요');
      log_(w, '환불', a.id, a.refund, q.v ? '처리 완료' : '확인 필요'); BUMP_ = true;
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
  dirty_(c.id);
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
  log_('학생', '차수 변경', x.id, x.label, to); dirty_(x.course);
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
  logs_(diff_(cur, next).map(function (d) { return [w].concat(d); }));
  dirty_('*');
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
let BUMP_ = false; // 이번 요청에서 내용이 바뀌었는지. 다 저장한 뒤에 표시를 바꿔야 앱이 옛 내용을 받지 않아요.
function stamp_() { return prop_().getProperty('STAMP') || '0'; }
function lock_(f) {
  const l = LockService.getScriptLock();
  if (!l.tryLock(15000)) return no_('지금 신청이 몰리고 있어요. 잠시 뒤에 다시 눌러 주세요.', 'busy');
  try { return f(); } finally { SpreadsheetApp.flush(); CacheService.getScriptCache().remove('PUB'); if (BUMP_) { prop_().setProperty('STAMP', Utilities.getUuid().slice(0, 12)); BUMP_ = false; } l.releaseLock(); }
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
    a.sess = +a.sess; a.payt = a.paid || '미확인'; a.said = a.paid === SAID; a.paid = a.paid === '입금확인'; a.pw = ('000' + a.pw).slice(-4); a.add = a.add ? a.add.split(',') : [];
    try { a.hist = JSON.parse(a.hist || '[]'); } catch (e) { a.hist = []; }
    return a;
  }).filter(function (a) { return /^A-\d+$/.test(a.id); });
}
function find_(id) { return rows_().filter(function (a) { return a.id === id; })[0]; }
function drop_(a, w) {
  const s = sh_(SH.app), v = s.getRange(a.row, 1, 1, COLS.length).getDisplayValues()[0];
  NUM.forEach(function (j) { v[j] = +String(v[j]).replace(/[^\d.-]/g, '') || 0; });
  const cs = sh_(SH.cancel); put_(cs, cs.getLastRow() + 1, v.concat([now_(), w, a.paid || a.said ? '확인 필요' : '']));
  s.deleteRow(a.row); log_(w, '신청 취소', a.id, a.label, '취소'); dirty_(a.course); SpreadsheetApp.flush();
}
function cancels_() {
  const s = sh_(SH.cancel), n = s.getLastRow() - 1, L = COLS.length; if (n < 1) return [];
  return s.getRange(2, 1, n, L + 3).getDisplayValues().map(function (r, i) {
    return { row: i + 2, id: r[C.id], course: r[C.course], cname: r[C.cname], label: r[C.label], name: r[C.name], tel: r[C.tel], sum: +String(r[C.sum]).replace(/[^\d.-]/g, '') || 0, at: r[L], by: r[L + 1], refund: r[L + 2] };
  }).filter(function (a) { return /^A-\d+$/.test(a.id); });
}
function log_(w, what, id, from, to) { logs_([[w, what, id, from || '', to || '']]); }
function logs_(L) { // [누가, 한 일, 대상, 전, 후]
  if (!L.length) return;
  const s = sh_(SH.log), n = s.getLastRow() + 1, t = now_(); room_(s, n + L.length - 1);
  s.getRange(n, 1, L.length, LOGH.length).setNumberFormat('@').setValues(L.map(function (r) { return [t].concat(r.map(function (v) { return safe_(String(v)); })); }));
}
function setPay_(a, v, w, noDraw) { // 입금 상태는 여기 한 곳에서만 바꿔요
  const b = a.payt; a.payt = v; a.paid = v === '입금확인'; a.said = v === SAID;
  cell_(a, C.paid, v); log_(w, '입금 상태', a.id, b, v); dirty_(a.course);
  if (!noDraw) patch_(a);
}

/* ===== 교육별 시트 (보기 + 입금 체크) =====
   원본은 "접수" 탭이에요. 교육별 탭은 원본을 보기 좋게 다시 그린 것이라 언제든 새로 만들 수 있어요. */
const HUE = { no: '#FFFFFF', said: '#FFF2CC', ok: '#D9EAD3', bad: '#F4CCCC', gray: '#EFEFEF', head: '#E8EBF5', title: '#1B2559', sess: '#D5DBEF' };
const TW = 13, TH = ['입금확인', '입금 상태', '접수번호', '이름', '연락처', '본인 학교', '선발 학교', '추가 교육', '합계', '접수 상태', '비밀번호', '비고', '접수일시'];
function dirty_(id) {
  BUMP_ = true;
  const d = prop_().getProperty('DIRTY') || '';
  if (d !== '*' && d.split(',').indexOf(id) < 0) prop_().setProperty('DIRTY', id === '*' ? '*' : d ? d + ',' + id : id);
}
function syncTabs() { // 바뀐 교육만 다시 그려요 (1분마다, 시트를 열 때, 새로고침을 눌렀을 때)
  if (!prop_().getProperty('DIRTY')) return;
  return lock_(function () { sync_(false); });
}
function sync_(force) {
  const d = prop_().getProperty('DIRTY') || ''; if (!d) return;
  const cfg = readCfg_(), all = rows_(), map = tabs_(), want = d.split(','), late = [];
  const wait = +(prop_().getProperty('WAIT') || 0); // 방금 누른 체크가 아직 처리 전이면 지우지 않고 다음 차례로 미뤄요 (최대 2번)
  cfg.courses.forEach(function (c) {
    if (d !== '*' && want.indexOf(c.id) < 0) return;
    if (!force && wait < 2 && pending_(c, all, map)) late.push(c.id); else draw_(c, cfg, all, map, force);
  });
  Object.keys(map).forEach(function (k) {
    if (cfg.courses.some(function (c) { return c.id === k; })) return;
    const s = SS_.getSheets().filter(function (x) { return x.getSheetId() === map[k]; })[0]; if (s) SS_.deleteSheet(s); // 접수가 없는 교육만 삭제할 수 있어서 명단은 비어 있어요
    delete map[k];
  });
  prop_().setProperty('TABS', JSON.stringify(map)); prop_().setProperty('DIRTY', late.join(',')); prop_().setProperty('WAIT', String(late.length ? wait + 1 : 0));
}
function tabOf_(cid, map) { const id = (map || tabs_())[cid]; if (!id) return null; sh_(SH.app); return SS_.getSheets().filter(function (x) { return x.getSheetId() === id; })[0] || null; }
function pending_(c, all, map) {
  const s = tabOf_(c.id, map), n = s ? s.getLastRow() : 0; if (!n || c.payOn === false) return false;
  return s.getRange(1, 1, n, 3).getDisplayValues().some(function (r) {
    const v = String(r[0]).toUpperCase(); if (!/^A-\d+$/.test(r[2]) || (v !== 'TRUE' && v !== 'FALSE')) return false;
    const a = all.filter(function (x) { return x.id === r[2]; })[0]; return !!a && a.paid !== (v === 'TRUE');
  });
}
function patch_(a) { // 바뀐 학생 한 줄만 바로 고쳐요. 위쪽 합계는 1분 안에 맞춰져요.
  const s = tabOf_(a.course), n = s ? s.getLastRow() : 0; if (!n) return;
  const v = s.getRange(1, 1, n, 3).getDisplayValues(); let i = v.length - 1; while (i >= 0 && v[i][2] !== a.id) i--;
  if (i < 0 || !/^(TRUE|FALSE)$/i.test(v[i][0])) return;
  s.getRange(i + 1, 1, 1, 2).setValues([[a.paid, a.payt]]); s.getRange(i + 1, 10).setValue(a.st);
  s.getRange(i + 1, 1, 1, TW).setBackground(hue_(a));
}
function tabs_() { try { return JSON.parse(prop_().getProperty('TABS') || '{}'); } catch (e) { return {}; } }
function tab_(c, map) {
  sh_(SH.app);
  let s = SS_.getSheets().filter(function (x) { return x.getSheetId() === map[c.id]; })[0];
  const base = c.name.replace(/[\[\]*?:\/\\']/g, ' ').trim() || '교육'; let n = base, i = 2;
  for (;;) { const o = SS_.getSheetByName(n); if (!o || (s && o.getSheetId() === s.getSheetId())) break; n = base + ' ' + i++; }
  if (!s) { s = SS_.insertSheet(n); map[c.id] = s.getSheetId(); warn_(s, ['A1:A'], '앱이 자동으로 그리는 화면이에요. 맨 앞 체크칸만 눌러 주세요.');}
  else if (s.getName() !== n) s.setName(n);
  return s;
}
function draw_(c, cfg, all, map, wide) {
  const isNew = !map[c.id], s = tab_(c, map), A = all.filter(function (a) { return a.course === c.id; }), pay = c.payOn !== false, V = [], B = [], F = [], W = [], box = [];
  const line = function (v, bg, bold, chk) {
    v = v.slice(); while (v.length < TW) v.push('');
    V.push(v.map(function (x) { return safe_(x); })); B.push(v.map(function () { return bg || HUE.no; })); W.push(v.map(function () { return bold ? 'bold' : 'normal'; }));
    F.push(v.map(function (x, i) { return typeof x === 'number' ? '#,##0' : i === 0 && chk ? 'General' : '@'; }));
    if (chk) box.push('A' + V.length);
  };
  const cap = c.sessions.reduce(function (m, x) { return m + x.cap; }, 0), num = function (L, k) { return L.filter(function (a) { return k ? a[k] : !a.paid && !a.said; }).length; };
  const fee = +(c.pay && c.pay.fee) || 0;
  line([c.name], HUE.sess, true);
  line(['', c.on === false ? '비공개' : '공개 중', '교육비', !pay ? '없음' : fee ? fee : '별도 안내', '총 접수', A.length + ' / ' + cap, pay ? '입금확인 ' + num(A, 'paid') : '', pay ? '확인할 입금 ' + num(A, 'said') : '']);
  line([false, '← 누르면 새로고침', '', '', '마지막 정리', now_()], HUE.gray, false, true);
  line([]);
  line(['', '차수', '상태', '정원', '날짜', '시간', '접수', '남은 자리', '입금확인', '입금 알림', '미입금'], HUE.head, true);
  c.sessions.forEach(function (x) {
    const L = A.filter(function (a) { return a.sess === x.id; });
    line(['', x.label, shut_(cfg, x, all) ? '마감' : '열림', x.cap, x.date, x.time, L.length, Math.max(0, x.cap - L.length)].concat(pay ? [num(L, 'paid'), num(L, 'said'), num(L)] : ['', '', '']));
  });
  c.sessions.forEach(function (x) {
    const L = A.filter(function (a) { return a.sess === x.id; }); if (!L.length) return;
    line([]);
    line([x.label + '  ' + x.date + '  ·  ' + L.length + '명'], HUE.sess, true);
    line(TH, HUE.head, true);
    L.forEach(function (a) { line([pay ? a.paid : '', pay ? a.payt : '해당없음', a.id, a.name, a.tel, a.school, a.sel, a.addn, a.sum, a.st, a.pw, a.memo, a.at], pay ? hue_(a) : HUE.no, false, pay); });
  });
  const n = V.length; room_(s, n);
  if (isNew || wide) [70, 80, 80, 90, 170, 120, 120, 130, 80, 80, 80, 180, 130].forEach(function (w, k) { s.setColumnWidth(k + 1, w); });
  const old = Math.max(s.getLastRow(), n), whole = s.getRange(1, 1, old, TW);
  whole.clearContent(); whole.clearDataValidations(); whole.setBackground(HUE.no);
  s.getRangeList(box).insertCheckboxes();
  s.getRange(1, 1, n, TW).setNumberFormats(F).setBackgrounds(B).setFontWeights(W).setValues(V);
}
function hue_(a) { return a.paid ? HUE.ok : a.said ? HUE.said : HUE.no; }
function warn_(s, open, why) {
  if (!s) return;
  s.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(function (p) { p.remove(); });
  const p = s.protect().setDescription(why).setWarningOnly(true);
  if (open) p.setUnprotectedRanges(open.map(function (x) { return s.getRange(x); }));
}

/* 시트에서 누른 것 처리. 누가 눌러도 이 코드를 설치한 계정으로 실행돼요. */
function onSheetOpen() { syncTabs(); }
function onOpen() { // 시트 위쪽 메뉴(도움말 옆)
  SpreadsheetApp.getUi().createMenu('💊 PNB PLUS').addItem('✅ 입금 맞추기', 'menuMatch').addItem('🧹 붙여 넣은 입금내역 비우기', 'menuClear').addSeparator().addItem('🔄 교육 명단 새로고침', 'menuSync').addToUi();
}
function menuMatch() {
  const ui = SpreadsheetApp.getUi(), s = sh_(SH.bank); go_(SH.bank);
  const r = lock_(function () { return bankRun_(s, false); });
  if (!r.ok) return ui.alert(r.msg);
  const look = r.look ? '\n직접 확인할 것 ' + r.look + '건 (노랑·빨강)' : '';
  if (!r.k) return ui.alert('새로 맞는 입금이 없어요.' + look);
  if (ui.alert('입금 맞추기', '이름, 뒤 4자리, 금액이 모두 맞아요 (초록)\n' + Object.keys(r.by).map(function (n) { return '  ' + n + ' : ' + r.by[n] + '명'; }).join('\n') + look + '\n\n초록 ' + r.k + '건을 입금확인으로 체크할까요?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  ui.alert(lock_(function () { return bankRun_(s, true); }).msg);
}
function menuClear() {
  const ui = SpreadsheetApp.getUi(), s = sh_(SH.bank); go_(SH.bank);
  if (ui.alert('입금내역 비우기', '붙여 넣은 내용을 지울까요? 이미 체크된 입금확인은 그대로예요.', ui.ButtonSet.YES_NO) === ui.Button.YES) bankClear_(s);
}
function menuSync() {
  const r = lock_(function () { dirty_('*'); sync_(true); return { ok: true }; });
  SpreadsheetApp.getUi().alert(r.ok ? '교육 명단을 새로 정리했어요.' : r.msg);
}
function go_(n) { const a = SpreadsheetApp.getActiveSpreadsheet(); a.setActiveSheet(a.getSheetByName(n)); }
function onSheetEdit(e) {
  const g = e && e.range; if (!g) return;
  const s = g.getSheet(), n = s.getName(), one = g.getNumRows() === 1 && g.getNumColumns() === 1;
  const say = function (m) { try { e.source.toast(m, 'PNB PLUS', 8); } catch (x) { /* 안내가 안 떠도 처리는 끝난 상태 */ } };
  if (n === SH.app) return dirty_('*');
  const map = tabs_(), cid = Object.keys(map).filter(function (k) { return map[k] === s.getSheetId(); })[0];
  if (!cid || g.getColumn() !== 1) return;
  const r = lock_(function () {
    const w = editor_(e), h = g.getNumRows(), v = s.getRange(g.getRow(), 1, h, 3).getDisplayValues(), all = rows_(), done = [];
    if (one && g.getRow() === 3) { dirty_(cid); sync_(true); return { ok: true, msg: '새로 정리했어요.' }; }
    let miss = one && String(v[0][0]).toUpperCase() !== String(e.value).toUpperCase(); // 누르는 사이에 명단이 다시 그려진 경우
    if (!miss) v.forEach(function (x) {
      if (!/^A-\d+$/.test(x[2])) return;
      const a = all.filter(function (y) { return y.id === x[2] && y.course === cid; })[0], to = String(x[0]).toUpperCase() === 'TRUE';
      if (!a) { miss = true; return; }
      if (a.paid !== to) { setPay_(a, to ? '입금확인' : '미확인', w); done.push(a.name + (to ? ' 입금확인' : ' 입금확인 해제')); }
    });
    if (miss) { dirty_(cid); sync_(true); }
    return { ok: true, msg: miss ? '그사이 명단이 바뀌었어요. 다시 확인하고 눌러 주세요.' : done.length > 3 ? done.length + '명 바꿨어요.' : done.join(', ') };
  });
  if (!r.ok) dirty_(cid);
  if (r.msg) say(r.ok ? r.msg : '지금 신청이 몰려서 저장하지 못했어요. 잠시 뒤에 다시 눌러 주세요.');
}
function editor_(e) {
  let m = '', me = ''; try { m = e.user && e.user.getEmail() || ''; me = Session.getEffectiveUser().getEmail(); } catch (x) { /* 알 수 없으면 비워 둠 */ }
  return m && m === me ? '제작자 (시트)' : m ? m + ' (시트)' : '시트에서';
}

/* ===== 입금내역 붙여넣기 ===== */
const BK = { row: 4, max: 30, head: ['거래일시', '적요', '입금액', '잔액'] }; // A4부터 은행 화면 그대로 붙여 넣고, 결과는 그 오른쪽 옆에
const RES = /^(맞음|입금확인 완료|직접 확인:|금액이 달라요|교육비가 0원|같은 학생 입금이|이미 입금확인된)/;
function bankSetup_(ss) {
  const isNew = !ss.getSheetByName(SH.bank), s = isNew ? ss.insertSheet(SH.bank) : ss.getSheetByName(SH.bank);
  if (!isNew && s.getRange(3, 1).getDisplayValues()[0][0] === '결과') { s.deleteColumns(1, 3); isNew_(s); } // 예전 모양이면 왼쪽 결과 칸을 없애 붙여 넣은 내용을 A열로 당김
  if (isNew) isNew_(s);
  s.getRange(1, 1, 3, s.getMaxColumns()).clearDataValidations().clearContent().setBackground(HUE.sess);
  s.getRange(1, 1, 2, 1).setValues([['쓰는 법 : ① A4 칸에 은행 입금내역을 그대로 붙여 넣기  →  ② 맨 위 메뉴(도움말 옆) 💊 PNB PLUS → 입금 맞추기'], ['초록 = 맞음    노랑·빨강 = 통장을 보고 교육 탭에서 직접 체크    회색 = 이미 확인된 학생']]).setFontWeight('bold');
  bankHead_(s, true, 0);
}
function isNew_(s) { s.setFrozenRows(3); [150, 180, 100, 110].forEach(function (w, i) { s.setColumnWidth(i + 1, w); }); }
function bankHead_(s, preset, rc) {
  s.getRange(3, 1, 1, s.getMaxColumns()).clearContent().setBackground(HUE.head).setFontWeight('bold');
  if (preset) s.getRange(3, 1, 1, BK.head.length).setValues([BK.head]);
  if (rc) { s.getRange(3, rc, 1, 3).setValues([['결과', '접수번호', '이름']]); [340, 100, 90].forEach(function (w, i) { s.setColumnWidth(rc + i, w); }); }
}
function bankClear_(s) {
  const n = s.getMaxRows() - BK.row + 1; if (n > 0) s.getRange(BK.row, 1, n, s.getMaxColumns()).clearContent().setBackground(HUE.no);
  bankHead_(s, true, 0); isNew_(s);
}
function bankRun_(s, commit) {
  const n = s.getLastRow() - BK.row + 1; if (n < 1) return no_('A4 칸에 은행 입금내역을 먼저 붙여 넣어 주세요.');
  const T = s.getRange(BK.row, 1, n, Math.min(s.getMaxColumns(), BK.max)).getDisplayValues();
  const old = T.map(function (v) { // 지난번에 적은 결과는 떼어 내고 은행 내역만 남겨요
    const i = v.findIndex(function (x, j) { return j >= BK.head.length && RES.test(x); }); if (i < 0) return ['', ''];
    const o = [v[i], v[i + 1] || '']; for (let j = i; j < v.length && j < i + 3; j++) v[j] = ''; return o;
  });
  const pc = s.getRange(3, 1, 1, T[0].length).getDisplayValues()[0].indexOf('결과'); // 더 넓은 내역을 덮어 붙였을 때 옆에 남은 옛 접수번호·이름 지우기
  if (pc >= 0) {
    const hr = T.filter(function (r) { return r.some(function (v) { return /입금|맡기신|받은|받으신|거래금액/.test(v); }); })[0], free = T.every(function (r) { return !r[pc]; });
    [pc + 1, pc + 2].forEach(function (j) { if (j < T[0].length && (free || (hr && !hr[j]))) T.forEach(function (r) { r[j] = ''; }); });
  }
  let w = BK.head.length; T.forEach(function (v) { for (let j = v.length; j > w; j--) if (String(v[j - 1]).trim()) { w = j; break; } });
  if (w + 3 > s.getMaxColumns()) s.insertColumnsAfter(s.getMaxColumns(), w + 3 - s.getMaxColumns());
  const M = match_(T, rows_(), readCfg_(), w); if (!M) return no_('어느 칸이 입금액인지 알 수 없어요. 은행의 제목 줄(입금액이 적힌 줄)까지 같이 붙여 넣어 주세요.');
  const R = M.R, cnt = {}, ids = function (x) { return (x.L || []).map(function (a) { return a.id; }).join(', '); };
  let k = 0, look = 0, by = ''; try { by = ' (' + Session.getEffectiveUser().getEmail() + ')'; } catch (x) { /* 알 수 없으면 비워 둠 */ }
  if (commit) R.forEach(function (x, i) { // 화면에 초록으로 보였던 학생만 확정
    if (x.k !== 'ok') return;
    if (old[i][1] === ids(x) && /^맞음/.test(old[i][0])) { x.L.forEach(function (a) { setPay_(a, '입금확인', '입금 맞추기' + by, true); k++; }); x.t = x.t.replace('맞음', '입금확인 완료'); }
  });
  R.forEach(function (x) { if (x.k === 'bad' || x.k === 'said') look++; else if (!commit && x.k === 'ok') x.L.forEach(function (a) { k++; cnt[a.cname] = (cnt[a.cname] || 0) + 1; }); });
  bankHead_(s, !M.own, w + 1);
  if (s.getMaxColumns() > w + 3) s.getRange(BK.row, w + 4, n, s.getMaxColumns() - w - 3).clearContent().setBackground(HUE.no);
  s.getRange(BK.row, w + 1, n, 3).setNumberFormat('@').setValues(R.map(function (x) { return [x.t, ids(x), x.L ? safe_(x.L[0].name) : '']; }));
  s.getRange(BK.row, 1, n, w + 3).setBackgrounds(R.map(function (x) { return Array.from({ length: w + 3 }, function () { return x.k ? HUE[x.k] : HUE.no; }); }));
  if (commit) { if (k) sync_(true); return { ok: true, msg: k ? k + '건 입금확인했어요. 교육 탭과 앱에도 체크됐어요.' : '체크할 학생이 없어요. 다시 맞춰 봐 주세요.' }; }
  return { ok: true, k: k, look: look, by: cnt };
}
/* 한 줄씩 결과: ok 초록(이름+뒤 4자리+금액 일치) / said 노랑(사람이 확인) / bad 빨강(금액 다름, 중복) / gray 이미 확인됨 */
function match_(T, all, cfg, w) {
  const key = function (v) { return String(v).replace(/\s|\(.*?\)|\[.*?\]/g, ''); }, amt = function (v) { const t = String(v).replace(/[\s,₩원+]/g, ''); return /^-?\d+(\.0+)?$/.test(t) ? +t : 0; };
  let h = -1, col = -1;
  for (let i = 0; i < Math.min(T.length, 30) && h < 0; i++) [/^(입금|입금액|입금금액|맡기신금액|받으신금액|받은금액)$/, /^거래금액$/].forEach(function (re) {
    if (h < 0) { const j = T[i].findIndex(function (v) { return re.test(key(v)); }); if (j >= 0) { h = i; col = j; } }
  });
  const own = h >= 0;
  if (!own) { // 제목 줄 없이 내용만 넣은 경우: 3번 줄 순서(거래일시·적요·입금액·잔액)로 읽어요. 칸이 더 많거나 출금 칸처럼 보이면 읽지 않아요.
    if (w > BK.head.length || !T.some(function (r) { return amt(r[2]) > 0; }) || T.some(function (r) { return amt(r[1]) || (!amt(r[2]) && amt(r[3])); })) return null;
    col = 2;
  }
  const P = all.filter(function (a) { const c = cfg.courses.filter(function (x) { return x.id === a.course; })[0]; return c && c.payOn !== false; });
  P.forEach(function (a) {
    const nm = Array.from(a.name.replace(/\s/g, '')).map(function (x) { return x.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }).join('\\s*'), d = dig_(a.tel).slice(-4);
    a.re = new RegExp('(^|[^가-힣A-Za-z])' + nm + '\\s*[-_/.]?\\s*' + d + '(?!\\d)|(^|\\D)' + d + '\\s*[-_/.]?\\s*' + nm + '(?![가-힣A-Za-z])');
    a.rn = new RegExp('(^|[^가-힣A-Za-z])' + nm + '(?![가-힣A-Za-z])');
  });
  const used = {};
  return { own: own, R: T.map(function (r, i) {
    const m = amt(r[col]);
    if (i <= h || m <= 0 || r.some(function (v) { return /^(출금|지급|이체출금)$/.test(key(v)); })) return { k: '', t: '' };
    const txt = r.filter(function (v, j) { return j !== col; }).map(String);
    const hit = function (re) { return P.filter(function (a) { return txt.some(function (v) { return a[re].test(v); }); }); }, W = function (n) { return n.toLocaleString('en-US') + '원'; };
    const M = hit('re'), open = M.filter(function (a) { return !a.paid && !used[a.id]; }), eq = open.filter(function (a) { return a.sum > 0 && a.sum === m; });
    const at = function (a) { return a.cname + ' ' + a.label.split(' ')[0]; }, ok = function (L, why) { L.forEach(function (a) { used[a.id] = 1; }); return { k: 'ok', L: L, t: '맞음 · ' + L.map(at).join(' + ') + ' · ' + W(m) + (why || '') }; };
    const told = eq.filter(function (a) { return a.said; }), total = open.reduce(function (x, a) { return x + a.sum; }, 0);
    if (eq.length === 1) return ok(eq);
    if (told.length === 1) return ok(told, ' (입금했다고 알린 교육)'); // 금액이 같은 교육이 여러 개면 학생이 "입금했어요"를 누른 쪽
    if (eq.length > 1) return { k: 'said', t: '직접 확인: 금액이 같은 신청이 ' + eq.length + '건 (' + eq.map(function (a) { return at(a) + ' ' + a.id; }).join(', ') + ')' };
    if (open.length > 1 && total === m && open.every(function (a) { return a.sum > 0; })) return ok(open, ' (합쳐서 입금)');
    if (open.length) return { k: 'bad', L: open, t: open.every(function (a) { return a.sum; }) ? '금액이 달라요: 입금 ' + W(m) + ' / 신청 ' + open.map(function (a) { return at(a) + ' ' + W(a.sum); }).join(', ') : '교육비가 0원인 신청이 있어 금액을 맞춰 볼 수 없어요' };
    if (M.some(function (a) { return used[a.id]; })) return { k: 'bad', L: M.slice(0, 1), t: '같은 학생 입금이 또 있어요' };
    if (M.length) return { k: 'gray', L: M.slice(0, 1), t: '이미 입금확인된 학생' };
    const N = hit('rn').filter(function (a) { return !a.paid; });
    if (N.length) return { k: 'said', t: '직접 확인: 이름만 같아요 (' + N.slice(0, 5).map(function (a) { return at(a) + ' ' + a.id; }).join(', ') + ')' };
    return { k: 'said', t: '직접 확인: 맞는 신청을 못 찾았어요' };
  }) };
}

/* ===== 무엇이 어떻게 바뀌었는지 (기록용) ===== */
function diff_(o, n) {
  const L = [], yn = function (v) { return v ? '켜짐' : '꺼짐'; }, add = function (what, id, a, b) { a = String(a === undefined || a === null ? '' : a); b = String(b === undefined || b === null ? '' : b); if (a !== b) L.push([what, id, a.slice(0, 500), b.slice(0, 500)]); };
  const by = function (A, id) { return (A || []).filter(function (x) { return x.id === id; })[0]; }, M = { apply: '바로 확정', approve: '승인 후 확정', info: '신청 안 받음' };
  o.courses.forEach(function (c) { if (!by(n.courses, c.id)) L.push(['교육 삭제', c.name, c.name, '']); });
  n.courses.forEach(function (c) {
    const p = by(o.courses, c.id), N = c.name; if (!p) { L.push(['교육 추가', N, '', '차수 ' + c.sessions.length + '개']); return; }
    const cn = function (cfg, id) { const x = by(cfg.courses, id); return x ? x.name : ''; };
    add('교육 이름', N, p.name, c.name); add('학생에게 보이기', N, yn(p.on !== false), yn(c.on !== false)); add('운영 주체', N, p.org, c.org); add('보관 기간', N, p.keep, c.keep);
    add('신청 방식', N, M[p.mode], M[c.mode]); add('신청 대상 제한', N, cn(o, p.req), cn(n, c.req)); add('안내 문구', N, p.info, c.info);
    p.sessions.forEach(function (x) { if (!by(c.sessions, x.id)) L.push(['차수 삭제', N, x.label + ' ' + x.date, '']); });
    c.sessions.forEach(function (x) {
      const y = by(p.sessions, x.id), t = N + ' ' + x.label; if (!y) { L.push(['차수 추가', t, '', x.date + ' 정원 ' + x.cap]); return; }
      add('차수명', t, y.label, x.label); add('날짜', t, y.date, x.date); add('시간', t, y.time, x.time); add('정원', t, y.cap, x.cap);
      add('마감', t, (o.closed || {})[x.id] ? '마감' : '열림', n.closed[x.id] ? '마감' : '열림');
    });
    const nt = function (c) { const z = c.notice || {}; return [z.title].concat((z.lines || []).map(function (l) { return l.join(': '); })).join(' / '); };
    add('공지', N, nt(p), nt(c)); add('입금 안내', N, yn(p.payOn !== false), yn(c.payOn !== false));
    [['bank', '은행'], ['acct', '계좌번호'], ['holder', '예금주'], ['fee', '교육비'], ['note', '입금 안내 문구']].forEach(function (k) { add(k[1], N, (p.pay || {})[k[0]], c.pay[k[0]]); });
    add('할인혜택', N, yn(p.add && p.add.on), yn(c.add.on));
    const ad = function (x) { return x ? x.name + ' 정가 ' + x.list + ' 할인가 ' + x.price + ' ' + yn(x.on !== false) : ''; };
    (p.addons || []).forEach(function (x) { if (!by(c.addons, x.id)) add('추가 교육', N, ad(x), ''); }); c.addons.forEach(function (x) { add('추가 교육', N, ad(by(p.addons, x.id)), ad(x)); });
    [['school', '본인 학교'], ['email', '이메일'], ['sel', '선발 학교'], ['memo', '비고']].forEach(function (k) { add('입력 항목: ' + k[1], N, yn((p.fields || {})[k[0]] !== false), yn(c.fields[k[0]])); });
  });
  return L;
}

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
function pub_(cfg, all) { const n = {}; all.forEach(function (a) { n[a.sess] = (n[a.sess] || 0) + 1; }); return { ok: true, ver: VER, courses: cfg.courses, closed: cfg.closed, rev: cfg.rev, counts: n, today: now_().slice(0, 10) }; }
function adm_(w) { const st = stamp_(), cfg = readCfg_(), all = rows_(); return Object.assign(pub_(cfg, all), { who: w, stamp: st, apps: all.map(view_), cancels: cancels_().reverse().filter(function (a, i) { return i < 200 || a.refund === '확인 필요'; }) }); }
function view_(a) { return { id: a.id, at: a.at, sess: a.sess, label: a.label, name: a.name, tel: a.tel, pw: a.pw, school: a.school, email: a.email, sel: a.sel, memo: a.memo, add: a.add, addn: a.addn, amt: a.amt, fee: a.fee, paid: a.paid, said: a.said, course: a.course, st: a.st, hist: a.hist }; }
function shut_(cfg, s, all) { return !!cfg.closed[s.id] || s.date.slice(0, 10) < now_().slice(0, 10) || all.filter(function (a) { return a.sess === s.id; }).length >= s.cap; }
function no_(m, code) { return { ok: false, code: code || 'input', msg: m }; }
function bad_() { return no_('관리자 암호가 맞지 않아요.', 'admin'); }
function dig_(t) { return String(t || '').replace(/\D/g, ''); }
function fmtTel_(t) { return t.length === 11 ? t.replace(/(\d{3})(\d{4})(\d{4})/, '$1-$2-$3') : t.length === 10 && t.slice(0, 2) !== '02' ? t.replace(/(\d{3})(\d{3})(\d{4})/, '$1-$2-$3') : t; }
function txt_(v, n) { return String(v === undefined || v === null ? '' : v).replace(/[\u0000-\u001f\u007f]/g, ' ').trim().slice(0, n); }
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
