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
const VER = '1.4.0';
const FIRST_CODE = '';          // 비워 두면 지금 암호 그대로. 적어 두면 setup 때 한 번만 이 암호로 바뀌어요.
const TZ = 'Asia/Seoul';
const SH = { app: '접수', cancel: '취소', log: '기록', cfg: '설정(수정금지)', bank: '입금내역' };
const LOGH = ['일시', '누가', '한 일', '대상', '전', '후'];
// 입금: 입금대기 → 확인중(학생이 "입금완료"를 누름) → 입금확인 / 취소: 취소완료 또는 환불대기 → 환불완료
const WAITP = '입금대기', SAID = '확인중', PAID = '입금확인', BACK = '환불대기', DONE = '환불완료';
const OLDP = { '': WAITP, '미확인': WAITP, '입금 알림': SAID }, OLDR = { '확인 필요': BACK, '처리 완료': DONE };
const HAND = '수동', BANK = '통장', FIXED = '직접 확정'; // 입금확인을 어떻게 했는지
/* 원본 탭은 칸 번호가 아니라 1번 줄 제목으로 찾아요. 칸을 끼워 넣거나 옮겨도 내용이 밀리지 않아요. */
const C = { id: '접수번호', at: '접수일시', cname: '교육', label: '차수', name: '이름', tel: '연락처', email: '이메일', pw: '비밀번호', school: '본인 학교', sel: '선발 학교', memo: '비고',
  addn: '추가 교육', fee: '교육비', amt: '추가 금액', sum: '합계', payt: '입금 상태', st: '접수 상태', histt: '변경 이력', agree: '동의 일시', course: '교육ID', sess: '차수ID', add: '추가ID', hist: '이력' };
const CA = Object.assign({}, C, { how: '확인 방법', warn: '확인 필요' });
const CX = Object.assign({}, C, { cat: '취소 일시', by: '취소한 사람', refund: '환불', how: '확인 방법', warn: '확인 필요', why: '취소 사유', acct: '환불 계좌', ramt: '환불 금액', rmemo: '환불 메모', rat: '환불 완료 일시', rby: '환불 처리' });
const LATE = ['how', 'warn', 'why', 'acct', 'ramt', 'rmemo', 'rat', 'rby']; // 1.3.0에서 뒤에 붙인 칸
const NUM = ['fee', 'amt', 'sum', 'ramt'], IDRE = /^A-\d+(-\d+)?$/;

/* ===== 설치와 관리 (편집기에서 직접 실행) ===== */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('구글 시트의 "확장 프로그램 > Apps Script"에서 열어 실행해 주세요.');
  prop_().setProperty('SS_ID', ss.getId());
  ss.setSpreadsheetTimeZone(TZ);
  [[SH.app, CA], [SH.cancel, CX]].forEach(function (x) {
    const s = ss.getSheetByName(x[0]) || ss.insertSheet(x[0]), m = cols_(s, x[1]); s.setFrozenRows(1);
    ['course', 'sess', 'add', 'hist'].forEach(function (k) { s.hideColumns(m[k] + 1, 1); });
  });
  const lg = sheet_(ss, SH.log, LOGH); [130, 150, 130, 160, 330, 330].forEach(function (w, i) { lg.setColumnWidth(i + 1, w); });
  bankSetup_(ss);
  const cs = ss.getSheetByName(SH.cfg) || ss.insertSheet(SH.cfg);
  cs.hideSheet();
  if (!prop_().getProperty('REV')) writeCfg_({ courses: [seedCourse_()], closed: {} }, 1);
  if (!prop_().getProperty('CODE_OWNER')) makeCodes_();
  if (FIRST_CODE && prop_().getProperty('FIRST') !== FIRST_CODE) { ['CODE_OWNER', 'CODE_PARTNER', 'FIRST'].forEach(function (k) { prop_().setProperty(k, FIRST_CODE); }); }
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
  prop_().setProperty('MAIL_AT', now_());
  ScriptApp.newTrigger('dailyMail').timeBased().atHour(18).everyDays(1).inTimezone(TZ).create();
  Logger.log('매일 저녁 6시쯤 새 접수가 있을 때만 메일을 보내요.');
}
function mailOff() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'dailyMail') ScriptApp.deleteTrigger(t); });
}
function dailyMail() {
  if (!MAIL_TO) return;
  const t = now_(), last = prop_().getProperty('MAIL_AT') || t;
  const n = {}; let k = 0;
  rows_().forEach(function (a) { if (a.at >= last && a.at < t) { const x = a.cname + ' / ' + a.label; n[x] = (n[x] || 0) + 1; k++; } });
  if (k) MailApp.sendEmail(MAIL_TO, '[PNB PLUS] 새 접수 ' + k + '건',
    Object.keys(n).map(function (x) { return x + ' : ' + n[x] + '건'; }).join('\n') + '\n\n자세한 내용은 앱의 관리자 화면에서 확인해 주세요.');
  prop_().setProperty('MAIL_AT', t);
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
    return out_({ ok: false, code: 'server', msg: err && err.show ? err.message : '서버에서 문제가 생겼어요. 잠시 뒤에 다시 시도해 주세요.' });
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
    return Object.assign(pub_(readCfg_(), a.all), { apps: a.mine.map(view_), gone: a.gone.map(gone_) });
  },
  change: function (q) { return lock_(function () { return change_(q); }); },
  cancel: function (q) {
    return lock_(function () {
      const a = auth_(q); if (!a.ok) return a;
      const x = a.mine.filter(function (y) { return y.id === q.id; })[0]; if (!x) return no_('신청 내역을 찾지 못했어요.');
      if (begun_(x)) return no_(BEGUN);
      const key = function (v) { return String(v || '').replace(/\s/g, '').toLowerCase(); };
      if (key(q.name) !== key(x.name)) return no_(q.name ? '이름이 신청 내용과 달라요. 신청할 때 적은 이름을 그대로 적어 주세요.' : '취소하려면 이름을 적어 주세요. 칸이 안 보이면 화면을 새로고침해 주세요.', 'name');
      const L = chain_(x, a.all); if (!same_(L, x, q.also)) return Object.assign(mine_(q), no_('함께 취소되는 교육이 바뀌었어요. 확인하고 다시 눌러 주세요.', 'chain'));
      const b = txt_(q.bank, 30), n = txt_(q.acct, 40), h = txt_(q.holder, 40), money = L.some(function (y) { return y.paid || y.said; });
      if (money && (!b || dig_(n).length < 6 || !h)) return no_('환불받을 은행, 계좌번호, 예금주를 적어 주세요.', 'acct');
      dropAll_(L, x, '학생', txt_(q.why, 100), money ? [b, n, h].map(function (v) { return v.replace(/\//g, ' '); }).join(' / ') : '');
      return mine_(q);
    });
  },
  said: function (q) { // 학생이 누르는 "입금완료". 상태는 확인중이 되고, 입금확인은 운영자가 해요.
    return lock_(function () {
      const a = auth_(q); if (!a.ok) return a;
      const x = a.mine.filter(function (y) { return y.id === q.id; })[0]; if (!x) return no_('신청 내역을 찾지 못했어요.');
      const c = readCfg_().courses.filter(function (y) { return y.id === x.course; })[0];
      if (!c || c.payOn === false) return no_('입금이 필요 없는 교육이에요.');
      if (!x.paid && x.said !== !!q.v) setPay_(x, q.v ? SAID : WAITP, '학생');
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
      if (q.k === 'paid') { if (a.paid !== !!q.v) setPay_(a, q.v ? PAID : WAITP, w, HAND); }
      else if (q.k === 'fix') setPay_(a, PAID, w, FIXED); // 금액이 달라도 사람이 보고 확정
      else if (q.k === 'warn') setWarn_(a, '', w);
      else if (q.k === 'st') { const b = a.st; a.st = q.v === '승인 대기' ? '승인 대기' : '확정'; cell_(a, 'st', a.st); log_(w, '접수 상태', a.id, b, a.st); dirty_(a.course); patch_(a); }
      else return no_('바꿀 수 없는 항목이에요.');
      return { ok: true };
    });
  },
  refund: function (q) { // to: 환불대기, 환불완료, ''(해당없음). 없으면 금액·메모·계좌만 고쳐요
    const w = who_(q); if (!w) return bad_();
    return lock_(function () {
      const a = cancels_().filter(function (x) { return x.id === q.id; })[0]; if (!a) return no_('취소 내역을 찾지 못했어요.');
      const to = q.to === undefined && q.v !== undefined ? (q.v ? DONE : BACK) : q.to;
      if (to !== undefined && ['', BACK, DONE].indexOf(to) < 0) return no_('바꿀 수 없는 항목이에요.');
      const o = {}; if (q.ramt !== undefined) o.ramt = dig_(q.ramt) === '' ? '' : Math.min(1e9, +dig_(q.ramt)); if (q.rmemo !== undefined) o.rmemo = txt_(q.rmemo, 200); if (q.acct !== undefined) o.acct = txt_(q.acct, 120);
      setRefund_(a, to === undefined ? a.refund : to, w, o);
      return { ok: true };
    });
  },
  admCancel: function (q) {
    const w = who_(q); if (!w) return bad_();
    return lock_(function () { const a = find_(q.id); if (!a) return no_('접수를 찾지 못했어요. 새로고침해 주세요.');
      const L = chain_(a, rows_()); if (!same_(L, a, q.also)) return Object.assign(adm_(w), no_('함께 취소되는 교육이 바뀌었어요. 확인하고 다시 눌러 주세요.', 'chain'));
      dropAll_(L, a, w, txt_(q.why, 100), ''); return adm_(w); });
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
  if (/\d/.test(name) || !/[가-힣A-Za-z\u00c0-\uffff]/.test(name)) return no_('이름에는 숫자를 쓸 수 없어요. 이름만 적어 주세요.');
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
  if (shut_(cfg, s, all)) return Object.assign(pub_(cfg, all), no_(soon_(s) ? '아직 접수를 시작하지 않은 차수예요.' : '방금 마감된 차수예요. 다른 차수를 선택해 주세요.', 'full'));
  const adds = c.add && c.add.on ? (c.addons || []).filter(function (x) { return x.on !== false && (q.add || []).indexOf(x.id) >= 0; }) : [];
  const amt = adds.reduce(function (m, x) { return m + (+x.price || 0); }, 0), fee = c.payOn === false ? 0 : +(c.pay && c.pay.fee) || 0;
  const t = now_(), a = { id: newId_(tel, all), at: t, cname: c.name, label: s.label + ' ' + s.date, name: name, tel: fmtTel_(tel), email: email, pw: pw,
    school: school, sel: sel, memo: on('memo') ? txt_(q.memo, 200) : '', addn: adds.map(function (x) { return x.name; }).join(', '), fee: fee, amt: amt, sum: fee + amt,
    payt: WAITP, st: c.mode === 'approve' ? '승인 대기' : '확정', histt: '', agree: t, course: c.id, sess: s.id, add: adds.map(function (x) { return x.id; }).join(','), hist: '[]' };
  put_(SH.app, CA, a);
  dirty_(c.id);
  SpreadsheetApp.flush();
  return Object.assign(mine_({ tel: tel, pw: pw }), { id: a.id });
}
function newId_(tel, all) { // 학생 고유번호: 같은 연락처면 앞 번호를 그대로 쓰고 뒤에 -2, -3을 붙여요 (취소한 신청도 셈에 넣음)
  const L = all.concat(cancels_()), mine = L.filter(function (a) { return dig_(a.tel) === tel; }).map(function (a) { return a.id.split('-'); });
  if (mine.length) {
    const b = mine.reduce(function (m, x) { return +x[1] < +m[1] ? x : m; })[1];
    return 'A-' + b + '-' + (L.reduce(function (m, a) { const x = a.id.split('-'); return x[1] === b ? Math.max(m, +(x[2] || 1)) : m; }, 1) + 1);
  }
  const seq = +(prop_().getProperty('SEQ') || 0) + 1; prop_().setProperty('SEQ', String(seq));
  return 'A-' + ('00' + seq).slice(-Math.max(3, String(seq).length));
}
function chain_(x, all) { // x를 취소하면 함께 취소할 신청 (그 교육 신청자만 받는 교육). 이미 시작한 교육은 남겨요
  const cs = readCfg_().courses, t = dig_(x.tel), L = [x];
  for (let i = 0; i < L.length; i++) cs.forEach(function (c) {
    if (c.req === L[i].course) all.forEach(function (a) { if (a.course === c.id && dig_(a.tel) === t && !begun_(a) && !L.some(function (y) { return y.id === a.id; })) L.push(a); });
  });
  return L;
}
function same_(L, x, also) { return L.filter(function (a) { return a.id !== x.id; }).every(function (a) { return (also || []).indexOf(a.id) >= 0; }); }
function change_(q) {
  const a = auth_(q); if (!a.ok) return a;
  const x = a.mine.filter(function (y) { return y.id === q.id; })[0]; if (!x) return no_('신청 내역을 찾지 못했어요.');
  if (begun_(x)) return no_(BEGUN);
  const cfg = readCfg_(), c = cfg.courses.filter(function (y) { return y.id === x.course; })[0];
  const s = c && c.sessions.filter(function (y) { return y.id === +q.sess; })[0];
  if (!s || s.id === x.sess) return no_('변경할 차수를 다시 선택해 주세요.');
  if (shut_(cfg, s, a.all)) return no_(soon_(s) ? '아직 접수를 시작하지 않은 차수예요.' : '이 차수는 마감됐어요.', 'full');
  const to = s.label + ' ' + s.date, h = x.hist.concat([{ at: now_(), from: x.label, to: to }]);
  cell_(x, 'label', to); cell_(x, 'sess', String(s.id)); cell_(x, 'hist', JSON.stringify(h));
  cell_(x, 'histt', h.map(function (y) { return y.at + ' ' + y.from + ' → ' + y.to; }).join('\n'));
  log_('학생', '차수 변경', x.id, x.label, to); dirty_(x.course);
  SpreadsheetApp.flush();
  return mine_(q);
}
function mine_(q) {
  const all = rows_(), t = dig_(q.tel), p = String(q.pw), my = function (a) { return dig_(a.tel) === t && a.pw === p; };
  return Object.assign(pub_(readCfg_(), all), { apps: all.filter(my).map(view_), gone: cancels_().filter(my).reverse().map(gone_) });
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
  const lost = cancels_().filter(function (a) { return a.refund === BACK && cur.courses.some(function (c) { return c.id === a.course; }) && !next.courses.some(function (c) { return c.id === a.course; }); })[0];
  if (lost) return back('"' + lost.cname + '"에 환불대기인 학생이 있어서 삭제하지 않았어요. 환불을 먼저 마쳐 주세요.');
  writeCfg_(next, cur.rev + 1);
  all.forEach(function (a) {
    const x = byS[a.course + '/' + a.sess], l = x.s.label + ' ' + x.s.date;
    if (a.label !== l) cell_(a, 'label', l);
    if (a.cname !== x.c.name) cell_(a, 'cname', x.c.name);
  });
  const re = Array.isArray(q.refee) ? q.refee : [], L = diff_(cur, next).map(function (d) { return [w].concat(d); }); // 교육비를 바꾸면서 입금대기 학생에게도 적용하기로 한 교육
  next.courses.forEach(function (c) {
    if (re.indexOf(c.id) < 0 || !c.payOn) return;
    all.forEach(function (a) { if (a.course === c.id && a.payt === WAITP && a.fee !== c.pay.fee) { L.push([w, '교육비 적용', a.id, String(a.sum), String(c.pay.fee + a.amt)]); cell_(a, 'fee', c.pay.fee); cell_(a, 'sum', c.pay.fee + a.amt); } });
  });
  logs_(L);
  dirty_('*');
  SpreadsheetApp.flush();
  return Object.assign({ ok: true, rev: cur.rev + 1 }, re.length ? { who: w, apps: rows_().map(admView_) } : {});
}

/* ===== 권한 ===== */
function who_(q) {
  const k = plain_(q.code), ca = CacheService.getScriptCache(), bad = (ca.get('ADMF') || '').split(',').filter(String);
  if (bad.length >= 20) return ''; // 서로 다른 암호로 20번 틀리면 10분 동안 막아요 (같은 암호를 또 보낸 건 세지 않음)
  if (k.length >= 5) {
    const o = k === plain_(prop_().getProperty('CODE_OWNER')), p = k === plain_(prop_().getProperty('CODE_PARTNER'));
    if (o || p) return o && p ? '관리자' : o ? '제작자' : '대표님'; // 암호를 같이 쓰면 누구인지 구분할 수 없어요
  }
  const x = k.slice(0, 20) || '-'; if (bad.indexOf(x) < 0) ca.put('ADMF', bad.concat(x).join(','), 600);
  Utilities.sleep(700);
  return '';
}
function plain_(s) { return String(s || '').toUpperCase().replace(/[^A-Z0-9]/g, ''); }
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
  const all = rows_(), my = function (a) { return t && p && dig_(a.tel) === t && a.pw === p; }, mine = all.filter(my), gone = cancels_().filter(my).reverse();
  if (mine.length || gone.length) { if (n) ca.remove(key); return { ok: true, all: all, mine: mine, gone: gone }; }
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
function stop_(m) { const e = new Error(m); e.show = true; return e; }
function cols_(s, M) { // 제목 → 칸 위치. 빈 시트면 제목을 새로 쓰고, 나중에 생긴 칸은 맨 뒤에 붙여요
  const n = s.getLastColumn(), h = n ? s.getRange(1, 1, 1, n).getDisplayValues()[0].map(function (v) { return v.trim(); }) : [], blank = !h.some(String), ks = Object.keys(M);
  const add = ks.filter(function (k) { return h.indexOf(M[k]) < 0; }); if (!blank) check_(s, add, M);
  if (add.length) {
    const at = blank ? 0 : h.length, w = at + add.length; if (w > s.getMaxColumns()) s.insertColumnsAfter(s.getMaxColumns(), w - s.getMaxColumns());
    s.getRange(1, at + 1, 1, add.length).setValues([add.map(function (k) { return M[k]; })]).setFontWeight('bold').setBackground('#E8EBF5');
    add.forEach(function (k, i) { h[at + i] = M[k]; });
  }
  const m = {}; ks.forEach(function (k) { m[k] = h.indexOf(M[k]); }); return m;
}
function check_(s, miss, M) {
  const bad = miss.filter(function (k) { return LATE.indexOf(k) < 0; }).map(function (k) { return M[k]; });
  if (bad.length) throw stop_('시트 "' + s.getName() + '" 탭의 1번 줄 제목(' + bad.join(', ') + ')이 지워지거나 바뀌었어요. 제목을 되돌려야 접수를 다시 쓸 수 있어요.');
}
function fmtN_(k, v) { return NUM.indexOf(k) >= 0 && v !== '' ? '#,##0' : '@'; }
function put_(n, M, a) { // 맨 아래에 한 줄 추가
  const s = sh_(n), m = cols_(s, M), w = Math.max(s.getLastColumn(), 1), V = [], F = []; for (let i = 0; i < w; i++) { V.push(''); F.push('@'); }
  Object.keys(m).forEach(function (k) { const v = a[k] === undefined || a[k] === null ? '' : a[k]; F[m[k]] = fmtN_(k, v); V[m[k]] = typeof v === 'number' && F[m[k]] !== '@' ? v : safe_(String(v)); });
  const row = s.getLastRow() + 1; room_(s, row);
  s.getRange(row, 1, 1, w).setNumberFormats([F]).setValues([V]);
}
function cell_(a, k, v) {
  const s = sh_(a.tab); if (a.m[k] === undefined) a.m = cols_(s, a.tab === SH.app ? CA : CX);
  const f = fmtN_(k, v); s.getRange(a.row, a.m[k] + 1).setNumberFormat(f).setValue(f === '@' ? safe_(String(v)) : v);
}
function table_(n, M) {
  const s = sh_(n), w = s.getLastColumn(); if (!w) throw stop_('시트 "' + n + '" 탭의 제목이 없어요. setup을 다시 실행해 주세요.');
  const V = s.getRange(1, 1, Math.max(1, s.getLastRow()), w).getDisplayValues(), h = V[0].map(function (v) { return v.trim(); }), m = {}, miss = [], ks = Object.keys(M);
  ks.forEach(function (k) { const i = h.indexOf(M[k]); if (i < 0) miss.push(k); else m[k] = i; }); check_(s, miss, M);
  return V.slice(1).map(function (r, i) {
    const a = { row: i + 2, tab: n, m: m }; ks.forEach(function (k) { a[k] = m[k] === undefined ? '' : r[m[k]]; });
    ['fee', 'amt', 'sum'].forEach(function (k) { a[k] = +String(a[k]).replace(/[^\d.-]/g, '') || 0; });
    a.payt = OLDP[a.payt] || a.payt; a.said = a.payt === SAID; a.paid = a.payt === PAID; if (a.paid && !a.how) a.how = HAND;
    a.sess = +a.sess; a.pw = ('000' + a.pw).slice(-4);
    return a;
  }).filter(function (a) { return IDRE.test(a.id); });
}
function rows_() {
  return table_(SH.app, CA).map(function (a) {
    a.add = a.add ? a.add.split(',') : []; try { a.hist = JSON.parse(a.hist || '[]'); } catch (e) { a.hist = []; }
    return a;
  });
}
function cancels_() { return table_(SH.cancel, CX).map(function (a) { a.refund = OLDR[a.refund] || a.refund; a.ramt = dig_(a.ramt); a.ramt = a.ramt === '' ? '' : +a.ramt; return a; }); }
function find_(id) { return rows_().filter(function (a) { return a.id === id; })[0]; }
function dropAll_(L, x, w, why, acct) { // 아래 줄부터 지워야 줄 번호가 밀리지 않아요
  L.slice().sort(function (a, b) { return b.row - a.row; }).forEach(function (a) { drop_(a, w, a.id === x.id ? why : x.cname + ' 취소로 함께 취소', a.paid || a.said ? acct : ''); });
}
function drop_(a, w, why, acct) {
  const o = Object.assign({}, a, { add: a.add.join(','), hist: JSON.stringify(a.hist), cat: now_(), by: w, refund: a.paid || a.said ? BACK : '', why: why, acct: acct });
  put_(SH.cancel, CX, o); SpreadsheetApp.flush();
  sh_(SH.app).deleteRow(a.row); log_(w, '신청 취소', a.id, a.label + ' · ' + a.payt, (o.refund || '취소완료') + (why ? ' · ' + why : '')); dirty_(a.course); SpreadsheetApp.flush();
}
function setRefund_(a, to, w, o) { // 환불 상태는 여기 한 곳에서만 바꿔요
  o = o || {}; const say = function (x) { return [x.refund || '해당없음', x.ramt === '' ? '' : x.ramt.toLocaleString('en-US') + '원', x.rmemo].filter(String).join(' · '); }, b = say(a), acct = a.acct;
  Object.keys(o).forEach(function (k) { if (k === 'acct' && o.acct === hideAcct_(a)) return; if (a[k] !== o[k]) { a[k] = o[k]; cell_(a, k, o[k]); } });
  if (a.refund !== to) { a.refund = to; cell_(a, 'refund', to); a.rat = to === DONE ? now_() : ''; a.rby = to === DONE ? w : ''; cell_(a, 'rat', a.rat); cell_(a, 'rby', a.rby); }
  if (b !== say(a)) log_(w, '환불', a.id, b, say(a)); if (acct !== a.acct) log_(w, '환불 계좌', a.id, '', '고침');
  dirty_(a.course); patch_(a);
}
/* 환불 계좌: 완료하면 화면에서는 바로 뒤 4자리만 보여주고, 실수로 누른 경우를 위해 7일 뒤에 시트에서도 지워요 */
function mask_(v) { return String(v).replace(/\d[\d\s-]{4,}\d/, function (x) { return '****' + dig_(x).slice(-4); }); }
function hideAcct_(a) { return a.refund === DONE ? mask_(a.acct) : a.acct; }
function wipe_() {
  const d = now_().slice(0, 10); if (prop_().getProperty('WIPE') === d) return;
  lock_(function () {
    const old = Utilities.formatDate(new Date(Date.now() - 7 * 864e5), TZ, 'yyyy-MM-dd HH:mm');
    cancels_().forEach(function (a) { if (a.refund === DONE && a.rat && a.rat < old && mask_(a.acct) !== a.acct) cell_(a, 'acct', mask_(a.acct)); });
    prop_().setProperty('WIPE', d); return { ok: true };
  });
}
function log_(w, what, id, from, to) { logs_([[w, what, id, from || '', to || '']]); }
function logs_(L) { // [누가, 한 일, 대상, 전, 후]
  if (!L.length) return;
  const s = sh_(SH.log), n = s.getLastRow() + 1, t = now_(); room_(s, n + L.length - 1);
  s.getRange(n, 1, L.length, LOGH.length).setNumberFormat('@').setValues(L.map(function (r) { return [t].concat(r.map(function (v) { return safe_(String(v)); })); }));
}
function setPay_(a, v, w, how, logs) { // 입금 상태는 여기 한 곳에서만 바꿔요. logs를 주면 기록을 모아 뒀다가 한 번에 써요
  const say = function () { return a.payt + (a.paid && a.how ? ' (' + a.how + ')' : ''); }, b = say();
  a.payt = v; a.paid = v === PAID; a.said = v === SAID; a.how = a.paid ? how || HAND : '';
  cell_(a, 'payt', v); cell_(a, 'how', a.how); if (a.warn) { a.warn = ''; cell_(a, 'warn', ''); }
  if (logs) logs.push([w, '입금 상태', a.id, b, say()]); else { log_(w, '입금 상태', a.id, b, say()); dirty_(a.course); patch_(a); }
}
function setWarn_(a, m, w, logs) {
  if (a.warn === m) return; const b = a.warn; a.warn = m; cell_(a, 'warn', m);
  if (logs) logs.push([w, '확인 필요', a.id, b, m]); else { log_(w, '확인 필요', a.id, b, m || '지움'); dirty_(a.course); patch_(a); }
}

/* ===== 교육별 시트 (보기 + 입금 체크) =====
   원본은 "접수" 탭이에요. 교육별 탭은 원본을 보기 좋게 다시 그린 것이라 언제든 새로 만들 수 있어요. */
const HUE = { no: '#FFFFFF', said: '#FFF2CC', ok: '#D9EAD3', bad: '#F4CCCC', gray: '#EFEFEF', head: '#E8EBF5', title: '#1B2559', sess: '#D5DBEF' };
const TW = 15, TH = ['입금확인', '입금 상태', '접수번호', '이름', '연락처', '본인 학교', '선발 학교', '추가 교육', '합계', '접수 상태', '확인 방법', '확인 필요', '비고', '접수일시', '비밀번호'];
const TX = ['환불완료', '환불 상태', '접수번호', '이름', '연락처', '차수', '취소 일시', '취소한 사람', '합계', '취소 전 입금', '취소 사유', '환불 계좌', '환불 금액·메모', '환불 완료', '비밀번호'];
function dirty_(id) {
  BUMP_ = true;
  const d = prop_().getProperty('DIRTY') || '';
  if (d !== '*' && d.split(',').indexOf(id) < 0) prop_().setProperty('DIRTY', id === '*' ? '*' : d ? d + ',' + id : id);
}
function syncTabs() { // 바뀐 교육만 다시 그려요 (1분마다, 시트를 열 때, 새로고침을 눌렀을 때)
  wipe_();
  if (!prop_().getProperty('DIRTY')) return;
  return lock_(function () { sync_(false); });
}
function sync_(force) {
  const d = prop_().getProperty('DIRTY') || ''; if (!d) return;
  const cfg = readCfg_(), all = rows_(), gone = cancels_(), map = tabs_(), want = d.split(','), late = [];
  const wait = +(prop_().getProperty('WAIT') || 0); // 방금 누른 체크가 아직 처리 전이면 지우지 않고 다음 차례로 미뤄요 (최대 2번)
  cfg.courses.forEach(function (c) {
    if (d !== '*' && want.indexOf(c.id) < 0) return;
    if (!force && wait < 2 && pending_(c, all, gone, map)) late.push(c.id); else draw_(c, cfg, all, gone, map, force);
  });
  Object.keys(map).forEach(function (k) {
    if (cfg.courses.some(function (c) { return c.id === k; })) return;
    const s = SS_.getSheets().filter(function (x) { return x.getSheetId() === map[k]; })[0]; if (s) SS_.deleteSheet(s); // 접수와 환불대기가 없는 교육만 삭제할 수 있어요. 취소 내역은 "취소" 탭에 남아요
    delete map[k];
  });
  prop_().setProperty('TABS', JSON.stringify(map)); prop_().setProperty('DIRTY', late.join(',')); prop_().setProperty('WAIT', String(late.length ? wait + 1 : 0));
}
function tabOf_(cid, map) { const id = (map || tabs_())[cid]; if (!id) return null; sh_(SH.app); return SS_.getSheets().filter(function (x) { return x.getSheetId() === id; })[0] || null; }
function pending_(c, all, gone, map) {
  const s = tabOf_(c.id, map), n = s ? s.getLastRow() : 0; if (!n) return false;
  return s.getRange(1, 1, n, 3).getDisplayValues().some(function (r) {
    const v = String(r[0]).toUpperCase(); if (!IDRE.test(r[2]) || (v !== 'TRUE' && v !== 'FALSE')) return false;
    const by = function (x) { return x.id === r[2]; }, a = all.filter(by)[0], g = a ? null : gone.filter(by)[0];
    return a ? c.payOn !== false && a.paid !== (v === 'TRUE') : !!g && !!g.refund && (g.refund === DONE) !== (v === 'TRUE');
  });
}
function patch_(a) { // 바뀐 학생 한 줄만 바로 고쳐요. 위쪽 합계는 1분 안에 맞춰져요.
  const s = tabOf_(a.course), n = s ? s.getLastRow() : 0; if (!n) return;
  const v = s.getRange(1, 1, n, 3).getDisplayValues(); let i = v.length - 1; while (i >= 0 && v[i][2] !== a.id) i--;
  if (i < 0 || !/^(TRUE|FALSE)$/i.test(v[i][0]) || (a.tab === SH.cancel && !a.refund)) return;
  const L = a.tab === SH.cancel ? goneLine_(a) : line_(a, true);
  s.getRange(i + 1, 1, 1, TW).setValues([L.map(safe_)]).setBackground(a.tab === SH.cancel ? hueX_(a) : hue_(a));
}
function line_(a, pay) { return [pay ? a.paid : '', pay ? a.payt : '해당없음', a.id, a.name, a.tel, a.school, a.sel, a.addn, a.sum, a.st, pay ? a.how : '', pay ? a.warn : '', a.memo, a.at, a.pw]; }
function goneLine_(a) {
  return [a.refund ? a.refund === DONE : '', a.refund || '취소완료', a.id, a.name, a.tel, a.label.split(' ')[0], a.cat, a.by, a.sum, a.paid ? '입금확인됨' : a.said ? '학생이 알리기만 함' : '입금 전', a.why, hideAcct_(a),
    [a.ramt === '' ? '' : a.ramt.toLocaleString('en-US') + '원', a.rmemo].filter(String).join(' / '), [a.rat, a.rby].filter(String).join(' · '), a.pw];
}
function hueX_(a) { return a.refund === BACK ? HUE.bad : a.refund === DONE ? HUE.gray : HUE.no; }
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
function draw_(c, cfg, all, gone, map, wide) {
  const isNew = !map[c.id], s = tab_(c, map), A = all.filter(function (a) { return a.course === c.id; }), pay = c.payOn !== false, V = [], B = [], F = [], W = [], box = [];
  const line = function (v, bg, bold, chk) {
    v = v.slice(); while (v.length < TW) v.push('');
    V.push(v.map(function (x) { return safe_(x); })); B.push(v.map(function () { return bg || HUE.no; })); W.push(v.map(function () { return bold ? 'bold' : 'normal'; }));
    F.push(v.map(function (x, i) { return typeof x === 'number' ? '#,##0' : i === 0 && chk ? 'General' : '@'; }));
    if (chk) box.push('A' + V.length);
  };
  const cap = c.sessions.reduce(function (m, x) { return m + x.cap; }, 0), num = function (L, k) { return L.filter(function (a) { return k ? a[k] : !a.paid && !a.said; }).length; };
  const fee = +(c.pay && c.pay.fee) || 0, X = gone.filter(function (a) { return a.course === c.id; }).reverse();
  line([c.name], HUE.sess, true);
  line(['', c.on === false ? '비공개' : '공개 중', (c.pay && c.pay.label) || '교육비', !pay ? '없음' : fee ? fee : '별도 안내', '총 접수', A.length + ' / ' + cap, pay ? '입금확인 ' + num(A, 'paid') : '', pay ? '확인중 ' + num(A, 'said') : '', pay && num(A, 'warn') ? '확인 필요 ' + num(A, 'warn') : '', X.filter(function (a) { return a.refund === BACK; }).length ? '환불대기 ' + X.filter(function (a) { return a.refund === BACK; }).length : '']);
  line([false, '← 누르면 새로고침', '', '', '마지막 정리', now_()], HUE.gray, false, true);
  line([]);
  line(['', '차수', '상태', '정원', '날짜', '시간', '접수', '남은 자리', '입금확인', '확인중', '입금대기', '접수시작일', '접수마감일'], HUE.head, true);
  c.sessions.forEach(function (x) {
    const L = A.filter(function (a) { return a.sess === x.id; });
    line(['', x.label, !shut_(cfg, x, all) ? '열림' : !cfg.closed[x.id] && soon_(x) ? '예정' : '마감', x.cap, x.date, x.time, L.length, Math.max(0, x.cap - L.length)].concat(pay ? [num(L, 'paid'), num(L, 'said'), num(L)] : ['', '', '']).concat([x.open || '', x.due || '']));
  });
  c.sessions.forEach(function (x) {
    const L = A.filter(function (a) { return a.sess === x.id; }); if (!L.length) return;
    line([]);
    line([x.label + '  ' + x.date + '  ·  ' + L.length + '명'], HUE.sess, true);
    line(TH, HUE.head, true);
    L.forEach(function (a) { line(line_(a, pay), pay ? hue_(a) : HUE.no, false, pay); });
  });
  if (X.length) {
    line([]); line(['취소 · 환불  ·  ' + X.length + '명'], HUE.sess, true); line(TX, HUE.head, true);
    X.slice(0, 300).forEach(function (a) { line(goneLine_(a), hueX_(a), false, !!a.refund); });
  }
  const n = V.length; room_(s, n);
  if (isNew || wide) [70, 90, 90, 90, 170, 120, 130, 130, 90, 120, 130, 260, 180, 170, 80].forEach(function (w, k) { s.setColumnWidth(k + 1, w); });
  const old = Math.max(s.getLastRow(), n), whole = s.getRange(1, 1, old, TW);
  whole.clearContent(); whole.clearDataValidations(); whole.setBackground(HUE.no);
  s.getRangeList(box).insertCheckboxes();
  s.getRange(1, 1, n, TW).setNumberFormats(F).setBackgrounds(B).setFontWeights(W).setValues(V);
}
function hue_(a) { return a.warn ? HUE.bad : a.paid ? HUE.ok : a.said ? HUE.said : HUE.no; }
function warn_(s, open, why) {
  if (!s) return;
  s.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(function (p) { p.remove(); });
  const p = s.protect().setDescription(why).setWarningOnly(true);
  if (open) p.setUnprotectedRanges(open.map(function (x) { return s.getRange(x); }));
}

/* 시트에서 누른 것 처리. 누가 눌러도 이 코드를 설치한 계정으로 실행돼요. */
function onSheetOpen() { syncTabs(); }
function onOpen() { // 시트 위쪽 메뉴(도움말 옆)
  SpreadsheetApp.getUi().createMenu('💊 PNB PLUS').addItem('✅ 입금 맞추기', 'menuMatch').addItem('🧹 붙여 넣은 입금내역 비우기', 'menuClear').addSeparator().addItem('🔄 교육 명단 새로고침', 'menuSync').addItem('🔑 관리자 암호 바꾸기', 'menuCode').addToUi();
}
function menuMatch() {
  const ui = SpreadsheetApp.getUi(), s = sh_(SH.bank); go_(SH.bank);
  const r = lock_(function () { return bankRun_(s, false); });
  if (!r.ok) return ui.alert(r.msg);
  const look = (r.look ? '\n직접 확인할 것 ' + r.look + '건 (노랑·빨강)' : '') + (r.lone.length ? '\n\n통장에서 못 찾은 수동확인 ' + r.lone.length + '명 : ' + r.lone.slice(0, 10).join(', ') + (r.lone.length > 10 ? ' …' : '') + '\n(현금이거나 다른 날짜 내역일 수 있어요. 체크는 그대로예요.)' : '');
  if (!r.k) return ui.alert('새로 맞는 입금이 없어요.' + look);
  if (ui.alert('입금 맞추기', '이름, 뒤 4자리, 금액이 모두 맞아요 (초록)\n' + Object.keys(r.by).map(function (n) { return '  ' + n + ' : ' + r.by[n] + '명'; }).join('\n') + (r.up ? '\n그중 수동확인 ' + r.up + '명은 통장확인으로 바뀌어요' : '') + look + '\n\n초록 ' + r.k + '건을 통장확인으로 처리할까요?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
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
function menuCode() {
  const ui = SpreadsheetApp.getUi(), set = [];
  for (const x of [['CODE_OWNER', '제작자'], ['CODE_PARTNER', '대표님']]) {
    const r = ui.prompt(x[1] + ' 암호 바꾸기', '새 암호를 적어 주세요. 영어와 숫자를 섞어 5글자 이상이에요. (대소문자는 구분하지 않아요)\n비워 두면 지금 암호를 그대로 써요.', ui.ButtonSet.OK_CANCEL);
    if (r.getSelectedButton() !== ui.Button.OK) return ui.alert('바꾸지 않았어요.');
    const v = r.getResponseText().trim().toUpperCase(); if (!v) continue;
    if (!/^[A-Z0-9]{5,20}$/.test(v) || !/[A-Z]/.test(v) || !/\d/.test(v)) return ui.alert('영어와 숫자를 섞어 5글자 이상으로 적어 주세요. 바꾸지 않았어요.');
    set.push([x, v]);
  }
  set.forEach(function (s) { prop_().setProperty(s[0][0], s[1]); });
  if (set.length) { CacheService.getScriptCache().remove('ADMF'); logs_(set.map(function (s) { return ['시트에서', '관리자 암호 변경', s[0][1], '', '']; })); }
  ui.alert(set.length ? set.map(function (s) { return s[0][1]; }).join(', ') + ' 암호를 바꿨어요. 예전 암호는 바로 막혀요.' : '바꾼 암호가 없어요.');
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
    const w = editor_(e), h = g.getNumRows(), v = s.getRange(g.getRow(), 1, h, 3).getDisplayValues(), all = rows_(), gone = cancels_(), done = [];
    if (one && g.getRow() === 3) { dirty_(cid); sync_(true); return { ok: true, msg: '새로 정리했어요.' }; }
    let miss = one && String(v[0][0]).toUpperCase() !== String(e.value).toUpperCase(); // 누르는 사이에 명단이 다시 그려진 경우
    if (!miss) v.forEach(function (x) {
      if (!IDRE.test(x[2])) return;
      const by = function (y) { return y.id === x[2] && y.course === cid; }, a = all.filter(by)[0], to = String(x[0]).toUpperCase() === 'TRUE';
      if (!a) {
        const r = gone.filter(by)[0]; if (!r) { miss = true; return; }
        if (r.refund && (r.refund === DONE) !== to) { setRefund_(r, to ? DONE : BACK, w); done.push(r.name + (to ? ' 환불완료' : ' 환불대기로 되돌림')); }
        return;
      }
      if (a.paid !== to) { setPay_(a, to ? PAID : WAITP, w, HAND); done.push(a.name + (to ? ' 입금확인' : ' 입금확인 해제')); }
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
const BK = { row: 4, max: 30, wide: 4, head: ['거래일시', '적요', '입금액'] }; // A4부터 은행 화면 그대로 붙여 넣고(잔액은 있어도 없어도 됨), 결과는 그 오른쪽 옆에
const RES = /^(맞음|입금확인 완료|직접 확인:|금액이 달라요|교육비가 0원|같은 학생 입금이|이미 (입금|통장|직접)|수동으로 체크했는데)/;
function bankSetup_(ss) {
  const isNew = !ss.getSheetByName(SH.bank), s = isNew ? ss.insertSheet(SH.bank) : ss.getSheetByName(SH.bank);
  if (!isNew && s.getRange(3, 1).getDisplayValues()[0][0] === '결과') { s.deleteColumns(1, 3); isNew_(s); } // 예전 모양이면 왼쪽 결과 칸을 없애 붙여 넣은 내용을 A열로 당김
  if (isNew) isNew_(s);
  s.getRange(1, 1, 3, s.getMaxColumns()).clearDataValidations().clearContent().setBackground(HUE.sess);
  s.getRange(1, 1, 2, 1).setValues([['쓰는 법 : ① A4 칸에 은행 입금내역을 그대로 붙여 넣기  →  ② 맨 위 메뉴(도움말 옆) 💊 PNB PLUS → 입금 맞추기'], ['초록 = 맞음    노랑·빨강 = 통장을 보고 교육 탭에서 직접 확인    회색 = 이미 확인된 학생    수동으로 체크한 학생도 통장과 다시 맞춰 봐요']]).setFontWeight('bold');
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
  if (pc >= 0) T.forEach(function (r) { if (/^A-\d/.test(r[pc + 1] || '')) r[pc + 1] = r[pc + 2] = ''; });
  let w = BK.head.length; T.forEach(function (v) { for (let j = v.length; j > w; j--) if (String(v[j - 1]).trim()) { w = j; break; } });
  if (w + 3 > s.getMaxColumns()) s.insertColumnsAfter(s.getMaxColumns(), w + 3 - s.getMaxColumns());
  const all = rows_(), M = match_(T, all, readCfg_(), w, cancels_()); if (!M) return no_('어느 칸이 입금액인지 알 수 없어요. 은행의 제목 줄(입금액이 적힌 줄)까지 같이 붙여 넣어 주세요.');
  const R = M.R, cnt = {}, seen = {}, logs = [], ids = function (x) { return (x.L || []).map(function (a) { return a.id; }).join(', '); };
  let k = 0, up = 0, look = 0, by = ''; try { by = ' (' + Session.getEffectiveUser().getEmail() + ')'; } catch (x) { /* 알 수 없으면 비워 둠 */ }
  const who = '입금 맞추기' + by, once = function (x, f) { x.L.forEach(function (a) { if (!seen[a.id]) { seen[a.id] = 1; f(a); } }); };
  R.forEach(function (x, i) {
    if (x.k === 'ok' && !commit) once(x, function (a) { k++; if (a.paid) up++; cnt[a.cname] = (cnt[a.cname] || 0) + 1; });
    else if (x.k === 'ok' && old[i][1] === ids(x) && /^맞음/.test(old[i][0])) { once(x, function (a) { setPay_(a, PAID, who, BANK, logs); k++; }); x.t = x.t.replace('맞음', '입금확인 완료'); } // 화면에 초록으로 보였던 학생만 확정
    if (x.k === 'bad' || x.k === 'said') look++;
    if (x.warn) setWarn_(x.L[0], x.warn, who, logs); // 관리자 화면과 교육 탭에도 빨강으로
  });
  const lone = all.filter(function (a) { return a.paid && a.how === HAND && !a.warn && !M.hit[a.id] && M.pay[a.id]; });
  bankHead_(s, !M.own, w + 1);
  if (s.getMaxColumns() > w + 3) s.getRange(BK.row, w + 4, n, s.getMaxColumns() - w - 3).clearContent().setBackground(HUE.no);
  s.getRange(BK.row, w + 1, n, 3).setNumberFormat('@').setValues(R.map(function (x) { return [x.t, ids(x), x.L && x.L[0] ? safe_(x.L[0].name) : '']; }));
  s.getRange(BK.row, 1, n, w + 3).setBackgrounds(R.map(function (x) { return Array.from({ length: w + 3 }, function () { return x.k ? HUE[x.k] : HUE.no; }); }));
  logs_(logs); if (logs.length) dirty_('*');
  if (logs.length) sync_(true);
  if (commit) { return { ok: true, msg: k ? k + '건 입금확인했어요. 교육 탭과 앱에도 체크됐어요.' : '체크할 학생이 없어요. 다시 맞춰 봐 주세요.' }; }
  return { ok: true, k: k, up: up, look: look, by: cnt, lone: lone.map(function (a) { return a.name; }) };
}
/* 한 줄씩 결과: ok 초록(이름+뒤 4자리+금액 일치) / said 노랑(사람이 확인) / bad 빨강(금액 다름, 중복) / gray 이미 확인됨 */
function match_(T, all, cfg, w, gone) {
  const key = function (v) { return String(v).replace(/\s|\(.*?\)|\[.*?\]/g, ''); }, amt = function (v) { const t = String(v).replace(/[\s,₩원+]/g, ''); return /^-?\d+(\.0+)?$/.test(t) ? +t : 0; };
  let h = -1, col = -1;
  for (let i = 0; i < Math.min(T.length, 30) && h < 0; i++) [/^(입금|입금액|입금금액|맡기신금액|받으신금액|받은금액)$/, /^거래금액$/].forEach(function (re) {
    if (h < 0) { const j = T[i].findIndex(function (v) { return re.test(key(v)); }); if (j >= 0) { h = i; col = j; } }
  });
  const own = h >= 0;
  if (!own) { // 제목 줄 없이 내용만 넣은 경우: 3번 줄 순서(거래일시·적요·입금액)로 읽어요. 칸이 더 많거나 출금 칸처럼 보이면 읽지 않아요.
    if (w > BK.wide || !T.some(function (r) { return amt(r[2]) > 0; }) || T.some(function (r) { return amt(r[1]) || (!amt(r[2]) && amt(r[3])); })) return null;
    col = 2;
  }
  const payOf = function (a) { const c = cfg.courses.filter(function (x) { return x.id === a.course; })[0]; return !!c && c.payOn !== false; }, P = all.filter(payOf), Q = all.filter(function (a) { return !payOf(a); });
  P.concat(Q, gone).forEach(function (a) {
    const n0 = a.name.replace(/\s/g, ''), nm = Array.from(n0).map(function (x) { return x.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }).join('\\s*'), d = dig_(a.tel).slice(-4);
    if (!/[^\d\W]|[^\x00-\x7f]/.test(n0)) { a.re = a.rn = /$^/; return; } // 숫자뿐인 이름은 계좌번호와 헷갈려서 맞추지 않아요
    a.re = new RegExp('(^|[^가-힣A-Za-z])' + nm + '\\s*[-_/.]?\\s*' + d + '(?!\\d)|(^|\\D)' + d + '\\s*[-_/.]?\\s*' + nm + '(?![가-힣A-Za-z])');
    a.rn = new RegExp('(^|[^가-힣A-Za-z])' + nm + '(?![가-힣A-Za-z])');
  });
  const used = {}, back = {}, hitBy = {}, pay = {}, W = function (n) { return n.toLocaleString('en-US') + '원'; }, sum = function (L) { return L.reduce(function (x, a) { return x + a.sum; }, 0); };
  P.forEach(function (a) { pay[a.id] = 1; });
  const at = function (a) { return a.cname + ' ' + a.label.split(' ')[0]; }, idList = function (L) { return L.slice(0, 5).map(function (a) { return at(a) + ' ' + a.id; }).join(', '); };
  const R = T.map(function (r, i) {
    const m = amt(r[col]);
    if (i <= h || m <= 0 || r.some(function (v) { return /^(출금|지급|이체출금)$/.test(key(v)); })) return { k: '', t: '' };
    const txt = r.filter(function (v, j) { return j !== col; }).map(String), hit = function (A, re) { return A.filter(function (a) { return txt.some(function (v) { return a[re].test(v); }); }); };
    const M = hit(P, 're'); M.forEach(function (a) { hitBy[a.id] = 1; });
    const open = M.filter(function (a) { return !(a.paid && a.how !== HAND) && !used[a.id]; }), eq = open.filter(function (a) { return a.sum > 0 && a.sum === m; }); // 수동확인도 통장과 다시 맞춰요
    const ok = function (L, why) { L.forEach(function (a) { used[a.id] = 1; }); return { k: 'ok', L: L, t: '맞음 · ' + L.map(at).join(' + ') + ' · ' + W(m) + (why || '') }; };
    const told = eq.filter(function (a) { return a.said || a.paid; });
    if (eq.length === 1) return ok(eq);
    if (told.length === 1) return ok(told, ' (입금했다고 알린 교육)'); // 금액이 같은 교육이 여러 개면 학생이 "입금완료"를 눌렀거나 수동으로 체크한 쪽
    if (eq.length > 1) return { k: 'said', t: '직접 확인: 금액이 같은 신청이 ' + eq.length + '건 (' + idList(eq) + ')' };
    if (open.length > 1 && sum(open) === m && open.every(function (a) { return a.sum > 0; })) return ok(open, ' (합쳐서 입금)');
    if (open.length) return open.every(function (a) { return a.sum; }) ? { k: 'bad', L: open, m: m } : { k: 'bad', L: open, t: '교육비가 0원인 신청이 있어 금액을 맞춰 볼 수 없어요' };
    if (M.some(function (a) { return used[a.id]; })) return { k: 'bad', L: M.slice(0, 1), t: '같은 학생 입금이 또 있어요' };
    if (M.length) { // 이미 통장으로 맞췄거나 사람이 확정한 학생
      const e = M.filter(function (a) { return a.sum === m; }), g = e.length ? e : sum(M) === m ? M : null;
      if (g) { const x = g.filter(function (a) { return !back[a.id]; }); if (!x.length) return { k: 'bad', L: g.slice(0, 1), t: '같은 학생 입금이 또 있어요' }; (e.length ? x.slice(0, 1) : x).forEach(function (a) { back[a.id] = 1; }); return { k: 'gray', L: x.slice(0, 1), t: '이미 입금확인된 학생' }; }
      if (M.every(function (a) { return a.how === FIXED; })) return { k: 'gray', L: M.slice(0, 1), t: '이미 직접 확정한 학생' };
      return { k: 'bad', L: M, m: m, set: true };
    }
    const N = hit(P, 'rn').filter(function (a) { return !a.paid; }), G = hit(gone, 're'), off = hit(Q, 're');
    if (off.length) return { k: 'said', t: '직접 확인: 입금 안내가 꺼져 있는 교육이에요 (' + idList(off) + ')' };
    if (G.length) return { k: 'said', t: '직접 확인: 취소한 학생이에요 (' + G.slice(-3).map(function (a) { return a.id + ' ' + (a.refund || '취소완료'); }).join(', ') + ')' };
    if (N.length) return { k: 'said', t: '직접 확인: 이름만 같아요 (' + idList(N) + ')' };
    return { k: 'said', t: '직접 확인: 맞는 신청을 못 찾았어요' };
  });
  const grp = {}; R.forEach(function (x) { if (x.m) { const g = x.L.map(function (a) { return a.id; }).join(); (grp[g] = grp[g] || []).push(x); } }); // 나눠서 보낸 입금은 합계로 한 번 더 봐요
  Object.keys(grp).forEach(function (g) {
    const X = grp[g], L = X[0].L, tot = X.reduce(function (n, x) { return n + x.m; }, 0), need = sum(L), late = L.some(function (a) { return used[a.id]; });
    if (tot === need && !late && X.length > 1) { X.forEach(function (x) { x.k = X[0].set ? 'gray' : 'ok'; x.t = X[0].set ? '이미 입금확인된 학생 (나눠서 입금)' : '맞음 · ' + L.map(at).join(' + ') + ' · ' + W(x.m) + ' (나눠서 입금, 합계 ' + W(tot) + ')'; }); return; }
    const hand = !X[0].set && L.length === 1 && L[0].paid, want = L.map(function (a) { return (L.length > 1 ? at(a) + ' ' : '') + W(a.sum); }).join(', ');
    X.forEach(function (x) { x.t = (hand ? '수동으로 체크했는데 금액이 달라요. ' : X[0].set ? '이미 통장확인된 학생인데 금액이 달라요. ' : '금액이 달라요. ') + '입금 ' + W(x.m) + (X.length > 1 ? ' (합계 ' + W(tot) + ')' : '') + ' / 신청 ' + want + '. 확인해 주세요'; });
    if (L.length === 1 && !X[0].set && !late) X[0].warn = (hand ? '수동으로 체크했는데 금액이 달라요. ' : '통장 금액이 달라요. ') + '입금 ' + W(tot) + ' / 신청 ' + want;
  });
  return { own: own, R: R, hit: hitBy, pay: pay };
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
      add('차수명', t, y.label, x.label); add('날짜', t, y.date, x.date); add('시간', t, y.time, x.time); add('정원', t, y.cap, x.cap); add('접수시작일', t, y.open || '', x.open); add('접수마감일', t, y.due || '', x.due);
      add('마감', t, (o.closed || {})[x.id] ? '마감' : '열림', n.closed[x.id] ? '마감' : '열림');
    });
    const nt = function (c) { const z = c.notice || {}; return [z.title].concat((z.lines || []).map(function (l) { return l.join(': '); })).join(' / '); };
    add('공지', N, nt(p), nt(c)); add('입금 안내', N, yn(p.payOn !== false), yn(c.payOn !== false)); add('금액 이름', N, (p.pay || {}).label || '교육비', c.pay.label || '교육비');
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
        const D = /^\d{4}-\d\d-\d\d$/, op = D.test(s.open || '') ? s.open : '', du = D.test(s.due || '') ? s.due : '';
        if ((du && du > String(s.date).slice(0, 10)) || (op && op > (du || String(s.date).slice(0, 10)))) bad = true;
        return { id: n(s.id), label: txt_(s.label, 40), date: String(s.date), time: txt_(s.time, 60), cap: Math.max(1, n(s.cap)), open: op, due: du, need: s.need === true };
      }),
      notice: { title: txt_(nt.title, 100), lines: (nt.lines || []).slice(0, 30).map(function (l) { return [txt_(l[0], 30), txt_(l[1], 500)]; }), at: nt.at ? txt_(nt.at, 20) : null },
      pay: { bank: txt_(p.bank, 30), acct: txt_(p.acct, 40).replace(/['"\\<>]/g, ''), holder: txt_(p.holder, 40), label: p.label === '보험료' ? '보험료' : '교육비', fee: n(p.fee), note: txt_(p.note, 300) },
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
function adm_(w) { const st = stamp_(), cfg = readCfg_(), all = rows_(); return Object.assign(pub_(cfg, all), { who: w, stamp: st, apps: all.map(admView_), cancels: cancels_().reverse().filter(function (a, i) { return i < 200 || a.refund === BACK; }).map(admGone_) }); }
function view_(a) { return { id: a.id, at: a.at, sess: a.sess, label: a.label, name: a.name, tel: a.tel, pw: a.pw, school: a.school, email: a.email, sel: a.sel, memo: a.memo, add: a.add, addn: a.addn, amt: a.amt, fee: a.fee, paid: a.paid, said: a.said, course: a.course, st: a.st, hist: a.hist }; }
function admView_(a) { return Object.assign(view_(a), { how: a.how, warn: a.warn }); } // 학생에게는 보내지 않는 것까지
function gone_(a) { return { id: a.id, at: a.at, cname: a.cname, label: a.label, name: a.name, addn: a.addn, sum: a.sum, pay: a.payt, cat: a.cat, by: a.by === '학생' ? '본인' : '운영자', why: a.why, refund: a.refund, acct: hideAcct_(a), ramt: a.ramt, rat: a.rat }; }
function admGone_(a) { return Object.assign(gone_(a), { by: a.by, course: a.course, tel: a.tel, email: a.email, school: a.school, sel: a.sel, memo: a.memo, pw: a.pw, rmemo: a.rmemo, rby: a.rby }); }
// 새로 만든 차수(need)는 접수마감일을 넣어야 열려요. 예전 차수는 마감일이 없으면 교육 시작일까지 받아요.
function soon_(s) { return !!s.open && s.open > now_().slice(0, 10); }
function shut_(cfg, s, all) { const t = now_().slice(0, 10); return !!cfg.closed[s.id] || s.date.slice(0, 10) < t || (!!s.due && s.due < t) || (!!s.need && !s.due) || soon_(s) || all.filter(function (a) { return a.sess === s.id; }).length >= s.cap; }
function no_(m, code) { return { ok: false, code: code || 'input', msg: m }; }
function bad_() { return no_((CacheService.getScriptCache().get('ADMF') || '').split(',').length >= 20 ? '관리자 암호를 여러 번 틀려 잠겼어요. 10분 뒤에 다시 시도해 주세요. 그동안 구글 시트는 쓸 수 있어요.' : '관리자 암호가 맞지 않아요.', 'admin'); }
function dig_(t) { return String(t || '').replace(/\D/g, ''); }
function fmtTel_(t) { return t.length === 11 ? t.replace(/(\d{3})(\d{4})(\d{4})/, '$1-$2-$3') : t.length === 10 && t.slice(0, 2) !== '02' ? t.replace(/(\d{3})(\d{3})(\d{4})/, '$1-$2-$3') : t; }
function txt_(v, n) { return String(v === undefined || v === null ? '' : v).replace(/[\u0000-\u001f\u007f]/g, ' ').trim().slice(0, n); }
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
