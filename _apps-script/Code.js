/**
 * 은하감귤체험농장 귤 주문 시스템 (구글 시트 + Apps Script)
 * 손님 주문서:   웹 앱 주소            (일반 주문)
 *               웹 앱 주소?mode=onsite (현장 주문)
 *               웹 앱 주소?mode=group  (단체 주문)
 * 직원 확인:     웹 앱 주소?page=staff
 * 처음 한 번: 위쪽 함수 목록에서 setup 을 골라 실행하세요.
 */

const SH = { set: '설정', ord: '주문' };
const ORD_H = ['주문번호','접수일시','구분','단체명','보내는분','보내는분연락처','결제방법','입금자명',
  '받는곳','본인수령','받는분','받는분연락처','우편번호','주소','상세주소','배송메모',
  '품종','무게','사이즈','포장','수량','금액','주문합계','최종금액','결제확인','확인시각','송장작성'];
const INV_H = ['보내는분성명','보내는분전화번호','보내는분기타연락처','보내는분주소(전체, 분할)','받는분성명',
  '받는분전화번호','받는분기타연락처','받는분주소(전체, 분할)','품목명','박스수량','배송메세지1'];
const CHK_H = ['구분', '주문번호'].concat(INV_H);
const C = Object.fromEntries(ORD_H.map((h, i) => [h, i]));
const MODES = { basic: '일반', onsite: '현장', group: '단체' };
const TYPE_COLOR = { '일반': '#e8f0fe', '현장': '#fde2c4', '단체': '#dff2e1' };

/* ---------- 열 너비 ---------- */
const WIDTH = {
  '주문번호': 95, '접수일시': 125, '구분': 55, '단체명': 90, '보내는분': 75, '보내는분연락처': 115, '결제방법': 70, '입금자명': 80,
  '받는곳': 50, '본인수령': 60, '받는분': 75, '받는분연락처': 115, '우편번호': 65, '주소': 320, '상세주소': 170, '배송메모': 160,
  '품종': 65, '무게': 50, '사이즈': 75, '포장': 60, '수량': 45, '금액': 80, '주문합계': 85, '최종금액': 85, '결제확인': 70, '확인시각': 125, '송장작성': 125,
  '보내는분성명': 120, '보내는분전화번호': 115, '보내는분기타연락처': 120, '보내는분주소(전체, 분할)': 340, '받는분성명': 90,
  '받는분전화번호': 115, '받는분기타연락처': 120, '받는분주소(전체, 분할)': 380, '품목명': 130, '박스수량': 65, '배송메세지1': 180,
};
function widths_(sh) {
  if (!sh || sh.getLastColumn() < 1) return;
  sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].forEach((h, i) => { if (WIDTH[h]) sh.setColumnWidth(i + 1, WIDTH[h]); });
}
/** 이미 설치한 시트에 열 너비를 한 번에 맞춰요. 함수 목록에서 fixWidths 를 골라 실행하세요. */
function fixWidths() {
  widths_(SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.ord));
  ['직원확인', '롯데송장'].forEach(k => { const b = bookFor_(k, false); if (b) b.getSheets().forEach(widths_); });
}

/* ---------- 처음 설정 ---------- */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(SH.set);
  if (!s) s = ss.insertSheet(SH.set);
  s.clear();
  const info = [
    ['농장 이름', '은하감귤체험농장'],
    ['농장 연락처1', '010-2955-3443'],
    ['농장 연락처2', '064-792-0008'],
    ['농장 주소', '제주도 서귀포시 안덕면 덕수서로 250 은하감귤체험농장'],
    ['입금 은행', '농협'],
    ['계좌번호', '356-1374-5346-23'],
    ['예금주', '고수양'],
    ['택배사', '롯데택배'],
    ['주문서 안내 문구', '여러 곳, 여러 박스도 한 번에 주문하세요.'],
    ['직원 비밀번호', '0000'],
  ];
  s.getRange('A1').setValue('주문서 설정 (B열 값과 아래 품목표만 고치면 주문서에 바로 반영돼요)').setFontWeight('bold').setFontSize(13);
  s.getRange(3, 1, info.length, 2).setValues(info);
  s.getRange(3, 1, info.length, 1).setFontWeight('bold');
  s.getRange(3, 2, info.length, 1).setBackground('#fff6d6');
  const top = 3 + info.length + 1;
  s.getRange(top, 1).setValue('판매 품목 (한 줄이 주문서의 선택지 하나예요. 판매중을 X로 바꾸면 숨겨져요. 사이즈 이름이 "기타"면 직접 입력 칸이 나와요)').setFontWeight('bold');
  const prod = [
    ['품종', '무게', '사이즈', '포장방식', '가격', '판매중'],
    ['조생귤', '5kg', '혼합', '가정용', 20000, 'O'],
    ['조생귤', '10kg', '혼합', '가정용', 30000, 'O'],
    ['조생귤', '10kg', '기타', '가정용', 20000, 'O'],
    ['조생귤', '5kg', '작은사이즈', '가정용', 20000, 'X'],
    ['조생귤', '10kg', '혼합', '선물용', 30000, 'X'],
  ];
  s.getRange(top + 1, 1, prod.length, 6).setValues(prod);
  s.getRange(top + 1, 1, 1, 6).setFontWeight('bold').setBackground('#f4a340').setFontColor('#ffffff');
  s.getRange(top + 2, 1, 40, 6).setBackground('#fff6d6');
  s.getRange(top + 2, 5, 40, 1).setNumberFormat('#,##0');
  s.setColumnWidth(1, 150); s.setColumnWidth(2, 380);
  const links = ['직원확인', '롯데송장'].map(k => [k + ' 파일', bookFor_(k, true).getUrl()]);
  s.getRange(top + 1 + prod.length + 42, 1, 2, 2).setValues(links);
  s.getRange(top + 1 + prod.length + 41, 1).setValue('날짜별 탭이 쌓이는 파일 (자동으로 만들어졌어요)').setFontWeight('bold');
  const blank = ss.getSheets().find(x => /^(시트|Sheet)\s?1$/.test(x.getName()) && x.getLastRow() === 0);
  if (blank && ss.getSheets().length > 1) ss.deleteSheet(blank);
  ss.setActiveSheet(s);

  let o = ss.getSheetByName(SH.ord);
  if (!o) o = ss.insertSheet(SH.ord);
  if (o.getLastRow() <= 1) {
    o.clear();
    o.getRange(1, 1, 1, ORD_H.length).setValues([ORD_H]).setFontWeight('bold').setBackground('#f4a340').setFontColor('#ffffff');
    o.setFrozenRows(1);
  }
  widths_(o);
}

/** 결제 확인한 날짜 탭 (예: "26.12.16(수)"), 파일 2개에 따로
 *  직원확인 파일 : 구분·주문번호 + 롯데 양식 (나중에 확인용)
 *  롯데송장 파일 : 롯데 양식 11칸만 (그대로 내려받아 업로드) */
/** 직원확인 / 롯데송장 파일 (없으면 새로 만들어요) */
function bookFor_(kind, create) {
  const props = PropertiesService.getScriptProperties(), key = 'book_' + kind;
  const id = props.getProperty(key);
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) { if (!create) return null; } }
  if (!create) return null;
  const b = SpreadsheetApp.create(readSettings_().farm + ' ' + kind);
  props.setProperty(key, b.getId());
  return b;
}

function daySheet_(date, kind, create) {
  const ss = bookFor_(kind, create); if (!ss) return null;
  const d = date instanceof Date ? date : new Date(date);
  const wd = '일월화수목금토'.charAt(Number(Utilities.formatDate(d, 'Asia/Seoul', 'u')) % 7);
  const name = Utilities.formatDate(d, 'Asia/Seoul', 'yy.MM.dd') + '(' + wd + ')';
  let v = ss.getSheetByName(name);
  if (!v && create) {
    const first = ss.getSheets()[0];
    if (ss.getSheets().length === 1 && first.getLastRow() === 0 && /^(시트|Sheet)\s?1$/.test(first.getName())) v = first.setName(name);
    else v = ss.insertSheet(name, 0);
    const h = kind === '직원확인' ? CHK_H : INV_H;
    v.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#f0f0f0');
    v.setFrozenRows(1);
    widths_(v);
  }
  return v;
}

function removeRows_(sh, width, keys) {
  if (!sh || sh.getLastRow() < 2 || !keys.length) return;
  const iv = sh.getRange(2, 1, sh.getLastRow() - 1, width).getDisplayValues();
  for (let i = iv.length - 1; i >= 0 && keys.length; i--) {
    const at = keys.indexOf(iv[i].join('\u0001'));
    if (at >= 0) { sh.deleteRow(i + 2); keys.splice(at, 1); }
  }
}

/* ---------- 설정 읽기 ---------- */
function readSettings_() {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.set);
  const vals = s.getDataRange().getValues();
  const kv = {}; let pRow = -1;
  vals.forEach((r, i) => {
    const k = String(r[0]).trim();
    if (k === '품종' && String(r[1]).trim() === '무게') pRow = i;
    else if (pRow < 0 && k) kv[k] = r[1];
  });
  const products = [];
  if (pRow >= 0) for (let i = pRow + 1; i < vals.length; i++) {
    const r = vals[i]; if (!String(r[0]).trim()) break;
    if (!String(r[1]).trim() || !(Number(r[4]) > 0)) continue;
    if (String(r[5]).trim().toUpperCase() === 'X') continue;
    products.push({ variety: String(r[0]).trim(), weight: String(r[1]).trim(), size: String(r[2]).trim(), pack: String(r[3]).trim(), price: Number(r[4]) || 0 });
  }
  const str = k => String(kv[k] == null ? '' : kv[k]).trim();
  return {
    farm: str('농장 이름'), phones: [str('농장 연락처1'), str('농장 연락처2')].filter(String), addr: str('농장 주소'),
    bank: str('입금 은행'), account: str('계좌번호'), holder: str('예금주'), courier: str('택배사'),
    notice: str('주문서 안내 문구'), pin: str('직원 비밀번호'), products,
  };
}

/* ---------- 웹 페이지 ---------- */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.api) return api_(p);
  const cfg = readSettings_();
  if (p.page === 'staff') {
    const t = HtmlService.createTemplateFromFile('Staff');
    t.farm = cfg.farm;
    t.sheetUrl = SpreadsheetApp.getActiveSpreadsheet().getUrl();
    const ck = bookFor_('직원확인', false), lt = bookFor_('롯데송장', false);
    t.chkUrl = ck ? ck.getUrl() : t.sheetUrl; t.lotUrl = lt ? lt.getUrl() : t.sheetUrl;
    return t.evaluate().setTitle(cfg.farm + ' 직원 확인').addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  const mode = MODES[p.mode] ? p.mode : 'basic';
  const pub = Object.assign({}, cfg); delete pub.pin;
  pub.mode = mode;
  const t = HtmlService.createTemplateFromFile('Order');
  t.cfgJson = JSON.stringify(pub).replace(/</g, '\\u003c');
  return t.evaluate().setTitle(cfg.farm + ' 귤 택배 주문서' + (mode === 'basic' ? '' : ' (' + MODES[mode] + ')'))
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------- 바깥 주문서(GitHub 등)용 API ----------
 *  GET  웹 앱 주소?api=config        → 설정(비밀번호 빼고)
 *  GET  웹 앱 주소?api=pay&no=주문번호 → 결제확인 상태
 *  POST 웹 앱 주소 (본문 JSON {api:'submit', order:{...}}) → 주문 접수
 *  기존 구글 주문서(?mode=…)와 직원 확인(?page=staff)은 그대로예요. */
function doPost(e) {
  let req = {};
  try { req = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (x) {}
  return api_(req);
}
function api_(req) {
  let out;
  try {
    if (req.api === 'config') { const pub = Object.assign({}, readSettings_()); delete pub.pin; out = { ok: true, cfg: pub }; }
    else if (req.api === 'pay') out = { ok: true, status: getPayStatus(req.no) };
    else if (req.api === 'submit') out = { ok: true, result: submitOrder(req.order || {}) };
    else out = { ok: false, error: '알 수 없는 요청이에요.' };
  } catch (err) { out = { ok: false, error: (err && err.message) || String(err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- 손님 주문 접수 ---------- */
function submitOrder(o) {
  const cfg = readSettings_();
  const mode = MODES[o.mode] ? o.mode : 'basic';
  const t = v => String(v == null ? '' : v).trim().slice(0, 200);
  const digits = v => t(v).replace(/\D/g, '');
  const sn = t(o.sName), sp = t(o.sPhone);
  if (!sn || digits(sp).length < 9) throw new Error('보내는 분 이름과 연락처를 확인해 주세요.');
  const payM = mode === 'onsite' ? (['계좌이체', '현금', '카드'].includes(o.payM) ? o.payM : '계좌이체') : '계좌이체';
  const payer = payM === '계좌이체' ? t(o.payer) : '';
  if (payM === '계좌이체' && !payer) throw new Error('입금자명을 적어주세요.');
  if (!Array.isArray(o.dests) || !o.dests.length || o.dests.length > 300) throw new Error('받는 곳을 확인해 주세요.');

  const rows = []; let total = 0, boxes = 0;
  o.dests.forEach((d, di) => {
    const self = !!d.self;
    const rn = self ? sn : t(d.name), rp = self ? sp : t(d.phone);
    if (!rn || digits(rp).length < 9 || !t(d.addr)) throw new Error('받는 곳 ' + (di + 1) + '의 이름, 연락처, 주소를 확인해 주세요.');
    (d.items || []).forEach(it => {
      const pr = cfg.products.find(p => p.variety === it.variety && p.weight === it.weight && p.size === it.size && p.pack === it.pack);
      if (!pr) throw new Error('판매하지 않는 품목이 있어요. 새로고침 후 다시 골라주세요.');
      const qty = Math.max(1, Math.min(99, parseInt(it.qty, 10) || 1));
      let size = pr.size;
      if (size === '기타') { size = t(it.sizeEtc); if (!size) throw new Error('기타 사이즈를 적어주세요.'); size = '기타:' + size; }
      const amt = pr.price * qty; total += amt; boxes += qty;
      rows.push([null, null, MODES[mode], mode === 'group' ? t(o.grp) : '', sn, sp, payM, payer,
        di + 1, self ? 'Y' : '', rn, rp, t(d.zip), t(d.addr), t(d.addr2), t(d.memo),
        pr.variety, pr.weight, size, pr.pack, qty, amt, null, '', '확인 전', '', '']);
    });
  });
  if (!rows.length) throw new Error('품목을 골라주세요.');

  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.ord);
    const now = new Date();
    const day = Utilities.formatDate(now, 'Asia/Seoul', 'yyMMdd');
    const prev = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().flat().filter(v => String(v).indexOf(day + '-') === 0) : [];
    const seq = prev.reduce((m, v) => Math.max(m, parseInt(String(v).split('-')[1], 10) || 0), 0) + 1;
    const no = day + '-' + ('00' + seq).slice(-3);
    rows.forEach(r => { r[0] = no; r[1] = now; r[22] = total; r[23] = mode === 'group' ? '' : total; });
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, ORD_H.length).setValues(rows);
    sh.getRange(sh.getLastRow() - rows.length + 1, 2, rows.length, 1).setNumberFormat('yyyy-mm-dd hh:mm');
    sh.getRange(sh.getLastRow() - rows.length + 1, 3, rows.length, 1).setBackground(TYPE_COLOR[MODES[mode]]).setFontWeight('bold');
    return { no, total, boxes, payM };
  } finally { lock.releaseLock(); }
}

function getPayStatus(no) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.ord);
  if (sh.getLastRow() < 2) return '';
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, ORD_H.length).getValues();
  const r = v.find(x => String(x[0]) === String(no));
  return r ? String(r[C['결제확인']]) : '';
}

/* ---------- 직원용 ---------- */
function checkPin_(pin) {
  if (String(pin) !== readSettings_().pin) throw new Error('비밀번호가 맞지 않아요.');
}

function staffLogin(pin) { checkPin_(pin); return true; }

function staffOrders(pin, days) {
  checkPin_(pin);
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.ord);
  if (sh.getLastRow() < 2) return [];
  const since = Date.now() - (Number(days) || 14) * 864e5;
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, ORD_H.length).getValues();
  const map = {}, list = [];
  v.forEach(r => {
    if (!r[0]) return;
    const at = r[1] instanceof Date ? r[1].getTime() : 0;
    if (at && at < since) return;
    let o = map[r[0]];
    if (!o) {
      o = map[r[0]] = { no: String(r[0]), at, type: r[C['구분']], grp: r[C['단체명']], sn: r[C['보내는분']], sp: r[C['보내는분연락처']],
        payM: r[C['결제방법']], payer: r[C['입금자명']], total: r[C['주문합계']], final: r[C['최종금액']],
        status: r[C['결제확인']], confirmedAt: r[C['확인시각']] instanceof Date ? r[C['확인시각']].getTime() : '', invoiced: !!r[C['송장작성']], lines: [] };
      list.push(o);
    }
    o.lines.push({ d: r[C['받는곳']], rn: r[C['받는분']], addr: r[C['주소']] + ' ' + r[C['상세주소']], item: r[C['품종']] + ' ' + r[C['무게']] + ' ' + String(r[C['사이즈']]).replace(/^기타:/, '') + ' ' + r[C['포장']], qty: r[C['수량']], amt: r[C['금액']] });
  });
  return list.reverse();
}

function staffSetPaid(pin, no, paid) {
  checkPin_(pin);
  const cfg = readSettings_();
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SH.ord);
    const n = sh.getLastRow() - 1; if (n < 1) return;
    const v = sh.getRange(2, 1, n, ORD_H.length).getValues();
    const now = new Date(), add = [], del = {};
    v.forEach((r, i) => {
      if (String(r[0]) !== String(no)) return;
      const row = i + 2;
      sh.getRange(row, C['결제확인'] + 1, 1, 2).setValues([[paid ? '완료' : '확인 전', paid ? now : '']]);
      sh.getRange(row, C['확인시각'] + 1).setNumberFormat('yyyy-mm-dd hh:mm');
      if (paid && !r[C['송장작성']]) { const lot = invRow_(cfg, r); add.push({ lot, chk: [String(r[C['구분']]), String(r[0])].concat(lot) }); sh.getRange(row, C['송장작성'] + 1).setValue(now).setNumberFormat('yyyy-mm-dd hh:mm'); }
      if (!paid && r[C['송장작성']]) { const k = new Date(r[C['송장작성']]).toDateString(); const lot = invRow_(cfg, r).map(String), g = (del[k] = del[k] || { at: r[C['송장작성']], lot: [], chk: [] }); g.lot.push(lot.join('\u0001')); g.chk.push([String(r[C['구분']]), String(r[0])].concat(lot).join('\u0001')); sh.getRange(row, C['송장작성'] + 1).setValue(''); }
    });
    if (add.length) {
      const chk = daySheet_(now, '직원확인', true), lot = daySheet_(now, '롯데송장', true);
      const a = add.map(x => x.chk), start = chk.getLastRow() + 1;
      chk.getRange(start, 1, a.length, CHK_H.length).setValues(a);
      chk.getRange(start, 1, a.length, 1).setBackgrounds(a.map(r => [TYPE_COLOR[r[0]] || '#ffffff'])).setFontWeight('bold');
      lot.getRange(lot.getLastRow() + 1, 1, add.length, INV_H.length).setValues(add.map(x => x.lot));
    }
    Object.values(del).forEach(g => {
      removeRows_(daySheet_(g.at, '직원확인', false), CHK_H.length, g.chk);
      removeRows_(daySheet_(g.at, '롯데송장', false), INV_H.length, g.lot);
    });
  } finally { lock.releaseLock(); }
}

function staffSetFinal(pin, no, finalAmt) {
  checkPin_(pin);
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.ord);
  const n = sh.getLastRow() - 1; if (n < 1) return;
  sh.getRange(2, 1, n, 1).getValues().flat().forEach((id, i) => {
    if (String(id) === String(no)) sh.getRange(i + 2, C['최종금액'] + 1).setValue(Number(finalAmt) || 0);
  });
}

/** 주문 한 줄을 롯데택배 양식 한 줄로 */
function invRow_(cfg, r) {
  const ph = x => { const d = String(x).replace(/\D/g, ''); return d.length === 11 ? d.slice(0, 3) + ' ' + d.slice(3, 7) + ' ' + d.slice(7) : d.length === 10 ? (d.indexOf('02') === 0 ? '02 ' + d.slice(2, 6) + ' ' + d.slice(6) : d.slice(0, 3) + ' ' + d.slice(3, 6) + ' ' + d.slice(6)) : String(x); };
  const self = r[C['본인수령']] === 'Y';
  let size = String(r[C['사이즈']]);
  size = size.indexOf('기타:') === 0 ? size.slice(3).replace(/\s*번$/, '') : size;
  const item = r[C['품종']] + ' ' + r[C['무게']] + (size && size !== '혼합' ? '(' + size + ')' : '');
  return [self ? cfg.farm : String(r[C['보내는분']]), self ? ph(cfg.phones[0] || '') : ph(r[C['보내는분연락처']]), self ? ph(cfg.phones[1] || '') : '',
    cfg.addr, r[C['받는분']] + ' 님', ph(r[C['받는분연락처']]), '', (r[C['주소']] + ' ' + r[C['상세주소']]).trim(), item, Number(r[C['수량']]), String(r[C['배송메모']])];
}
