/**
 * 은하감귤체험농장 귤 주문 시스템 (구글 시트 + Apps Script)
 * 손님 주문서:   웹 앱 주소            (일반 주문)
 *               웹 앱 주소?mode=onsite (현장 주문)
 *               웹 앱 주소?mode=group  (단체 주문)
 * 주문관리 프로그램(직원용): 웹 앱 주소?page=staff
 * 처음 한 번: 편집기에서 setup_ 을 한 번 부르는 임시 함수를 만들어 실행하고, 끝나면 지우세요. (설정이 이미 있으면 아무것도 안 해요)
 */

const SH = { set: '설정', ord: '주문' };
const ORD_H = ['주문번호','접수일시','구분','단체명','보내는분','보내는분연락처','결제방법','입금자명',
  '받는곳','본인수령','받는분','받는분연락처','우편번호','주소','상세주소','배송메모',
  '품종','무게','사이즈','포장','수량','금액','주문합계','최종금액','결제확인','확인시각','송장작성','메시지','송장탭','송장올림','취소'];
const INV_H = ['보내는분성명','보내는분전화번호','보내는분기타연락처','보내는분주소(전체, 분할)','받는분성명',
  '받는분전화번호','받는분기타연락처','받는분주소(전체, 분할)','품목명','박스수량','배송메세지1'];
const CHK_H = ['구분', '주문번호'].concat(INV_H, ['메시지', '상태']);
const C = Object.fromEntries(ORD_H.map((h, i) => [h, i]));
const MODES = { basic: '일반', onsite: '현장', group: '단체', phone: '전화·문자' };
const TYPE_COLOR = { '일반': '#e8f0fe', '현장': '#fde2c4', '단체': '#dff2e1', '전화·문자': '#f1e4f7' };

/* ---------- 열 너비 ---------- */
const WIDTH = {
  '주문번호': 95, '접수일시': 125, '구분': 55, '단체명': 90, '보내는분': 75, '보내는분연락처': 115, '결제방법': 70, '입금자명': 80,
  '받는곳': 50, '본인수령': 60, '받는분': 75, '받는분연락처': 115, '우편번호': 65, '주소': 320, '상세주소': 170, '배송메모': 160,
  '품종': 65, '무게': 50, '사이즈': 75, '포장': 60, '수량': 45, '금액': 80, '주문합계': 85, '최종금액': 85, '결제확인': 70, '확인시각': 125, '송장작성': 125,
  '보내는분성명': 120, '보내는분전화번호': 115, '보내는분기타연락처': 120, '보내는분주소(전체, 분할)': 340, '받는분성명': 90,
  '받는분전화번호': 115, '받는분기타연락처': 120, '받는분주소(전체, 분할)': 380, '품목명': 130, '박스수량': 65, '배송메세지1': 180, '메시지': 260, '송장탭': 110, '송장올림': 125, '취소': 300, '상태': 220,
};
function widths_(sh) {
  if (!sh || sh.getLastColumn() < 1) return;
  sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].forEach((h, i) => { if (WIDTH[h]) sh.setColumnWidth(i + 1, WIDTH[h]); });
}
/** 이미 설치한 시트에 열 너비를 한 번에 맞춰요. 이름 끝의 _ 는 편집기 안에서만 쓰는 함수라는 뜻이에요. */
function fixWidths_() {
  jusoKey_();   // 설정 탭에 '주소 API 키' 칸이 없으면 만들어요
  widths_(SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.ord));
  ['직원확인', '롯데송장'].forEach(k => { const b = bookFor_(k, false); if (b) b.getSheets().forEach(widths_); });
}

/* ---------- 전화번호 ---------- */
/** 숫자만 뽑고, 시트가 앞 0을 지운 번호(1012345678)는 0을 다시 붙여요 */
function phoneDigits_(x) {
  let d = String(x == null ? '' : x).replace(/\D/g, '');
  if (d.length === 10 && /^1[0-9]/.test(d)) d = '0' + d;
  if (d.length === 9 && /^[2-9]/.test(d)) d = '0' + d;
  return d;
}
/** sep '-' → 010-1234-5678 (주문 탭), sep ' ' → 010 1234 5678 (롯데 양식) */
function fmtPhone_(x, sep) {
  const d = phoneDigits_(x), j = sep == null ? '-' : sep;
  if (d.length === 11) return d.slice(0, 3) + j + d.slice(3, 7) + j + d.slice(7);
  if (d.length === 10) return d.indexOf('02') === 0 ? '02' + j + d.slice(2, 6) + j + d.slice(6) : d.slice(0, 3) + j + d.slice(3, 6) + j + d.slice(6);
  if (d.length === 9 && d.indexOf('02') === 0) return '02' + j + d.slice(2, 5) + j + d.slice(5);
  return String(x == null ? '' : x).trim();
}

/** 이미 저장된 번호를 고쳐요 (앞 0 복구, 글자로 저장). 이름 끝의 _ 는 편집기 안에서만 쓰는 함수라는 뜻이에요. */
function fixPhones_() {
  jusoKey_();   // 설정 탭에 '주소 API 키' 칸이 없으면 만들어요
  const fix = (sh, sep) => {
    if (!sh || sh.getLastRow() < 2) return;
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    head.forEach((h, i) => {
      if (!/연락처|전화번호/.test(String(h))) return;
      const rg = sh.getRange(2, i + 1, sh.getLastRow() - 1, 1);
      const v = rg.getValues().map(r => [r[0] === '' ? '' : fmtPhone_(r[0], sep)]);
      rg.setNumberFormat('@').setValues(v);
    });
  };
  fix(SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.ord), '-');
  ['직원확인', '롯데송장'].forEach(k => { const b = bookFor_(k, false); if (b) b.getSheets().forEach(sh => fix(sh, ' ')); });
}

/* ---------- 자동 백업 ----------
 *  직원 화면이 열려 있으면 하루에 한 번, 그날 첫 새로고침 때 주문 탭과 설정(비밀번호·키 빼고)을 '농장명 백업 yyyy-MM' 파일에
 *  날짜 탭으로 베껴 둬요. 파일 하나에 다 넣으면 구글 시트 크기 한도에 걸려서 달마다 나눠요. 최근 6개월치를 남겨요. 저장이 늦어지지 않게 화면이 따로 불러요. */
const BK_KEEP = 183;   // 6개월 (2026-12-23 사용자 결정)
const bkMonths_ = () => Object.keys(PropertiesService.getScriptProperties().getProperties()).map(k => (k.match(/^book_백업 (\d{4}-\d\d)$/) || [])[1]).filter(Boolean).sort();
/** 가장 최근 백업 파일 주소 */
function bkUrl_() { const m = bkMonths_().pop(), b = m && bookFor_('백업 ' + m, false); return b ? b.getUrl() : ''; }
/** 보관 기간이 지난 날짜 탭 지우기. 다 지난 달은 빈 파일만 남고 목록에서 빠져요 */
function bkPrune_(now) {
  const cut = Utilities.formatDate(new Date(now.getTime() - BK_KEEP * 864e5), 'Asia/Seoul', 'yyyy-MM-dd');
  bkMonths_().filter(m => m <= cut.slice(0, 7)).forEach(m => {
    const b = bookFor_('백업 ' + m, false); if (!b) return;
    b.getSheets().forEach(x => { const d = x.getName().slice(0, 10); if (/^\d{4}-\d\d-\d\d$/.test(d) && d <= cut) b.deleteSheet(x); });
    if (m < cut.slice(0, 7)) PropertiesService.getScriptProperties().deleteProperty('book_백업 ' + m);
  });
}
function staffBackup(pin) {
  checkPin_(pin);
  const props = PropertiesService.getScriptProperties(), now = new Date();
  const day = Utilities.formatDate(now, 'Asia/Seoul', 'yyyy-MM-dd'), was = props.getProperty('bkDay') || '';
  if (was === day) return { day, url: bkUrl_() };
  if (now.getTime() - Number(props.getProperty('bkTry') || 0) < 10 * 6e4) return { busy: true };   // 다른 화면이 하는 중
  const lock = LockService.getScriptLock(); if (!lock.tryLock(3000)) return { busy: true };
  let ord, set;
  try {
    if (now.getTime() - Number(props.getProperty('bkTry') || 0) < 10 * 6e4 || props.getProperty('bkDay') === day) return { busy: true };
    ord = ordSheet_().getDataRange().getValues();
    set = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.set).getDataRange().getValues()
      .map(r => /비밀번호|API 키/.test(String(r[0])) ? [r[0]].concat(r.slice(1).map(() => '')) : r);
    props.setProperty('bkTry', String(now.getTime()));
  } finally { lock.releaseLock(); }
  try {
    const kind = '백업 ' + day.slice(0, 7), has = !!props.getProperty('book_' + kind), before = has ? [] : bkMonths_();
    if (has && !bookFor_(kind, false)) throw new Error('백업 파일을 열지 못했어요.');
    const b = bookFor_(kind, true);
    if (!has) {   // 새 달 파일의 첫 탭에는 지난 달 백업 파일 주소를 적어 둬요
      const g = [['주문 자동 백업', '날짜마다 탭이 하나씩 있어요. ' + BK_KEEP + '일(6개월)이 지난 탭은 저절로 지워져요.']]
        .concat(before.map(m => { const x = bookFor_('백업 ' + m, false); return [m + ' 백업 파일', x ? x.getUrl() : '']; }));
      b.getSheets()[0].setName('안내').getRange(1, 1, g.length, 2).setValues(g);
    }
    const put = (name, v) => {
      const old = b.getSheetByName(name); if (old) old.clear();
      const sh = old || b.insertSheet(name, 0), w = Math.max.apply(null, v.map(r => r.length));
      needRows_(sh, v.length); needCols_(sh, w);
      // 0815 같은 글자가 바뀌지 않게 모두 글자 형식으로, 날짜는 읽을 수 있는 글로
      const g = v.map(r => r.map(x => x instanceof Date ? Utilities.formatDate(x, 'Asia/Seoul', 'yyyy-MM-dd HH:mm') : x));
      sh.getRange(1, 1, g.length, w).setNumberFormat('@').setValues(g);
      // 빈 줄·빈 칸도 파일 크기에 들어가서 잘라내요
      if (sh.getMaxRows() > g.length) sh.deleteRows(g.length + 1, sh.getMaxRows() - g.length);
      if (sh.getMaxColumns() > w) sh.deleteColumns(w + 1, sh.getMaxColumns() - w);
    };
    put(day + ' 설정', set); put(day, ord);
    SpreadsheetApp.flush();   // 정말 저장됐는지 확인한 뒤에 '오늘 했음'으로 적어요
    try { bkPrune_(now); } catch (e) {}   // 못 지워도 백업은 된 거예요. 다음 날 다시 지워요
    props.setProperty('bkDay', day);
    return { day, url: b.getUrl(), done: true };
  } catch (e) {
    props.deleteProperty('bkTry');   // 실패하면 다음에 다시
    throw new Error('오늘 주문 백업을 하지 못했어요. ' + (e && e.message || ''));
  }
}

/** 전화번호 자릿수 확인: 010은 꼭 11자리, 나머지는 9~12자리 */
function phoneOk_(x) { const d = phoneDigits_(x); return /^010/.test(d) ? d.length === 11 : d.length >= 9 && d.length <= 12; }

/** 시트 줄이 모자라면 미리 늘려요 (구글 시트는 정해진 줄 수를 넘겨 쓰면 오류가 나요). last: 쓰려는 마지막 줄 */
function needRows_(sh, last) {
  const max = sh.getMaxRows();
  if (last <= max) return;
  const add = last - max + 500;
  sh.insertRowsAfter(max, add);
  sh.getRange(max + 1, 1, add, sh.getMaxColumns()).clearFormat();   // 마지막 줄의 취소 회색 등이 따라오지 않게
}

/** 시트 칸이 모자라면 늘려요 (새 탭은 26칸, 취소기록은 27칸이에요) */
function needCols_(sh, w) { const max = sh.getMaxColumns(); if (max < w) sh.insertColumnsAfter(max, w - max); }

/** 주문 한 건의 여러 줄을 한 번에 써요 (줄마다 따로 쓰면 중간에 멈췄을 때 반만 바뀌어요). c: 첫 칸 번호(0부터) */
function putRows_(sh, rows, c, vals) {
  for (let i = 0; i < rows.length;) {
    let j = i + 1; while (j < rows.length && rows[j] === rows[j - 1] + 1) j++;
    sh.getRange(rows[i], c + 1, j - i, vals[0].length).setValues(vals.slice(i, j));
    i = j;
  }
}
/** 색·글꼴처럼 안 돼도 기록에는 지장 없는 일. 앞서 쓴 값이 저장됐는지 먼저 확인하고 해요 */
function deco_(f) { SpreadsheetApp.flush(); try { f(); SpreadsheetApp.flush(); } catch (e) {} }
/** 손님·직원이 적은 글. '='로 시작하면 시트가 수식으로 봐서 떼고, 너무 길면 말없이 자르지 않고 알려요 */
function text_(v, label, max) {
  const s = String(v == null ? '' : v).trim().replace(/^[=\s]+/, ''), m = max || 200;
  if (s.length > m) throw new Error((label || '적은 내용') + ' 칸이 너무 길어요. ' + m + '자까지 적을 수 있어요.');
  return s;
}

/* ---------- 처음 설정 ---------- */
function setup_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(SH.set);
  if (s && s.getLastRow() > 0) throw new Error('이미 설정이 있어서 처음 설정을 하지 않았어요.');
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
    ['주소 API 키', ''],
    [FARM_K, 'O'],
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
  needCols_(o, ORD_H.length);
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
/** 직원확인 / 롯데송장 파일 (없으면 새로 만들어요). strict: 파일이 있는데 못 열면 null 대신 오류 */
function bookFor_(kind, create, strict) {
  const props = PropertiesService.getScriptProperties(), key = 'book_' + kind;
  const id = props.getProperty(key);
  if (id) {
    for (let i = 0; i < 2; i++) { try { return SpreadsheetApp.openById(id); } catch (e) { if (!i) Utilities.sleep(500); } }
    // 파일이 있는데 잠깐 못 연 거예요. 새 파일을 만들면 예전 기록이 사라진 것처럼 보여서 멈춰요
    if (create || strict) throw new Error("'" + kind + "' 파일을 열지 못했어요. 잠시 뒤 다시 해주세요. 계속 안 되면 구글 드라이브 휴지통에 그 파일이 있는지 봐주세요.");
    return null;
  }
  if (!create) return null;
  const b = SpreadsheetApp.create(readSettings_().farm + ' ' + kind);
  props.setProperty(key, b.getId());
  return b;
}

function dayName_(date) {
  const d = date instanceof Date ? date : new Date(date);
  const wd = '일월화수목금토'.charAt(Number(Utilities.formatDate(d, 'Asia/Seoul', 'u')) % 7);
  return Utilities.formatDate(d, 'Asia/Seoul', 'yy.MM.dd') + '(' + wd + ')';
}
function daySheet_(date, kind, create) { return tabSheet_(kind, dayName_(date), create); }

/** 롯데에 올린 탭 목록. 올린 뒤 결제 확인한 주문은 "26.12.16(수) 2차" 탭으로 */
function upTabs_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('upTabs') || '[]'); } catch (e) { return []; } }
function openBatch_(now) {
  const base = dayName_(now), up = upTabs_();
  for (let k = 1; k < 50; k++) { const n = k === 1 ? base : base + ' ' + k + '차'; if (up.indexOf(n) < 0) return n; }
  return base + ' 50차';
}

/** 주문 탭 (새 칸이 생기면 머리글·칸 수를 맞춰요) */
function ordSheet_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.ord);
  needCols_(sh, ORD_H.length);
  const head = sh.getRange(1, 1, 1, ORD_H.length).getValues()[0];
  // 시트에 칸을 끼워 넣거나 옮기면 엉뚱한 칸에 적혀요. 머리글만 덮어쓰지 않고 멈춰서 알려요
  const moved = head.find((h, i) => h !== ORD_H[i] && ORD_H.indexOf(String(h)) >= 0);
  if (moved) throw new Error("주문 시트의 칸 순서가 바뀌었어요 ('" + moved + "' 칸). 주문 시트에서 끼워 넣거나 옮긴 칸을 되돌려 주세요. 그 전에는 저장할 수 없어요.");
  if (head[ORD_H.length - 1] !== ORD_H[ORD_H.length - 1]) sh.getRange(1, 1, 1, ORD_H.length).setValues([ORD_H]).setFontWeight('bold').setBackground('#f4a340').setFontColor('#ffffff');
  return sh;
}

function tabSheet_(kind, name, create) {
  const ss = bookFor_(kind, create, true); if (!ss) return null;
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

/** 예전 직원확인 탭(결제방법 칸이 있거나 메시지 칸이 없음)을 지금 칸 구성으로 맞춰요 */
function upgradeChk_(sh) {
  if (!sh) return;
  const head = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0];
  if (head[1] === '결제방법') sh.deleteColumn(2);
  needCols_(sh, CHK_H.length);
  sh.getRange(1, 1, 1, CHK_H.length).setValues([CHK_H]).setFontWeight('bold').setBackground('#f0f0f0');
  widths_(sh);
}

/** 직원확인 탭에서 주문번호가 같은 줄을 지워요 */
function removeByNo_(sh, no) {
  if (!sh || sh.getLastRow() < 2) return;
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0], c = head.indexOf('주문번호');
  if (c < 0) return;
  const v = sh.getRange(2, c + 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = v.length - 1; i >= 0; i--) if (String(v[i][0]) === String(no)) sh.deleteRow(i + 2);
}

function removeRows_(sh, width, keys) {
  if (!sh || sh.getLastRow() < 2 || !keys.length) return;
  const iv = sh.getRange(2, 1, sh.getLastRow() - 1, width).getDisplayValues();
  for (let i = iv.length - 1; i >= 0 && keys.length; i--) {
    const at = keys.indexOf(iv[i].join('\u0001'));
    if (at >= 0) { sh.deleteRow(i + 2); keys.splice(at, 1); }
  }
}

/* ---------- 송장 줄 넣기 · 빼기 ----------
 *  롯데송장 탭에는 주문번호가 없어서, 직원확인 탭에 같이 적어 둔 똑같은 줄을 보고 찾아 지워요.
 *  (지금 설정으로 다시 만들어 비교하면, 그 사이 농장 주소나 송장 표기가 바뀐 줄을 못 찾아요) */
function invTextFmt_(sh, start, n, c0) {   // 박스수량(10번째)만 빼고 글자로 저장: 0815 → 815, 3-2 → 날짜로 바뀌지 않게
  sh.getRange(start, c0, n, 9).setNumberFormat('@');
  sh.getRange(start, c0 + 10, n, 1).setNumberFormat('@');
}
function putInv_(cfg, rows, tab, state) {
  if (!rows.length) return;
  const chk = tabSheet_('직원확인', tab, true), lot = tabSheet_('롯데송장', tab, true);
  upgradeChk_(chk);
  const lots = rows.map(r => invRow_(cfg, r));
  const a = rows.map((r, i) => [String(r[C['구분']]), String(r[0])].concat(lots[i], [String(r[C['메시지']] || ''), state || '']));
  const start = chk.getLastRow() + 1, ls = lot.getLastRow() + 1;
  needRows_(chk, start + a.length - 1); needRows_(lot, ls + lots.length - 1);
  invTextFmt_(chk, start, a.length, 3); chk.getRange(start, 14, a.length, 1).setNumberFormat('@');
  chk.getRange(start, 1, a.length, CHK_H.length).setValues(a);
  chk.getRange(start, 1, a.length, 1).setBackgrounds(a.map(r => [TYPE_COLOR[r[0]] || '#ffffff'])).setFontWeight('bold');
  invTextFmt_(lot, ls, lots.length, 1);
  lot.getRange(ls, 1, lots.length, INV_H.length).setValues(lots);
}
/** 그 주문의 송장 줄을 두 파일에서 지워요. 롯데송장에서 못 찾은 줄 수를 돌려줘요. keepChk: 직원확인 줄은 남겨요 */
function dropInv_(cfg, no, tab, rows, keepChk) {
  const chk = tabSheet_('직원확인', tab, false), lot = tabSheet_('롯데송장', tab, false);
  let keys = [];
  if (chk && chk.getLastRow() > 1) {
    upgradeChk_(chk);
    chk.getRange(2, 1, chk.getLastRow() - 1, CHK_H.length).getDisplayValues()
      .forEach(r => { if (r[1] === String(no)) keys.push(r.slice(2, 2 + INV_H.length).join('\u0001')); });
  }
  if (!keys.length) keys = (rows || []).map(r => invRow_(cfg, r).map(String).join('\u0001'));
  removeRows_(lot, INV_H.length, keys);
  if (!keepChk) removeByNo_(chk, no);
  return keys.length;
}
/** 송장을 쓰다 멈춘 적이 있으면(pend_주문번호) 그때 쓴 줄을 지워요 */
function dropPend_(cfg, no) {
  const props = PropertiesService.getScriptProperties(), pend = props.getProperty('pend_' + no);
  if (!pend) return;
  dropInv_(cfg, no, pend, []); SpreadsheetApp.flush();
  props.deleteProperty('pend_' + no);
}
const tabOf_ = r => r[C['송장작성']] ? String(r[C['송장탭']] || dayName_(r[C['송장작성']])) : '';
function byTab_(mine) { const m = {}; mine.forEach(x => { const t = tabOf_(x.r); if (t) (m[t] = m[t] || []).push(x.r); }); return m; }
const lotWarn_ = (n, tabs) => n ? '롯데송장 파일(' + tabs.join(', ') + ' 탭)에서 이 주문의 송장 ' + n + '줄을 못 찾았어요. 파일을 직접 고친 적이 있으면 그 줄이 남아 있는지 확인해 주세요.' : '';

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
  const products = [], inv = {};
  if (pRow >= 0) for (let i = pRow + 1; i < vals.length; i++) {
    const r = vals[i]; if (!String(r[0]).trim()) break;
    inv[[r[0], r[1], r[2], r[3]].map(v => String(v).trim()).join('|')] = String(r[6] == null ? '' : r[6]).trim();
    if (!String(r[1]).trim() || !(Number(r[4]) > 0)) continue;
    if (String(r[5]).trim().toUpperCase() === 'X') continue;
    products.push({ variety: String(r[0]).trim(), weight: String(r[1]).trim(), size: String(r[2]).trim(), pack: String(r[3]).trim(), price: Number(r[4]) || 0 });
  }
  const str = k => String(kv[k] == null ? '' : kv[k]).trim();
  return {
    farm: str('농장 이름'), phones: [str('농장 연락처1'), str('농장 연락처2')].filter(String), addr: str('농장 주소'),
    bank: str('입금 은행'), account: str('계좌번호'), holder: str('예금주'), courier: str('택배사'),
    notice: str('주문서 안내 문구'), pin: str('직원 비밀번호'), products, inv,
    selfFarm: str(FARM_K).toUpperCase() !== 'X',
  };
}

/* ---------- 웹 페이지 ---------- */
function doGet(e) {
  const p = (e && e.parameter) || {};
  ensureJusoRow_(); ensureFarmRow_(); ensureInvCol_();
  if (p.api) return api_(p);
  const cfg = readSettings_();
  if (p.page === 'staff') {
    const t = HtmlService.createTemplateFromFile('Staff');
    t.farm = cfg.farm;

    jusoKey_();
    ensureCxBook_(); cxFillOnce_();
    // 전화·문자 주문: 직원 사이트 안의 표(PhoneGrid)에서 바로 입력
    const pub = Object.assign({}, cfg); delete pub.pin; pub.mode = 'phone';
    t.cfgJson = JSON.stringify(pub).replace(/</g, '\\u003c');
    t.phoneGrid = HtmlService.createHtmlOutputFromFile('PhoneGrid').getContent();
    return t.evaluate().setTitle(cfg.farm + ' 주문관리 프로그램').addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  const mode = MODES[p.mode] ? p.mode : 'basic';
  if (mode === 'phone') jusoKey_();
  const pub = Object.assign({}, cfg); delete pub.pin;
  pub.mode = mode;
  const t = HtmlService.createTemplateFromFile('Order');
  t.cfgJson = JSON.stringify(pub).replace(/</g, '\\u003c');
  return t.evaluate().setTitle(cfg.farm + ' 귤 택배 주문서' + (mode === 'basic' ? '' : ' (' + MODES[mode] + ')'))
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------- 주소 확인 (행정안전부 도로명주소 검색 API) ----------
 *  설정 탭 '주소 API 키' 칸에 business.juso.go.kr 에서 받은 승인키를 넣으면
 *  직원 전화·문자 주문 화면에서 붙여넣은 주소를 자동으로 확인해요.
 *  키가 없거나 확인이 안 되면 카카오 주소 검색창으로 대신 골라요. */
function jusoKey_() {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.set);
  if (!s) return '';
  const vals = s.getDataRange().getValues();
  let pinRow = -1;
  for (let i = 0; i < vals.length; i++) {
    const k = String(vals[i][0]).trim();
    if (k === '주소 API 키') return String(vals[i][1]).trim();
    if (k === '직원 비밀번호') pinRow = i + 1;
    if (k === '품종') break;
  }
  if (pinRow > 0) {            // 예전 설정 탭이면 칸을 자동으로 만들어요
    s.insertRowAfter(pinRow);
    s.getRange(pinRow + 1, 1, 1, 2).setValues([['주소 API 키', '']]);
    s.getRange(pinRow + 1, 1).setFontWeight('bold');
    s.getRange(pinRow + 1, 2).setBackground('#fff6d6');
  }
  return '';
}

/** 설정 탭 '받는 분=보내는 분이면 송장 보내는 분을 농장으로' 칸 (O = 농장, X = 손님 이름·전화 그대로) */
const FARM_K = '받는 분=보내는 분이면 송장 보내는 분을 농장으로';
function ensureFarmRow_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('farmRow') === '1') return;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.set);
    const vals = s.getDataRange().getValues();
    let after = -1, has = false;
    for (let i = 0; i < vals.length; i++) {
      const k = String(vals[i][0]).trim();
      if (k === FARM_K) { has = true; break; }
      if (k === '주소 API 키' || k === '직원 비밀번호') after = i + 1;
      if (k === '품종') break;
    }
    if (!has && after > 0) {
      s.insertRowAfter(after);
      s.getRange(after + 1, 1, 1, 2).setValues([[FARM_K, 'O']]);
      s.getRange(after + 1, 1).setFontWeight('bold');
      s.getRange(after + 1, 2).setBackground('#fff6d6').setNote('O: 받는 분과 보내는 분이 같으면 롯데 송장의 보내는 분을 농장 이름·농장 전화 2개로 적어요.\nX: 손님 이름·전화를 그대로 적어요.\n(직접 주문에서 보내는 분을 비운 주문은 항상 농장이에요)');
    }
    SpreadsheetApp.flush(); props.setProperty('farmRow', '1');
  } catch (err) {} finally { lock.releaseLock(); }
}

/** 웹앱이 열릴 때 한 번만 확인해서 '주소 API 키' 칸이 없으면 만들어요 (동시에 열려도 한 줄만) */
function ensureJusoRow_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('jusoRow') === '1') return;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try { jusoKey_(); SpreadsheetApp.flush(); props.setProperty('jusoRow', '1'); } catch (err) {} finally { lock.releaseLock(); }
}

/** 설정 탭 품목표에 '송장 표기' 칸(G열)이 없으면 만들고 지금 규칙으로 채워요 (한 번만) */
function ensureInvCol_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('invCol') === '1') return;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.set);
    const vals = s.getDataRange().getValues();
    const h = vals.findIndex(r => String(r[0]).trim() === '품종' && String(r[1]).trim() === '무게');
    if (h >= 0 && String((vals[h][6] == null ? '' : vals[h][6])).trim() !== '송장 표기') {
      s.getRange(h + 1, 6).copyTo(s.getRange(h + 1, 7));
      s.getRange(h + 1, 7).setValue('송장 표기');
      for (let i = h + 1; i < vals.length && String(vals[i][0]).trim(); i++) {
        const size = String(vals[i][2]).trim();
        const v = size === '혼합' ? '' : size === '기타' ? '(직접입력)' : /^작은/.test(size) ? '(2)' : '(' + size + ')';
        s.getRange(i + 1, 6).copyTo(s.getRange(i + 1, 7), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
        s.getRange(i + 1, 7).setNumberFormat('@').setValue(v);
      }
      s.setColumnWidth(7, 110);
      s.getRange(h + 1, 7).setNote("롯데 송장 품목명에서 무게 뒤에 붙는 글자예요. 예: (2) → 조생귤 10kg(2). 비워두면 아무것도 안 붙어요. (직접입력)은 주문서에 적은 숫자로 바뀌어요.");
    }
    SpreadsheetApp.flush(); props.setProperty('invCol', '1');
  } catch (err) {} finally { lock.releaseLock(); }
}

function cleanAddr_(raw) {
  return String(raw || '').replace(/([가-힣](?:로|길))(\d)/g, '$1 $2').replace(/[^0-9A-Za-z가-힣\-\s]/g, ' ').replace(/\s+/g, ' ').trim();
}

function jusoFetch_(key, kw) {
  const url = 'https://business.juso.go.kr/addrlink/addrLinkApi.do?currentPage=1&countPerPage=7&resultType=json'
    + '&confmKey=' + encodeURIComponent(key) + '&keyword=' + encodeURIComponent(kw);
  const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) return { err: '주소 서버 응답 ' + res.getResponseCode() };
  const j = JSON.parse(res.getContentText()).results || {};
  const c = j.common || {};
  if (c.errorCode !== '0') {
    if (['E0001', 'E0014', '-999'].indexOf(c.errorCode) >= 0) return { err: c.errorMessage || c.errorCode };
    return { list: [] };      // 검색어가 짧거나 특수문자 등: 결과 없음으로 봐요
  }
  const list = (j.juso || []).map(x => ({
    zip: x.zipNo,
    addr: x.roadAddrPart1 + (x.bdKdcd === '1' && x.bdNm ? ' (' + x.bdNm + ')' : ''),
    jibun: x.jibunAddr,
  }));
  return { list, total: Number(c.totalCount) || list.length };
}

/** 붙여넣은 주소 → 표준 도로명 주소 후보. 뒤쪽 동·호수 등은 rest(상세주소)로 나눠요. */
function checkAddress(raw) {
  const key = jusoKey_();
  if (!key) return { nokey: true };
  const toks = cleanAddr_(raw).split(' ').filter(String);
  const min = Math.max(2, toks.length - 6);
  for (let n = toks.length; n >= min; n--) {
    const r = jusoFetch_(key, toks.slice(0, n).join(' '));
    if (r.err) return { err: r.err };
    if (r.list.length) return { list: r.list, total: r.total, rest: toks.slice(n).join(' ') };
  }
  return { list: [], rest: '' };
}

/* ---------- 바깥 주문서(GitHub 등)용 API ----------
 *  GET  웹 앱 주소?api=config        → 설정(비밀번호 빼고)
 *  GET  웹 앱 주소?api=pay&no=주문번호 → 결제확인 상태
 *  GET  웹 앱 주소?api=addr&q=주소     → 도로명주소 후보 (키는 서버에만 있어요)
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
    else if (req.api === 'addr') out = { ok: true, result: checkAddress(String(req.q || '').slice(0, 120)) };
    else if (req.api === 'submit') out = { ok: true, result: submitOrder(req.order || {}) };
    else out = { ok: false, error: '알 수 없는 요청이에요.' };
  } catch (err) { out = { ok: false, error: (err && err.message) || String(err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- 손님 주문 접수 ---------- */
function submitOrder(o) {
  const cfg = readSettings_();
  const mode = MODES[o.mode] ? o.mode : 'basic';
  const t = text_, sn = t(o.sName, '보내는 분 이름'), sp = fmtPhone_(t(o.sPhone, '보내는 분 연락처'));
  if (!sn || !phoneOk_(sp)) throw new Error('보내는 분 이름과 연락처를 확인해 주세요. (010 번호는 11자리)');
  const payM = mode === 'onsite' ? '' : '계좌이체';
  const payer = t(o.payer, '입금자명'), note = t(o.note, '농장에 전할 메시지', 300), grp = mode === 'group' ? t(o.grp, '단체명') : '';
  if ((mode === 'basic' || mode === 'group') && !payer) throw new Error('입금자명을 적어주세요.');
  if (!Array.isArray(o.dests) || !o.dests.length || o.dests.length > 300) throw new Error('받는 곳을 확인해 주세요.');

  const rows = []; let total = 0, boxes = 0;
  o.dests.forEach((d, di) => {
    const self = !!d.self, at = '받는 곳 ' + (di + 1) + ' ';
    const rn = self ? sn : t(d.name, at + '받는 분'), rp = self ? sp : fmtPhone_(t(d.phone, at + '연락처'));
    if (!rn || !phoneOk_(rp) || !t(d.addr)) throw new Error('받는 곳 ' + (di + 1) + '의 이름, 연락처, 주소를 확인해 주세요. (010 번호는 11자리)');
    if (!Array.isArray(d.items) || !d.items.length) throw new Error(at + '품목을 골라주세요.');
    d.items.forEach(it => {
      const pr = cfg.products.find(p => p.variety === it.variety && p.weight === it.weight && p.size === it.size && p.pack === it.pack);
      if (!pr) throw new Error('판매하지 않는 품목이 있어요. 새로고침 후 다시 골라주세요.');
      const qty = Math.max(1, parseInt(it.qty, 10) || 1);
      if (qty > 999) throw new Error('한 품목은 999박스까지 적을 수 있어요.');
      let size = pr.size;
      if (size === '기타') { size = t(it.sizeEtc, at + '사이즈'); if (!size) throw new Error('기타 사이즈를 적어주세요.'); size = '기타:' + size; }
      const amt = pr.price * qty; total += amt; boxes += qty;
      rows.push([null, null, MODES[mode], grp, sn, sp, payM, payer,
        di + 1, self ? 'Y' : '', rn, rp, t(d.zip, at + '우편번호'), t(d.addr, at + '주소'), t(d.addr2, at + '상세주소'), t(d.memo, at + '배송 메모'),
        pr.variety, pr.weight, size, pr.pack, qty, amt, null, '', '확인 전', '', '', note, '', '', '']);
    });
  });
  if (!rows.length) throw new Error('품목을 골라주세요.');

  const staff = mode === 'phone' && isStaff_(o.pin);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    // 인터넷이 끊겨 다시 누른 주문: 같은 열쇠면 새로 저장하지 않고 처음 접수한 번호를 돌려줘요
    const cache = CacheService.getScriptCache(), ck = /^[\w-]{8,60}$/.test(String(o.key || '')) ? 'sub_' + o.key : '';
    const body = JSON.stringify(rows), was = ck ? JSON.parse(cache.get(ck) || 'null') : null;
    const sum = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, body, Utilities.Charset.UTF_8));
    if (was) {
      if (was.sum === sum) return was.res;
      throw new Error('앞서 누른 주문이 이미 접수됐어요 (주문번호 ' + was.res.no + '). 내용을 바꾸려면 농장에 알려주세요. 한 건 더 주문하시는 거면 다시 눌러주세요.');
    }
    const lim = staff ? null : limit_(cache, sp);   // 장난 주문 막기
    let sh;
    try { sh = ordSheet_(); } catch (e) { if (staff) throw e; throw new Error('지금은 주문을 저장할 수 없어요. 농장으로 전화해 주세요.' + (cfg.phones[0] ? ' (' + cfg.phones[0] + ')' : '')); }
    const now = new Date();
    const day = Utilities.formatDate(now, 'Asia/Seoul', 'yyMMdd');
    const prev = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().flat().filter(v => String(v).indexOf(day + '-') === 0) : [];
    const seq = prev.reduce((m, v) => Math.max(m, parseInt(String(v).split('-')[1], 10) || 0), 0) + 1;
    const no = day + '-' + String(seq).padStart(3, '0');
    rows.forEach(r => { r[0] = no; r[1] = now; r[22] = total; r[23] = mode === 'group' ? '' : total; });
    if (sh.getLastColumn() < ORD_H.length) sh.getRange(1, 1, 1, ORD_H.length).setValues([ORD_H]).setFontWeight('bold').setBackground('#f4a340').setFontColor('#ffffff');
    const first = sh.getLastRow() + 1;
    needRows_(sh, first + rows.length - 1);
    // 글자 칸은 글자 그대로 (0815 → 815, 3-2 → 날짜로 바뀌지 않게)
    [['단체명', '입금자명'], ['받는분', '사이즈'], ['메시지', '메시지']].forEach(([a, b]) => sh.getRange(first, C[a] + 1, rows.length, C[b] - C[a] + 1).setNumberFormat('@'));
    sh.getRange(first, 2, rows.length, 1).setNumberFormat('yyyy-mm-dd hh:mm');
    sh.getRange(first, 3, rows.length, 1).setBackground(TYPE_COLOR[MODES[mode]]).setFontWeight('bold');
    // 주문은 맨 마지막에 한 번에 쓰고, 정말 저장됐는지 확인한 뒤에만 접수됐다고 해요
    sh.getRange(first, 1, rows.length, ORD_H.length).setValues(rows);
    SpreadsheetApp.flush();
    const res = { no, total, boxes, payM };
    if (lim) lim();
    if (ck) try { cache.put(ck, JSON.stringify({ sum, res }), 21600); } catch (e) {}
    return res;
  } finally { lock.releaseLock(); }
}

/* 장난 주문 막기: 10분 동안 같은 연락처 10건, 손님 주문 모두 합쳐 100건까지만 받아요. 직원이 쓰는 표는 세지 않아요.
 *  돌려주는 함수는 저장이 끝난 뒤에 불러서 한 건을 세요. */
const LIM_ONE = 10, LIM_ALL = 100;
function limit_(cache, sp) {
  const w = Math.floor(Date.now() / 6e5), a = 'lim_' + w + '_' + phoneDigits_(sp), b = 'lim_' + w + '_all';
  const na = Number(cache.get(a) || 0), nb = Number(cache.get(b) || 0);
  if (na >= LIM_ONE || nb >= LIM_ALL) {
    const tel = readSettings_().phones[0] || '';
    throw new Error((na >= LIM_ONE ? '같은 연락처로 주문이 짧은 시간에 많이 들어왔어요.' : '지금 주문이 한꺼번에 많이 들어오고 있어요.') + ' 10분 뒤에 다시 눌러주시거나 농장으로 전화해 주세요.' + (tel ? ' (' + tel + ')' : ''));
  }
  return () => { try { cache.put(a, String(na + 1), 1200); cache.put(b, String(nb + 1), 1200); } catch (e) {} };
}
/** 로그인한 직원의 열쇠인지 (틀려도 비밀번호 틀림으로 세지 않아요) */
function isStaff_(tok) {
  if (!/^t_[0-9a-f-]{36}$/.test(String(tok || ''))) return false;
  try { checkPin_(tok); return true; } catch (e) { return false; }
}

function getPayStatus(no) {
  const sh = ordSheet_();
  if (sh.getLastRow() < 2) return '';
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, ORD_H.length).getValues();
  const r = v.find(x => String(x[0]) === String(no));
  return r ? String(r[C['결제확인']]) : '';
}

/* ---------- 직원용 ---------- */
/* 직원 비밀번호: 5번 틀리면 10분 잠금. 한 번 들어온 기기는 '열쇠'(토큰)로 계속 써서 잠금에 안 걸려요.
 *  설정 탭에서 비밀번호를 바꾸면 예전 열쇠는 모두 못 써요. */
const TOK_DAYS = 30, FAIL_MAX = 5;
const pinHash_ = p => Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'gyul|' + p)).slice(0, 16);
function checkPin_(pin) {
  pin = String(pin == null ? '' : pin);
  if (/^t_[0-9a-f-]{36}$/.test(pin)) {
    const v = String(PropertiesService.getScriptProperties().getProperty(pin) || '').split('|');
    if (Number(v[0]) > Date.now() && v[1] === pinHash_(readSettings_().pin)) return;
    throw new Error('다시 로그인해 주세요. (비밀번호가 바뀌었거나 오래돼서 로그인이 풀렸어요)');
  }
  const c = CacheService.getScriptCache(), n = Number(c.get('pinFail') || 0);
  if (n >= FAIL_MAX) throw new Error('비밀번호를 여러 번 틀려서 10분 동안 잠겼어요. 이미 들어와 있는 직원은 계속 쓸 수 있어요.');
  if (!pin || pin !== readSettings_().pin) {
    c.put('pinFail', String(n + 1), 600);
    Utilities.sleep(1000);
    const rest = FAIL_MAX - n - 1;
    throw new Error('비밀번호가 맞지 않아요.' + (rest <= 2 ? (rest > 0 ? ' ' + rest + '번 더 틀리면 10분 동안 잠겨요.' : ' 10분 동안 잠겼어요.') : ''));
  }
}

function staffLogin(pin) {
  checkPin_(pin);
  if (/^t_/.test(String(pin))) return { token: String(pin) };
  CacheService.getScriptCache().remove('pinFail');
  const props = PropertiesService.getScriptProperties(), now = Date.now();
  // 오래된 열쇠 정리
  const all = props.getProperties();
  Object.keys(all).forEach(k => { if (/^t_/.test(k) && Number(String(all[k]).split('|')[0]) < now) props.deleteProperty(k); });
  const tok = 't_' + Utilities.getUuid().toLowerCase();
  props.setProperty(tok, (now + TOK_DAYS * 864e5) + '|' + pinHash_(String(pin)));
  return { token: tok };
}

/** 로그인한 뒤에만 파일 주소를 알려줘요 (로그인 화면에는 안 보이게) */
function staffLinks(pin) {
  checkPin_(pin);
  const u = k => { const b = bookFor_(k, false); return b ? b.getUrl() : ''; };
  return { sheet: SpreadsheetApp.getActiveSpreadsheet().getUrl(), chk: u('직원확인'), lot: u('롯데송장'), cx: cxUrl_(), bk: bkUrl_(), app: ScriptApp.getService().getUrl() };
}

function orderList_(v, keep) {
  const map = {}, list = [];
  v.forEach(r => {
    if (!r[0]) return;
    let o = map[r[0]];
    if (!o) {
      o = map[r[0]] = { no: String(r[0]), at: r[1] instanceof Date ? r[1].getTime() : 0, type: r[C['구분']], grp: r[C['단체명']], sn: r[C['보내는분']], sp: fmtPhone_(r[C['보내는분연락처']]),
        payM: r[C['결제방법']], payer: r[C['입금자명']], total: r[C['주문합계']], final: r[C['최종금액']],
        status: r[C['결제확인']], confirmedAt: r[C['확인시각']] instanceof Date ? r[C['확인시각']].getTime() : '', invoiced: !!r[C['송장작성']], tab: String(r[C['송장탭']] || (r[C['송장작성']] ? dayName_(r[C['송장작성']]) : '')), up: r[C['송장올림']] instanceof Date ? r[C['송장올림']].getTime() : '', cx: String(r[C['취소']] || ''), note: String(r[C['메시지']] || ''), lines: [], _k: false };
      list.push(o);
    }
    if (keep(r)) o._k = true;
    o.lines.push({ d: r[C['받는곳']], rn: r[C['받는분']], rp: fmtPhone_(r[C['받는분연락처']]), zip: String(r[C['우편번호']] || ''), a1: String(r[C['주소']]), a2: String(r[C['상세주소']]), memo: String(r[C['배송메모']]), addr: r[C['주소']] + ' ' + r[C['상세주소']], item: r[C['품종']] + ' ' + r[C['무게']] + ' ' + String(r[C['사이즈']]).replace(/^기타:/, '') + ' ' + r[C['포장']], qty: r[C['수량']], amt: r[C['금액']] });
  });
  return list.filter(o => o._k).reverse();
}

function staffOrders(pin, days) {
  checkPin_(pin);
  const sh = ordSheet_();
  if (sh.getLastRow() < 2) return [];
  const since = Date.now() - (Number(days) || 14) * 864e5;
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, ORD_H.length).getValues();
  return orderList_(v, r => !(r[1] instanceof Date) || r[1].getTime() >= since || r[C['결제확인']] === '확인 전');   // 입금 안 된 주문은 오래돼도 보여요
}

/** 주문 검색 (기간 상관없이): 주문번호, 이름, 전화 끝자리, 입금자명, 받는 분, 주소 */
function staffSearch(pin, q) {
  checkPin_(pin);
  q = String(q || '').trim(); if (q.length < 2) return [];
  const sh = ordSheet_();
  if (sh.getLastRow() < 2) return [];
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, ORD_H.length).getValues();
  const qd = q.replace(/\D/g, ''), words = q.split(/\s+/);
  const hit = r => {
    const txt = [r[0], r[C['보내는분']], r[C['입금자명']], r[C['받는분']], r[C['단체명']], r[C['주소']], r[C['상세주소']], r[C['메시지']], r[C['배송메모']], r[C['품종']], r[C['무게']], String(r[C['사이즈']]).replace(/^기타:/, ''), r[C['포장']], r[C['품종']] + ' ' + r[C['무게']]].join(' ');
    if (words.every(w => txt.indexOf(w) >= 0)) return true;
    return qd.length >= 4 && /^[\d\s-]+$/.test(q) && [r[C['보내는분연락처']], r[C['받는분연락처']]].some(x => String(x).replace(/\D/g, '').indexOf(qd) >= 0);
  };
  return orderList_(v, hit).slice(0, 60);
}

/* ---------- 확인 기록 (누가 언제 무엇을 했는지) ---------- */
const LOG_H = ['시각', '직원', '한 일', '주문번호', '보내는분', '금액', '내용'];
function logSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName('확인 기록');
  if (!s) {
    s = ss.insertSheet('확인 기록');
    s.getRange(1, 1, 1, LOG_H.length).setValues([LOG_H]).setFontWeight('bold').setBackground('#2b1a0e').setFontColor('#ffffff');
    s.setFrozenRows(1);
    [130, 80, 100, 95, 80, 85, 320].forEach((w, i) => s.setColumnWidth(i + 1, w));
  }
  return s;
}
/** 한 줄 적기. 여기서 못 쓴 기록은 따로 보관했다가 다음에 적을 때나 확인 기록을 열 때 채워요 */
function log_(who, act, no, sn, amt, detail) {
  SpreadsheetApp.flush();   // 앞에서 쓴 주문·송장이 저장 안 됐으면 여기서 오류로 알려요 (아래 catch에 묻히지 않게)
  const row = [Date.now(), String(who || '').trim().slice(0, 20) || '(이름 없음)', act, String(no || ''), String(sn || ''), amt === '' || amt == null ? '' : Number(amt) || 0, String(detail || '')];
  try { logFill_(); logPut_([row]); }
  catch (e) { try { PropertiesService.getScriptProperties().setProperty('logQ_' + row[0] + '_' + Utilities.getUuid().slice(0, 4), JSON.stringify(row)); } catch (e2) { console.error('확인 기록을 못 남겼어요', act, no, e2); } }
}
function logPut_(rows) {
  const s = logSheet_(), r = s.getLastRow() + 1, n = rows.length;
  needRows_(s, r + n - 1); needCols_(s, LOG_H.length);
  s.getRange(r, 2, n, 4).setNumberFormat('@'); s.getRange(r, 7, n, 1).setNumberFormat('@');
  s.getRange(r, 1, n, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss'); s.getRange(r, 6, n, 1).setNumberFormat('#,##0');
  s.getRange(r, 1, n, LOG_H.length).setValues(rows.map(x => [new Date(x[0])].concat(x.slice(1))));
  SpreadsheetApp.flush();
}
/** 보관해 둔 기록 채우기 */
function logFill_() {
  const props = PropertiesService.getScriptProperties(), all = props.getProperties(), ks = Object.keys(all).filter(k => /^logQ_/.test(k)).sort();
  if (!ks.length) return;
  logPut_(ks.map(k => JSON.parse(all[k])));
  ks.forEach(k => props.deleteProperty(k));
}
function staffLog(pin, limit) {
  checkPin_(pin);
  const lock = LockService.getScriptLock();
  if (lock.tryLock(3000)) try { logFill_(); } catch (e) {} finally { lock.releaseLock(); }
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('확인 기록');
  if (!s || s.getLastRow() < 2) return [];
  const n = Math.min(s.getLastRow() - 1, Number(limit) || 300);
  return s.getRange(s.getLastRow() - n + 1, 1, n, LOG_H.length).getValues().reverse()
    .map(r => ({ at: r[0] instanceof Date ? r[0].getTime() : 0, who: String(r[1]), act: String(r[2]), no: String(r[3]), sn: String(r[4]), amt: r[5], d: String(r[6]) }));
}

/* 직접 주문 작성: 지난 주문 손님·받는 분 찾기 (직원 비밀번호 필요) */
function staffCustomers(pin) {
  checkPin_(pin);
  const sh = ordSheet_();
  if (sh.getLastRow() < 2) return { senders: [], recips: [] };
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, ORD_H.length).getValues();
  const dg = x => String(x == null ? '' : x).replace(/\D/g, '');
  const ord = {}, olist = [];
  v.forEach(r => {
    if (!r[0]) return;
    let o = ord[r[0]];
    if (!o) {
      o = ord[r[0]] = { at: r[1] instanceof Date ? r[1].getTime() : 0, sn: String(r[C['보내는분']]).trim(), sp: fmtPhone_(r[C['보내는분연락처']]),
        payer: String(r[C['입금자명']] || '').trim(), dmap: {}, dests: [] };
      olist.push(o);
    }
    const dk = String(r[C['받는곳']]);
    let d = o.dmap[dk];
    if (!d) {
      d = o.dmap[dk] = { self: r[C['본인수령']] === 'Y', rn: String(r[C['받는분']]).trim(), rp: fmtPhone_(r[C['받는분연락처']]), zip: String(r[C['우편번호']] || ''),
        addr: String(r[C['주소']] || '').trim(), addr2: String(r[C['상세주소']] || '').trim(), memo: String(r[C['배송메모']] || '').trim(), items: [] };
      o.dests.push(d);
    }
    const sz = String(r[C['사이즈']]);
    d.items.push({ variety: r[C['품종']], weight: r[C['무게']], size: sz.indexOf('기타:') === 0 ? '기타' : sz, sizeEtc: sz.indexOf('기타:') === 0 ? sz.slice(3) : '', pack: r[C['포장']], qty: Number(r[C['수량']]) || 1 });
  });
  olist.sort((a, b) => a.at - b.at);
  const S = {}, Rc = {};
  olist.forEach(o => {
    const sk = dg(o.sp) || o.sn;
    const prev = S[sk];
    S[sk] = { sn: o.sn, sp: o.sp, payer: o.payer, at: o.at, n: (prev ? prev.n : 0) + 1, last: o.dests.map(d => { const x = Object.assign({}, d); return x; }) };
    o.dests.forEach(d => {
      if (d.self || !d.rn) return;
      const rk = d.rn + '|' + dg(d.rp);
      const p = Rc[rk];
      const s = p ? p.s : [];
      if (s.indexOf(dg(o.sp)) < 0) s.push(dg(o.sp));
      Rc[rk] = { rn: d.rn, rp: d.rp, zip: d.zip, addr: d.addr, addr2: d.addr2, memo: d.memo, at: o.at, s: s };
    });
  });
  const by = (a, b) => b.at - a.at;
  return { senders: Object.keys(S).map(k => S[k]).sort(by).slice(0, 3000), recips: Object.keys(Rc).map(k => Rc[k]).sort(by).slice(0, 5000) };
}

function staffSetPaid(pin, no, paid, who) {
  checkPin_(pin);
  const cfg = readSettings_();
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = ordSheet_();
    const n = sh.getLastRow() - 1; if (n < 1) throw new Error('주문을 찾지 못했어요. 새로고침해 주세요.');
    const v = sh.getRange(2, 1, n, ORD_H.length).getValues();
    const mine = v.map((r, i) => ({ r, row: i + 2 })).filter(x => String(x.r[0]) === String(no));
    if (!mine.length) throw new Error('주문을 찾지 못했어요. 새로고침해 주세요.');
    if (mine.some(x => x.r[C['결제확인']] === '취소')) throw new Error('취소된 주문이에요. 먼저 복구해 주세요.');
    if (!paid && mine.some(x => x.r[C['송장올림']])) throw new Error('이미 롯데에 올린 송장이에요. 확인 취소 대신 "주문 취소"를 눌러 주세요.');
    const now = new Date(), props = PropertiesService.getScriptProperties(), pk = 'pend_' + no;
    const old = byTab_(mine); let warn = 0, tab = '', add = [];
    const setAll = f => {   // f(줄) → [결제확인, 확인시각, 송장작성, 송장탭]
      mine.forEach(({ row }) => sh.getRange(row, C['확인시각'] + 1, 1, 2).setNumberFormat('yyyy-mm-dd hh:mm'));
      putRows_(sh, mine.map(x => x.row), C['결제확인'], mine.map(({ r }) => { const a = f(r); return [a[0], a[1], a[2], r[C['메시지']], a[3]]; }));
    };
    if (paid) {
      if (mine.every(x => x.r[C['결제확인']] === '완료' && x.r[C['송장작성']])) return {};   // 다른 직원이 먼저 확인
      add = mine.filter(x => !x.r[C['송장작성']]);
      tab = openBatch_(now);
      // 송장을 먼저 쓰고, 다 된 다음에 '완료'로 바꿔요. 중간에 멈춘 적이 있으면 그때 쓴 줄부터 지워요
      dropPend_(cfg, no);
      props.setProperty(pk, tab);
      try {
        putInv_(cfg, add.map(x => x.r), tab);
        SpreadsheetApp.flush();
        setAll(r => ['완료', now, r[C['송장작성']] || now, r[C['송장작성']] ? r[C['송장탭']] : tab]);
        SpreadsheetApp.flush();
      } catch (e) {
        try {
          setAll(r => [r[C['결제확인']], r[C['확인시각']], r[C['송장작성']], r[C['송장탭']]]);
          dropInv_(cfg, no, tab, []); SpreadsheetApp.flush();
          props.deleteProperty(pk);
        } catch (e2) {}
        throw new Error('구글 오류로 결제 확인을 끝내지 못했어요. 잠시 뒤 다시 눌러주세요.');
      }
      props.deleteProperty(pk);
    } else {
      dropPend_(cfg, no);
      Object.keys(old).forEach(k => { warn += dropInv_(cfg, no, k, old[k]); });
      setAll(() => ['확인 전', '', '', '']);
    }
    const f = mine[0].r;
    log_(who, paid ? '결제 확인' : '확인 취소', no, f[C['보내는분']], f[C['주문합계']], paid ? (f[C['입금자명']] ? '입금자 ' + f[C['입금자명']] : '') + (add.length ? ' · 송장 ' + tab + ' 탭' : '') : '');
    return { warn: lotWarn_(warn, Object.keys(old)) };
  } finally { lock.releaseLock(); }
}

/* ---------- 주문 취소 · 복구 · 롯데에 올렸어요 ---------- */
const CX_H = ['취소일시', '주문번호', '구분', '단체명', '보내는분', '보내는분연락처', '입금자명', '받는분', '받는분연락처', '우편번호', '주소', '상세주소', '배송메모',
  '품종', '무게', '사이즈', '포장', '수량', '금액', '주문합계', '취소 전 상태', '송장', '사유', '환불', '접수일시', '메시지', '복구'];

/** 취소기록 파일: 달마다 탭 하나 ("2026-12") */
function cxSheet_(date) {
  const ss = bookFor_('취소기록', true);
  const name = Utilities.formatDate(date || new Date(), 'Asia/Seoul', 'yyyy-MM');
  let v = ss.getSheetByName(name);
  if (!v) {
    const first = ss.getSheets()[0];
    v = (ss.getSheets().length === 1 && first.getLastRow() === 0) ? first.setName(name) : ss.insertSheet(name, 0);
    needCols_(v, CX_H.length);
    v.getRange(1, 1, 1, CX_H.length).setValues([CX_H]).setFontWeight('bold').setBackground('#c0392b').setFontColor('#ffffff');
    v.setFrozenRows(1);
    [130, 95, 55, 90, 75, 115, 80, 75, 115, 65, 300, 150, 150, 65, 50, 75, 60, 45, 80, 85, 90, 160, 200, 60, 130, 220, 140].forEach((w, i) => v.setColumnWidth(i + 1, w));
  }
  needCols_(v, CX_H.length);
  if (v.getLastRow() === 0) { v.getRange(1, 1, 1, CX_H.length).setValues([CX_H]).setFontWeight('bold').setBackground('#c0392b').setFontColor('#ffffff'); v.setFrozenRows(1); }
  return v;
}

/** 취소기록 한 줄 */
function cxRow_(r, when, before, lotNote, reason, refund) {
  return [when, String(r[0]), r[C['구분']], r[C['단체명']], r[C['보내는분']], fmtPhone_(r[C['보내는분연락처']]), r[C['입금자명']], r[C['받는분']], fmtPhone_(r[C['받는분연락처']]),
    String(r[C['우편번호']] || ''), r[C['주소']], r[C['상세주소']], r[C['배송메모']], r[C['품종']], r[C['무게']], String(r[C['사이즈']]).replace(/^기타:/, '기타 '), r[C['포장']],
    r[C['수량']], r[C['금액']], r[C['주문합계']], before, lotNote, reason, refund ? '필요' : '', r[C['접수일시']], r[C['메시지']], ''];
}

/** 그 주문의 복구 안 된 취소기록 줄을 지워요 */
function cxDrop_(cx, no) {
  const last = cx.getLastRow(); if (last < 2) return;
  const c = cx.getRange(2, 1, last - 1, CX_H.length).getValues();
  for (let i = c.length - 1; i >= 0; i--) if (String(c[i][1]) === String(no) && !c[i][CX_H.length - 1]) cx.deleteRow(i + 2);
}

/** 취소기록 탭에 쓰기. 앞서 쓰다 멈춘 같은 주문의 줄(복구 안 된 것)이 있으면 지우고 다시 써요 */
function cxPut_(cx, no, rows) {
  cxDrop_(cx, no);
  const start = cx.getLastRow() + 1, n = rows.length;
  needRows_(cx, start + n - 1);
  cx.getRange(start, 4, n, 14).setNumberFormat('@'); cx.getRange(start, 26, n, 1).setNumberFormat('@');
  cx.getRange(start, 1, n, CX_H.length).setValues(rows);
  cx.getRange(start, 1, n, 1).setNumberFormat('yyyy-mm-dd hh:mm'); cx.getRange(start, 25, n, 1).setNumberFormat('yyyy-mm-dd hh:mm');
  SpreadsheetApp.flush();
}

/** 주문 탭에는 취소인데 취소기록 파일에 없는 주문을 찾아 채워요.
 *  (2026-12-23 전에는 새 달 탭의 칸이 모자라 기록만 빠진 취소가 있었어요) */
function cxFill_() {
  const sh = ordSheet_(); if (sh.getLastRow() < 2) return 0;
  const miss = {};
  sh.getRange(2, 1, sh.getLastRow() - 1, ORD_H.length).getValues().forEach(r => {
    if (r[0] && r[C['결제확인']] === '취소') (miss[r[0]] = miss[r[0]] || []).push(r);
  });
  bookFor_('취소기록', true).getSheets().forEach(cx => {
    if (cx.getLastRow() < 1 || cx.getLastColumn() < CX_H.length) return;
    cx.getRange(1, 1, cx.getLastRow(), CX_H.length).getValues().forEach(r => { if (!r[CX_H.length - 1]) delete miss[r[1]]; });
  });
  const nos = Object.keys(miss);
  nos.forEach(no => {
    const rows = miss[no].map(r => {
      // 주문 탭 '취소' 칸: "12/20 14:03 · 사유 · 송장 없음 · 환불 필요"
      const p = String(r[C['취소']] || '').split(' · '), m = /^(\d\d)\/(\d\d) (\d\d:\d\d)$/.exec(p[0]), at = r[C['접수일시']] instanceof Date ? r[C['접수일시']] : new Date();
      const refund = p[p.length - 1] === '환불 필요'; if (refund) p.pop();
      const lotNote = p.length > 2 ? p.pop() : '';
      let when = at;
      if (m) {
        const y = Number(Utilities.formatDate(at, 'Asia/Seoul', 'yyyy')), d = k => new Date(k + '-' + m[1] + '-' + m[2] + 'T' + m[3] + ':59+09:00');
        when = d(y) < at ? d(y + 1) : d(y);   // 해를 넘겨 취소한 주문
      }
      return cxRow_(r, when, r[C['확인시각']] ? '완료' : '확인 전', lotNote, p.slice(1).join(' · '), refund);
    });
    cxPut_(cxSheet_(rows[0][0]), no, rows);
  });
  return nos.length;
}

/** 빠진 취소기록 채우기는 직원 화면을 열 때 한 번만. 실패해도 화면은 열리고, 다음에 다시 해요 */
function cxFillOnce_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('cxFill')) return;
  const lock = LockService.getScriptLock(); if (!lock.tryLock(1000)) return;
  try { if (!props.getProperty('cxFill')) { cxFill_(); props.setProperty('cxFill', '1'); } } catch (e) {} finally { lock.releaseLock(); }
}

/** 취소기록 파일 주소. 이번 달 탭이 있으면 그 탭이 바로 열리게 */
function cxUrl_() {
  const b = bookFor_('취소기록', false); if (!b) return '';
  const v = b.getSheetByName(Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM'));
  return b.getUrl() + (v ? '#gid=' + v.getSheetId() : '');
}

/** 설정 탭에 '취소기록 파일' 링크 줄을 한 번만 넣어요 (처음 설정을 다시 안 해도 됨) */
function ensureCxBook_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('cxBook')) return;
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    if (props.getProperty('cxBook')) return;
    cxSheet_();
    const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.set);
    const vals = s.getDataRange().getValues();
    if (!vals.some(r => String(r[0]).trim() === '취소기록 파일')) {
      const at = vals.findIndex(r => String(r[0]).trim() === '롯데송장 파일');
      const url = bookFor_('취소기록', true).getUrl();
      if (at >= 0) { s.insertRowAfter(at + 1); s.getRange(at + 2, 1, 1, 2).setValues([['취소기록 파일', url]]); }
      else s.getRange(s.getLastRow() + 2, 1, 1, 2).setValues([['취소기록 파일', url]]);
    }
    SpreadsheetApp.flush(); props.setProperty('cxBook', '1');
  } finally { lock.releaseLock(); }
}

/** 직원확인 탭에서 그 주문 줄을 빨간 줄로 남기거나(올린 뒤) 지워요(올리기 전) */
function markChk_(sh, no, text, color, font) {
  if (!sh || sh.getLastRow() < 2) return;
  upgradeChk_(sh);
  const v = sh.getRange(2, 2, sh.getLastRow() - 1, 1).getValues();
  v.forEach((x, i) => {
    if (String(x[0]) !== String(no)) return;
    sh.getRange(i + 2, CHK_H.length).setValue(text);
    if (color) sh.getRange(i + 2, 2, 1, CHK_H.length - 1).setBackground(color).setFontColor(font || null);
  });
}

const hm_ = d => Utilities.formatDate(d, 'Asia/Seoul', 'MM/dd HH:mm');

function staffCancel(pin, no, reason, lotDeleted, refund, who) {
  checkPin_(pin);
  const cfg = readSettings_();
  reason = String(reason || '').trim().slice(0, 100) || '사유 없음';
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = ordSheet_();
    const n = sh.getLastRow() - 1; if (n < 1) throw new Error('주문을 찾지 못했어요. 새로고침해 주세요.');
    const v = sh.getRange(2, 1, n, ORD_H.length).getValues();
    const mine = v.map((r, i) => ({ r, row: i + 2 })).filter(x => String(x.r[0]) === String(no));
    if (!mine.length) throw new Error('주문을 찾지 못했어요. 새로고침해 주세요.');
    if (mine.every(x => x.r[C['결제확인']] === '취소')) { cxFill_(); return; }
    const up = mine.some(x => x.r[C['송장올림']]);
    if (up && !lotDeleted) throw new Error('롯데택배에 이미 올린 송장이에요. 롯데에서 송장을 지운 뒤 "지웠어요"에 체크해 주세요.');
    const now = new Date();
    const lotNote = up ? '송장 올린 뒤 취소(롯데에서 지움)' : (mine.some(x => x.r[C['송장작성']]) ? '송장 올리기 전 취소' : '송장 없음');
    const info = hm_(now) + ' · ' + reason + ' · ' + lotNote + (refund ? ' · 환불 필요' : '');
    const old = byTab_(mine); let warn = 0;
    // 취소기록을 가장 먼저 써요. 기록을 못 쓰면 여기서 멈춰서, 기록 없이 취소되는 주문이 없게 해요
    const cx = cxSheet_(now), cols = [C['결제확인'], C['취소'] + 1];
    cxPut_(cx, no, mine.map(x => cxRow_(x.r, now, x.r[C['결제확인']], lotNote, reason, refund)));
    try {
      // 송장부터 지우고 취소로 바꿔요 (중간에 멈춰도 취소된 주문의 송장이 남지 않게)
      dropPend_(cfg, no);
      Object.keys(old).forEach(k => {
        warn += dropInv_(cfg, no, k, old[k], up);
        if (up) markChk_(tabSheet_('직원확인', k, false), no, '취소 ' + hm_(now) + ' (롯데에서 지움) · ' + reason, '#fdeceb', '#aa3333');
      });
      putRows_(sh, mine.map(x => x.row), cols[0], mine.map(({ r }) => {
        const a = r.slice(); a[C['결제확인']] = '취소'; a[C['송장작성']] = ''; a[C['취소']] = info; return a.slice(cols[0], cols[1]);
      }));
      SpreadsheetApp.flush();
    } catch (e) {
      // 취소가 안 됐으면 먼저 적은 취소기록을 지워요. 됐는지 모르면 기록을 남겨 둬요
      try {
        const v2 = sh.getRange(2, 1, n, ORD_H.length).getValues().filter(r => String(r[0]) === String(no));
        if (v2.length && v2.every(r => r[C['결제확인']] !== '취소')) { cxDrop_(cx, no); SpreadsheetApp.flush(); }
      } catch (e2) {}
      throw new Error('구글 오류로 취소를 끝내지 못했어요. 새로고침해서 확인하고, 아직 취소가 안 됐으면 다시 눌러주세요.');
    }
    deco_(() => mine.forEach(({ row }) => {
      sh.getRange(row, 1, 1, ORD_H.length).setBackground('#eeeeee').setFontColor('#999999');
      sh.getRange(row, C['결제확인'] + 1).setFontColor('#c0392b').setFontWeight('bold');
    }));
    log_(who, '주문 취소', no, mine[0].r[C['보내는분']], mine[0].r[C['주문합계']], reason + ' · ' + lotNote + (refund ? ' · 환불 필요' : ''));
    return { warn: lotWarn_(warn, Object.keys(old)) };
  } finally { lock.releaseLock(); }
}

/* ---------- 주문 고치기 (취소하지 않고 받는 분·주소·메모·수량 바꾸기) ----------
 *  ed.was: 화면에서 고치기 전 값, ed.lines: 고친 값 (주문 탭 줄 순서 그대로) */
function staffEditOrder(pin, no, ed, who) {
  checkPin_(pin);
  const cfg = readSettings_(), t = text_;
  const L = (ed && ed.lines) || [], W = (ed && ed.was) || [];
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = ordSheet_(), n = sh.getLastRow() - 1;
    const v = n < 1 ? [] : sh.getRange(2, 1, n, ORD_H.length).getValues();
    const mine = v.map((r, i) => ({ r, row: i + 2 })).filter(x => String(x.r[0]) === String(no));
    if (!mine.length) throw new Error('주문을 찾지 못했어요. 새로고침해 주세요.');
    if (mine.some(x => x.r[C['결제확인']] === '취소')) throw new Error('취소된 주문이에요. 먼저 복구해 주세요.');
    const cur = r => [String(r[C['받는분']]), fmtPhone_(r[C['받는분연락처']]), String(r[C['주소']]), String(r[C['상세주소']]), String(r[C['배송메모']]), Number(r[C['수량']])].join('|');
    if (L.length !== mine.length || W.length !== mine.length || mine.some((x, i) => cur(x.r) !== [W[i].rn, W[i].rp, W[i].a1, W[i].a2, W[i].memo, Number(W[i].qty)].join('|')))
      throw new Error('그 사이 주문이 바뀌었어요. 닫고 새로고침한 뒤 다시 고쳐주세요.');
    const ch = [], before = mine.reduce((s, x) => s + Number(x.r[C['금액']] || 0), 0);
    const nu = mine.map((x, i) => {
      const r = x.r.slice(), e = L[i], d = '받는 곳 ' + r[C['받는곳']], rn = t(e.rn, d + ' 받는 분'), rp = fmtPhone_(t(e.rp, d + ' 연락처')), a1 = t(e.a1, d + ' 주소'), qty = Number(e.qty);
      if (!rn || !phoneOk_(rp) || !a1) throw new Error(d + '의 이름, 연락처, 주소를 확인해 주세요.');
      if (!(qty >= 1 && qty <= 999 && Math.floor(qty) === qty)) throw new Error('수량은 1~999로 적어주세요.');
      const set = (k, val, label) => { if (String(r[C[k]]) !== String(val)) { ch.push(d + ' ' + label + ' ' + (r[C[k]] || '없음') + '→' + (val || '없음')); r[C[k]] = val; return true; } return false; };
      const moved = set('받는분', rn, '받는 분');
      const ph = fmtPhone_(r[C['받는분연락처']]) !== rp && set('받는분연락처', rp, '연락처');
      if (moved || ph) r[C['본인수령']] = '';
      if (set('주소', a1, '주소')) r[C['우편번호']] = t(e.zip); else if (t(e.zip)) r[C['우편번호']] = t(e.zip);
      set('상세주소', t(e.a2, d + ' 상세주소'), '상세주소'); set('배송메모', t(e.memo, d + ' 배송 메모'), '메모');
      const oq = Number(r[C['수량']]) || 1;
      if (oq !== qty) { ch.push(d + ' ' + r[C['품종']] + ' ' + r[C['무게']] + ' ' + oq + '→' + qty + '박스'); r[C['금액']] = Number(r[C['금액']]) / oq * qty; r[C['수량']] = qty; }
      return r;
    });
    const zipNew = nu.some((r, i) => String(r[C['우편번호']]) !== String(mine[i].r[C['우편번호']]));
    // 앞서 고치다 멈춘 적이 있으면(fix_주문번호) 바뀐 곳이 없어도 송장을 다시 맞춰요
    const props = PropertiesService.getScriptProperties(), fk = 'fix_' + no, fix = !!props.getProperty(fk);
    if (!ch.length && !zipNew && !fix) return { changed: 0 };
    if (!ch.length && zipNew) ch.push('주소 확인(우편번호)');   // 우편번호만 바뀌어도 '바뀐 곳이 없어요'라고 하지 않게
    const total = nu.reduce((s, r) => s + Number(r[C['금액']] || 0), 0);
    nu.forEach(r => { r[C['주문합계']] = total; if (r[C['구분']] !== '단체') r[C['최종금액']] = total; });
    const old = byTab_(mine); let warn = 0;
    const c1 = C['본인수령'], c2 = C['최종금액'] + 1, txt = [C['본인수령'], C['배송메모'] + 1], rowNos = mine.map(x => x.row);
    const m2 = byTab_(nu.map(r => ({ r })));
    const write = list => putRows_(sh, rowNos, c1, list.map(r => r.slice(c1, c2).map((x, j) => c1 + j === C['받는분연락처'] ? fmtPhone_(x) : c1 + j < txt[1] ? String(x) : x)));
    props.setProperty(fk, '1');
    try {
      dropPend_(cfg, no);
      Object.keys(old).forEach(k => { warn += dropInv_(cfg, no, k, fix ? [] : old[k]); });
      rowNos.forEach(row => sh.getRange(row, txt[0] + 1, 1, txt[1] - txt[0]).setNumberFormat('@'));
      write(nu);
      Object.keys(m2).forEach(k => putInv_(cfg, m2[k], k, '고침 ' + hm_(new Date())));
      SpreadsheetApp.flush();
    } catch (e) {
      // 고치기 전으로 되돌려요. 되돌리지도 못하면 표시(fix_)가 남아서 다시 저장할 때 송장을 맞춰요
      let back = false;
      try {
        write(mine.map(x => x.r));
        Object.keys(old).forEach(k => { dropInv_(cfg, no, k, []); putInv_(cfg, old[k], k, ''); });
        SpreadsheetApp.flush(); props.deleteProperty(fk); back = true;
      } catch (e2) {}
      throw new Error(back ? '구글 오류로 고치지 못했어요. 주문은 고치기 전 그대로예요. 잠시 뒤 다시 저장해 주세요.' : '구글 오류로 고치다 멈췄어요. 송장이 빠졌을 수 있어요. 새로고침한 뒤 이 주문을 다시 고쳐서 저장해 주세요.');
    }
    props.deleteProperty(fk);
    log_(who, '주문 고침', no, nu[0][C['보내는분']], total, ch.join(', ').slice(0, 500));
    return { changed: ch.length, total, diff: total - before, paid: nu[0][C['결제확인']] === '완료', tab: Object.keys(m2).join(', '), group: nu[0][C['구분']] === '단체', warn: lotWarn_(warn, Object.keys(old)) };
  } finally { lock.releaseLock(); }
}

/* ---------- 송장 맞춰보기: 최근 7일 주문과 롯데송장 파일을 받는 분 기준으로 비교 ---------- */
function staffInvoiceCheck(pin) {
  checkPin_(pin);
  const out = { missing: [], extra: [] }, sh = ordSheet_(), n = sh.getLastRow() - 1;
  const book = bookFor_('롯데송장', false, true), cb = bookFor_('직원확인', false, true);
  if (n < 1 || !book) return out;
  const lock = LockService.getScriptLock(); if (!lock.tryLock(5000)) return null;   // 저장하는 중이면 다음에
  try {
    const days = []; for (let i = 0; i < 7; i++) days.push(dayName_(new Date(Date.now() - i * 864e5)));
    const inDays = t => days.some(d => t === d || t.indexOf(d + ' ') === 0);
    const key = (name, ph) => String(name).replace(/\s*님$/, '').trim() + '|' + phoneDigits_(ph);
    const want = {};
    sh.getRange(2, 1, n, ORD_H.length).getValues().forEach(r => {
      const t = r[C['결제확인']] === '완료' ? tabOf_(r) : '';
      if (!t || !inDays(t)) return;
      const w = want[t] = want[t] || {}, k = key(r[C['받는분']], r[C['받는분연락처']]);
      (w[k] = w[k] || []).push({ no: String(r[0]), sn: String(r[C['보내는분']]) });
    });
    const tabs = Object.keys(want);
    book.getSheets().forEach(s => { const m = s.getName(); if (inDays(m) && tabs.indexOf(m) < 0) tabs.push(m); });
    const miss = {};
    tabs.forEach(t => {
      const ls = book.getSheetByName(t), have = {}, w = want[t] || {};
      if (ls && ls.getLastRow() > 1) ls.getRange(2, 1, ls.getLastRow() - 1, INV_H.length).getDisplayValues()
        .forEach(r => { if (r[4] || r[5]) { const k = key(r[4], r[5]); have[k] = (have[k] || 0) + 1; } });
      let chkNos = null;
      Object.keys(w).forEach(k => {
        let lack = w[k].length - (have[k] || 0);
        if (lack <= 0) return;
        if (!chkNos) { const c = cb && cb.getSheetByName(t); chkNos = c && c.getLastRow() > 1 ? c.getRange(2, 2, c.getLastRow() - 1, 1).getDisplayValues().map(x => x[0]) : []; }
        w[k].slice().sort((a, b) => (chkNos.indexOf(a.no) >= 0) - (chkNos.indexOf(b.no) >= 0)).slice(0, lack)
          .forEach(x => { if (!miss[x.no]) { miss[x.no] = 1; out.missing.push({ no: x.no, sn: x.sn, rn: k.split('|')[0], tab: t }); } });
      });
      Object.keys(have).forEach(k => { const over = have[k] - (w[k] || []).length; if (over > 0) out.extra.push({ rn: k.split('|')[0], tab: t, n: over }); });
    });
    return out;
  } finally { lock.releaseLock(); }
}

/** 빠진 송장 다시 넣기: 남은 줄을 지우고 오늘 탭에 새로 넣어요 */
function staffRefillInvoice(pin, no, who) {
  checkPin_(pin);
  const cfg = readSettings_();
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = ordSheet_(), n = sh.getLastRow() - 1;
    const mine = (n < 1 ? [] : sh.getRange(2, 1, n, ORD_H.length).getValues()).map((r, i) => ({ r, row: i + 2 })).filter(x => String(x.r[0]) === String(no));
    if (!mine.length || mine.some(x => x.r[C['결제확인']] !== '완료')) throw new Error('결제 완료된 주문이 아니에요. 새로고침해 주세요.');
    const now = new Date(), tab = openBatch_(now), old = byTab_(mine);
    dropPend_(cfg, no);
    Object.keys(old).forEach(k => dropInv_(cfg, no, k, old[k]));
    const props = PropertiesService.getScriptProperties();
    props.setProperty('pend_' + no, tab);   // 여기서 멈추면 다음에 이 탭에 쓴 줄부터 지워요 (송장이 두 번 들어가지 않게)
    putInv_(cfg, mine.map(x => x.r), tab, '다시 넣음 ' + hm_(now));
    mine.forEach(({ row }) => sh.getRange(row, C['송장작성'] + 1).setNumberFormat('yyyy-mm-dd hh:mm'));
    putRows_(sh, mine.map(x => x.row), C['송장작성'], mine.map(({ r }) => [now, r[C['메시지']], tab]));
    SpreadsheetApp.flush();
    props.deleteProperty('pend_' + no);
    log_(who, '송장 다시 넣음', no, mine[0].r[C['보내는분']], mine[0].r[C['주문합계']], '송장 ' + tab + ' 탭');
    return { tab };
  } finally { lock.releaseLock(); }
}

function staffRestore(pin, no, who) {
  checkPin_(pin);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = ordSheet_();
    const n = sh.getLastRow() - 1; if (n < 1) throw new Error('주문을 찾지 못했어요. 새로고침해 주세요.');
    const v = sh.getRange(2, 1, n, ORD_H.length).getValues();
    const now = new Date();
    const mine = v.map((r, i) => ({ r, row: i + 2 })).filter(x => String(x.r[0]) === String(no) && x.r[C['결제확인']] === '취소');
    if (!mine.length) throw new Error('취소된 주문을 찾지 못했어요. 새로고침해 주세요.');
    // 취소기록에 '복구'를 먼저 적고, 못 적으면 복구도 하지 않아요
    const marked = [], mark = t => { marked.forEach(([cx, row]) => cx.getRange(row, CX_H.length).setValue(t)); SpreadsheetApp.flush(); };
    bookFor_('취소기록', true).getSheets().forEach(cx => {
      if (cx.getLastRow() < 2 || cx.getLastColumn() < CX_H.length) return;
      cx.getRange(2, 1, cx.getLastRow() - 1, CX_H.length).getValues().forEach((r, i) => { if (String(r[1]) === String(no) && !r[CX_H.length - 1]) marked.push([cx, i + 2]); });
    });
    try {
      mark('복구 ' + hm_(now));
      putRows_(sh, mine.map(x => x.row), C['결제확인'], mine.map(({ r }) => ['확인 전', '', '', r[C['메시지']], '', '', '복구 ' + hm_(now) + ' (전에: ' + r[C['취소']] + ')']));
      SpreadsheetApp.flush();
    } catch (e) {
      try { if (mine.every(x => sh.getRange(x.row, C['결제확인'] + 1).getValues()[0][0] === '취소')) mark(''); } catch (e2) {}
      throw new Error('구글 오류로 복구하지 못했어요. 새로고침해서 확인하고, 아직 취소로 보이면 다시 눌러주세요.');
    }
    deco_(() => mine.forEach(({ r, row }) => {
      sh.getRange(row, 1, 1, ORD_H.length).setBackground(null).setFontColor(null).setFontWeight(null);
      sh.getRange(row, C['구분'] + 1).setBackground(TYPE_COLOR[r[C['구분']]] || null).setFontWeight('bold');
    }));
    log_(who, '복구', no, mine[0].r[C['보내는분']], mine[0].r[C['주문합계']], '결제 확인 전으로 되돌림');
  } finally { lock.releaseLock(); }
}

/** 롯데에 엑셀을 올렸다고 표시. 그 뒤 결제 확인한 주문은 다음 차수 탭으로
 *  nos: 직원 화면에서 "정말 올렸어요"를 물을 때 보이던 주문번호들. 이 주문만 '올림'으로 표시하고,
 *  그 사이 새로 결제 확인된 주문은 남겨서 다음 차수 탭으로 옮겨요 (안 올린 송장이 올림으로 잘못 표시되지 않게). */
function staffMarkUploaded(pin, who, nos) {
  checkPin_(pin);
  const cfg = readSettings_();
  const only = Array.isArray(nos) ? nos.map(String) : null;
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = ordSheet_();
    const n = sh.getLastRow() - 1; if (n < 1) return { n: 0, tabs: [], left: 0, moved: 0 };
    const v = sh.getRange(2, 1, n, ORD_H.length).getValues();
    const now = new Date(), tabs = {}, nos2 = {}, left = [];
    const tabOf = r => String(r[C['송장탭']] || dayName_(r[C['송장작성']]));
    v.forEach((r, i) => {
      if (r[C['결제확인']] !== '완료' || !r[C['송장작성']] || r[C['송장올림']]) return;
      if (only && only.indexOf(String(r[0])) < 0) { left.push({ r, row: i + 2 }); return; }
      const tab = tabOf(r);
      sh.getRange(i + 2, C['송장탭'] + 1, 1, 2).setValues([[tab, now]]);
      sh.getRange(i + 2, C['송장올림'] + 1).setNumberFormat('yyyy-mm-dd hh:mm');
      tabs[tab] = true; (nos2[tab] = nos2[tab] || {})[r[0]] = true;
    });
    const list = Object.keys(tabs);
    const up = upTabs_().concat(list.filter(t => upTabs_().indexOf(t) < 0)).slice(-400);
    PropertiesService.getScriptProperties().setProperty('upTabs', JSON.stringify(up));
    list.forEach(t => { const chk = tabSheet_('직원확인', t, false); Object.keys(nos2[t]).forEach(no => markChk_(chk, no, '송장 올림 ' + hm_(now), '#eef6ee')); });
    // 화면에 없던(그 사이 결제 확인된) 주문이 방금 올린 탭에 있으면 다음 차수 탭으로 옮겨요
    const mv = left.filter(x => tabs[tabOf(x.r)]);
    let nt = '';
    if (mv.length) {
      nt = openBatch_(now);
      const del = {}, add = [];
      mv.forEach(({ r, row }) => {
        const k = tabOf(r), lot = invRow_(cfg, r);
        const d = del[k] = del[k] || { keys: [], nos: {} };
        d.keys.push(lot.map(String).join('\u0001')); d.nos[r[0]] = true;
        add.push({ lot, chk: [String(r[C['구분']]), String(r[0])].concat(lot, [String(r[C['메시지']] || ''), '']) });
        sh.getRange(row, C['송장탭'] + 1).setValue(nt);
      });
      Object.keys(del).forEach(k => {
        const chk = tabSheet_('직원확인', k, false);
        Object.keys(del[k].nos).forEach(no => removeByNo_(chk, no));
        removeRows_(tabSheet_('롯데송장', k, false), INV_H.length, del[k].keys);
      });
      const chk = tabSheet_('직원확인', nt, true), lot = tabSheet_('롯데송장', nt, true);
      upgradeChk_(chk);
      const a = add.map(x => x.chk), start = chk.getLastRow() + 1;
      chk.getRange(start, 1, a.length, CHK_H.length).setValues(a);
      chk.getRange(start, 1, a.length, 1).setBackgrounds(a.map(r => [TYPE_COLOR[r[0]] || '#ffffff'])).setFontWeight('bold');
      lot.getRange(lot.getLastRow() + 1, 1, add.length, INV_H.length).setValues(add.map(x => x.lot));
    }
    const uniq = a => Object.keys(a.reduce((m, x) => (m[x.r[0]] = 1, m), {})).length;
    const cnt = Object.keys(nos2).reduce((s, t) => s + Object.keys(nos2[t]).length, 0);
    if (cnt) log_(who, '롯데에 올림', '', '', '', cnt + '건 · ' + list.join(', ') + ' 탭' + (mv.length ? ' · 그 사이 결제 확인된 ' + uniq(mv) + '건은 ' + nt + ' 탭으로 옮김' : ''));
    return { n: cnt, tabs: list, left: uniq(left), moved: uniq(mv), next: nt };
  } finally { lock.releaseLock(); }
}

function staffSetFinal(pin, no, finalAmt, who) {
  checkPin_(pin);
  const raw = String(finalAmt == null ? '' : finalAmt).trim(), amt = raw === '' ? '' : Number(raw);   // 빈칸이면 금액을 지워요 (0원으로 적히지 않게)
  if (amt !== '' && !(amt >= 0)) throw new Error('최종 금액을 숫자로 적어주세요.');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = ordSheet_(), n = sh.getLastRow() - 1;
    const mine = (n < 1 ? [] : sh.getRange(2, 1, n, ORD_H.length).getValues()).map((r, i) => ({ r, row: i + 2 })).filter(x => String(x.r[0]) === String(no));
    if (!mine.length) throw new Error('주문을 찾지 못했어요. 새로고침해 주세요.');
    if (mine.some(x => x.r[C['결제확인']] === '취소')) throw new Error('취소된 주문이에요. 먼저 복구해 주세요.');
    putRows_(sh, mine.map(x => x.row), C['최종금액'], mine.map(() => [amt]));
    log_(who, '최종 금액', no, mine[0].r[C['보내는분']], amt, amt === '' ? '최종 금액 지움' : '단체 할인 후 금액');
  } finally { lock.releaseLock(); }
}

/** 품목표에 '송장 표기' 칸이 있으면(값이 하나라도 있으면) 빈칸도 '아무것도 안 붙임'으로 봐요 */
function cfgHasInvCol_(cfg) { return !!cfg.inv && Object.keys(cfg.inv).some(k => cfg.inv[k]); }

/** 주문 한 줄을 롯데택배 양식 한 줄로 */
function invRow_(cfg, r) {
  const ph = x => fmtPhone_(x, ' ');
  const self = r[C['본인수령']] === 'Y';
  let size = String(r[C['사이즈']]);
  const typed = size.indexOf('기타:') === 0 ? size.slice(3).replace(/\s*번$/, '') : '';
  const key = [r[C['품종']], r[C['무게']], typed ? '기타' : size, r[C['포장']]].map(v => String(v).trim()).join('|');
  const mark = cfg.inv && Object.prototype.hasOwnProperty.call(cfg.inv, key) ? cfg.inv[key] : null;
  size = size.indexOf('기타:') === 0 ? size.slice(3).replace(/\s*번$/, '') : size;
  if (/^작은\s*사이즈$|^작은$|^소$/.test(size)) size = '2';   // 작은사이즈는 송장에 10kg(2)처럼
  const item = r[C['품종']] + ' ' + r[C['무게']] + (mark != null && (mark || cfgHasInvCol_(cfg)) ? mark.replace('직접입력', typed) : (size && size !== '혼합' ? '(' + size + ')' : ''));
  // 받는 분 = 보내는 분이거나, 보내는 분이 농장(직접 주문에서 보내는 분을 비운 경우)이면 농장 이름·전화 2개
  const farmS = String(r[C['보내는분']]).trim() === cfg.farm || (cfg.phones || []).some(p => p && phoneDigits_(p) === phoneDigits_(r[C['보내는분연락처']]));
  const fs = (self && cfg.selfFarm !== false) || farmS;
  return [fs ? cfg.farm : String(r[C['보내는분']]), fs ? ph(cfg.phones[0] || '') : ph(r[C['보내는분연락처']]), fs ? ph(cfg.phones[1] || '') : '',
    cfg.addr, r[C['받는분']] + ' 님', ph(r[C['받는분연락처']]), '', (r[C['주소']] + ' ' + r[C['상세주소']]).trim(), item, Number(r[C['수량']]), String(r[C['배송메모']])];
}

/* ---------- 설정 화면 (주문관리 프로그램 안에서 품목·가격·판매중지·농장 정보 고치기) ----------
 *  설정 탭에 그대로 적어요. 손님 주문서는 다음에 열 때 바뀐 값을 받아요. */
const INFO_K = ['농장 이름', '농장 연락처1', '농장 연락처2', '농장 주소', '입금 은행', '계좌번호', '예금주', '택배사', '주문서 안내 문구'];
function setRows_() {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH.set);
  const vals = s.getDataRange().getValues();
  const h = vals.findIndex(r => String(r[0]).trim() === '품종' && String(r[1]).trim() === '무게');
  const kv = {};
  vals.forEach((r, i) => { const k = String(r[0]).trim(); if (k && (h < 0 || i < h) && !(k in kv)) kv[k] = i; });
  let n = 0; if (h >= 0) while (h + 1 + n < vals.length && String(vals[h + 1 + n][0]).trim()) n++;
  return { s, vals, h, kv, n };
}

function staffGetSettings(pin) {
  checkPin_(pin);
  const { vals, h, kv, n } = setRows_();
  const val = k => kv[k] == null ? '' : String(vals[kv[k]][1] == null ? '' : vals[kv[k]][1]).trim();
  const info = {}; INFO_K.forEach(k => info[k] = val(k));
  const products = [];
  for (let i = 0; i < n; i++) {
    const r = vals[h + 1 + i];
    products.push({ variety: String(r[0]).trim(), weight: String(r[1]).trim(), size: String(r[2]).trim(), pack: String(r[3]).trim(),
      price: Number(r[4]) || 0, on: String(r[5]).trim().toUpperCase() !== 'X', inv: String(r[6] == null ? '' : r[6]).trim() });
  }
  return { info, selfFarm: val(FARM_K).toUpperCase() !== 'X', products, juso: !!val('주소 API 키') };
}

function staffSaveSettings(pin, d, who) {
  checkPin_(pin);
  d = d || {};
  const t = v => { const s = String(v == null ? '' : v).trim(); if (s.length > 300) throw new Error('300자까지 적을 수 있어요: ' + s.slice(0, 20) + '…'); return s; };
  // 확인
  const P = (Array.isArray(d.products) ? d.products : []).map(p => ({ variety: t(p.variety), weight: t(p.weight), size: t(p.size) || '혼합', pack: t(p.pack) || '가정용',
    price: Math.round(Number(String(p.price).replace(/[^\d.]/g, '')) || 0), on: !!p.on, inv: t(p.inv) }));
  if (!P.length) throw new Error('품목이 하나도 없어요.');
  if (P.length > 60) throw new Error('품목은 60개까지만 돼요.');
  const seen = {};
  P.forEach((p, i) => {
    if (!p.variety || !p.weight) throw new Error((i + 1) + '번 품목의 품종과 무게를 적어주세요.');
    if (!(p.price > 0)) throw new Error((i + 1) + '번 품목(' + p.variety + ' ' + p.weight + ') 가격을 적어주세요.');
    const k = [p.variety, p.weight, p.size, p.pack].join('|');
    if (seen[k]) throw new Error('같은 품목이 두 번 있어요: ' + k.replace(/\|/g, ' '));
    seen[k] = 1;
  });
  if (!P.some(p => p.on)) throw new Error('판매 중인 품목이 하나는 있어야 손님이 주문할 수 있어요.');
  const info = d.info || {};
  if (!t(info['농장 이름'])) throw new Error('농장 이름을 적어주세요.');
  if (phoneDigits_(info['농장 연락처1']).length < 9) throw new Error('농장 연락처1을 확인해 주세요.');
  if (!t(info['계좌번호']) || !t(info['입금 은행']) || !t(info['예금주'])) throw new Error('입금 은행, 계좌번호, 예금주를 모두 적어주세요.');

  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const before = staffGetSettings(pin);
    let { s, vals, h, kv, n } = setRows_();
    // 농장 정보: 있는 줄은 그대로 고치고, 없는 줄은 정보 맨 아래에 추가
    const put = (k, v) => {
      if (kv[k] == null) {
        const last = Math.max.apply(null, Object.keys(kv).map(x => kv[x]).filter(i => h < 0 || i < h).concat([1]));
        s.insertRowAfter(last + 1);
        s.getRange(last + 2, 1).setValue(k).setFontWeight('bold');
        s.getRange(last + 2, 2).setBackground('#fff6d6');
        ({ s, vals, h, kv, n } = setRows_());
      }
      s.getRange(kv[k] + 1, 2).setNumberFormat('@').setValue(v);
    };
    INFO_K.forEach(k => { if (k in info) put(k, t(info[k])); });
    if ('selfFarm' in d) put(FARM_K, d.selfFarm ? 'O' : 'X');
    if (t(d.juso)) put('주소 API 키', t(d.juso));
    ({ s, vals, h, kv, n } = setRows_());
    if (h < 0) throw new Error("설정 탭에서 '품종 / 무게' 머리글 줄을 찾지 못했어요.");
    // 품목표: 줄 수가 늘면 아래 내용(파일 링크 등)이 덮이지 않게 줄을 끼워 넣어요
    if (P.length > n) s.insertRowsAfter(h + 1 + n, P.length - n);
    if (P.length < n) s.getRange(h + 2 + P.length, 1, n - P.length, 7).clearContent();
    if (String(vals[h][6] == null ? '' : vals[h][6]).trim() !== '송장 표기') s.getRange(h + 1, 7).setValue('송장 표기');
    const rows = P.map(p => [p.variety, p.weight, p.size, p.pack, p.price, p.on ? 'O' : 'X', p.inv]);
    s.getRange(h + 2, 7, rows.length, 1).setNumberFormat('@');
    s.getRange(h + 2, 1, rows.length, 7).setValues(rows).setBackground('#fff6d6');
    s.getRange(h + 2, 5, rows.length, 1).setNumberFormat('#,##0');
    SpreadsheetApp.flush();
    // 무엇이 바뀌었는지 확인 기록에 남겨요
    const ch = [];
    INFO_K.forEach(k => { if (k in info && t(info[k]) !== before.info[k]) ch.push(k); });
    if ('selfFarm' in d && !!d.selfFarm !== before.selfFarm) ch.push('송장 보내는 분 규칙');
    if (t(d.juso)) ch.push('주소 API 키');
    const key = p => [p.variety, p.weight, p.size, p.pack].join(' ');
    const old = {}; before.products.forEach(p => old[key(p)] = p);
    P.forEach(p => { const o = old[key(p)]; if (!o) ch.push('+' + key(p) + ' ' + p.price); else { if (o.price !== p.price) ch.push(key(p) + ' ' + o.price + '→' + p.price); if (o.on !== p.on) ch.push(key(p) + (p.on ? ' 판매' : ' 판매중지')); if (o.inv !== p.inv) ch.push(key(p) + ' 송장표기'); delete old[key(p)]; } });
    Object.keys(old).forEach(k => ch.push('-' + k));
    if (ch.length) log_(who, '설정 변경', '', '', '', ch.join(', ').slice(0, 500));
    return { changed: ch };
  } finally { lock.releaseLock(); }
}

/** 직원 비밀번호 바꾸기: 지금 비밀번호를 한 번 더 확인. 바꾸면 다른 기기는 다시 로그인해야 해요 */
function staffSetPin(pin, oldPin, newPin, who) {
  checkPin_(pin);
  newPin = String(newPin || '').trim();
  if (!/^\d{6,12}$/.test(newPin)) throw new Error('새 비밀번호는 숫자 6~12자리로 정해주세요.');
  if (String(oldPin || '').trim() !== readSettings_().pin) {
    const c = CacheService.getScriptCache(), n = Number(c.get('pinFail') || 0); c.put('pinFail', String(n + 1), 600);
    throw new Error('지금 비밀번호가 맞지 않아요.');
  }
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const { s, kv } = setRows_();
    if (kv['직원 비밀번호'] == null) throw new Error("설정 탭에 '직원 비밀번호' 줄이 없어요.");
    s.getRange(kv['직원 비밀번호'] + 1, 2).setNumberFormat('@').setValue(newPin);
    SpreadsheetApp.flush();
    log_(who, '설정 변경', '', '', '', '직원 비밀번호 바꿈');
  } finally { lock.releaseLock(); }
  return staffLogin(newPin);
}
