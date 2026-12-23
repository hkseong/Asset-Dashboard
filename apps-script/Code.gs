/**
 * 자산 대시보드 - Apps Script (데이터 금고 + API)
 * 화면은 GitHub Pages, 여기는 PIN 검증 후 데이터만 내줌
 * 시트: 거래 / 종목 / 시세
 */

const CODE_VERSION = '2026.10.12 10:16'; // Code.gs 버전 (수정할 때마다 갱신)
const SH_TRADES = '거래';
const SH_TICKERS = '종목';
const SH_PRICES = '시세';

const TRADE_HEADER = ['날짜', '계좌', '구분', '종목코드', '종목명', '수량', '단가', '통화', '환율', '금액', '수수료', '세금', '메모'];
const TYPES = ['매수', '매도', '입금', '출금', '환전', '재환전', '분배금', '배당', '이자', '세금', '평단보정'];
const ACCOUNTS = ['ISA', '종합', 'CMA'];
const FX_CODE = 'USDKRW';
const BENCHMARKS = [['IDX_SPX', '^GSPC'], ['IDX_NDX', '^NDX'], ['IDX_KOSPI', '^KS11']];
const SH_SMS = '문자';
const SMS_HEADER = ['수신시각', '종류', '계좌', '처리결과', '원문', '지문'];

// 계좌번호 → 계좌 이름 표(SMS_ACCOUNTS)는 Private.gs에 있음. 형식은 Private.example.gs 참고

/**
 * 안전용 빈 함수. 편집기에서 ⌘R(실행)을 누르면 파일 맨 위 함수가 실행되는데,
 * 이게 맨 위에 있어서 실수로 눌러도 아무 일도 안 일어남. 실제 함수는 위 선택칸에서 골라서 실행할 것
 */
function 아무것도_안_함() {
  console.log('실행할 함수를 위 선택칸에서 고르세요. (이 함수는 아무것도 하지 않습니다)');
}

/** 최초 1회 (또는 초기화할 때만) 실행: 거래·종목 시트를 시드 데이터로 덮어씀 */
function setup() { setup_(false); }
/** 정말로 초기 데이터로 되돌리고 싶을 때만 (지금 장부 기록이 전부 사라짐) */
function setupForce() { setup_(true); }

function setup_(force) {
  const ss = SpreadsheetApp.getActive();
  const cur = ss.getSheetByName(SH_TRADES);
  if (!force && cur && cur.getLastRow() - 1 > SEED_TRADES.length) {
    throw new Error('거래 탭 기록(' + (cur.getLastRow() - 1) + '건)이 초기 데이터(' + SEED_TRADES.length + '건)보다 많아서 setup을 멈췄습니다. 덮어쓰면 그동안의 기록이 사라집니다.');
  }

  const tr = getOrCreate_(ss, SH_TRADES);
  tr.clear();
  tr.getRange("A:M").clearDataValidations();
  tr.getRange('A:E').setNumberFormat('@');
  tr.getRange('H:H').setNumberFormat('@');
  tr.getRange(1, 1, 1, TRADE_HEADER.length).setValues([TRADE_HEADER]).setFontWeight('bold');
  tr.getRange(2, 1, SEED_TRADES.length, TRADE_HEADER.length).setValues(SEED_TRADES);
  tr.setFrozenRows(1);
  tr.getRange('B2:B').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(ACCOUNTS, true).build());
  tr.getRange('C2:C').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(TYPES, true).build());
  tr.getRange('H2:H').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['KRW', 'USD'], true).build());

  const tk = getOrCreate_(ss, SH_TICKERS);
  tk.clear();
  tk.getRange('A:C').setNumberFormat('@');
  tk.getRange(1, 1, 1, 3).setValues([['종목코드', '종목명', '통화']]).setFontWeight('bold');
  tk.getRange(2, 1, SEED_TICKERS.length, 3).setValues(SEED_TICKERS);
  tk.setFrozenRows(1);

  getOrCreate_(ss, SH_PRICES);
  migrate();
  updatePrices();
  createDailyTrigger();
}

/** 종목 시트에 별칭 열(D) 추가 + 기본 별칭 채우기. 기존 데이터는 안 건드림 (여러 번 실행해도 안전) */
function migrate() {
  // 거래 탭 구분 드롭다운을 최신 목록으로 (평단보정 등 추가분 반영)
  SpreadsheetApp.getActive().getSheetByName(SH_TRADES).getRange('C2:C')
    .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(TYPES, true).build());
  const tk = SpreadsheetApp.getActive().getSheetByName(SH_TICKERS);
  tk.getRange('A:D').setNumberFormat('@');
  tk.getRange(1, 4).setValue('별칭').setFontWeight('bold');
  const DEFAULT_ALIAS = {
    '360750': 'S&P500', '144600': '은선물', '487230': 'AI전력', '442580': 'HBM반도체', '069500': 'KODEX200',
    '446770': '반도체TOP4', '0183J0': '우주테크', '0204D0': '현대차로보틱스', '0224X0': '엔비알파벳채권', '005930': '삼성전자',
    'QLD': 'QLD', 'SOXX': 'SOXX', 'SPCX': '스페이스X', 'NVDA': '엔비디아', 'TSLA': '테슬라', 'IONQ': '아이온큐', 'INTC': '인텔',
    'MSFT': 'MS', 'SLV': 'SLV', 'TLT': 'TLT', 'XLV': 'XLV', 'GLD': 'GLD', 'SOXL': 'SOXL', 'DRAM': 'DRAM',
    '_DARKIRIS': '다크아이리스', '_SPCXM2X': 'SPCX-2X',
  };
  const n = tk.getLastRow() - 1;
  if (n < 1) return;
  const rng = tk.getRange(2, 1, n, 4);
  const v = rng.getDisplayValues();
  v.forEach(r => { if (!r[3] && DEFAULT_ALIAS[r[0]]) r[3] = DEFAULT_ALIAS[r[0]]; });
  rng.setValues(v);
}

/** 종목 시트의 모든 종목 + 달러 환율 일봉을 받아 시세 시트를 통째로 갱신 */
function updatePrices() {
  const ss = SpreadsheetApp.getActive();
  const list = ss.getSheetByName(SH_TICKERS).getDataRange().getDisplayValues().slice(1)
    .map(r => ({ code: r[0].trim(), ccy: (r[2] || 'KRW').trim().toUpperCase() }))
    .filter(t => t.code && !t.code.startsWith('_')); // _로 시작하는 코드는 시세 없음(조회 생략)

  const out = [];
  const failed = [];
  const push = (code, rows) => rows.forEach(r => out.push([r[0], code, r[1], r[2], r[3], r[4]]));

  list.forEach(t => {
    let rows = [];
    if (t.ccy === 'KRW') {
      rows = fetchNaver_(t.code);
      if (!rows.length) rows = fetchYahoo_(t.code + '.KS');
    } else {
      rows = fetchYahoo_(t.code);
    }
    if (!rows.length) failed.push(t.code);
    push(t.code, rows);
    Utilities.sleep(300);
  });

  const fx = fetchYahoo_('KRW=X');
  if (!fx.length) failed.push(FX_CODE);
  push(FX_CODE, fx);

  // 벤치마크 지수 (대시보드 손익 캔들의 지수 비교선용)
  BENCHMARKS.forEach(([code, symbol]) => {
    const rows = fetchYahoo_(symbol);
    if (!rows.length) failed.push(code);
    push(code, rows);
    Utilities.sleep(300);
  });

  const sh = ss.getSheetByName(SH_PRICES);
  sh.clear();
  sh.getRange('A:B').setNumberFormat('@');
  sh.getRange(1, 1, 1, 6).setValues([['날짜', '종목코드', '시가', '고가', '저가', '종가']]).setFontWeight('bold');
  if (out.length) sh.getRange(2, 1, out.length, 6).setValues(out);
  sh.setFrozenRows(1);

  if (failed.length) console.warn('시세 수집 실패: ' + failed.join(', '));
  console.log('시세 ' + out.length + '행 저장');
}

/** 종목 하나만 시세를 받아 시세 시트에 추가 (폼에서 새 종목 넣을 때) */
function fetchOne_(code, ccy) {
  if (!code || code.startsWith('_')) return 0;
  let rows = ccy === 'KRW' ? fetchNaver_(code) : fetchYahoo_(code);
  if (!rows.length && ccy === 'KRW') rows = fetchYahoo_(code + '.KS');
  if (!rows.length) return 0;
  const sh = SpreadsheetApp.getActive().getSheetByName(SH_PRICES);
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, 6).setValues(rows.map(r => [r[0], code, r[1], r[2], r[3], r[4]]));
  return rows.length;
}

/**
 * 보유 종목 + 환율의 최근 2일치 5분봉을 한꺼번에 받아옴 (fetchAll로 병렬 요청)
 * 반환: 종목별 현재가, 오늘(거래소 현지 날짜) 시가·고가·저가, 전일 종가, 5분봉 [초단위 시각, 종가]
 */
function liveQuotes_(list) {
  const items = list.filter(t => t && t.code && !String(t.code).startsWith('_')).slice(0, 40)
    .map(t => ({ code: String(t.code), ccy: t.ccy === 'USD' ? 'USD' : 'KRW' }));
  items.push({ code: FX_CODE, ccy: 'FX' });
  const sym = t => t.ccy === 'FX' ? 'KRW=X' : t.ccy === 'KRW' ? t.code + '.KS' : t.code;
  const res = UrlFetchApp.fetchAll(items.map(t => ({
    url: 'https://query2.finance.yahoo.com/v8/finance/chart/' + encodeURIComponent(sym(t)) + '?range=2d&interval=5m',
    muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0' },
  })));
  return items.map((t, i) => {
    try {
      if (res[i].getResponseCode() !== 200) return { code: t.code, ok: false };
      const r = JSON.parse(res[i].getContentText()).chart.result[0];
      const m = r.meta, q = r.indicators.quote[0], off = m.gmtoffset || 0;
      const day = ts => Utilities.formatDate(new Date((ts + off) * 1000), 'UTC', 'yyyy-MM-dd');
      const date = day(m.regularMarketTime || r.timestamp[r.timestamp.length - 1]);
      const pts = [];
      let o = null, h = -Infinity, l = Infinity, prev = null;
      r.timestamp.forEach((ts, j) => {
        const c = q.close[j];
        if (c == null) return;
        pts.push([ts, round4_(c)]);
        if (day(ts) === date) {
          if (o == null) o = q.open[j] != null ? q.open[j] : c;
          h = Math.max(h, q.high[j] != null ? q.high[j] : c);
          l = Math.min(l, q.low[j] != null ? q.low[j] : c);
        } else prev = c; // 오늘 이전 마지막 봉 = 전일 종가
      });
      const price = m.regularMarketPrice != null ? m.regularMarketPrice : (pts.length ? pts[pts.length - 1][1] : null);
      if (prev == null) prev = m.chartPreviousClose != null ? m.chartPreviousClose : m.previousClose;
      if (o == null) { o = price; h = price; l = price; }
      return { code: t.code, ok: price != null, date, price: round4_(price), prev: prev != null ? round4_(prev) : null,
        o: round4_(o), h: round4_(Math.max(h, price)), l: round4_(Math.min(l, price)), pts };
    } catch (e) {
      return { code: t.code, ok: false };
    }
  });
}

/** 상장 이후 전체 일봉 */
function fetchHistory_(code, ccy) {
  if (!code || code.startsWith('_')) return [];
  let rows = fetchYahoo_(ccy === 'KRW' ? code + '.KS' : code, 'max');
  if (!rows.length && ccy === 'KRW') {
    rows = fetchNaver_(code, 8000);
  }
  return rows;
}

/** 네이버 차트 (국내 종목): date|open|high|low|close|volume */
function fetchNaver_(code, count) {
  try {
    const url = 'https://fchart.stock.naver.com/sise.nhn?symbol=' + code + '&timeframe=day&count=' + (count || 600) + '&requestType=0';
    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return [];
    const xml = res.getContentText('EUC-KR');
    const rows = [];
    const re = /data="([^"]+)"/g;
    let m;
    while ((m = re.exec(xml)) !== null) {
      const p = m[1].split('|');
      if (p.length < 5) continue;
      rows.push([p[0].slice(0, 4) + '-' + p[0].slice(4, 6) + '-' + p[0].slice(6, 8), +p[1], +p[2], +p[3], +p[4]]);
    }
    return rows;
  } catch (e) {
    return [];
  }
}

/** 야후 파이낸스: 날짜는 해당 거래소 현지 날짜로 변환 */
function fetchYahoo_(symbol, range) {
  const hosts = ['query2', 'query1'];
  for (const h of hosts) {
    try {
      const url = 'https://' + h + '.finance.yahoo.com/v8/finance/chart/' + encodeURIComponent(symbol) + (range === 'max' ? '?period1=0&period2=9999999999' : '?range=' + (range || '2y')) + '&interval=1d'; // range=max는 월봉으로 바뀌어서 기간 지정으로 일봉 요청
      const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0' } });
      if (res.getResponseCode() !== 200) continue;
      const r = JSON.parse(res.getContentText()).chart.result[0];
      const q = r.indicators.quote[0];
      const off = r.meta.gmtoffset || 0;
      const rows = [];
      r.timestamp.forEach((t, i) => {
        if (q.close[i] == null) return;
        const d = Utilities.formatDate(new Date((t + off) * 1000), 'UTC', 'yyyy-MM-dd');
        rows.push([d, round4_(q.open[i]), round4_(q.high[i]), round4_(q.low[i]), round4_(q.close[i])]);
      });
      if (rows.length) return rows;
    } catch (e) { /* 다음 호스트 시도 */ }
  }
  return [];
}

function round4_(x) { return Math.round(x * 10000) / 10000; }

/** 매일 18시쯤 시세 자동 갱신 (중복 등록 방지) */
function createDailyTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'updatePrices')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('updatePrices').timeBased().everyDays(1).atHour(18).create();
}

/** PIN이 맞을 때만 시트 원본 데이터 반환 (PIN은 프로젝트 설정 > 스크립트 속성 PIN) */
function getData(pin) {
  checkPin_(pin);
  return readAll_();
}

function checkPin_(pin) {
  const saved = PropertiesService.getScriptProperties().getProperty('PIN');
  if (!saved) throw new Error('스크립트 속성에 PIN이 없습니다. 프로젝트 설정에서 PIN을 추가하세요.');

  const cache = CacheService.getScriptCache();
  const fails = +(cache.get('pinFails') || 0);
  if (fails >= 5) throw new Error('PIN을 5회 틀려 10분간 잠겼습니다.');
  if (String(pin) !== saved) {
    cache.put('pinFails', String(fails + 1), 600);
    throw new Error('PIN이 틀렸습니다. (' + (fails + 1) + '/5)');
  }
  cache.remove('pinFails');
}

function readAll_() {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  const cell = v => v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : v;
  const read = name => ss.getSheetByName(name).getDataRange().getValues().slice(1).map(r => r.map(cell));

  const trades = read(SH_TRADES).map((r, i) => r.concat([i + 2])).filter(r => r[0] && r[2]); // 마지막 값 = 시트 행번호
  const tickers = read(SH_TICKERS).filter(r => r[0]);
  const prices = read(SH_PRICES).filter(r => r[0]);
  const version = { code: CODE_VERSION, seed: typeof SEED_VERSION !== 'undefined' ? SEED_VERSION : '' };
  const sms = ss.getSheetByName(SH_SMS);
  const lastSms = sms && sms.getLastRow() > 1 ? sms.getRange(sms.getLastRow(), 1, 1, 4).getDisplayValues()[0] : null; // 수신시각, 종류, 계좌, 처리결과
  return JSON.stringify({ trades, tickers, prices, version, lastSms });
}

/**
 * GitHub Pages 화면이 호출하는 API: POST {"pin": "...", "action": "...", ...} → JSON
 * action: get(기본) / add(거래 추가) / delete(거래 삭제) / alias(별칭 변경)
 */
function doPost(e) {
  let body;
  try {
    const req = JSON.parse(e.postData.contents);
    if (req.action === 'sms') return json_(handleSms_(req)); // 아이폰 단축어 전용 (PIN 대신 문자 키)
    if (req.action === 'smsBatch') return json_(handleSmsBatch_(req)); // 맥 단축어: 이미 받은 문자 여러 개 한꺼번에
    if (req.action === 'live') { // 장중 5분봉 + 현재가 (저장 안 하고 바로 돌려줌)
      checkPin_(req.pin);
      return json_({ ok: true, at: Date.now(), quotes: liveQuotes_(req.list || []) });
    }
    if (req.action === 'history') { // 종목 상장 이후 전체 일봉 (저장 안 하고 바로 돌려줌)
      checkPin_(req.pin);
      return json_({ ok: true, code: req.code, rows: fetchHistory_(String(req.code || ''), req.ccy === 'USD' ? 'USD' : 'KRW') });
    }
    const data = JSON.parse(getData(req.pin)); // PIN 검증 겸 최신 데이터
    const action = req.action || 'get';
    if (action === 'get') body = { ok: true, data };
    else {
      const lock = LockService.getScriptLock();
      lock.waitLock(10000);
      try {
        if (action === 'add') body = addTrade_(req.trade, req.ticker);
        else if (action === 'delete') body = deleteTrade_(req.row, req.check);
        else if (action === 'alias') body = setAlias_(req.code, req.alias);
        else if (action === 'import') body = importRows_(req.rows || [], req.updates || [], req.tickers || []);
        else if (action === 'smsPaste') body = pasteSms_(String(req.text || ''), String(req.at || ''));
        else throw new Error('알 수 없는 요청: ' + action);
      } finally { lock.releaseLock(); }
      body.data = JSON.parse(getData(req.pin));
    }
  } catch (err) {
    body = { ok: false, error: err.message };
  }
  return json_(body);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/** 최초 1회 실행: 단축어에 넣을 문자 전용 키 생성 → 실행 로그에서 복사 */
function makeSmsToken() {
  const token = Utilities.getUuid().replace(/-/g, '');
  PropertiesService.getScriptProperties().setProperty('SMS_TOKEN', token);
  console.log('단축어에 넣을 키: ' + token);
}

/** 맥 단축어 '미래에셋 문자 동기화': items = [{text, at:'yyyy-MM-dd HH:mm'}] (받은 시각 기준으로 각각 처리) */
function handleSmsBatch_(req) {
  const saved = PropertiesService.getScriptProperties().getProperty('SMS_TOKEN');
  if (!saved || req.token !== saved) return { ok: false, error: '문자 키가 맞지 않습니다.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const results = [];
    (req.items || []).slice(0, 300).forEach(it => {
      try { results.push(...pasteSms_(String(it.text || ''), String(it.at || '')).results); } catch (e) { /* 미래에셋 문자가 아니면 건너뜀 */ }
    });
    const added = results.filter(x => x.result.startsWith('거래 등록'));
    return { ok: true, total: results.length, added: added.length,
      message: `문자 ${results.length}개 확인, 새로 ${added.length}건 반영` + (added.length ? ': ' + added.map(x => x.result.replace('거래 등록 ', '')).join(', ') : '') };
  } finally {
    lock.releaseLock();
  }
}

function smsSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SH_SMS);
  if (!sh) {
    sh = ss.insertSheet(SH_SMS);
    sh.getRange('A:F').setNumberFormat('@');
    sh.getRange(1, 1, 1, SMS_HEADER.length).setValues([SMS_HEADER]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

/**
 * 대시보드 '문자 붙여넣기': 여러 문자를 한꺼번에 붙여넣으면 [미래에셋증권] 단위로 나눠서 하나씩 처리
 * at = 문자 받은 날짜·시각 (한국 시간 'yyyy-MM-dd HH:mm'). 입출금 문자는 본문의 시각을 우선 사용
 */
function pasteSms_(text, at) {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  const sh = smsSheet_();
  const base = /^\d{4}-\d{2}-\d{2} \d{2}:\d{2}$/.test(at) ? at : Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
  // 문자마다 '[미래에셋증권] 전량체결 / 입금 / 출금 / 환전안내'가 한 번씩 들어 있어서 그걸 기준으로 나눔
  const idx = [];
  const re = /\[미래에셋증권\]/g; let m;
  while ((m = re.exec(text)) !== null) idx.push(m.index);
  const parts = idx.map((st, i) => text.slice(st, idx[i + 1] ?? text.length)
    .replace(/\[미래에셋증권 알림\]|\[Web발신\]/g, '').trim()).filter(Boolean);
  if (!parts.length) throw new Error('미래에셋 문자를 찾지 못했습니다. [미래에셋증권] 이 들어간 문자를 붙여넣어 주세요.');

  const n = sh.getLastRow();
  const seen = n > 1 ? sh.getRange(Math.max(2, n - 400), 6, Math.min(400, n - 1), 1).getValues().flat() : [];
  const results = [];
  parts.forEach(part => {
    const hash = smsHash_(part);
    const r = parseSms_(part);
    let res;
    if (seen.includes(hash)) res = '이미 받은 문자';
    else {
      const hm = r.time || base.slice(11);
      const when = Utilities.parseDate(base.slice(0, 10) + ' ' + hm, 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
      res = applySms_(r, when);
      sh.appendRow([Utilities.formatDate(when, tz, 'yyyy-MM-dd HH:mm:ss'), r.kind, r.acct || r.masked || '', res + ' (붙여넣기)', part, hash]);
      seen.push(hash);
    }
    results.push({ kind: r.kind, acct: r.acct || '', result: res });
  });
  const added = results.filter(x => x.result.startsWith('거래 등록')).length;
  return { ok: true, message: `문자 ${results.length}개 중 ${added}건 반영`, results };
}

/** 미래에셋 문자 수신 → 문자 탭에 원문 저장 + 아는 형식이면 거래로 자동 등록 */
function handleSms_(req) {
  const saved = PropertiesService.getScriptProperties().getProperty('SMS_TOKEN');
  if (!saved || req.token !== saved) return { ok: false, error: '문자 키가 맞지 않습니다.' };
  const text = String(req.text || '').trim();
  if (!text) return { ok: false, error: '문자 내용이 비어 있습니다.' };

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = smsSheet_();
    // 같은 문자가 두 번 들어오면 무시 (단축어 중복 실행 대비)
    const hash = smsHash_(text);
    const last = sh.getLastRow();
    if (last > 1) {
      const recent = sh.getRange(Math.max(2, last - 200), 6, Math.min(200, last - 1), 1).getValues().flat();
      if (recent.includes(hash)) return { ok: true, kind: '중복', message: '이미 받은 문자' };
    }
    const now = new Date();
    const r = parseSms_(text);
    const result = applySms_(r, now);
    sh.appendRow([Utilities.formatDate(now, ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd HH:mm:ss'), r.kind, r.acct || r.masked || '', result, text, hash]);
    return { ok: true, kind: r.kind, result };
  } finally {
    lock.releaseLock();
  }
}

function smsHash_(text) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, text, Utilities.Charset.UTF_8));
}

/**
 * 해석된 문자를 거래 탭에 반영하고 처리결과 문구를 돌려줌
 * 날짜: 국내 거래·입출금은 한국 날짜, 미국 체결·환전은 뉴욕 날짜 (기존 거래내역과 같은 기준)
 */
function applySms_(r, at) {
  const ss = SpreadsheetApp.getActive();
  const tr = ss.getSheetByName(SH_TRADES);
  const kst = f => Utilities.formatDate(at, 'Asia/Seoul', f);
  const nyDate = Utilities.formatDate(at, 'America/New_York', 'yyyy-MM-dd');
  const hm = r.time || kst('HH:mm');

  // 거래 탭 전체 (중복 확인용). 날짜 칸이 Date 값으로 읽히는 경우도 'yyyy-MM-dd'로 맞춤
  const recent = tradeRows_();
  if (r.kind === '입금' || r.kind === '출금') {
    if (!r.acct) return '계좌 미확인: ' + r.masked + ' (SMS_ACCOUNTS에 추가 필요)';
    if (recent.some(v => String(v[0]) === kst('yyyy-MM-dd') && v[1] === r.acct && v[2] === r.kind && +v[9] === r.amount
      && (String(v[12]).includes('잔액=' + r.balance) || !String(v[12]).includes('잔액=')))) return '이미 반영된 입출금';
    tr.appendRow([kst('yyyy-MM-dd'), r.acct, r.kind, '', '', 0, 0, 'KRW', 1, r.amount, 0, 0, '문자자동 ' + hm + ' 잔액=' + r.balance]);
    return '거래 등록 (' + r.kind + ' ' + r.amount + '원)';
  }

  if (r.kind === '선환전차액') {
    if (!r.acct) return '계좌 미확인: ' + r.masked;
    if (!(r.amount > 0)) return '저장만 함';
    const near3 = d => Math.abs(new Date(String(d)) - new Date(kst('yyyy-MM-dd'))) <= 864e5 * 3;
    if (recent.some(v => near3(v[0]) && v[1] === r.acct && v[2] === r.dir && +v[9] === r.amount && String(v[12]).includes('선환전차액'))) return '이미 반영된 선환전차액';
    tr.appendRow([kst('yyyy-MM-dd'), r.acct, r.dir, '', '', 0, 0, 'KRW', 1, r.amount, 0, 0, '문자자동 ' + hm + ' 선환전차액 (야간환전 재정산)']);
    return '거래 등록 (선환전차액 ' + r.dir + ' ' + r.amount + '원)';
  }

  if (r.kind === '환전') {
    if (!r.acct) return '계좌 미확인: ' + r.masked;
    const toUsd = r.buyCcy === 'USD';
    const krw = toUsd ? r.sellAmt : r.buyAmt;
    const near = d => Math.abs(new Date(String(d)) - new Date(nyDate)) <= 864e5 * 2;
    if (recent.some(v => near(v[0]) && v[1] === r.acct && v[2] === (toUsd ? '환전' : '재환전') && +v[9] === krw)) return '이미 반영된 환전';
    const memo = '문자자동 ' + hm + (r.usdBal != null ? ' 잔액USD=' + r.usdBal : '');
    tr.appendRow([nyDate, r.acct, toUsd ? '환전' : '재환전', '', '', 0, 0, 'KRW', r.rate, krw, 0, 0, memo]);
    return '거래 등록 (' + (toUsd ? '원화→달러 ' + krw + '원' : '달러→원화 ' + krw + '원') + ')';
  }

  if (r.kind === '체결') {
    if (!r.acct) return '계좌 미확인: ' + r.masked;
    if (!r.code || !(r.qty > 0) || !(r.price > 0)) return '해석 실패 (원문 확인 필요)';
    const d = r.ccy === 'USD' ? nyDate : kst('yyyy-MM-dd');
    // 같은 주문의 문자가 여러 번 오면(합산 통보) 이미 넣은 수량·금액을 빼고 차이만 추가
    let doneQ = 0, doneA = 0;
    {
      recent.forEach(v => {
        if (String(v[1]) === r.acct && String(v[3]) === r.code && String(v[12]).includes('주문번호=' + r.orderNo + ' ')) { doneQ += +v[5] || 0; doneA += +v[9] || 0; }
      });
    }
    const q = Math.round((r.qty - doneQ) * 1e6) / 1e6;
    if (q <= 0) return '이미 반영된 주문';
    const close = v => Math.abs(new Date(String(v[0])) - new Date(d)) <= 864e5 * 3;
    if (!doneQ && recent.some(v => close(v) && v[1] === r.acct && String(v[3]) === r.code && v[2] === r.side
      && Math.abs(+v[5] - r.qty) < 1e-6 && !String(v[12]).includes('주문번호='))) return '이미 반영된 거래 (엑셀·직접 입력)';
    const amt = r.amount > 0 ? Math.round((r.amount - doneA) * 1e4) / 1e4 : Math.round(q * r.price * 1e4) / 1e4;
    const price = Math.round(amt / q * 1e4) / 1e4;
    ensureTicker_(r.code, r.name, r.ccy);
    tr.appendRow([d, r.acct, r.side, r.code, r.name, q, price, r.ccy, '', amt, 0, 0,
      '문자자동 ' + hm + ' 주문번호=' + r.orderNo + ' ' + (r.status || '')]);
    return '거래 등록 (' + r.code + ' ' + r.side + ' ' + q + '주)';
  }
  return '저장만 함';
}

function dateStr_(v) {
  return v instanceof Date ? Utilities.formatDate(v, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd') : String(v || '').slice(0, 10);
}
function tradeRows_() {
  const tr = SpreadsheetApp.getActive().getSheetByName(SH_TRADES);
  const n = tr.getLastRow();
  if (n < 2) return [];
  return tr.getRange(2, 1, n - 1, 13).getValues().map(v => { v[0] = dateStr_(v[0]); return v; });
}

/**
 * 한 번만 실행: 맥 동기화(2026-10-12)가 중복으로 넣은 행 정리.
 * 거래 탭 맨 아래 BATCH개 행(그때 한꺼번에 들어간 것)만 검사해서, 그 위(원래 장부)에 같은 거래가 있으면 삭제.
 * 같은 거래 = 체결: 같은 주문번호, 또는 주문번호 없는 기록(엑셀·직접 입력)과 같은 종목·수량 ±3일
 *           입출금: 같은 날 같은 금액이면서 같은 잔액, 또는 잔액 기록 없는 행(엑셀)
 *           환전: ±2일 같은 금액
 * 엑셀·직접 입력 행 하나는 한 번만 짝지어서, 같은 날 같은 금액 이체가 여러 번이어도 엉뚱한 행을 지우지 않음
 */
function removeDuplicates() {
  const BATCH = 16; // 그때 '새로 16건 반영'
  const tr = SpreadsheetApp.getActive().getSheetByName(SH_TRADES);
  const rows = tradeRows_();
  const start = Math.max(0, rows.length - BATCH);
  const day = (a, b) => Math.abs(new Date(a) - new Date(b)) / 864e5;
  const ord = m => (String(m).match(/주문번호=(\S+)/) || [])[1] || '';
  const bal = m => (String(m).match(/잔액=(\d+)/) || [])[1] || '';
  const usedLoose = new Set(), del = [];
  for (let i = start; i < rows.length; i++) {
    const v = rows[i];
    if (!String(v[12]).startsWith('문자자동')) continue;
    const same = e => e[1] === v[1] && e[2] === v[2];
    let hit = -1;
    for (let j = 0; j < start && hit < 0; j++) {            // 1) 정확히 같은 기록
      const e = rows[j]; if (!same(e)) continue;
      if ((v[2] === '매수' || v[2] === '매도') && ord(e[12]) && ord(e[12]) === ord(v[12]) && String(e[3]) === String(v[3])) hit = j;
      if ((v[2] === '입금' || v[2] === '출금') && bal(e[12]) && e[0] === v[0] && +e[9] === +v[9] && bal(e[12]) === bal(v[12])) hit = j;
      if ((v[2] === '환전' || v[2] === '재환전') && String(e[12]).startsWith('문자') && +e[9] === +v[9] && day(e[0], v[0]) <= 2) hit = j;
    }
    for (let j = 0; j < start && hit < 0; j++) {            // 2) 주문번호·잔액 없는 엑셀·직접 입력 기록 (한 번씩만)
      const e = rows[j]; if (!same(e) || usedLoose.has(j) || String(e[12]).startsWith('문자')) continue;
      if ((v[2] === '매수' || v[2] === '매도') && String(e[3]) === String(v[3]) && Math.abs(+e[5] - +v[5]) < 1e-6 && day(e[0], v[0]) <= 3) hit = j;
      if ((v[2] === '입금' || v[2] === '출금') && e[0] === v[0] && +e[9] === +v[9]) hit = j;
      if ((v[2] === '환전' || v[2] === '재환전') && +e[9] === +v[9] && day(e[0], v[0]) <= 2) hit = j;
      if (hit >= 0) usedLoose.add(j);
    }
    if (hit >= 0) del.push(i);
  }
  del.slice().reverse().forEach(i => {
    console.log('삭제: ' + (i + 2) + '행 ' + rows[i].slice(0, 6).join(' | ') + ' | ' + rows[i][12]);
    tr.deleteRow(i + 2);
  });
  console.log('중복 ' + del.length + '행 삭제 완료 (검사한 행 ' + (rows.length - start) + '개)');
}

/** 처음 보는 종목이면 종목 탭에 추가하고 시세도 바로 받아옴 */
function ensureTicker_(code, name, ccy) {
  const tk = SpreadsheetApp.getActive().getSheetByName(SH_TICKERS);
  const codes = tk.getDataRange().getDisplayValues().slice(1).map(r => r[0]);
  if (codes.includes(code)) return;
  tk.appendRow([code, name || code, ccy, '']);
  fetchOne_(code, ccy);
}

function parseSms_(text) {
  const t = String(text).replace(/\r/g, '');
  const num = s => +String(s || '').replace(/[^\d.]/g, '') || 0;
  const acctOf = masked => {
    const m = String(masked || '').match(/^(\d{3}).*(\d{2}-\d)$/);
    return m ? SMS_ACCOUNTS[m[1] + '|' + m[2]] || '' : '';
  };
  // 입출금: [미래에셋증권] 입금 123-45**-**67-0 입금액: 10,000 잔액: 20,000 이름 16:14
  let m = t.match(/\[미래에셋증권\]\s*(입금|출금)\s*([\d*]{3}[\d*-]+)\s*(?:입금액|출금액)\s*:\s*([\d,]+)\s*잔액\s*:\s*([\d,]+)/);
  if (m) {
    const time = (t.match(/(\d{1,2}:\d{2})\s*$/) || [])[1] || '';
    return { kind: m[1], masked: m[2], acct: acctOf(m[2]), amount: num(m[3]), balance: num(m[4]), time };
  }
  // 환전: 환전안내 10/09[00:21] 123-45**-**67-0 KRW매도 13,000 USD매수 10.00 적용환율 @1,300.0 잔액 USD10.00
  m = t.match(/환전안내[\s\S]*?([\d*]{3}-[\d*]+-[\d*]+-\d)\s*(KRW|USD)\s*매도\s*([\d,.]+)\s*(KRW|USD)\s*매수\s*([\d,.]+)\s*적용환율\s*@?\s*([\d,.]+)/);
  if (m) {
    const bal = t.match(/잔액\s*USD\s*([\d,.]+)/);
    const time = (t.match(/\[(\d{1,2}:\d{2})\]/) || [])[1] || '';
    return { kind: '환전', masked: m[1], acct: acctOf(m[1]), sellCcy: m[2], sellAmt: num(m[3]), buyCcy: m[4], buyAmt: num(m[5]),
      rate: num(m[6]), usdBal: bal ? num(bal[1]) : null, time };
  }
  // 야간환전 재정산: … 123-45**-**67-0 … 보정금액 100원 선환전차액 입금되었습니다.
  m = t.match(/재정산[\s\S]*?([\d*]{3}-[\d*]+-[\d*]+-\d)[\s\S]*?보정금액\s*([\d,]+)\s*원\s*선환전차액\s*(입금|출금)/);
  if (m) return { kind: '선환전차액', masked: m[1], acct: acctOf(m[1]), amount: num(m[2]), dir: m[3] };
  // 체결: [미래에셋증권] 전량체결 / 계좌번호 : … / 종목명 : ISHARES SEMICOND(SOXX) / 매매구분 : 매수 / 체결수량 : 1 주 / 체결단가 : USD 100 …
  if (/체결/.test(t) && /종목명\s*:/.test(t)) {
    const get = label => ((t.match(new RegExp(label + '\\s*:\\s*([^\\n]+)')) || [])[1] || '').trim();
    const masked = get('계좌번호'), nameRaw = get('종목명'), side = get('매매구분'), priceStr = get('체결단가');
    let code = ((nameRaw.match(/\(([0-9A-Za-z.\-]+)\)\s*$/) || [])[1] || '').toUpperCase();
    const usd = /USD|\$/.test(priceStr + get('체결금액')) || /나스닥|뉴욕|아멕스|NASDAQ|NYSE|AMEX/i.test(get('거래소'));
    // 국내 종목은 표준코드 앞에 A가 붙어서 옴 (A442580 → 442580)
    if (!usd && /^A[0-9A-Z]{6}$/.test(code)) code = code.slice(1);
    return {
      kind: '체결', masked, acct: acctOf(masked), code, name: nameRaw.replace(/\([^)]*\)\s*$/, '').trim(),
      side: /매도/.test(side) ? '매도' : '매수', qty: num(get('체결수량')), price: num(priceStr), amount: num(get('체결금액')),
      ccy: usd ? 'USD' : 'KRW', orderNo: get('주문번호'), status: (t.match(/\]\s*(\S*체결)/) || [])[1] || '',
    };
  }
  if (/체결/.test(t)) {
    const mm = t.match(/(\d{3}-[\d*]+-[\d*]+(?:-\d)?)/);
    return { kind: '체결', masked: mm ? mm[1] : '', acct: mm ? acctOf(mm[1]) : '' };
  }
  return { kind: '기타' };
}

/**
 * 해석기 생기기 전에 받아둔 문자(저장만 함 / 해석기 준비 중)를 다시 처리. 한 번만 실행하면 됨
 * 수신 시각 기준으로 날짜를 매겨서 그때 바로 처리한 것과 같은 결과가 됨
 */
function reprocessSms() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(SH_SMS);
  if (!sh || sh.getLastRow() < 2) return;
  const tz = ss.getSpreadsheetTimeZone();
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 5).getDisplayValues();
  rows.forEach((v, i) => {
    if (!/저장만|해석기 준비/.test(v[3])) return;
    const at = Utilities.parseDate(v[0], tz, 'yyyy-MM-dd HH:mm:ss');
    const r = parseSms_(v[4]);
    const res = applySms_(r, at);
    sh.getRange(i + 2, 2, 1, 3).setValues([[r.kind, r.acct || r.masked || '', res + ' (재처리)']]);
    console.log(v[0] + ' ' + r.kind + ' → ' + res);
  });
}

function addTrade_(t, ticker) {
  if (!t) throw new Error('거래 내용이 없습니다.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(t.d)) throw new Error('날짜 형식이 잘못됐습니다.');
  if (!ACCOUNTS.includes(t.acct)) throw new Error('계좌를 선택하세요.');
  if (!TYPES.includes(t.t)) throw new Error('구분이 잘못됐습니다.');
  const trade = t.t === '매수' || t.t === '매도';
  const fix = t.t === '평단보정'; // 증권사 앱 평단으로 맞춤 (단가 칸 = 평단)
  const q = +t.q || 0, p = +t.p || 0, a = trade ? Math.round(q * p * 10000) / 10000 : +t.a || 0;
  if (trade && (!t.code || q <= 0 || p <= 0)) throw new Error('종목·수량·단가를 확인하세요.');
  if (fix && (!t.code || p <= 0)) throw new Error('종목과 평단을 확인하세요.');
  if (!trade && !fix && a <= 0) throw new Error('금액을 확인하세요.');
  const ccy = t.ccy === 'USD' ? 'USD' : 'KRW';

  const ss = SpreadsheetApp.getActive();
  let added = 0;
  if (ticker && ticker.code) { // 새 종목 등록
    const tk = ss.getSheetByName(SH_TICKERS);
    const codes = tk.getDataRange().getDisplayValues().slice(1).map(r => r[0]);
    if (!codes.includes(ticker.code)) {
      tk.appendRow([ticker.code, ticker.name || ticker.code, ccy, ticker.alias || '']);
      added = fetchOne_(ticker.code, ccy);
    }
  }
  const row = [t.d, t.acct, t.t, t.code || '', t.name || '', trade ? q : 0, trade || fix ? p : 0, ccy,
    ccy === 'USD' ? (+t.fx || '') : 1, a, +t.fee || 0, +t.tax || 0, '폼입력' + (t.memo ? ' ' + t.memo : '')];
  ss.getSheetByName(SH_TRADES).appendRow(row);
  return { ok: true, message: '저장했습니다.' + (ticker && ticker.code ? (added ? ' 시세 ' + added + '일치 받음.' : ' (시세는 다음 갱신 때 붙습니다)') : '') };
}

/**
 * 엑셀 업로드 반영: 화면에서 해석·중복 제거까지 끝낸 행을 한 번에 추가하고,
 * 문자로 들어간 거래의 수수료·환율을 엑셀 값으로 교정 (행 내용 대조 후)
 */
function importRows_(rows, updates, tickers) {
  const ss = SpreadsheetApp.getActive();
  const tr = ss.getSheetByName(SH_TRADES);
  tickers.forEach(t => { if (t && t.code) ensureTicker_(String(t.code), t.name, t.ccy === 'USD' ? 'USD' : 'KRW'); });

  const clean = rows.filter(r => Array.isArray(r) && r.length >= 13 && /^\d{4}-\d{2}-\d{2}$/.test(r[0]) && ACCOUNTS.includes(r[1]) && TYPES.includes(r[2]))
    .map(r => r.slice(0, 13));
  if (clean.length) tr.getRange(tr.getLastRow() + 1, 1, clean.length, 13).setValues(clean);

  let fixed = 0;
  updates.forEach(u => {
    const row = +u.row;
    if (!(row >= 2 && row <= tr.getLastRow())) return;
    const v = tr.getRange(row, 1, 1, 13).getDisplayValues()[0];
    if (v[0] !== u.check.d || v[1] !== u.check.acct || v[2] !== u.check.t || v[3] !== (u.check.code || '')) return; // 행이 바뀌었으면 건드리지 않음
    if (u.fee != null) tr.getRange(row, 11).setValue(+u.fee);
    if (u.fx != null) tr.getRange(row, 9).setValue(+u.fx);
    tr.getRange(row, 13).setValue(v[12] + ' (엑셀 교정)');
    fixed++;
  });
  return { ok: true, message: `엑셀 반영: 추가 ${clean.length}건, 교정 ${fixed}건` };
}

function deleteTrade_(row, check) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SH_TRADES);
  row = +row;
  if (!(row >= 2 && row <= sh.getLastRow())) throw new Error('삭제할 행을 찾지 못했습니다.');
  const v = sh.getRange(row, 1, 1, 6).getDisplayValues()[0];
  // 행번호가 그사이 바뀌었으면 엉뚱한 행을 지우지 않도록 내용 대조
  if (!check || v[0] !== check.d || v[1] !== check.acct || v[2] !== check.t || v[3] !== (check.code || '')) {
    throw new Error('시트 내용이 바뀌었습니다. 새로고침 후 다시 시도하세요.');
  }
  sh.deleteRow(row);
  return { ok: true, message: '삭제했습니다.' };
}

function setAlias_(code, alias) {
  const tk = SpreadsheetApp.getActive().getSheetByName(SH_TICKERS);
  const v = tk.getDataRange().getDisplayValues();
  const i = v.findIndex((r, k) => k > 0 && r[0] === code);
  if (i < 1) throw new Error('종목을 찾지 못했습니다.');
  tk.getRange(i + 1, 4).setValue(String(alias || '').slice(0, 20));
  return { ok: true, message: '별칭을 바꿨습니다.' };
}

function doGet() {
  return ContentService.createTextOutput('자산 대시보드 API입니다. 화면은 GitHub Pages 주소로 여세요.');
}

function getOrCreate_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}
