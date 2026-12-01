// 도시락 관리 - Google 시트 + Apps Script 서버
//
// 시트 구성 (setup() 실행 시 자동 생성)
//   사람        : 도시락을 먹는 사람 (이름, 색, 먹기 시작한 날, 그만 먹은 날)
//   2026, 2027… : 년도별 시트. 한 줄에 하루. 메뉴, 쉬는 날 설정, 안 먹은 사람이 날짜별로 저장돼요.
// 금액(1끼 가격)은 달마다 바꿀 수 있고, 비밀번호와 Gemini 키는 앱의 ⚙️ 설정에서 바꿔요.
//
// 이 서버는 GitHub 웹 주소와 안드로이드 앱이 보내는 요청(doPost)에 답해요.
//   받는 모양: { action, pin, payload } → 돌려주는 모양: { ok: true, result } 또는 { ok: false, error }

const TZ = 'Asia/Seoul';
const SHEET_PEOPLE = '사람';
const PEOPLE_COLS = ['id', 'name', 'color', 'from', 'to', 'createdAt'];
const PEOPLE_HEAD = ['번호', '이름', '색', '먹기 시작한 날', '그만 먹은 날', '등록한 때'];
const DAY_COLS = ['date', 'menu', 'off', 'note', 'absent', 'absentNames'];
const DAY_HEAD = ['날짜', '메뉴', '쉬는 날 설정(off=도시락 없음, on=공휴일이지만 있음)', '메모', '안 먹은 사람(번호)', '안 먹은 사람(이름)'];
const DEFAULT_PIN = '3579';
const DEFAULT_PRICE = 7500;
const MAX_PEOPLE = 12;
const PALETTE = ['#e8590c', '#1c7ed6', '#2f9e44', '#ae3ec9', '#f08c00', '#0ca678', '#e03131', '#4263eb', '#d6336c', '#5c7cfa', '#868e96', '#74b816'];

// 공휴일 (2026~2028). 인사혁신처 고시·우주항공청 월력요항 기준으로 정리했어요. 틀린 날은 앱에서 날짜를 눌러 직접 고칠 수 있어요.
const HOLIDAYS = {
  '2026-01-01': '신정', '2026-02-16': '설날 연휴', '2026-02-17': '설날', '2026-02-18': '설날 연휴', '2026-03-01': '삼일절', '2026-03-02': '대체공휴일(삼일절)',
  '2026-05-05': '어린이날', '2026-05-24': '부처님오신날', '2026-05-25': '대체공휴일(부처님오신날)', '2026-06-03': '지방선거', '2026-06-06': '현충일',
  '2026-08-15': '광복절', '2026-08-17': '대체공휴일(광복절)', '2026-09-24': '추석 연휴', '2026-09-25': '추석', '2026-09-26': '추석 연휴',
  '2026-10-03': '개천절', '2026-10-05': '대체공휴일(개천절)', '2026-10-09': '한글날', '2026-12-25': '성탄절',
  '2027-01-01': '신정', '2027-02-06': '설날 연휴', '2027-02-07': '설날', '2027-02-08': '설날 연휴', '2027-02-09': '대체공휴일(설날)', '2027-03-01': '삼일절',
  '2027-05-01': '노동절', '2027-05-03': '대체공휴일(노동절)', '2027-05-05': '어린이날', '2027-05-13': '부처님오신날', '2027-06-06': '현충일',
  '2027-07-17': '제헌절', '2027-07-19': '대체공휴일(제헌절)', '2027-08-15': '광복절', '2027-08-16': '대체공휴일(광복절)',
  '2027-09-14': '추석 연휴', '2027-09-15': '추석', '2027-09-16': '추석 연휴', '2027-10-03': '개천절', '2027-10-04': '대체공휴일(개천절)',
  '2027-10-09': '한글날', '2027-10-11': '대체공휴일(한글날)', '2027-12-25': '성탄절', '2027-12-27': '대체공휴일(성탄절)',
  '2028-01-01': '신정', '2028-01-26': '설날 연휴', '2028-01-27': '설날', '2028-01-28': '설날 연휴', '2028-03-01': '삼일절', '2028-04-12': '국회의원 선거',
  '2028-05-01': '노동절', '2028-05-02': '부처님오신날', '2028-05-05': '어린이날', '2028-06-06': '현충일', '2028-07-17': '제헌절', '2028-08-15': '광복절',
  '2028-10-02': '추석 연휴', '2028-10-03': '추석·개천절', '2028-10-04': '추석 연휴', '2028-10-05': '대체공휴일(개천절)', '2028-10-09': '한글날', '2028-12-25': '성탄절',
};
const HOLIDAY_YEARS = [2026, 2027, 2028];
// 표에 없는 해는 날짜가 고정된 공휴일만 쉬는 날로 봐요 (설날·추석·부처님오신날과 대체공휴일은 날짜가 해마다 달라서 직접 지정해 주세요)
const FIXED_HOLIDAYS = { '01-01': '신정', '03-01': '삼일절', '05-05': '어린이날', '06-06': '현충일', '08-15': '광복절', '10-03': '개천절', '10-09': '한글날', '12-25': '성탄절' };

function doGet() {
  return ContentService.createTextOutput('도시락 관리 서버가 켜져 있어요. (이 주소는 앱과 웹 주소가 사용해요. config.js 의 API_URL 에 넣어 주세요.)');
}

function doPost(e) {
  let out;
  try {
    const b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    out = { ok: true, result: api(String(b.action || ''), b.pin == null ? '' : String(b.pin), b.payload == null ? null : b.payload) };
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err).replace(/^(Exception|Error): /, '') };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function api(action, pin, payload) {
  checkPin_(pin);
  const p = payload || {};
  switch (action) {
    case 'check': return { ok: true, pinIsDefault: pin_() === DEFAULT_PIN };
    case 'load': return load_(p.ym);
    case 'addPerson': return withLock_(p.ym, () => addPerson_(p));
    case 'updatePerson': return withLock_(p.ym, () => updatePerson_(p));
    case 'deletePerson': return withLock_(p.ym, () => deletePerson_(p));
    case 'setAbsent': return withLock_(p.ym, () => setAbsent_(p));
    case 'setDay': return withLock_(p.ym, () => setDay_(p));
    case 'saveMenu': return withLock_(p.ym, () => saveMenu_(p));
    case 'analyzeMenu': return analyzeMenu_(p);
    case 'saveMenus': return withLock_(p.ym, () => saveMenus_(p));
    case 'setPrice': return withLock_(p.ym, () => setPrice_(p));
    case 'settings': return settingsView_();
    case 'saveSettings': saveSettings_(p); return settingsView_();
    default: throw new Error('알 수 없는 요청이에요: ' + action);
  }
}

// ---------------------------------------------------------------- 최초 설정
// Apps Script 편집기에서 한 번 실행하세요. 다시 실행해도 데이터는 지워지지 않아요.
function setup() {
  const ss = ss_();
  let sh = ss.getSheetByName(SHEET_PEOPLE);
  if (!sh) sh = ss.insertSheet(SHEET_PEOPLE);
  sh.getRange(1, 1, 1, PEOPLE_HEAD.length).setValues([PEOPLE_HEAD]).setFontWeight('bold');
  sh.setFrozenRows(1);
  sh.getRange(1, 4, sh.getMaxRows(), 2).setNumberFormat('@');
  yearSheet_(Number(todayStr_().slice(0, 4)), true);
  if (!props_().getProperty('PIN')) props_().setProperty('PIN', DEFAULT_PIN);
  Logger.log('설정 완료! 구글 시트 주소: ' + ss.getUrl() + ' / 처음 비밀번호: ' + pin_());
}

function ss_() {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    const id = props_().getProperty('SHEET_ID');
    ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.create('도시락 관리');
    props_().setProperty('SHEET_ID', ss.getId());
  }
  return ss;
}
function props_() { return PropertiesService.getScriptProperties(); }
function pin_() { return props_().getProperty('PIN') || DEFAULT_PIN; }
function todayStr_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function cellDate_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v || '').trim(); }
function isDate_(s) { return /^\d{4}-\d{2}-\d{2}$/.test(s) && !isNaN(new Date(s + 'T00:00:00Z')) && new Date(s + 'T00:00:00Z').toISOString().slice(0, 10) === s; }
function isYm_(s) { return /^\d{4}-(0[1-9]|1[0-2])$/.test(String(s || '')); }
function dowOf_(s) { return new Date(s + 'T00:00:00Z').getUTCDay(); }
function lastDay_(ym) { return new Date(Date.UTC(Number(ym.slice(0, 4)), Number(ym.slice(5, 7)), 0)).getUTCDate(); }
function pad_(n) { return ('0' + n).slice(-2); }

function checkPin_(pin) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('pinFails') || 0);
  if (fails >= 20) throw new Error('LOCKED');
  if (String(pin || '') !== pin_()) {
    cache.put('pinFails', String(fails + 1), 600);
    throw new Error('AUTH');
  }
}

function withLock_(ym, fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { fn(); } finally { lock.releaseLock(); }
  return load_(ym);
}

// ---------------------------------------------------------------- 휴일
function holidayName_(date) {
  const y = Number(date.slice(0, 4));
  if (HOLIDAY_YEARS.indexOf(y) >= 0) return HOLIDAYS[date] || '';
  return FIXED_HOLIDAYS[date.slice(5)] || '';
}

// ---------------------------------------------------------------- 사람
function peopleSheet_() {
  const sh = ss_().getSheetByName(SHEET_PEOPLE);
  if (!sh) throw new Error('먼저 Apps Script에서 setup 함수를 한 번 실행해 주세요.');
  return sh;
}
function readPeople_() {
  const sh = peopleSheet_(), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, PEOPLE_COLS.length).getValues().map((r, i) => ({
    row: i + 2, id: String(r[0] || ''), name: String(r[1] || ''), color: String(r[2] || ''), from: cellDate_(r[3]), to: cellDate_(r[4]), createdAt: Number(r[5]) || 0,
  })).filter(p => p.id).sort((a, b) => a.createdAt - b.createdAt);
}
function cleanName_(v) { return String(v == null ? '' : v).replace(/[<>&"'`\\]/g, '').replace(/\s+/g, ' ').trim().slice(0, 12); }
function cleanColor_(v, used) {
  const c = String(v || '').trim();
  if (/^#[0-9a-fA-F]{6}$/.test(c)) return c.toLowerCase();
  const free = PALETTE.filter(x => used.indexOf(x) < 0);
  return (free.length ? free : PALETTE)[0];
}
function cleanPerson_(p, people, selfId) {
  const name = cleanName_(p.name);
  if (!name) throw new Error('이름을 입력해 주세요.');
  if (people.some(x => x.id !== selfId && x.name.toLowerCase() === name.toLowerCase())) throw new Error('이미 같은 이름이 있어요. 다른 이름으로 해 주세요.');
  const from = String(p.from || '').trim() || todayStr_();
  if (!isDate_(from)) throw new Error('먹기 시작한 날을 날짜로 입력해 주세요.');
  const to = String(p.to || '').trim();
  if (to && !isDate_(to)) throw new Error('그만 먹은 날을 날짜로 입력해 주세요.');
  if (to && to < from) throw new Error('그만 먹은 날이 시작한 날보다 빠를 수 없어요.');
  return { name: name, color: cleanColor_(p.color, people.filter(x => x.id !== selfId).map(x => x.color)), from: from, to: to };
}
function addPerson_(p) {
  const people = readPeople_();
  if (people.length >= MAX_PEOPLE) throw new Error('사람은 ' + MAX_PEOPLE + '명까지 등록할 수 있어요.');
  const c = cleanPerson_(p, people, '');
  const sh = peopleSheet_();
  const row = sh.getLastRow() + 1;
  sh.getRange(row, 1, 1, PEOPLE_COLS.length).setNumberFormats([['General', 'General', 'General', '@', '@', 'General']]).setValues([[Utilities.getUuid(), c.name, c.color, c.from, c.to, Date.now()]]);
}
function updatePerson_(p) {
  const people = readPeople_(), cur = people.find(x => x.id === String(p.id || ''));
  if (!cur) throw new Error('그 사람을 찾을 수 없어요.');
  const c = cleanPerson_(p, people, cur.id);
  peopleSheet_().getRange(cur.row, 2, 1, 4).setValues([[c.name, c.color, c.from, c.to]]);
}
function deletePerson_(p) {
  const cur = readPeople_().find(x => x.id === String(p.id || ''));
  if (!cur) throw new Error('그 사람을 찾을 수 없어요.');
  peopleSheet_().deleteRow(cur.row);
}

// ---------------------------------------------------------------- 날짜별 기록 (년도별 시트)
function yearSheet_(y, create) {
  const ss = ss_(), name = String(y);
  let sh = ss.getSheetByName(name);
  if (!sh && create) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, DAY_HEAD.length).setValues([DAY_HEAD]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange(1, 1, sh.getMaxRows(), 1).setNumberFormat('@');
  }
  return sh || null;
}
function readYear_(y) {
  const sh = yearSheet_(y, false), out = {};
  if (!sh) return out;
  const n = sh.getLastRow() - 1;
  if (n < 1) return out;
  sh.getRange(2, 1, n, DAY_COLS.length).getValues().forEach((r, i) => {
    const date = cellDate_(r[0]);
    if (!isDate_(date)) return;
    out[date] = { row: i + 2, menu: String(r[1] || ''), off: String(r[2] || ''), note: String(r[3] || ''), absent: String(r[4] || '').split(',').map(s => s.trim()).filter(Boolean) };
  });
  return out;
}
function upsertDay_(date, patch) {
  const y = Number(date.slice(0, 4)), sh = yearSheet_(y, true), cur = readYear_(y)[date];
  const base = cur || { menu: '', off: '', note: '', absent: [] };
  const d = { menu: base.menu, off: base.off, note: base.note, absent: base.absent.slice() };
  Object.keys(patch).forEach(k => { d[k] = patch[k]; });
  const names = {};
  readPeople_().forEach(p => { names[p.id] = p.name; });
  const vals = [date, d.menu, d.off, d.note, d.absent.join(','), d.absent.map(id => names[id]).filter(Boolean).join(', ')];
  const row = cur ? cur.row : sh.getLastRow() + 1;
  if (!cur) sh.getRange(row, 1, 1, 1).setNumberFormat('@');
  sh.getRange(row, 1, 1, DAY_COLS.length).setValues([vals]);
}
function needDate_(p) {
  const date = String((p && p.date) || '').trim();
  if (!isDate_(date)) throw new Error('날짜가 올바르지 않아요.');
  return date;
}
function setAbsent_(p) {
  const date = needDate_(p), id = String(p.personId || '');
  if (!readPeople_().some(x => x.id === id)) throw new Error('그 사람을 찾을 수 없어요.');
  const cur = (readYear_(Number(date.slice(0, 4)))[date] || { absent: [] }).absent.filter(x => x !== id);
  if (p.absent) cur.push(id);
  upsertDay_(date, { absent: cur });
}
function setDay_(p) {
  const date = needDate_(p), ov = String(p.override || '');
  if (ov !== '' && ov !== 'off' && ov !== 'on') throw new Error('설정 값이 올바르지 않아요.');
  upsertDay_(date, { off: ov, note: String(p.note == null ? '' : p.note).replace(/[<>]/g, '').trim().slice(0, 40) });
}
function cleanMenu_(v) {
  return String(v == null ? '' : v).replace(/\r/g, '').replace(/[<>]/g, '').split('\n').map(s => s.trim()).filter(Boolean).join('\n').slice(0, 600);
}
function saveMenu_(p) {
  const date = needDate_(p);
  upsertDay_(date, { menu: cleanMenu_(p.menu) });
}
function saveMenus_(p) {
  if (!isYm_(p.ym)) throw new Error('저장할 달이 올바르지 않아요.');
  const items = Array.isArray(p.items) ? p.items : [];
  if (!items.length) throw new Error('저장할 메뉴가 없어요.');
  const last = lastDay_(p.ym), seen = {};
  const list = [];
  items.forEach(it => {
    const day = Number(it && it.day), menu = cleanMenu_(it && it.menu);
    if (!(day >= 1 && day <= last) || !menu || seen[day]) return;
    seen[day] = 1; list.push({ date: p.ym + '-' + pad_(day), menu: menu });
  });
  if (!list.length) throw new Error('저장할 수 있는 메뉴가 없어요.');
  list.forEach(it => upsertDay_(it.date, { menu: it.menu }));
}

// ---------------------------------------------------------------- 금액
function pricesMap_() { try { return JSON.parse(props_().getProperty('PRICES') || '{}') || {}; } catch (e) { return {}; } }
// 그 달에 적용되는 금액: 그 달 또는 그 이전 달 중 가장 최근에 정한 금액. 정한 적이 없으면 7,500원
function priceFor_(ym) {
  const m = pricesMap_();
  const ks = Object.keys(m).filter(k => isYm_(k) && k <= ym).sort();
  return ks.length ? { price: Number(m[ks[ks.length - 1]]), since: ks[ks.length - 1] } : { price: DEFAULT_PRICE, since: '' };
}
function setPrice_(p) {
  if (!isYm_(p.ym)) throw new Error('달이 올바르지 않아요.');
  const price = Math.round(Number(p.price));
  if (!(price >= 100 && price <= 100000)) throw new Error('금액은 100원에서 100,000원 사이로 입력해 주세요.');
  const m = pricesMap_(); m[p.ym] = price;
  props_().setProperty('PRICES', JSON.stringify(m));
}

// ---------------------------------------------------------------- 읽기 (한 달치)
function curYm_() { return todayStr_().slice(0, 7); }
function load_(ymIn) {
  const ym = isYm_(ymIn) ? String(ymIn) : curYm_();
  const today = todayStr_(), y = Number(ym.slice(0, 4)), last = lastDay_(ym);
  const people = readPeople_(), recs = readYear_(y);
  const first = ym + '-01', end = ym + '-' + pad_(last);
  const monthPeople = people.filter(p => p.from <= end && (!p.to || p.to >= first));
  const pr = priceFor_(ym);
  const counts = {}; monthPeople.forEach(p => { counts[p.id] = 0; });
  const days = [];
  for (let d = 1; d <= last; d++) {
    const date = ym + '-' + pad_(d), dow = dowOf_(date), r = recs[date] || { menu: '', off: '', note: '', absent: [] };
    const hol = holidayName_(date);
    let off = false, reason = '';
    if (dow === 0 || dow === 6) { off = true; reason = '주말'; }
    else if (hol && r.off !== 'on') { off = true; reason = hol; }
    if (r.off === 'off') { off = true; reason = r.note || '도시락 없음'; }
    const active = monthPeople.filter(p => p.from <= date && (!p.to || p.to >= date)).map(p => p.id);
    const absent = off ? [] : r.absent.filter(id => active.indexOf(id) >= 0);
    const eaters = off ? [] : active.filter(id => absent.indexOf(id) < 0);
    eaters.forEach(id => { counts[id]++; });
    days.push({ date: date, d: d, dow: dow, off: off, reason: reason, holiday: hol, override: r.off, note: r.note, menu: r.menu, active: off ? [] : active, absent: absent, eaters: eaters });
  }
  const rows = monthPeople.map(p => ({ id: p.id, name: p.name, color: p.color, count: counts[p.id], amount: counts[p.id] * pr.price }));
  const totalCount = rows.reduce((a, r) => a + r.count, 0);
  return {
    today: today, ym: ym, price: pr.price, priceSince: pr.since,
    people: monthPeople, allPeople: people,
    days: days,
    summary: { rows: rows, totalCount: totalCount, total: totalCount * pr.price },
    holidayKnown: HOLIDAY_YEARS.indexOf(y) >= 0,
    pinIsDefault: pin_() === DEFAULT_PIN, hasKey: !!props_().getProperty('GEMINI_KEY'),
  };
}

// ---------------------------------------------------------------- 설정 / AI
function settingsView_() {
  const key = props_().getProperty('GEMINI_KEY') || '';
  return { pinIsDefault: pin_() === DEFAULT_PIN, keyMasked: key ? key.slice(0, 4) + '••••' + key.slice(-4) : '', hasKey: !!key };
}
function saveSettings_(p) {
  p = p || {};
  if (p.pin != null) {
    const pin = String(p.pin).trim();
    if (pin.length < 4) throw new Error('비밀번호는 4글자 이상으로 정해 주세요.');
    if (pin === DEFAULT_PIN) throw new Error('처음 비밀번호와 다른 값으로 정해 주세요.');
    props_().setProperty('PIN', pin);
  }
  if (p.clearKey) {
    props_().deleteProperty('GEMINI_KEY');
  } else if (p.key) {
    const key = String(p.key).trim();
    // 예전 키는 AIza…, 새 키는 AQ.… 로 시작해요
    if (!/^[A-Za-z0-9._-]{30,200}$/.test(key)) throw new Error('Gemini API 키 형식이 아니에요. AI Studio에서 "키 복사"로 키 전체를 복사해 주세요.');
    const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=1', { headers: { 'x-goog-api-key': key }, muteHttpExceptions: true });
    const code = res.getResponseCode();
    if (code === 400 || code === 401 || code === 403) throw new Error('이 Gemini 키는 사용할 수 없어요. 키를 다시 복사해서 넣어 주세요.');
    props_().setProperty('GEMINI_KEY', key);
  }
}

const MENU_PROMPT = '이 자료는 도시락 업체가 보내 준 한 달치 메뉴판(식단표)입니다. 날짜별 메뉴를 뽑아 주세요.\n' +
  '규칙:\n' +
  '- year, month: 표에 적힌 연도와 월입니다(예: 2026년 12월이면 year 2026, month 12). 표나 파일 이름 어디에도 알 수 없으면 null로 두세요. 절대 추측하지 마세요.\n' +
  '- days: 메뉴가 있는 날만 넣습니다. day는 1~31 정수, menu는 그날 도시락 메뉴입니다.\n' +
  '- menu는 음식 이름을 쉼표로 이어서 한 줄로 씁니다. 반찬이 줄로 나뉘어 있어도 쉼표로 이어 주세요.\n' +
  '- 알레르기 번호(예: (1.2.5)), 칼로리, 영양 정보, 원산지는 빼고 음식 이름만 쓰세요.\n' +
  '- 휴일·주말 표시만 있는 날은 넣지 마세요.\n' +
  '설명 없이 JSON만 답하세요.';
const MENU_SCHEMA = {
  type: 'OBJECT',
  properties: {
    year: { type: 'INTEGER', nullable: true },
    month: { type: 'INTEGER', nullable: true },
    days: { type: 'ARRAY', items: { type: 'OBJECT', properties: { day: { type: 'INTEGER' }, menu: { type: 'STRING' } }, required: ['day', 'menu'] } },
  },
  required: ['days'],
};
function modelList_() {
  const m = props_().getProperty('GEMINI_MODEL');
  // 모델 이름은 자주 바뀌고 무료 한도도 모델마다 달라서, 안 되면 다음 모델로 넘어가요
  return (m ? [m] : []).concat(['gemini-flash-lite-latest', 'gemini-2.5-flash', 'gemini-flash-latest']);
}
function gemini_(parts) {
  const key = props_().getProperty('GEMINI_KEY');
  const body = { contents: [{ parts: parts }], generationConfig: { temperature: 0, responseMimeType: 'application/json', responseSchema: MENU_SCHEMA } };
  let last = '';
  const models = modelList_();
  for (let i = 0; i < models.length; i++) {
    const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + models[i] + ':generateContent',
      { method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key }, payload: JSON.stringify(body), muteHttpExceptions: true });
    const code = res.getResponseCode(), text = res.getContentText();
    if (code === 200) {
      let j = null; try { j = JSON.parse(text); } catch (e) { }
      const t = j && j.candidates && j.candidates[0] && j.candidates[0].content && j.candidates[0].content.parts && j.candidates[0].content.parts.map(x => x.text || '').join('');
      if (t) { try { return JSON.parse(t); } catch (e) { } }
      last = 'EMPTY'; continue;
    }
    last = String(code);
    if (code === 401 || code === 403) throw new Error('KEY');
    if (code === 400 && /API key|API_KEY/i.test(text)) throw new Error('KEY');
    // 404(모델 없음), 429(한도), 5xx(서버 바쁨)은 다음 모델로 넘어가요
  }
  throw new Error('AI_' + last);
}

// 메뉴판 분석: 저장하지 않고 분석 결과만 돌려줘요. 앱이 보여 주고 사용자가 확인한 뒤 saveMenus 로 저장해요.
function analyzeMenu_(b) {
  if (!props_().getProperty('GEMINI_KEY')) throw new Error('메뉴판 분석을 쓰려면 Gemini 키가 필요해요. 앱의 ⚙️ 설정에서 키를 넣어 주세요.');
  if (b.kind !== 'image' && b.kind !== 'text') throw new Error('엑셀이나 이미지 파일만 올릴 수 있어요.');
  const parts = [{ text: MENU_PROMPT }];
  if (b.kind === 'image') {
    const data = String(b.data || '');
    if (!data) throw new Error('이미지를 읽지 못했어요. 다시 올려 주세요.');
    if (data.length > 6000000) throw new Error('파일이 너무 커요. 더 작은 파일을 올려 주세요.');
    parts.push({ inline_data: { mime_type: /^image\/(jpeg|png|webp)$/.test(b.mime) ? b.mime : 'image/jpeg', data: data } });
  } else {
    const text = String(b.text || '').slice(0, 60000);
    if (!text.trim()) throw new Error('파일 안에서 내용을 찾지 못했어요. 다른 파일을 올려 주세요.');
    parts.push({ text: '파일 이름: ' + String(b.fileName || '') + '\n--- 표 내용(탭으로 구분) ---\n' + text });
  }
  if (b.fileName) parts.push({ text: '파일 이름: ' + String(b.fileName).slice(0, 100) });
  let res;
  try { res = gemini_(parts); }
  catch (e) {
    const m = String((e && e.message) || e);
    if (m === 'KEY') throw new Error('Gemini 키가 맞지 않아요. ⚙️ 설정에서 키를 다시 확인해 주세요.');
    if (m === 'AI_429') throw new Error('분석 요청이 많아요. 잠시 후에 다시 올려 주세요. (무료 키는 하루 사용량이 있어요)');
    throw new Error('메뉴판을 분석하지 못했어요. 잠시 후 다시 해 보거나 더 선명한 파일을 올려 주세요.');
  }
  const year = res.year == null ? null : Number(res.year), month = res.month == null ? null : Number(res.month);
  const found = (year >= 2000 && year <= 2100 && month >= 1 && month <= 12) ? year + '-' + pad_(month) : '';
  const target = isYm_(b.ym) ? String(b.ym) : curYm_();
  const ym = found || target;
  const last = lastDay_(ym), seen = {}, items = [];
  (res.days || []).forEach(d => {
    const day = Number(d.day), menu = cleanMenu_(d.menu);
    if (!(day >= 1 && day <= last) || !menu || seen[day]) return;
    seen[day] = 1; items.push({ day: day, date: ym + '-' + pad_(day), dow: dowOf_(ym + '-' + pad_(day)), menu: menu });
  });
  items.sort((a, c) => a.day - c.day);
  if (!items.length) throw new Error('메뉴판에서 날짜별 메뉴를 찾지 못했어요. 다른 파일을 올려 주세요.');
  return { detected: found, ym: ym, items: items };
}
