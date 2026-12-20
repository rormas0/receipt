/* 영수증 품목 검색 — data/receipts.xlsx(또는 직접 연 엑셀)의 '품목내역' 시트를 읽어 필터링합니다. */
'use strict';

const DATA_URL = 'data/receipts.xlsx';
const SHEET_NAME = '품목내역';
const PAGE_SIZE = 500;           // 한 번에 그리는 줄 수 (더 보기로 추가)
const DEBOUNCE_MS = 150;

const COLS = {                   // 머리글 이름 → 내부 키
  '영수증ID': 'id', '날짜': 'date', '시간': 'time', '상호명': 'store', '구매물품': 'name',
  '규격/단위': 'spec', '카테고리': 'cat', '가격(단가)': 'price', '수량': 'qty', '할인액': 'disc',
  '금액': 'amount', '원본파일명': 'file', '검수': 'check', '비고': 'note',
};
const NUM_KEYS = new Set(['price', 'qty', 'disc', 'amount']);
const LS_SAVED = 'receipt2excel.searchData.v1';
const SIMILAR_MIN = 0.6;          // 비슷한 품목으로 볼 최소 점수 (0~1)
const MAX_CHIPS = 14;
const MAX_SIMILAR = 8;

// 첫 단어로 검색하면 나머지 말이 들어간 품목을 '비슷한 품목'으로 보여 줌.
// ^로 시작하는 말은 단어 첫머리에서만 찾음 (예: ^라면 → 라면컵 O, 신라면 X)
const SYNONYMS = [
  ['우유', '라떼', '시유', '연유'],
  ['맥주', '테라캔', '테라병', '카스캔', '카스맥주', '에일', '맥주'],
  ['술', '고량주', '위스키', '데킬라', '막걸리', '듀어스', '사파이어', '엠페라도르', '맥주', '테라캔', '테라병', '카스캔', '카스맥주', '에일'],
  ['라면', '사발면', '볶음면', '탕면', '신라면', '스낵면', '짜파게티', '라면컵', '라면'],
  ['아이스크림', '아이스', '파인트', '하겐다즈', '월드콘', '돼지콘', '거북알', '빠삐코', '돼지바', '누가바', '스크류바', '폴라포', '부라보', '더위사냥'],
  ['커피', '라떼', '콜드브루', '카누', '맥심', '커피믹스', '에스프레소', '바리스타'],
  ['요구르트', '요거트', '액티비아', '요플레', '엔요', '이오', '드링킹'],
  ['음료', '에이드', '아이스티', '파워에이드', '파워오투', '게토레이', '콜라', '사이다', '밀키스', '웰치', '코코팜'],
  ['과자', '빼빼로', '포카칩', '프링글스', '새우깡', '콘칩', '감자', '크래커', '쿠키'],
  ['소시지', '핫도그', '맥스봉', '후랑크', '프랑크', '소세지'],
  ['김', '곱창김', '캔김', '김자반', '김스낵'],
  ['영양제', '오메가', '루테인', '유산균', '비타민', '콜라겐', '레모나', '홍삼', '밀크씨슬'],
  ['화장품', '크림', '세럼', '토너', '클렌징', '폼클렌저', '마스크', '멀티밤', '아이크림'],
];

const CHO = 'ㄱㄲㄴㄷㄸㄹㅁㅂㅃㅅㅆㅇㅈㅉㅊㅋㅌㅍㅎ';
const choseong = (s) => [...s].map((ch) => {
  const c = ch.charCodeAt(0) - 0xac00;
  return c >= 0 && c <= 11171 ? CHO[Math.floor(c / 588)] : ch;
}).join('');
const isChoseong = (t) => /^[ㄱ-ㅎ]+$/.test(t);

// 인터넷 가격 검색 링크 (군마트 가격은 공개 조회가 없어 검색어에 '군마트/PX 가격'을 붙여 찾음)
const WEB_LINKS = [
  { label: '네이버 · 군마트 가격', url: (q) => `https://search.naver.com/search.naver?query=${encodeURIComponent(q + ' 군마트 가격')}` },
  { label: '네이버 블로그 · PX 후기', url: (q) => `https://search.naver.com/search.naver?where=blog&query=${encodeURIComponent(q + ' PX 가격')}` },
  { label: '구글 · 군마트/PX 가격', url: (q) => `https://www.google.com/search?q=${encodeURIComponent(q + ' 군마트 OR PX OR 국군복지단 가격')}` },
  { label: '네이버쇼핑 · 시중 최저가', url: (q) => `https://search.shopping.naver.com/search/all?query=${encodeURIComponent(q)}` },
  { label: '다나와 · 시중 최저가', url: (q) => `https://search.danawa.com/dsearch.php?query=${encodeURIComponent(q)}` },
  { label: '국군복지포털 (와몰, 로그인 필요)', url: () => 'https://www.welfare.mil.kr' },
];

const $ = (s) => document.querySelector(s);
const state = { rows: [], names: [], similarNames: [], similarOnly: false, filtered: [], shown: PAGE_SIZE, sort: 'date', dir: 'desc', expanded: new Set() };

/* ───────── 헬퍼 ───────── */
function h(tag, attrs = {}, ...children) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs)) {
    if (v == null || v === false) continue;
    if (k === 'class') el.className = v;
    else if (k === 'colspan') el.colSpan = v;
    else el.setAttribute(k, v);
  }
  for (const c of children.flat()) if (c != null && c !== false) el.append(c instanceof Node ? c : String(c));
  return el;
}
const fmt = (n) => (n == null || n === '' || Number.isNaN(n) ? '' : Number(n).toLocaleString('ko-KR', { maximumFractionDigits: 2 }));
const norm = (s) => String(s ?? '').replace(/\s+/g, '').toLowerCase();
const pad = (n) => String(n).padStart(2, '0');

function cellValue(v) {
  if (v == null) return null;
  if (v instanceof Date) return v;
  if (typeof v === 'object') {
    if ('result' in v) return v.result ?? null;          // 수식 셀
    if (Array.isArray(v.richText)) return v.richText.map((t) => t.text).join('');
    if ('text' in v) return v.text;                       // 하이퍼링크
    if ('error' in v) return null;
  }
  return v;
}
function toDateStr(v) {
  if (v instanceof Date && !Number.isNaN(v)) return `${v.getUTCFullYear()}-${pad(v.getUTCMonth() + 1)}-${pad(v.getUTCDate())}`;
  if (typeof v === 'number') {                            // 엑셀 날짜 일련번호
    const d = new Date(Math.round((v - 25569) * 86400000));
    return toDateStr(d);
  }
  const m = String(v ?? '').match(/(\d{4})\D?(\d{1,2})\D?(\d{1,2})/);
  return m ? `${m[1]}-${pad(m[2])}-${pad(m[3])}` : '';
}
function toTimeStr(v) {
  if (v instanceof Date) return `${pad(v.getUTCHours())}:${pad(v.getUTCMinutes())}`;
  if (typeof v === 'number' && v < 1) { const m = Math.round(v * 1440); return `${pad(Math.floor(m / 60))}:${pad(m % 60)}`; }
  const m = String(v ?? '').match(/(\d{1,2}):(\d{2})/);
  return m ? `${pad(m[1])}:${m[2]}` : String(v ?? '');
}
function toNum(v) {
  if (typeof v === 'number') return v;
  if (v == null || v === '') return null;
  const n = Number(String(v).replace(/[^\d.\-]/g, ''));
  return Number.isFinite(n) ? n : null;
}

/* ───────── 엑셀 읽기 ───────── */
async function parseWorkbook(buffer) {
  if (!window.ExcelJS) throw new Error('엑셀 라이브러리를 불러오지 못했어요');
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer);
  const ws = wb.getWorksheet(SHEET_NAME) || wb.worksheets[0];
  if (!ws) throw new Error('시트를 찾지 못했어요');

  const colIndex = {};
  ws.getRow(1).eachCell((cell, c) => {
    const key = COLS[String(cellValue(cell.value) ?? '').trim()];
    if (key) colIndex[key] = c;
  });
  if (!colIndex.name) throw new Error("'구매물품' 열을 찾지 못했어요");

  const rows = [];
  ws.eachRow((row, r) => {
    if (r === 1) return;
    const get = (k) => (colIndex[k] ? cellValue(row.getCell(colIndex[k]).value) : null);
    const name = String(get('name') ?? '').trim();
    if (!name) return;
    const price = toNum(get('price')) ?? 0;
    const qty = toNum(get('qty')) ?? 0;
    const disc = toNum(get('disc')) ?? 0;
    let amount = toNum(get('amount'));
    if (amount == null) amount = price * qty - disc;
    rows.push({
      idx: rows.length,
      id: String(get('id') ?? ''), date: toDateStr(get('date')), time: toTimeStr(get('time')),
      store: String(get('store') ?? ''), name, spec: String(get('spec') ?? ''), cat: String(get('cat') ?? ''),
      price, qty, disc, amount, file: String(get('file') ?? ''), note: String(get('note') ?? ''),
      key: norm(name),
      cho: choseong(norm(name)),
    });
  });
  return rows;
}

function setData(rows, label) {
  state.rows = rows;
  state.names = buildNames(rows);
  state.expanded.clear();
  const stores = [...new Set(rows.map((r) => r.store).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'ko'));
  const sel = $('#store');
  const keep = sel.value || new URLSearchParams(location.search).get('store') || '';
  sel.replaceChildren(h('option', { value: '' }, '전체'), ...stores.map((s) => h('option', { value: s }, s)));
  if (stores.includes(keep)) sel.value = keep;
  const status = $('#data-status');
  status.textContent = `${label} · 품목 ${rows.length.toLocaleString('ko-KR')}줄`;
  status.className = 'status-text ok';
  apply();
}

function saveLocal(rows, label) {
  try {
    const slim = rows.map(({ key, cho, ...r }) => r);
    localStorage.setItem(LS_SAVED, JSON.stringify({ label, savedAt: new Date().toISOString(), rows: slim }));
    $('#forget-btn').hidden = false;
  } catch (e) {
    console.warn(e);
    alert('브라우저 저장 공간이 부족해 이 기기에 기억하지 못했어요. 검색은 그대로 할 수 있어요.');
  }
}

function loadLocal() {
  try {
    const saved = JSON.parse(localStorage.getItem(LS_SAVED) || 'null');
    if (!saved || !Array.isArray(saved.rows) || !saved.rows.length) return false;
    const rows = saved.rows.map((r, i) => ({ ...r, idx: i, key: norm(r.name), cho: choseong(norm(r.name)) }));
    const when = saved.savedAt ? saved.savedAt.slice(0, 10) : '';
    setData(rows, `이 기기에 저장된 ${saved.label}${when ? ` (${when})` : ''}`);
    $('#forget-btn').hidden = false;
    return true;
  } catch { return false; }
}

async function loadDefault() {
  if (loadLocal()) return;            // 이 기기에 기억한 파일이 있으면 그것부터
  try {
    const res = await fetch(DATA_URL, { cache: 'no-cache' });
    if (!res.ok) throw new Error(String(res.status));
    setData(await parseWorkbook(await res.arrayBuffer()), DATA_URL);
  } catch (e) {
    console.warn(e);
    const status = $('#data-status');
    status.textContent = '데이터 파일을 불러오지 못했어요. 엑셀 파일을 직접 선택해 주세요';
    status.className = 'status-text err';
    apply();
  }
}

async function loadFile(file) {
  const status = $('#data-status');
  status.textContent = `${file.name} 읽는 중…`;
  status.className = 'status-text';
  try {
    const rows = await parseWorkbook(await file.arrayBuffer());
    setData(rows, file.name);
    if ($('#remember').checked) saveLocal(rows, file.name);
  } catch (e) {
    status.textContent = `파일을 읽지 못했어요: ${e.message}`;
    status.className = 'status-text err';
  }
}

/* ───────── 필터 · 정렬 ───────── */
function readFilters() {
  return {
    q: $('#q').value, cat: $('#cat').value, store: $('#store').value,
    from: $('#from').value, to: $('#to').value,
  };
}
const terms = (q) => q.trim().split(/\s+/).map(norm).filter(Boolean);

function compare(a, b, key) {
  if (NUM_KEYS.has(key)) return a[key] - b[key];
  if (key === 'date') return (a.date + a.time).localeCompare(b.date + b.time) || a.idx - b.idx;
  return a[key].localeCompare(b[key], 'ko') || (a.date + a.time).localeCompare(b.date + b.time);
}

/* ── 비슷한 품목 ── */
function buildNames(rows) {
  const map = new Map();
  for (const r of rows) {
    let n = map.get(r.key);
    if (!n) { n = { key: r.key, cho: r.cho, name: r.name, count: 0, last: r }; map.set(r.key, n); }
    n.count++;
    if ((r.date + r.time) >= (n.last.date + n.last.time)) n.last = r;
  }
  return [...map.values()];
}
const bigrams = (s) => { const a = []; for (let i = 0; i < s.length - 1; i++) a.push(s.slice(i, i + 2)); return a; };
function dice(a, b) {
  const A = bigrams(a), B = bigrams(b);
  if (!A.length || !B.length) return 0;
  const pool = [...B]; let hit = 0;
  for (const x of A) { const i = pool.indexOf(x); if (i >= 0) { hit++; pool.splice(i, 1); } }
  return (2 * hit) / (A.length + B.length);
}
function charOverlap(t, name) {        // 검색어 글자가 품목명에 몇 개 들어 있나 (오타 대응)
  const pool = [...name]; let hit = 0;
  for (const ch of t) { const i = pool.indexOf(ch); if (i >= 0) { hit++; pool.splice(i, 1); } }
  return hit / t.length;
}
function inOrder(t, name) {            // 글자가 순서대로 들어 있나 (예: 바우 → 바나나우유)
  let i = 0;
  for (const ch of name) if (ch === t[i]) i++;
  return i === t.length;
}
function wordHit(w, n) {
  if (!w.startsWith('^')) return n.key.includes(w);
  const head = w.slice(1);
  return n.name.split(/[\s()]+/).some((tok) => tok.toLowerCase().startsWith(head));
}
function synonymHit(t, n) {
  return SYNONYMS.some((g) => g[0] === t && g.slice(1).some((w) => wordHit(w, n)));
}
function termScore(t, n) {
  if (n.key.includes(t) || (isChoseong(t) && n.cho.includes(t))) return 1;
  if (t.length < 2) return 0;
  let s = Math.max(dice(t, n.key), charOverlap(t, n.key) * 0.85);
  if (t.length >= 2 && inOrder(t, n.key)) s = Math.max(s, 0.7);
  if (synonymHit(t, n)) s = Math.max(s, 0.75);   // 같은 종류는 글자 비슷한 것보다 앞에
  return s;
}
const exactMatch = (r, ts) => ts.every((t) => r.key.includes(t) || (isChoseong(t) && r.cho.includes(t)));

function apply() {
  const f = readFilters();
  const ts = terms(f.q);
  const pass = (r) =>
    (!f.cat || r.cat === f.cat) &&
    (!f.store || r.store === f.store) &&
    (!f.from || r.date >= f.from) &&
    (!f.to || r.date <= f.to);

  state.filtered = state.rows.filter((r) => exactMatch(r, ts) && pass(r));
  state.similarOnly = false;
  state.similarNames = [];
  if (ts.length && state.names) {
    const exactKeys = new Set(state.filtered.map((r) => r.key));
    state.similarNames = state.names
      .filter((n) => !exactKeys.has(n.key))
      .map((n) => ({ ...n, score: Math.min(...ts.map((t) => termScore(t, n))) }))
      .filter((n) => n.score >= SIMILAR_MIN)
      .sort((a, b) => b.score - a.score || b.count - a.count);
    if (!state.filtered.length && state.similarNames.length) {   // 정확히 맞는 게 없으면 비슷한 품목을 표에
      const keys = new Set(state.similarNames.map((n) => n.key));
      state.filtered = state.rows.filter((r) => keys.has(r.key) && pass(r));
      state.similarOnly = true;
    }
  }
  sortAndShow(f, ts);
}

function sortAndShow(f, ts) {
  const sign = state.dir === 'asc' ? 1 : -1;
  state.filtered.sort((a, b) => sign * compare(a, b, state.sort));
  state.shown = PAGE_SIZE;
  syncUrl(f);
  render(ts);
}

function syncUrl(f) {
  const p = new URLSearchParams();
  if (f.q.trim()) p.set('q', f.q.trim());
  if (f.cat) p.set('cat', f.cat);
  if (f.store) p.set('store', f.store);
  if (f.from) p.set('from', f.from);
  if (f.to) p.set('to', f.to);
  if (state.sort !== 'date' || state.dir !== 'desc') { p.set('sort', state.sort); p.set('dir', state.dir); }
  const qs = p.toString();
  history.replaceState(null, '', qs ? `?${qs}` : location.pathname);
}

function restoreFromUrl() {
  const p = new URLSearchParams(location.search);
  $('#q').value = p.get('q') || '';
  $('#cat').value = p.get('cat') || '';
  $('#from').value = p.get('from') || '';
  $('#to').value = p.get('to') || '';
  const sort = p.get('sort');
  if (sort && document.querySelector(`th[data-key="${sort}"]`)) state.sort = sort;
  if (p.get('dir') === 'asc' || p.get('dir') === 'desc') state.dir = p.get('dir');
}

/* ───────── 렌더링 ───────── */
// 띄어쓰기를 무시한 일치 위치를 원문 글자 위치로 바꿔 형광펜 표시
function highlight(text, ts) {
  if (!ts.length) return [text];
  const map = [];
  let flat = '';
  for (let i = 0; i < text.length; i++) {
    if (/\s/.test(text[i])) continue;
    flat += text[i].toLowerCase();
    map.push(i);
  }
  const marked = new Array(text.length).fill(false);
  for (const t of ts) {
    let pos = flat.indexOf(t);
    while (pos !== -1) {
      for (let k = pos; k < pos + t.length; k++) {
        const from = map[k], to = k + 1 < pos + t.length ? map[k + 1] : map[k] + 1;
        for (let j = from; j < to; j++) marked[j] = true;  // 중간 공백도 같이 칠함
      }
      pos = flat.indexOf(t, pos + 1);
    }
  }
  const out = [];
  let buf = '', cur = false;
  for (let i = 0; i <= text.length; i++) {
    const m = i < text.length ? marked[i] : !cur;
    if (i === text.length || m !== cur) {
      if (buf) out.push(cur ? h('mark', {}, buf) : buf);
      buf = '';
      cur = m;
    }
    if (i < text.length) buf += text[i];
  }
  return out;
}

function rowNodes(r, ts) {
  const open = state.expanded.has(r.idx);
  const tr = h('tr', { class: `item-row${open ? ' open' : ''}`, 'data-idx': r.idx, tabindex: '0', 'aria-expanded': String(open) },
    h('td', { class: 'sticky' }, r.date),
    h('td', {}, r.store),
    h('td', { class: 'name' }, highlight(r.name, ts)),
    h('td', {}, r.spec),
    h('td', {}, r.cat),
    h('td', { class: 'num' }, fmt(r.price)),
    h('td', { class: 'num' }, fmt(r.qty)),
    h('td', { class: 'num' }, r.disc ? fmt(r.disc) : ''),
    h('td', { class: 'num strong' }, fmt(r.amount)),
  );
  if (!open) return [tr];
  const detail = h('tr', { class: 'detail-row' },
    h('td', { colspan: 9 },
      h('dl', { class: 'detail' },
        h('dt', {}, '영수증ID'), h('dd', {}, r.id || '-'),
        h('dt', {}, '시간'), h('dd', {}, r.time || '-'),
        h('dt', {}, '원본파일명'), h('dd', {}, r.file || '-'),
        h('dt', {}, '비고'), h('dd', {}, r.note || '-'),
        h('dt', {}, '인터넷 가격'), h('dd', {}, webLinks(r.name.replace(/^\((명외|L)\)/, '').trim())),
      )));
  return [tr, detail];
}

function renderSummary(list) {
  const n = list.length;
  if (!state.rows.length) { $('#summary').textContent = ''; $('#price-change').hidden = true; return; }
  if (!n) { $('#summary').textContent = '검색 결과 0건'; $('#price-change').hidden = true; return; }
  const qty = list.reduce((s, r) => s + r.qty, 0);
  const amount = list.reduce((s, r) => s + r.amount, 0);
  const gross = list.reduce((s, r) => s + r.price * r.qty, 0);
  const prices = list.map((r) => r.price);
  const avg = qty ? Math.round(gross / qty) : 0;
  $('#summary').textContent = (state.similarOnly ? '정확히 일치하는 품목이 없어 비슷한 품목을 보여 드려요 · ' : '') +
    `검색 결과 ${fmt(n)}건 · 총 수량 ${fmt(qty)}개 · 총 금액 ${fmt(amount)}원 · 평균 단가 ${fmt(avg)}원 · ` +
    `최저/최고 단가 ${fmt(Math.min(...prices))}원/${fmt(Math.max(...prices))}원`;

  // 결과가 한 품목(같은 이름)뿐이면 처음과 마지막 단가
  const pc = $('#price-change');
  const names = new Set(list.map((r) => r.key));
  if (names.size === 1 && n >= 2) {
    const byDate = list.slice().sort((a, b) => (a.date + a.time).localeCompare(b.date + b.time));
    const first = byDate[0], last = byDate[byDate.length - 1];
    pc.textContent = first.price === last.price
      ? `단가 변화 없음: ${first.date} ~ ${last.date} ${fmt(first.price)}원`
      : `단가 변화: ${first.date} ${fmt(first.price)}원 → ${last.date} ${fmt(last.price)}원`;
    pc.hidden = false;
  } else {
    pc.hidden = true;
  }
}

function chip(n, label) {
  return h('button', { type: 'button', class: 'chip', 'data-name': n.name, title: `${n.name} · 최근 ${n.last.date}` },
    h('span', { class: 'chip-name' }, n.name), h('span', { class: 'chip-price' }, `${fmt(n.last.price)}원`), label ? h('span', { class: 'chip-tag' }, label) : null);
}

function renderChips(ts) {
  const nameBox = $('#name-chips'), simBox = $('#similar-chips');
  const q = $('#q').value.trim();
  // 검색된 품목 이름별로 묶어서 (최근 단가) — 눌러서 그 품목만 보기
  const byName = new Map();
  for (const r of state.filtered) {
    const n = byName.get(r.key) || { name: r.name, count: 0, last: r };
    n.count++;
    if ((r.date + r.time) >= (n.last.date + n.last.time)) n.last = r;
    byName.set(r.key, n);
  }
  const names = [...byName.values()].sort((a, b) => b.count - a.count);
  if (q && names.length > 1 && !state.similarOnly) {
    nameBox.replaceChildren(h('span', { class: 'chips-label' }, `검색된 품목 ${names.length}종 (최근 단가)`),
      ...names.slice(0, MAX_CHIPS).map((n) => chip(n)),
      ...(names.length > MAX_CHIPS ? [h('span', { class: 'chips-more' }, `외 ${names.length - MAX_CHIPS}종`)] : []));
    nameBox.hidden = false;
  } else nameBox.hidden = true;

  const sims = state.similarOnly ? names : state.similarNames;
  if (q && sims.length) {
    simBox.replaceChildren(h('span', { class: 'chips-label' }, state.similarOnly ? '비슷한 품목 (눌러서 보기)' : '비슷한 품목도 있어요'),
      ...sims.slice(0, MAX_SIMILAR).map((n) => chip(n)),
      ...(sims.length > MAX_SIMILAR ? [h('span', { class: 'chips-more' }, `외 ${sims.length - MAX_SIMILAR}종`)] : []));
    simBox.hidden = false;
  } else simBox.hidden = true;
}

function render(ts = terms($('#q').value)) {
  const list = state.filtered;
  const body = $('#result-body');
  body.replaceChildren(...list.slice(0, state.shown).flatMap((r) => rowNodes(r, ts)));
  $('#empty').hidden = !(state.rows.length && list.length === 0);
  const more = $('#more-btn');
  more.hidden = list.length <= state.shown;
  more.textContent = `더 보기 (${fmt(list.length - state.shown)}줄 남음)`;
  document.querySelectorAll('#result-table th').forEach((th) => {
    const on = th.dataset.key === state.sort;
    th.classList.toggle('sorted', on);
    th.setAttribute('aria-sort', on ? (state.dir === 'asc' ? 'ascending' : 'descending') : 'none');
    th.dataset.arrow = on ? (state.dir === 'asc' ? '▲' : '▼') : '';
  });
  renderSummary(list);
  renderChips(ts);
  updateWebMenu();
}

/* ── 인터넷 가격 검색 ── */
function webLinks(q) {
  return h('div', { class: 'web-links' }, WEB_LINKS.map((l) =>
    h('a', { href: l.url(q), target: '_blank', rel: 'noopener noreferrer', class: 'web-link' }, l.label)));
}
function updateWebMenu() {
  const q = $('#q').value.trim();
  const btn = $('#web-btn');
  btn.disabled = !q;
  btn.title = q ? `"${q}" 가격을 인터넷에서 찾아요` : '검색어를 먼저 입력해 주세요';
  const menu = $('#web-menu');
  if (!menu.hidden) menu.replaceChildren(h('p', { class: 'web-title' }, `"${q}" 인터넷 가격 찾기`), webLinks(q),
    h('p', { class: 'hint' }, '군마트 판매가는 공개 조회 사이트가 없어서, 검색어에 "군마트/PX 가격"을 붙여 블로그·후기에서 찾아요. 시중가와 비교하려면 네이버쇼핑·다나와를 눌러 보세요.'));
}

/* ───────── 이벤트 ───────── */
function init() {
  restoreFromUrl();

  let timer = null;
  $('#q').addEventListener('input', () => { clearTimeout(timer); timer = setTimeout(apply, DEBOUNCE_MS); });
  for (const id of ['#cat', '#store', '#from', '#to']) $(id).addEventListener('change', apply);

  $('#reset-btn').addEventListener('click', () => {
    $('#q').value = ''; $('#cat').value = ''; $('#store').value = ''; $('#from').value = ''; $('#to').value = '';
    state.sort = 'date'; state.dir = 'desc';
    apply();
  });

  document.querySelectorAll('#result-table th').forEach((th) => {
    th.tabIndex = 0;
    const toggle = () => {
      const key = th.dataset.key;
      if (state.sort === key) state.dir = state.dir === 'asc' ? 'desc' : 'asc';
      else { state.sort = key; state.dir = key === 'date' || NUM_KEYS.has(key) ? 'desc' : 'asc'; }
      apply();
    };
    th.addEventListener('click', toggle);
    th.addEventListener('keydown', (e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); toggle(); } });
  });

  const body = $('#result-body');
  const toggleRow = (tr) => {
    const idx = Number(tr.dataset.idx);
    if (state.expanded.has(idx)) state.expanded.delete(idx); else state.expanded.add(idx);
    render();
  };
  body.addEventListener('click', (e) => { const tr = e.target.closest('tr.item-row'); if (tr) toggleRow(tr); });

  for (const box of ['#name-chips', '#similar-chips']) {
    $(box).addEventListener('click', (e) => {
      const c = e.target.closest('.chip');
      if (!c) return;
      $('#q').value = c.dataset.name;
      apply();
    });
  }

  const webBtn = $('#web-btn'), menu = $('#web-menu');
  webBtn.addEventListener('click', () => {
    menu.hidden = !menu.hidden;
    webBtn.setAttribute('aria-expanded', String(!menu.hidden));
    updateWebMenu();
  });

  $('#forget-btn').addEventListener('click', () => {
    if (!confirm('이 기기에 저장한 영수증 데이터를 지울까요? (엑셀 원본 파일은 그대로예요)')) return;
    localStorage.removeItem(LS_SAVED);
    $('#forget-btn').hidden = true;
    state.rows = []; state.names = []; state.filtered = [];
    loadDefault();
  });
  body.addEventListener('keydown', (e) => {
    const tr = e.target.closest('tr.item-row');
    if (tr && (e.key === 'Enter' || e.key === ' ')) { e.preventDefault(); toggleRow(tr); }
  });

  $('#more-btn').addEventListener('click', () => { state.shown += PAGE_SIZE; render(); });

  const input = $('#xlsx-input');
  $('#open-btn').addEventListener('click', () => input.click());
  input.addEventListener('change', () => {
    const file = input.files && input.files[0];
    input.value = '';
    if (file) loadFile(file);
  });

  loadDefault();
}

document.addEventListener('DOMContentLoaded', init);
