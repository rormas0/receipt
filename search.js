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

const $ = (s) => document.querySelector(s);
const state = { rows: [], filtered: [], shown: PAGE_SIZE, sort: 'date', dir: 'desc', expanded: new Set() };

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
    });
  });
  return rows;
}

function setData(rows, label) {
  state.rows = rows;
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

async function loadDefault() {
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
    setData(await parseWorkbook(await file.arrayBuffer()), file.name);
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

function apply() {
  const f = readFilters();
  const ts = terms(f.q);
  state.filtered = state.rows.filter((r) =>
    ts.every((t) => r.key.includes(t)) &&
    (!f.cat || r.cat === f.cat) &&
    (!f.store || r.store === f.store) &&
    (!f.from || r.date >= f.from) &&
    (!f.to || r.date <= f.to));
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
  $('#summary').textContent =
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
