/* 영수증 → 엑셀 변환기
 * 정적 사이트(GitHub Pages)용. 서버 없이 브라우저에서 Claude API를 직접 호출합니다.
 * API 키는 사용자가 입력한 값을 localStorage에만 저장합니다. 코드에 키를 넣지 마세요.
 */
'use strict';

/* ───────── 설정 ───────── */
const MODEL = 'claude-sonnet-5-5';
const API_URL = 'https://api.anthropic.com/v1/messages';
const API_VERSION = '2023-06-01';
const MAX_TOKENS = 8192;

const MAX_FILES = 100;        // 첨부 한도 (PDF 페이지 포함)
const MAX_SIDE = 1600;        // 전송용 이미지 긴 변 최대 px
const JPEG_QUALITY = 0.8;
const THUMB_SIDE = 160;       // 썸네일 긴 변 px
const CONCURRENCY = 3;        // 동시 API 호출 수
const MAX_RETRIES = 3;        // 429/5xx 재시도 횟수

const LS_KEY = 'receipt2excel.apiKey';
const LS_DATA = 'receipt2excel.data.v1';

const PDFJS_WORKER = 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js';

const CATEGORIES = ['식비', '생활용품', '의류', '교통', '의료', '문화/여가', '기타'];
const RECEIPT_FIELDS = ['date', 'time', 'store', 'total'];

const PROMPT = `이 이미지는 영수증 사진(또는 PDF 한 페이지)입니다. 영수증을 읽고 아래 형식의 JSON만 출력하세요.
설명 문장이나 마크다운 코드블록 없이 JSON 객체 하나만 출력합니다.

{
  "date": "YYYY-MM-DD",
  "time": "HH:MM 또는 빈 문자열",
  "store": "상호명",
  "total": 영수증 최종 결제금액(숫자),
  "uncertain": ["확실하지 않은 영수증 공통 필드명들 (date, time, store, total 중)"],
  "items": [
    {
      "name": "영수증에 적힌 품목명 그대로",
      "spec": "500ml, 1kg 등 규격, 없으면 빈 문자열",
      "category": "식비|생활용품|의류|교통|의료|문화/여가|기타 중 하나",
      "price": 단가(숫자),
      "qty": 수량(숫자),
      "discount": 품목 할인액(숫자, 없으면 0),
      "uncertain": ["확실하지 않은 필드명들 (name, spec, category, price, qty, discount 중)"],
      "note": "읽기 어려웠던 부분 설명, 없으면 빈 문자열"
    }
  ]
}

규칙:
- 금액은 원, 쉼표 없이 숫자만 (예: 12500)
- price는 단가입니다. 영수증에 줄 금액만 있고 수량이 2 이상이면 줄 금액 ÷ 수량
- 특정 품목에 붙은 할인(행사할인 등)은 그 품목의 discount에 양수로 넣기
- 쿠폰, 포인트 사용 등 영수증 전체 할인은 name을 "전체할인"으로 한 품목으로 넣고 price를 음수로, qty는 1, discount는 0
- 포인트 적립, 부가세, 과세/면세 물품가액, 받은 돈, 거스름돈 같은 줄은 품목에 넣지 않기
- total은 실제로 결제한 최종 금액
- 영수증에 없는 정보는 지어내지 말고 빈 값으로 (문자열은 "", 숫자는 null)
- 흐리거나 잘린 값은 최선으로 추정하고 uncertain에 필드명을 기록, note에 이유 설명
- 영수증이 아닌 이미지면 {"error": "not_receipt"}만 출력`;

/* ───────── 상태 ───────── */
const state = {
  attachments: [],   // { id, key, fileKey, file, page, name, thumb, status, error }
  receipts: [],      // 저장됨: { key, fileName, order, date, time, store, total, uncertain[], note, items[] }
  failures: [],      // 저장됨: { key, fileName, reason }
  running: false,
  controller: null,
};

let uidSeq = 0;
const uid = () => `${Date.now().toString(36)}${(uidSeq++).toString(36)}`;

/* ───────── DOM 헬퍼 ───────── */
const $ = (sel) => document.querySelector(sel);

function h(tag, attrs = {}, ...children) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs)) {
    if (v == null || v === false) continue;
    if (k === 'class') el.className = v;
    else if (k === 'dataset') Object.assign(el.dataset, v);
    else if (k === 'value') el.value = v;
    else if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
    else el.setAttribute(k, v === true ? '' : v);
  }
  for (const c of children.flat()) {
    if (c == null || c === false) continue;
    el.append(c instanceof Node ? c : document.createTextNode(String(c)));
  }
  return el;
}

let toastTimer = null;
function toast(msg, ms = 3500) {
  const t = $('#toast');
  t.textContent = msg;
  t.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { t.hidden = true; }, ms);
}

/* ───────── 숫자·날짜 정리 ───────── */
function toNum(v, fallback = 0) {
  if (typeof v === 'number') return Number.isFinite(v) ? v : fallback;
  if (v == null) return fallback;
  const s = String(v).replace(/[^\d.\-]/g, '');
  if (s === '' || s === '-' || s === '.') return fallback;
  const n = Number(s);
  return Number.isFinite(n) ? n : fallback;
}

function fmt(n) {
  if (n == null || n === '') return '';
  return Number(n).toLocaleString('ko-KR', { maximumFractionDigits: 3 });
}

function str(v) { return v == null ? '' : String(v).trim(); }
function arr(v) { return Array.isArray(v) ? v.map(String) : []; }

function normDate(v) {
  const s = str(v);
  let m = s.match(/^(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
  if (!m) {
    const m2 = s.match(/^(\d{2})\D+(\d{1,2})\D+(\d{1,2})/);
    if (m2) m = [null, `20${m2[1]}`, m2[2], m2[3]];
  }
  if (!m) {
    const m3 = s.match(/^(\d{4})(\d{2})(\d{2})$/);
    if (m3) m = m3;
  }
  if (!m) return '';
  const y = +m[1], mo = +m[2], d = +m[3];
  if (mo < 1 || mo > 12 || d < 1 || d > 31) return '';
  return `${y}-${String(mo).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
}

function normTime(v) {
  const m = str(v).match(/(\d{1,2})\s*[:시]\s*(\d{2})/);
  if (!m) return '';
  const hh = +m[1], mm = +m[2];
  if (hh > 23 || mm > 59) return '';
  return `${String(hh).padStart(2, '0')}:${String(mm).padStart(2, '0')}`;
}

const itemAmount = (it) => toNum(it.price) * toNum(it.qty) - toNum(it.discount);
const receiptSum = (r) => r.items.reduce((s, it) => s + itemAmount(it), 0);
const receiptDiff = (r) => toNum(r.total, 0) - receiptSum(r);
const isMismatch = (r) => Math.abs(receiptDiff(r)) > 0.0001;

/* ───────── 저장 ───────── */
function save() {
  try {
    localStorage.setItem(LS_DATA, JSON.stringify({ receipts: state.receipts, failures: state.failures }));
  } catch (e) {
    toast('브라우저 저장 공간이 부족해 결과를 저장하지 못했어요. 엑셀로 먼저 받아두세요.');
  }
}

function load() {
  try {
    const data = JSON.parse(localStorage.getItem(LS_DATA) || 'null');
    if (data) {
      state.receipts = Array.isArray(data.receipts) ? data.receipts : [];
      state.failures = Array.isArray(data.failures) ? data.failures : [];
    }
  } catch { /* 손상된 데이터는 무시 */ }
}

const getKey = () => localStorage.getItem(LS_KEY) || '';

/* ───────── API 키 UI ───────── */
function initKeyUI() {
  const input = $('#api-key');
  const status = $('#key-status');
  const showStatus = (msg, cls = '') => { status.textContent = msg; status.className = `status-text ${cls}`; };

  input.value = getKey();
  showStatus(getKey() ? '저장된 키가 있어요' : '키를 입력하고 저장해 주세요', getKey() ? 'ok' : '');

  $('#toggle-key').addEventListener('click', (e) => {
    const hidden = input.type === 'password';
    input.type = hidden ? 'text' : 'password';
    e.currentTarget.textContent = hidden ? '숨기기' : '보기';
  });

  $('#save-key').addEventListener('click', () => {
    const v = input.value.trim();
    if (!v) { showStatus('키를 입력해 주세요', 'err'); return; }
    localStorage.setItem(LS_KEY, v);
    input.value = v;
    input.type = 'password';
    $('#toggle-key').textContent = '보기';
    showStatus(v.startsWith('sk-ant-') ? '저장했어요' : '저장했어요 (sk-ant-로 시작하는지 확인해 주세요)', 'ok');
    updateButtons();
  });

  $('#delete-key').addEventListener('click', () => {
    localStorage.removeItem(LS_KEY);
    input.value = '';
    showStatus('키를 삭제했어요');
    updateButtons();
  });
}

/* ───────── 이미지 · PDF 처리 ───────── */
async function decodeImage(file) {
  if ('createImageBitmap' in window) {
    try {
      const bmp = await createImageBitmap(file, { imageOrientation: 'from-image' });
      return { source: bmp, w: bmp.width, h: bmp.height, cleanup: () => bmp.close && bmp.close() };
    } catch { /* 아래 방식으로 재시도 */ }
  }
  const url = URL.createObjectURL(file);
  try {
    const img = await new Promise((resolve, reject) => {
      const im = new Image();
      im.onload = () => resolve(im);
      im.onerror = () => reject(new Error('decode'));
      im.src = url;
    });
    return { source: img, w: img.naturalWidth, h: img.naturalHeight, cleanup: () => URL.revokeObjectURL(url) };
  } catch (e) {
    URL.revokeObjectURL(url);
    throw new Error('이미지를 열 수 없어요 (HEIC 등은 JPG로 바꿔서 첨부해 주세요)');
  }
}

function makeCanvas(w, h) {
  const c = document.createElement('canvas');
  c.width = Math.max(1, Math.round(w));
  c.height = Math.max(1, Math.round(h));
  const ctx = c.getContext('2d');
  ctx.fillStyle = '#fff';
  ctx.fillRect(0, 0, c.width, c.height);
  return [c, ctx];
}

async function imageToCanvas(file, maxSide) {
  const d = await decodeImage(file);
  try {
    const scale = Math.min(1, maxSide / Math.max(d.w, d.h));
    const [c, ctx] = makeCanvas(d.w * scale, d.h * scale);
    ctx.imageSmoothingQuality = 'high';
    ctx.drawImage(d.source, 0, 0, c.width, c.height);
    return c;
  } finally {
    d.cleanup();
  }
}

const pdfCache = new Map(); // fileKey -> Promise<PDFDocumentProxy>

function loadPdf(file, fileKey) {
  if (!pdfCache.has(fileKey)) {
    const p = (async () => {
      if (!window.pdfjsLib) throw new Error('PDF 라이브러리를 불러오지 못했어요');
      const data = new Uint8Array(await file.arrayBuffer());
      return window.pdfjsLib.getDocument({ data }).promise;
    })();
    p.catch(() => pdfCache.delete(fileKey));
    pdfCache.set(fileKey, p);
  }
  return pdfCache.get(fileKey);
}

async function pdfPageToCanvas(a, maxSide) {
  const pdf = await loadPdf(a.file, a.fileKey);
  const page = await pdf.getPage(a.page);
  try {
    const base = page.getViewport({ scale: 1 });
    const scale = maxSide / Math.max(base.width, base.height);
    const vp = page.getViewport({ scale });
    const [c, ctx] = makeCanvas(vp.width, vp.height);
    await page.render({ canvasContext: ctx, viewport: vp }).promise;
    return c;
  } finally {
    page.cleanup();
  }
}

const attachmentToCanvas = (a, maxSide) =>
  a.page ? pdfPageToCanvas(a, maxSide) : imageToCanvas(a.file, maxSide);

function releaseCanvas(c) { c.width = 0; c.height = 0; }

function canvasToBase64(c) {
  return new Promise((resolve, reject) => {
    c.toBlob((blob) => {
      if (!blob) { reject(new Error('이미지 변환에 실패했어요')); return; }
      const r = new FileReader();
      r.onload = () => resolve(String(r.result).split(',')[1]);
      r.onerror = () => reject(r.error);
      r.readAsDataURL(blob);
    }, 'image/jpeg', JPEG_QUALITY);
  });
}

/* 썸네일은 한 번에 2개씩 천천히 만들어 메모리를 아낍니다 */
const thumbQueue = [];
let thumbWorkers = 0;
function queueThumb(a) {
  thumbQueue.push(a);
  while (thumbWorkers < 2 && thumbQueue.length) {
    thumbWorkers++;
    (async () => {
      while (thumbQueue.length) {
        const item = thumbQueue.shift();
        if (!state.attachments.includes(item)) continue;
        try {
          const c = await attachmentToCanvas(item, THUMB_SIDE);
          item.thumb = c.toDataURL('image/jpeg', 0.6);
          releaseCanvas(c);
        } catch {
          item.thumb = null;
        }
        renderThumb(item);
      }
      thumbWorkers--;
    })();
  }
}

/* ───────── 첨부 ───────── */
const isPdfFile = (f) => f.type === 'application/pdf' || /\.pdf$/i.test(f.name);
const isImageFile = (f) => (f.type || '').startsWith('image/') || /\.(jpe?g|png|gif|webp|bmp|heic|heif|avif)$/i.test(f.name);

function statusFromStore(key) {
  if (state.receipts.some((r) => r.key === key)) return { status: 'done', error: '' };
  const f = state.failures.find((x) => x.key === key);
  if (f) return { status: 'error', error: f.reason };
  return { status: 'pending', error: '' };
}

function newAttachment(file, fileKey, page, pageCount) {
  const key = page ? `${fileKey}#p${page}` : fileKey;
  const name = page && pageCount > 1 ? `${file.name} (${page}쪽)` : file.name;
  return { id: uid(), key, fileKey, file, page, name, thumb: null, ...statusFromStore(key) };
}

async function addFiles(fileList) {
  const files = Array.from(fileList || []);
  if (!files.length) return;
  let excluded = 0, dup = 0, unsupported = 0, broken = 0;
  const added = [];

  for (const file of files) {
    const fileKey = `${file.name}|${file.size}`;
    if (state.attachments.some((a) => a.fileKey === fileKey)) { dup++; continue; }
    const remaining = MAX_FILES - state.attachments.length;

    if (isPdfFile(file)) {
      if (remaining <= 0) { excluded++; continue; }
      let pdf;
      try {
        pdf = await loadPdf(file, fileKey);
      } catch {
        broken++;
        continue;
      }
      const n = pdf.numPages;
      const take = Math.min(n, remaining);
      excluded += n - take;
      for (let p = 1; p <= take; p++) {
        const a = newAttachment(file, fileKey, p, n);
        state.attachments.push(a);
        added.push(a);
      }
    } else if (isImageFile(file)) {
      if (remaining <= 0) { excluded++; continue; }
      const a = newAttachment(file, fileKey, null, 1);
      state.attachments.push(a);
      added.push(a);
    } else {
      unsupported++;
    }
  }

  const msgs = [];
  if (excluded) msgs.push(`최대 ${MAX_FILES}장까지 첨부할 수 있어요 (${excluded}장 제외됨)`);
  if (dup) msgs.push(`이미 첨부한 파일 ${dup}개는 중복이라 제외했어요`);
  if (unsupported) msgs.push(`이미지·PDF가 아닌 파일 ${unsupported}개는 제외했어요`);
  if (broken) msgs.push(`열 수 없는 PDF ${broken}개는 제외했어요`);
  const notice = $('#attach-notice');
  notice.textContent = msgs.join(' · ');
  notice.hidden = msgs.length === 0;

  renderAttachments();
  added.forEach(queueThumb);
}

function removeAttachment(id) {
  const idx = state.attachments.findIndex((a) => a.id === id);
  if (idx < 0) return;
  const [a] = state.attachments.splice(idx, 1);
  // 해당 첨부의 인식 결과도 함께 지움
  state.receipts = state.receipts.filter((r) => r.key !== a.key);
  state.failures = state.failures.filter((f) => f.key !== a.key);
  if (a.page && !state.attachments.some((x) => x.fileKey === a.fileKey)) {
    const p = pdfCache.get(a.fileKey);
    pdfCache.delete(a.fileKey);
    p && p.then((doc) => doc.destroy()).catch(() => {});
  }
  save();
  renderAttachments();
  renderResults();
}

function clearAttachments() {
  if (!state.attachments.length) return;
  if (!confirm('첨부한 영수증과 그 인식 결과를 모두 지울까요?')) return;
  const keys = new Set(state.attachments.map((a) => a.key));
  state.receipts = state.receipts.filter((r) => !keys.has(r.key));
  state.failures = state.failures.filter((f) => !keys.has(f.key));
  state.attachments = [];
  thumbQueue.length = 0;
  for (const p of pdfCache.values()) p.then((d) => d.destroy()).catch(() => {});
  pdfCache.clear();
  $('#attach-notice').hidden = true;
  save();
  renderAttachments();
  renderResults();
}

/* ───────── 첨부 렌더링 ───────── */
const STATUS_LABEL = { pending: '대기', working: '처리 중', done: '완료 ✓', error: '실패 ✗' };

function thumbNode(a) {
  const img = a.thumb
    ? h('img', { class: 'thumb-img', src: a.thumb, alt: '' })
    : h('div', { class: 'thumb-ph' }, a.page ? 'PDF' : '이미지');
  return h('li', { class: `thumb s-${a.status}`, dataset: { id: a.id }, title: a.error ? `${a.name}\n${a.error}` : a.name },
    img,
    h('button', {
      type: 'button', class: 'thumb-x', 'aria-label': `${a.name} 삭제`, disabled: state.running,
      onclick: () => removeAttachment(a.id),
    }, '×'),
    h('div', { class: 'thumb-name' }, a.name),
    h('div', { class: 'thumb-status' }, STATUS_LABEL[a.status]),
  );
}

function renderThumb(a) {
  const old = document.querySelector(`.thumb[data-id="${a.id}"]`);
  if (old) old.replaceWith(thumbNode(a));
}

function renderAttachments() {
  const grid = $('#thumb-grid');
  grid.replaceChildren(...state.attachments.map(thumbNode));
  $('#attach-count').textContent = `첨부 ${state.attachments.length} / ${MAX_FILES}장`;
  updateButtons();
}

function setStatus(a, status, error = '') {
  a.status = status;
  a.error = error;
  renderThumb(a);
}

function updateButtons() {
  const hasKey = !!getKey();
  const n = state.attachments.length;
  const pending = state.attachments.filter((a) => a.status === 'pending').length;
  $('#convert-btn').disabled = state.running || !hasKey || n === 0;
  $('#clear-btn').disabled = state.running || n === 0;
  $('#attach-btn').disabled = false;
  $('#retry-btn').disabled = state.running || !hasKey || !state.attachments.some((a) => a.status === 'error');
  $('#download-btn').disabled = state.receipts.length === 0 && state.failures.length === 0;
  $('#reset-btn').disabled = state.running || (state.receipts.length === 0 && state.failures.length === 0);

  let hint = '';
  if (!hasKey) hint = 'API 키를 먼저 저장해 주세요.';
  else if (n === 0) hint = '영수증을 첨부해 주세요.';
  else if (!state.running) hint = pending ? `대기 중인 ${pending}장을 인식해요.` : '새로 인식할 영수증이 없어요. 결과를 확인하고 다운로드하세요.';
  $('#convert-hint').textContent = hint;
}

/* ───────── Claude API ───────── */
function sleep(ms, signal) {
  return new Promise((resolve, reject) => {
    if (signal && signal.aborted) { reject(new DOMException('Aborted', 'AbortError')); return; }
    const t = setTimeout(resolve, ms);
    signal && signal.addEventListener('abort', () => { clearTimeout(t); reject(new DOMException('Aborted', 'AbortError')); }, { once: true });
  });
}

const backoff = (attempt) => 2000 * 2 ** attempt + Math.random() * 1000; // 약 2s, 4s, 8s

function httpErrorMessage(status, msg) {
  if (status === 401) return 'API 키가 올바르지 않아요 (401)';
  if (status === 403) return 'API 키에 권한이 없어요 (403)';
  if (status === 404) return `모델(${MODEL})을 찾을 수 없어요 (404)`;
  if (status === 413) return '이미지가 너무 커요 (413)';
  if (status === 429) return '요청이 너무 많아요. 잠시 후 다시 시도해 주세요 (429)';
  if (status >= 500) return `Anthropic 서버 오류 (${status})`;
  return `API 오류 (${status})${msg ? `: ${msg}` : ''}`;
}

async function callClaude(base64, signal) {
  const body = JSON.stringify({
    model: MODEL,
    max_tokens: MAX_TOKENS,
    messages: [{
      role: 'user',
      content: [
        { type: 'image', source: { type: 'base64', media_type: 'image/jpeg', data: base64 } },
        { type: 'text', text: PROMPT },
      ],
    }],
  });

  for (let attempt = 0; ; attempt++) {
    let res;
    try {
      res = await fetch(API_URL, {
        method: 'POST',
        headers: {
          'content-type': 'application/json',
          'x-api-key': getKey(),
          'anthropic-version': API_VERSION,
          'anthropic-dangerous-direct-browser-access': 'true',
        },
        body,
        signal,
      });
    } catch (e) {
      if (e.name === 'AbortError') throw e;
      if (attempt < MAX_RETRIES) { await sleep(backoff(attempt), signal); continue; }
      throw new Error('네트워크 오류로 API에 연결하지 못했어요');
    }

    if (res.ok) {
      const data = await res.json();
      return (data.content || []).filter((b) => b.type === 'text').map((b) => b.text).join('');
    }

    if ((res.status === 429 || res.status >= 500) && attempt < MAX_RETRIES) {
      const ra = Number(res.headers.get('retry-after'));
      await sleep(ra > 0 ? Math.min(ra, 60) * 1000 : backoff(attempt), signal);
      continue;
    }

    let msg = '';
    try { msg = (await res.json())?.error?.message || ''; } catch { /* 무시 */ }
    const err = new Error(httpErrorMessage(res.status, msg));
    err.fatal = res.status === 401 || res.status === 403 || res.status === 404;
    throw err;
  }
}

function parseJson(text) {
  const t = String(text).trim().replace(/^```(?:json)?\s*/i, '').replace(/\s*```$/, '');
  const s = t.indexOf('{');
  const e = t.lastIndexOf('}');
  if (s < 0 || e < s) throw new Error('JSON 없음');
  return JSON.parse(t.slice(s, e + 1));
}

let orderSeq = Date.now();

function normalizeReceipt(p, a) {
  const items = (Array.isArray(p.items) ? p.items : []).map((it) => {
    const uncertain = arr(it.uncertain);
    const name = str(it.name);
    let price = toNum(it.price, 0);
    let qty = toNum(it.qty, NaN);
    if (!Number.isFinite(qty) || qty === 0) { qty = 1; if (!uncertain.includes('qty') && it.qty != null) uncertain.push('qty'); }
    let category = str(it.category);
    if (!CATEGORIES.includes(category)) { category = '기타'; }
    if (name.replace(/\s/g, '') === '전체할인' && price > 0) price = -price;
    return {
      id: uid(), name, spec: str(it.spec), category, price, qty,
      discount: toNum(it.discount, 0), uncertain, note: str(it.note),
    };
  });

  // 품목 쪽 uncertain에 영수증 공통 필드가 섞여 오면 영수증 쪽으로 옮김
  const rUnc = new Set(arr(p.uncertain).filter((f) => RECEIPT_FIELDS.includes(f)));
  for (const it of items) {
    it.uncertain = it.uncertain.filter((f) => {
      if (RECEIPT_FIELDS.includes(f)) { rUnc.add(f); return false; }
      return true;
    });
  }

  const date = normDate(p.date);
  if (str(p.date) && !date) rUnc.add('date');
  const total = p.total == null || p.total === '' ? null : toNum(p.total, null);

  return {
    key: a.key,
    fileName: a.name,
    order: orderSeq++,
    date,
    time: normTime(p.time),
    store: str(p.store),
    total,
    uncertain: [...rUnc],
    note: str(p.note),
    items,
  };
}

async function recognize(a, signal) {
  let canvas;
  try {
    canvas = await attachmentToCanvas(a, MAX_SIDE);
  } catch (e) {
    throw new Error(e.message || '파일을 열 수 없어요');
  }
  const b64 = await canvasToBase64(canvas);
  releaseCanvas(canvas);

  let parsed = null;
  for (let i = 0; i < 2; i++) {               // JSON 파싱 실패 시 1회 재시도
    const text = await callClaude(b64, signal);
    try { parsed = parseJson(text); break; } catch { /* 재시도 */ }
  }
  if (!parsed) throw new Error('응답(JSON)을 해석하지 못했어요');
  if (parsed.error === 'not_receipt') throw new Error('영수증이 아닌 이미지로 판단됐어요');
  if (parsed.error) throw new Error(`인식 실패: ${parsed.error}`);
  return normalizeReceipt(parsed, a);
}

/* ───────── 처리 큐 ───────── */
async function runQueue(targets) {
  if (state.running || !targets.length) return;
  if (!getKey()) { toast('API 키를 먼저 저장해 주세요'); return; }

  state.running = true;
  const controller = new AbortController();
  state.controller = controller;
  const total = targets.length;
  let finished = 0, ok = 0, failed = 0;
  let fatal = null;

  targets.forEach((a) => setStatus(a, 'pending'));
  $('#progress').hidden = false;
  $('#stop-btn').hidden = false;
  renderAttachments();
  const progress = () => {
    $('#progress-fill').style.width = `${(finished / total) * 100}%`;
    $('#progress-text').textContent = `${finished} / ${total}장 처리 중`;
  };
  progress();

  const queue = targets.slice();
  const worker = async () => {
    while (queue.length && !controller.signal.aborted) {
      const a = queue.shift();
      if (!state.attachments.includes(a)) { finished++; progress(); continue; }
      setStatus(a, 'working');
      try {
        const r = await recognize(a, controller.signal);
        state.receipts = state.receipts.filter((x) => x.key !== a.key);
        state.receipts.push(r);
        state.failures = state.failures.filter((f) => f.key !== a.key);
        setStatus(a, 'done');
        ok++;
      } catch (e) {
        if (e.name === 'AbortError') { setStatus(a, 'pending'); continue; }
        if (e.fatal) {
          fatal = e;
          setStatus(a, 'pending');
          controller.abort();
          continue;
        }
        state.failures = state.failures.filter((f) => f.key !== a.key);
        state.failures.push({ key: a.key, fileName: a.name, reason: e.message || '알 수 없는 오류' });
        setStatus(a, 'error', e.message);
        failed++;
      }
      finished++;
      progress();
      save();
      scheduleResultsRender();
    }
  };

  await Promise.all(Array.from({ length: Math.min(CONCURRENCY, queue.length) }, worker));

  // 중지·치명적 오류로 남은 항목은 대기 상태로 되돌림
  for (const a of queue) if (a.status !== 'done' && a.status !== 'error') setStatus(a, 'pending');

  state.running = false;
  state.controller = null;
  $('#stop-btn').hidden = true;
  save();

  let msg;
  if (fatal) msg = `중단됨: ${fatal.message}`;
  else if (controller.signal.aborted) msg = `중지됨 · 완료 ${ok}장, 실패 ${failed}장 (완료된 것만으로 엑셀을 받을 수 있어요)`;
  else msg = `완료 · 성공 ${ok}장, 실패 ${failed}장`;
  $('#progress-text').textContent = msg;
  toast(msg, 5000);

  renderAttachments();
  renderResults();
  if (!fatal && ok) $('#result-section').scrollIntoView({ behavior: 'smooth', block: 'start' });
}

/* ───────── 결과 (미리보기 · 편집) ───────── */
function withIds(receipts) {
  const sorted = receipts.slice().sort((a, b) =>
    (a.date || '9999-99-99').localeCompare(b.date || '9999-99-99') ||
    (a.time || '99:99').localeCompare(b.time || '99:99') ||
    a.order - b.order);
  const seq = {};
  return sorted.map((r) => {
    const d = r.date ? r.date.replace(/-/g, '') : '날짜없음';
    seq[d] = (seq[d] || 0) + 1;
    return { r, id: `${d}-${String(seq[d]).padStart(3, '0')}` };
  });
}

function cellInput(field, value, { num = false, uncertain = false, placeholder = '', type = 'text' } = {}) {
  return h('input', {
    class: `cell${num ? ' num' : ''}${uncertain ? ' uncertain' : ''}`,
    type,
    inputmode: num ? 'decimal' : null,
    value: num ? fmt(value) : (value ?? ''),
    placeholder,
    dataset: { field },
    'aria-label': placeholder || field,
  });
}

function categorySelect(value, uncertain) {
  return h('select', { class: `cell${uncertain ? ' uncertain' : ''}`, dataset: { field: 'category' }, 'aria-label': '카테고리' },
    CATEGORIES.map((c) => h('option', { value: c, selected: c === value }, c)));
}

function totalsNode(r) {
  const sum = receiptSum(r);
  const diff = receiptDiff(r);
  return h('span', { class: 'totals' },
    '품목합계 ', h('b', {}, fmt(sum)),
    ' · 차이 ', h('b', { class: isMismatch(r) ? 'diff-bad' : '' }, fmt(diff)));
}

function itemRow(it) {
  const u = new Set(it.uncertain);
  const amt = h('td', { class: 'num amount' }, fmt(itemAmount(it)));
  return h('tr', { dataset: { item: it.id } },
    h('td', {}, cellInput('name', it.name, { uncertain: u.has('name'), placeholder: '구매물품' })),
    h('td', {}, cellInput('spec', it.spec, { uncertain: u.has('spec'), placeholder: '규격' })),
    h('td', {}, categorySelect(it.category, u.has('category'))),
    h('td', {}, cellInput('price', it.price, { num: true, uncertain: u.has('price'), placeholder: '단가' })),
    h('td', {}, cellInput('qty', it.qty, { num: true, uncertain: u.has('qty'), placeholder: '수량' })),
    h('td', {}, cellInput('discount', it.discount, { num: true, uncertain: u.has('discount'), placeholder: '할인' })),
    amt,
    h('td', {}, cellInput('note', it.note, { placeholder: '비고' })),
    h('td', {}, h('button', { type: 'button', class: 'row-del', dataset: { action: 'del-item' }, 'aria-label': '품목 삭제', title: '품목 삭제' }, '×')),
  );
}

function receiptCard({ r, id }) {
  const u = new Set(r.uncertain);
  return h('article', { class: `receipt${isMismatch(r) ? ' mismatch' : ''}`, dataset: { key: r.key } },
    h('div', { class: 'receipt-head' },
      h('span', { class: 'rid' }, id),
      h('span', { class: 'fname', title: r.fileName }, r.fileName),
      h('button', { type: 'button', class: 'btn ghost danger small', dataset: { action: 'del-receipt' } }, '영수증 삭제'),
    ),
    h('div', { class: 'receipt-fields' },
      h('label', {}, '날짜', cellInput('date', r.date, { uncertain: u.has('date'), placeholder: 'YYYY-MM-DD', type: 'date' })),
      h('label', {}, '시간', cellInput('time', r.time, { uncertain: u.has('time'), placeholder: 'HH:MM', type: 'time' })),
      h('label', {}, '상호명', cellInput('store', r.store, { uncertain: u.has('store'), placeholder: '상호명' })),
      h('label', {}, '영수증총액', cellInput('total', r.total, { num: true, uncertain: u.has('total'), placeholder: '결제금액' })),
    ),
    h('div', { class: 'table-wrap' },
      h('table', { class: 'items' },
        h('colgroup', {}, ['name', 'spec', 'cat', 'price', 'qty', 'disc', 'amt', 'note', 'del'].map((c) => h('col', { class: `c-${c}` }))),
        h('thead', {}, h('tr', {},
          h('th', {}, '구매물품'), h('th', {}, '규격/단위'), h('th', {}, '카테고리'),
          h('th', { class: 'num' }, '단가'), h('th', { class: 'num' }, '수량'), h('th', { class: 'num' }, '할인액'),
          h('th', { class: 'num' }, '금액'), h('th', {}, '비고'), h('th', {}, ''))),
        h('tbody', {}, r.items.map(itemRow)),
      ),
    ),
    h('div', { class: 'receipt-foot' },
      h('button', { type: 'button', class: 'btn ghost small', dataset: { action: 'add-item' } }, '+ 품목 추가'),
      totalsNode(r),
    ),
  );
}

let renderPending = false;
function scheduleResultsRender() {
  const list = $('#receipt-list');
  if (list.contains(document.activeElement)) { renderPending = true; return; } // 편집 중에는 미룸
  renderResults();
}

function renderResults() {
  renderPending = false;
  const list = $('#receipt-list');
  const items = withIds(state.receipts);
  list.replaceChildren(...items.map(receiptCard));

  const nItems = state.receipts.reduce((s, r) => s + r.items.length, 0);
  const sum = state.receipts.reduce((s, r) => s + toNum(r.total, 0), 0);
  const bad = state.receipts.filter(isMismatch).length;
  $('#result-summary').textContent = state.receipts.length
    ? `영수증 ${state.receipts.length}장 · 품목 ${nItems}개 · 결제 합계 ${fmt(sum)}원${bad ? ` · 금액 불일치 ${bad}장` : ''}`
    : '아직 인식한 영수증이 없어요.';

  // 실패 목록
  const box = $('#fail-box');
  box.hidden = state.failures.length === 0;
  $('#fail-count').textContent = `(${state.failures.length}장)`;
  $('#fail-list').replaceChildren(...state.failures.map((f) => h('li', {}, h('b', {}, f.fileName), ` — ${f.reason}`)));
  const attachedKeys = new Set(state.attachments.map((a) => a.key));
  const missing = state.failures.filter((f) => !attachedKeys.has(f.key)).length;
  const missEl = $('#fail-missing');
  missEl.hidden = missing === 0;
  missEl.textContent = `새로고침 등으로 원본이 없는 ${missing}장은 같은 파일을 다시 첨부하면 재시도할 수 있어요.`;

  updateButtons();
}

function findReceipt(el) {
  const card = el.closest('.receipt');
  if (!card) return {};
  const r = state.receipts.find((x) => x.key === card.dataset.key);
  const tr = el.closest('tr[data-item]');
  const it = r && tr ? r.items.find((x) => x.id === tr.dataset.item) : null;
  return { card, r, tr, it };
}

function refreshTotals(card, r) {
  card.classList.toggle('mismatch', isMismatch(r));
  card.querySelector('.totals').replaceWith(totalsNode(r));
}

function onResultChange(e) {
  const el = e.target;
  const field = el.dataset && el.dataset.field;
  if (!field) return;
  const { card, r, tr, it } = findReceipt(el);
  if (!r) return;
  const numeric = ['price', 'qty', 'discount', 'total'].includes(field);
  let value = el.value;

  if (it) {
    if (numeric) value = toNum(value, field === 'qty' ? 1 : 0);
    it[field] = value;
    it.uncertain = it.uncertain.filter((f) => f !== field); // 사람이 고친 값은 확정으로 봄
    if (numeric) el.value = fmt(value);
    el.classList.remove('uncertain');
    tr.querySelector('.amount').textContent = fmt(itemAmount(it));
  } else {
    if (field === 'total') value = el.value.trim() === '' ? null : toNum(value, 0);
    if (field === 'date') value = normDate(value);
    if (field === 'time') value = normTime(value);
    r[field] = value;
    r.uncertain = r.uncertain.filter((f) => f !== field);
    if (field === 'total') el.value = fmt(value);
    el.classList.remove('uncertain');
    if (field === 'date' || field === 'time') renderPending = true; // 정렬·ID가 바뀌므로 편집 후 다시 그림
  }
  refreshTotals(card, r);
  save();
}

function onResultClick(e) {
  const btn = e.target.closest('[data-action]');
  if (!btn) return;
  const { r, it } = findReceipt(btn);
  if (!r) return;
  const action = btn.dataset.action;

  if (action === 'del-item' && it) {
    r.items = r.items.filter((x) => x !== it);
  } else if (action === 'add-item') {
    r.items.push({ id: uid(), name: '', spec: '', category: '기타', price: 0, qty: 1, discount: 0, uncertain: [], note: '' });
  } else if (action === 'del-receipt') {
    if (!confirm('이 영수증을 결과에서 삭제할까요?')) return;
    state.receipts = state.receipts.filter((x) => x !== r);
    const a = state.attachments.find((x) => x.key === r.key);
    if (a) setStatus(a, 'pending');
  }
  save();
  renderResults();
  if (action === 'add-item') {
    const card = document.querySelector(`.receipt[data-key="${CSS.escape(r.key)}"]`);
    const inputs = card && card.querySelectorAll('tbody tr:last-child input');
    inputs && inputs[0] && inputs[0].focus();
  }
}

function addManualReceipt() {
  const r = {
    key: `manual:${uid()}`, fileName: '(직접 입력)', order: orderSeq++,
    date: new Date().toISOString().slice(0, 10), time: '', store: '', total: null, uncertain: [], note: '',
    items: [{ id: uid(), name: '', spec: '', category: '기타', price: 0, qty: 1, discount: 0, uncertain: [], note: '' }],
  };
  state.receipts.push(r);
  save();
  renderResults();
  const card = document.querySelector(`.receipt[data-key="${CSS.escape(r.key)}"]`);
  card && card.scrollIntoView({ behavior: 'smooth', block: 'center' });
}

function resetResults() {
  if (!confirm('인식 결과와 실패 목록을 모두 지울까요? (첨부 목록은 남아요)')) return;
  state.receipts = [];
  state.failures = [];
  state.attachments.forEach((a) => { a.status = 'pending'; a.error = ''; });
  save();
  renderAttachments();
  renderResults();
}

/* ───────── 엑셀 ───────── */
const HEADER_FILL = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9E2F3' } };
const YELLOW_FILL = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2CC' } };
const MONEY = '#,##0';

function textWidth(v) {
  let w = 0;
  for (const ch of String(v ?? '')) w += /[\u1100-\u11ff\u3000-\u9fff\uac00-\ud7af\uff00-\uffef]/.test(ch) ? 2 : 1;
  return w;
}

function styleSheet(ws, nCols, lastRow) {
  const header = ws.getRow(1);
  header.font = { bold: true };
  header.alignment = { vertical: 'middle', horizontal: 'center' };
  for (let c = 1; c <= nCols; c++) {
    const cell = header.getCell(c);
    cell.fill = HEADER_FILL;
    cell.border = { bottom: { style: 'thin', color: { argb: 'FF8EA9DB' } } };
  }
  ws.views = [{ state: 'frozen', ySplit: 1 }];
  ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: Math.max(1, lastRow), column: nCols } };
}

function fitColumns(ws, widthsByCol) {
  widthsByCol.forEach((w, i) => { ws.getColumn(i + 1).width = Math.min(Math.max(w + 2, 6), 60); });
}

function excelDate(s) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s || '');
  return m ? new Date(Date.UTC(+m[1], +m[2] - 1, +m[3])) : null;
}

function buildWorkbook() {
  const wb = new ExcelJS.Workbook();
  wb.creator = '영수증 → 엑셀';
  wb.created = new Date();
  wb.calcProperties.fullCalcOnLoad = true;

  const list = withIds(state.receipts);

  /* 시트 1: 품목내역 */
  const h1 = ['영수증ID', '날짜', '시간', '상호명', '구매물품', '규격/단위', '카테고리', '가격(단가)', '수량', '할인액', '금액', '원본파일명', '검수', '비고'];
  const ws1 = wb.addWorksheet('품목내역');
  ws1.addRow(h1);
  const w1 = h1.map(textWidth);
  const itemCol = { name: 5, spec: 6, category: 7, price: 8, qty: 9, discount: 10 };
  const rcptCol = { date: 2, time: 3, store: 4 };
  const fieldKo = { name: '품목명', spec: '규격', category: '카테고리', price: '가격', qty: '수량', discount: '할인액', date: '날짜', time: '시간', store: '상호명', total: '총액' };

  for (const { r, id } of list) {
    r.items.forEach((it, idx) => {
      const rowNo = ws1.rowCount + 1;
      const amount = itemAmount(it);
      const remarkParts = [];
      if (it.note) remarkParts.push(it.note);
      if (idx === 0 && r.note) remarkParts.push(r.note);
      const unc = [...(idx === 0 ? r.uncertain : []), ...it.uncertain];
      if (unc.length) remarkParts.push(`추정: ${unc.map((f) => fieldKo[f] || f).join(', ')}`);
      const remark = remarkParts.join(' / ');

      const row = ws1.addRow([
        id, excelDate(r.date), r.time, r.store, it.name, it.spec, it.category,
        toNum(it.price), toNum(it.qty), toNum(it.discount),
        { formula: `H${rowNo}*I${rowNo}-J${rowNo}`, result: amount },
        r.fileName, null, remark || null,
      ]);
      row.getCell(2).numFmt = 'yyyy-mm-dd';
      [8, 10, 11].forEach((c) => { row.getCell(c).numFmt = MONEY; });
      row.getCell(9).numFmt = 'General';
      row.getCell(13).alignment = { horizontal: 'center' };
      row.getCell(13).dataValidation = { type: 'list', allowBlank: true, formulae: ['"✓"'] };

      for (const f of r.uncertain) if (rcptCol[f]) row.getCell(rcptCol[f]).fill = YELLOW_FILL;
      for (const f of it.uncertain) if (itemCol[f]) row.getCell(itemCol[f]).fill = YELLOW_FILL;

      const shown = [id, r.date, r.time, r.store, it.name, it.spec, it.category, fmt(it.price), fmt(it.qty), fmt(it.discount), fmt(amount), r.fileName, '', remark];
      shown.forEach((v, i) => { w1[i] = Math.max(w1[i], textWidth(v)); });
    });
  }
  styleSheet(ws1, h1.length, ws1.rowCount);
  w1[13] = Math.min(w1[13], 50);
  fitColumns(ws1, w1);

  /* 시트 2: 영수증요약 */
  const h2 = ['영수증ID', '날짜', '상호명', '품목수', '품목합계', '영수증총액', '차이', '원본파일명'];
  const ws2 = wb.addWorksheet('영수증요약');
  ws2.addRow(h2);
  const w2 = h2.map(textWidth);
  const SHEET1 = "'품목내역'";

  for (const { r, id } of list) {
    const rowNo = ws2.rowCount + 1;
    const sum = receiptSum(r);
    const total = r.total == null ? null : toNum(r.total);
    const row = ws2.addRow([
      id, excelDate(r.date), r.store,
      { formula: `COUNTIF(${SHEET1}!$A:$A,A${rowNo})`, result: r.items.length },
      { formula: `SUMIF(${SHEET1}!$A:$A,A${rowNo},${SHEET1}!$K:$K)`, result: sum },
      total,
      { formula: `F${rowNo}-E${rowNo}`, result: (total ?? 0) - sum },
      r.fileName,
    ]);
    row.getCell(2).numFmt = 'yyyy-mm-dd';
    [5, 6, 7].forEach((c) => { row.getCell(c).numFmt = MONEY; });
    if (r.uncertain.includes('date')) row.getCell(2).fill = YELLOW_FILL;
    if (r.uncertain.includes('store')) row.getCell(3).fill = YELLOW_FILL;
    if (r.uncertain.includes('total')) row.getCell(6).fill = YELLOW_FILL;
    [id, r.date, r.store, String(r.items.length), fmt(sum), fmt(total), fmt((total ?? 0) - sum), r.fileName]
      .forEach((v, i) => { w2[i] = Math.max(w2[i], textWidth(v)); });
  }
  const lastData = ws2.rowCount;

  if (list.length) {
    // 차이가 0이 아닌 행은 빨간 배경
    ws2.addConditionalFormatting({
      ref: `A2:H${lastData}`,
      rules: [{
        type: 'expression',
        formulae: ['$G2<>0'],
        style: {
          fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFC7CE' } },
          font: { color: { argb: 'FF9C0006' } },
        },
      }],
    });

    // 마지막 행: 전체 합계
    const sumRow = ws2.addRow([
      '합계', null, null,
      { formula: `SUM(D2:D${lastData})`, result: list.reduce((s, { r }) => s + r.items.length, 0) },
      { formula: `SUM(E2:E${lastData})`, result: list.reduce((s, { r }) => s + receiptSum(r), 0) },
      { formula: `SUM(F2:F${lastData})`, result: list.reduce((s, { r }) => s + toNum(r.total, 0), 0) },
      { formula: `SUM(G2:G${lastData})`, result: list.reduce((s, { r }) => s + receiptDiff(r), 0) },
      null,
    ]);
    sumRow.font = { bold: true };
    for (let c = 1; c <= h2.length; c++) {
      const cell = sumRow.getCell(c);
      cell.border = { top: { style: 'double' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF2F2F2' } };
    }
    [5, 6, 7].forEach((c) => { sumRow.getCell(c).numFmt = MONEY; });
  }
  styleSheet(ws2, h2.length, lastData); // 자동 필터는 합계 행 제외
  fitColumns(ws2, w2.map((w) => w + 2));

  /* 시트 3: 실패목록 */
  if (state.failures.length) {
    const ws3 = wb.addWorksheet('실패목록');
    const h3 = ['원본파일명', '실패 이유'];
    ws3.addRow(h3);
    const w3 = h3.map(textWidth);
    for (const f of state.failures) {
      ws3.addRow([f.fileName, f.reason]);
      w3[0] = Math.max(w3[0], textWidth(f.fileName));
      w3[1] = Math.max(w3[1], textWidth(f.reason));
    }
    styleSheet(ws3, h3.length, ws3.rowCount);
    fitColumns(ws3, w3);
  }

  return wb;
}

async function downloadExcel() {
  if (!window.ExcelJS) { toast('엑셀 라이브러리를 불러오지 못했어요. 인터넷 연결을 확인하고 새로고침해 주세요.'); return; }
  // 편집 중인 칸의 값을 먼저 반영
  if (document.activeElement && $('#receipt-list').contains(document.activeElement)) document.activeElement.blur();

  const btn = $('#download-btn');
  btn.disabled = true;
  try {
    const wb = buildWorkbook();
    const buf = await wb.xlsx.writeBuffer();
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const d = new Date();
    const ymd = `${d.getFullYear()}${String(d.getMonth() + 1).padStart(2, '0')}${String(d.getDate()).padStart(2, '0')}`;
    const url = URL.createObjectURL(blob);
    const a = h('a', { href: url, download: `영수증정리_${ymd}.xlsx` });
    document.body.append(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 30000);
  } catch (e) {
    console.error(e);
    toast(`엑셀을 만들지 못했어요: ${e.message}`);
  } finally {
    updateButtons();
  }
}

/* ───────── 이벤트 연결 ───────── */
function initDropZone() {
  const zone = $('#drop-zone');
  let depth = 0;
  const hasFiles = (e) => e.dataTransfer && Array.from(e.dataTransfer.types || []).includes('Files');

  // 영역 밖에 떨어뜨려도 브라우저가 파일을 열지 않게 막음
  window.addEventListener('dragover', (e) => { if (hasFiles(e)) e.preventDefault(); });
  window.addEventListener('drop', (e) => {
    if (!hasFiles(e)) return;
    e.preventDefault();
    if (!zone.contains(e.target)) addFiles(e.dataTransfer.files);
  });

  zone.addEventListener('dragenter', (e) => { if (hasFiles(e)) { depth++; zone.classList.add('dragover'); } });
  zone.addEventListener('dragleave', () => { depth = Math.max(0, depth - 1); if (!depth) zone.classList.remove('dragover'); });
  zone.addEventListener('drop', (e) => {
    e.preventDefault();
    depth = 0;
    zone.classList.remove('dragover');
    addFiles(e.dataTransfer.files);
  });
}

function init() {
  if (window.pdfjsLib) window.pdfjsLib.GlobalWorkerOptions.workerSrc = PDFJS_WORKER;

  load();
  initKeyUI();
  initDropZone();

  const fileInput = $('#file-input');
  const cameraInput = $('#camera-input');
  $('#attach-btn').addEventListener('click', () => fileInput.click());
  $('#camera-btn').addEventListener('click', () => cameraInput.click());
  for (const inp of [fileInput, cameraInput]) {
    inp.addEventListener('change', async () => {
      const files = Array.from(inp.files || []);
      inp.value = ''; // 같은 파일을 다시 고를 수 있게 초기화
      await addFiles(files);
    });
  }

  $('#clear-btn').addEventListener('click', clearAttachments);
  $('#convert-btn').addEventListener('click', () => {
    const targets = state.attachments.filter((a) => a.status === 'pending');
    if (!targets.length) {
      toast('새로 인식할 영수증이 없어요. 실패한 것은 "실패한 것만 다시 시도"를 눌러 주세요.');
      return;
    }
    runQueue(targets);
  });
  $('#stop-btn').addEventListener('click', () => {
    if (state.controller) {
      state.controller.abort();
      $('#progress-text').textContent = '중지하는 중…';
    }
  });
  $('#retry-btn').addEventListener('click', () => runQueue(state.attachments.filter((a) => a.status === 'error')));

  const list = $('#receipt-list');
  list.addEventListener('change', onResultChange);
  list.addEventListener('click', onResultClick);
  list.addEventListener('focusout', () => {
    setTimeout(() => {
      if (renderPending && !list.contains(document.activeElement)) renderResults();
    }, 0);
  });
  list.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && e.target.matches('input.cell')) e.target.blur();
  });

  $('#add-receipt-btn').addEventListener('click', addManualReceipt);
  $('#download-btn').addEventListener('click', downloadExcel);
  $('#reset-btn').addEventListener('click', resetResults);

  window.addEventListener('beforeunload', (e) => {
    if (state.running) { e.preventDefault(); e.returnValue = ''; }
  });

  renderAttachments();
  renderResults();
}

document.addEventListener('DOMContentLoaded', init);
