// 화면 동작: 버튼 처리, worker(Python)와 통신, 결과를 표·그래프로 표시
const $ = id => document.getElementById(id);
const LEVELS = {
  large: { name: '대분류', file: './data/io-2023-large.xlsx' },
  mid:   { name: '중분류', file: './data/io-2023-mid.xlsx' },
  small: { name: '소분류', file: './data/io-2023-small.xlsx' },
  basic: { name: '기본부문', file: './data/io-2023-basic.xlsx' },
  custom:{ name: '직접 불러온 파일', file: null },
};
const F = {
  int: x => Math.round(x).toLocaleString('ko-KR'),
  amt: x => Number(x).toLocaleString('ko-KR', { maximumFractionDigits: Math.abs(x) < 100 ? 2 : 0 }),
  f3: x => Number(x).toLocaleString('ko-KR', { minimumFractionDigits: 3, maximumFractionDigits: 3 }),
  f4: x => Number(x).toLocaleString('ko-KR', { minimumFractionDigits: 4, maximumFractionDigits: 4 }),
  pct: x => Number(x).toLocaleString('ko-KR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }),
  jo: x => (x / 1e6).toLocaleString('ko-KR', { maximumFractionDigits: 1 }),
  text: x => x,
};

let worker, nextId = 0;
const pending = new Map();
let current = null;            // 현재 분류 label
let sectors = [];              // [{code,name}]
let classRows = [];            // [기본코드, 기본명, 소코드, 소명, 중코드, 중명, 대코드, 대명]
const loadedLevels = new Set();
const cache = {};              // cache[label][name]
let busy = false;

// ---------- worker 통신 ----------
function startWorker() {
  worker = new Worker('./worker.js');
  worker.onmessage = ({ data: d }) => {
    if (d.type === 'status') { setStatus(d.text); return; }
    const p = pending.get(d.id); if (!p) return;
    pending.delete(d.id);
    d.ok ? p.resolve(d.result) : p.reject(Error(d.error));
  };
  worker.onerror = e => { for (const p of pending.values()) p.reject(Error(e.message || 'Worker 오류')); pending.clear(); };
}
function send(type, payload, transfer) {
  return new Promise((resolve, reject) => {
    const id = ++nextId; pending.set(id, { resolve, reject });
    worker.postMessage({ id, type, payload }, transfer || []);
  });
}
const py = (fn, ...args) => send('call', { fn, args });

function setStatus(t, err) { const s = $('status'); s.textContent = t; s.classList.toggle('err', !!err); }
function el(tag, text, cls) { const e = document.createElement(tag); if (text !== undefined) e.textContent = text; if (cls) e.className = cls; return e; }
function fill(select, list, keep) {
  const prev = keep ? select.value : null;
  select.replaceChildren(...list.map(x => { const o = el('option', x.code + ' ' + x.name); o.value = x.code; return o; }));
  if (prev && list.some(x => x.code === prev)) select.value = prev;
}
const match = (q, ...xs) => !q || xs.some(x => String(x).toLowerCase().includes(q.toLowerCase()));

// ---------- 표 그리기(정렬·검색·CSV 공통) ----------
const tables = {};
function table(id, cols, rows, opts = {}) {
  const t = tables[id] || (tables[id] = { sort: opts.sort || null, dir: opts.dir || -1 });
  t.cols = cols; t.rows = rows; t.filter = opts.filter || t.filter || (() => true);
  drawTable(id);
}
function drawTable(id) {
  const t = tables[id], tbl = $(id);
  const head = el('tr');
  t.cols.forEach(c => {
    const th = el('th', c.label, 'sortable' + (c.fmt && c.fmt !== 'text' && c.fmt !== 'tag' ? ' num' : ''));
    if (c.unit) th.append(el('span', c.unit, 'u'));
    if (t.sort === c.key) th.append(t.dir > 0 ? ' ▲' : ' ▼');
    th.onclick = () => { t.dir = t.sort === c.key ? -t.dir : (c.fmt === 'text' ? 1 : -1); t.sort = c.key; drawTable(id); };
    head.append(th);
  });
  let rows = t.rows.filter(t.filter);
  if (t.sort) rows = [...rows].sort((a, b) => {
    const x = a[t.sort], y = b[t.sort];
    return (typeof x === 'number' ? x - y : String(x).localeCompare(String(y), 'ko')) * t.dir;
  });
  const body = el('tbody');
  rows.forEach(r => {
    const tr = el('tr');
    t.cols.forEach(c => {
      const v = r[c.key];
      if (c.fmt === 'tag') { const td = el('td'); const s = el('span', v, 'tag ' + (TYPE_CLASS[v] || '')); td.append(s); tr.append(td); return; }
      const isNum = typeof v === 'number';
      const td = el('td', v === null || v === undefined ? '' : isNum ? F[c.fmt || 'f3'](v) : v, isNum ? 'num' + (v < 0 ? ' neg' : '') : '');
      tr.append(td);
    });
    body.append(tr);
  });
  tbl.replaceChildren(el('thead'), body); tbl.tHead.append(head);
}
function csv(id, filename) {
  const t = tables[id]; if (!t) return;
  const q = v => { let s = String(v ?? ''); if (/^[=+@-]/.test(s) && typeof v !== 'number') s = "'" + s; return '"' + s.replaceAll('"', '""') + '"'; };
  const lines = [t.cols.map(c => q(c.label + (c.unit ? '(' + c.unit + ')' : ''))).join(',')];
  t.rows.filter(t.filter).forEach(r => lines.push(t.cols.map(c => q(r[c.key])).join(',')));
  const url = URL.createObjectURL(new Blob(['﻿' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8' }));
  const a = el('a'); a.href = url; a.download = `${filename}-${current || 'io'}.csv`; a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
function bars(container, rows, key, fmt, unit) {
  const max = Math.max(...rows.map(r => Math.abs(r[key])), 1e-12);
  container.replaceChildren(...rows.map(r => {
    const d = el('div', undefined, 'bar');
    const l = el('div', undefined, 'lbl'); l.append(el('span', r.code + ' ' + r.name), el('b', F[fmt](r[key]) + ' ' + unit));
    const tr = el('div', undefined, 'track'); const f = el('div', undefined, 'fill' + (r[key] < 0 ? ' neg' : ''));
    f.style.width = (Math.abs(r[key]) / max * 100) + '%'; tr.append(f); d.append(l, tr); return d;
  }));
}
function cards(container, list) {
  container.replaceChildren(...list.map(([title, value, unit]) => {
    const c = el('div', undefined, 'card'); c.append(el('small', title), el('strong', value), el('span', unit)); return c;
  }));
}

// ---------- 자료 불러오기 ----------
async function fetchBuffer(level) {
  setStatus(LEVELS[level].name + ' 엑셀 내려받는 중…');
  const r = await fetch(LEVELS[level].file);
  if (!r.ok) throw Error(LEVELS[level].name + ' 엑셀 다운로드 실패 (HTTP ' + r.status + ')');
  return r.arrayBuffer();
}
async function loadLevel(level, buffer) {
  if (busy) return; busy = true;
  setButtons(true);
  try {
    if (!worker) startWorker();
    const buf = buffer || await fetchBuffer(level);
    const info = await send('load', { label: level, name: LEVELS[level].name, buffer: buf }, [buf]);
    loadedLevels.add(level); markLoaded();
    afterLoad(info);
  } catch (e) {
    setStatus('불러오기 실패: ' + e.message, true);
  } finally { busy = false; setButtons(false); }
}
function setButtons(dis) { ['load', 'cmp-run', 'run', 'price-run'].forEach(i => $(i).disabled = dis); }
function markLoaded() {
  document.querySelectorAll('.level').forEach(l => l.classList.toggle('loaded', loadedLevels.has(l.querySelector('input').value)));
}
function afterLoad(info) {
  current = info.label; sectors = info.sectors; cache[current] = {};
  const name = LEVELS[current] ? LEVELS[current].name : current;
  setStatus(`준비 완료 · ${name} ${info.n}개 부문 · ${info.sheets.length}개 시트 · 계수 검증 ${info.valid ? '통과' : '확인 필요'}`, !info.valid);
  $('validation').textContent = Object.entries(info.residuals).map(([k, v]) => `${k}: ${v === null ? '비교 불가' : v.toExponential(2)}`).join('\n') +
    '\n\n값이 0에 가까울수록(1e-6 미만) 엑셀 계수표와 재계산 결과가 일치합니다.';
  $('summary').hidden = false;
  cards($('summary'), [
    ['현재 분류', name, info.n + '개 부문'],
    ['총산출', F.jo(info.total['총산출']), '조원'],
    ['부가가치', F.jo(info.total['부가가치']), '조원'],
    ['수입', F.jo(info.total['수입']), '조원'],
    ['수출', F.jo(info.total['수출']), '조원'],
  ]);
  ['sheet', 'row', 'row-search', 'col-search', 'col-sort'].forEach(i => $(i).disabled = false);
  $('sheet').replaceChildren(...info.sheets.map(s => { const o = el('option', s); o.value = s; return o; }));
  $('row-search').value = ''; $('col-search').value = ''; $('sector-search').value = ''; $('price-search').value = '';
  fill($('sector'), sectors); fill($('price-sector'), sectors);
  basket = []; renderBasket(); $('sim-result').hidden = true; $('price-result').hidden = true;
  renderPresets();
  explore();
  openTab(activeTab);
}

$('load').onclick = async () => {
  const level = document.querySelector('input[name=level]:checked').value;
  if (loadedLevels.has(level)) {
    // 이미 불러온 분류는 다시 내려받지 않고 전환만 한다
    try { await py('use', level); afterLoad(await py('info')); } catch (e) { setStatus(e.message, true); }
  } else loadLevel(level);
};
$('file').onchange = async e => {
  const f = e.target.files[0]; if (!f) return;
  setStatus(f.name + ' 읽는 중… (파일은 이 브라우저 안에서만 처리되고 어디에도 올라가지 않습니다)');
  await loadLevel('custom', await f.arrayBuffer());
  e.target.value = '';
};

// ---------- 탭 ----------
let activeTab = 'explore';
document.querySelectorAll('#tabs button').forEach(b => b.onclick = () => openTab(b.dataset.tab));
function openTab(name) {
  activeTab = name;
  document.querySelectorAll('#tabs button').forEach(b => b.setAttribute('aria-selected', b.dataset.tab === name));
  document.querySelectorAll('.tab').forEach(s => s.hidden = s.id !== 'tab-' + name);
  if (!current) return;
  if (name === 'structure') loadStructure();
  if (name === 'link') loadLinks();
  if (name === 'items') loadItems();
}
async function cached(key, fn) {
  const c = cache[current] || (cache[current] = {});
  if (!c[key]) c[key] = await fn();
  return c[key];
}

// ---------- ① 원자료 탐색 ----------
let rowChoices = [], cells = [], exploreSeq = 0;
async function explore() {
  const seq = ++exploreSeq;
  try {
    const d = await py('explore', $('sheet').value, $('row').value || '');
    if (seq !== exploreSeq) return;
    rowChoices = d.rows; filterRows(d.selected); cells = d.cells;
    $('unit').textContent = d.unit;
    $('explore-caption').textContent = `${d.title} › 행 ${d.selected} ${d.name}`;
    renderCells();
  } catch (e) { setStatus(e.message, true); }
}
function filterRows(selected) {
  const q = $('row-search').value.trim();
  fill($('row'), rowChoices.filter(r => match(q, r.code, r.name)));
  if (selected && [...$('row').options].some(o => o.value === selected)) $('row').value = selected;
}
function renderCells() {
  const q = $('col-search').value.trim(), s = $('col-sort').value;
  let list = cells.filter(c => match(q, c.code, c.name));
  if (s !== 'code') list = [...list].sort((a, b) => ((typeof a.value === 'number' ? a.value : -Infinity) - (typeof b.value === 'number' ? b.value : -Infinity)) * (s === 'desc' ? -1 : 1));
  $('cells').replaceChildren(...list.map(c => {
    const tr = el('tr'); const v = c.value;
    tr.append(el('td', c.code), el('td', c.name), el('td', v === null ? '빈 셀' : typeof v === 'number' ? Number(v).toLocaleString('ko-KR', { maximumFractionDigits: 6 }) : v, 'num'));
    return tr;
  }));
}
$('sheet').onchange = () => { $('row-search').value = ''; $('row').replaceChildren(); explore(); };
$('row').onchange = explore;
$('row-search').oninput = () => { filterRows(); if ($('row').value) explore(); else { $('cells').replaceChildren(); $('explore-caption').textContent = '일치하는 행이 없습니다.'; } };
$('col-search').oninput = renderCells; $('col-sort').onchange = renderCells;

// ---------- ② 산업 구조 ----------
async function loadStructure() {
  const d = await cached('structure', () => py('structure'));
  table('st-table', [
    { key: 'code', label: '코드', fmt: 'text' }, { key: 'name', label: '산업', fmt: 'text' },
    { key: 'output', label: '총산출', unit: '백만원', fmt: 'int' }, { key: 'share', label: '산출 비중', unit: '%', fmt: 'pct' },
    { key: 'valueAdded', label: '부가가치', unit: '백만원', fmt: 'int' }, { key: 'vaRate', label: '부가가치율', unit: '%', fmt: 'pct' },
    { key: 'wageRate', label: '피용자보수율', unit: '%', fmt: 'pct' }, { key: 'interRate', label: '중간투입률', unit: '%', fmt: 'pct' },
    { key: 'importInputRate', label: '수입중간재 투입률', unit: '%', fmt: 'pct' }, { key: 'exportRate', label: '수출/산출', unit: '%', fmt: 'pct' },
    { key: 'importShare', label: '수입의존도(공급)', unit: '%', fmt: 'pct' },
  ], d.rows, { sort: tables['st-table']?.sort || 'output', filter: r => match($('st-search').value.trim(), r.code, r.name) });
}
$('st-search').oninput = () => tables['st-table'] && drawTable('st-table');
$('st-csv').onclick = () => csv('st-table', '산업구조');

// ---------- ③ 수요 충격 ----------
let basket = [];
const SIM_PRESETS = [
  { label: '반도체 수출 1조원 증가', items: [['3102', 1e6]] },
  { label: '주택 건설투자 5조원', items: [['5010', 5e6]] },
  { label: '관광 소비 1조원 (숙박 0.4·음식 0.6)', items: [['5820', 4e5], ['5811', 6e5]] },
  { label: '승용차 수출 2조원 감소', items: [['4011', -2e6]] },
  { label: '의료서비스 수요 1조원 증가', items: [['7703', 1e6]] },
];
const PRICE_PRESETS = [
  { label: '국제유가 50% 상승', mode: 'import_one', code: '0621', rate: 50 },
  { label: 'LNG 수입가격 30% 상승', mode: 'import_one', code: '0622', rate: 30 },
  { label: '환율 10% 상승(수입품 전체)', mode: 'import_all', rate: 10 },
  { label: '임금 5% 상승', mode: 'wage', rate: 5 },
  { label: '전기요금 10% 인상', mode: 'sector', code: '4502', rate: 10, noBasic: true },
];
function levelCode(basic) {
  // 기본부문 코드를 현재 분류의 코드로 변환
  if (current === 'basic') return basic;
  if (current === 'small') return basic.slice(0, 3);
  if (current === 'mid') return basic.slice(0, 2);
  if (current === 'large') { const r = classRows.find(r => r[0] === basic); return r ? r[6] : null; }
  return null;
}
function renderPresets() {
  const custom = current === 'custom';
  $('sim-presets').replaceChildren(...(custom ? [el('span', '직접 불러온 파일에서는 예시를 쓸 수 없습니다.')] : SIM_PRESETS.map(p => {
    const b = el('button', p.label); b.type = 'button';
    b.onclick = () => {
      basket = [];
      p.items.forEach(([code, amount]) => {
        const c = levelCode(code), s = sectors.find(x => x.code === c); if (!s) return;
        const ex = basket.find(x => x.code === c); ex ? ex.amount += amount : basket.push({ ...s, amount });
      });
      renderBasket(); runSim();
    };
    return b;
  })));
  $('price-presets').replaceChildren(...(custom ? [el('span', '직접 불러온 파일에서는 예시를 쓸 수 없습니다.')] : PRICE_PRESETS.map(p => {
    const b = el('button', p.label); b.type = 'button';
    if (p.noBasic && current === 'basic') { b.disabled = true; b.title = '기본부문에서는 전력이 발전원별(수력·화력 등)로 나뉘어 있어 중·소·대분류에서 사용하세요.'; b.style.cursor = 'not-allowed'; }
    b.onclick = () => {
      $('price-mode').value = p.mode; $('price-rate').value = p.rate; $('price-search').value = '';
      fill($('price-sector'), sectors);
      if (p.code) $('price-sector').value = levelCode(p.code);
      togglePriceInputs(); runPrice();
    };
    return b;
  })));
}
$('sector-search').oninput = () => fill($('sector'), sectors.filter(s => match($('sector-search').value.trim(), s.code, s.name)));
function renderBasket() {
  $('basket').replaceChildren(...basket.map((s, i) => {
    const li = el('li'); li.append(el('span', `${s.code} ${s.name} : ${F.amt(s.amount)} 백만원 (${F.jo(s.amount)}조원)`));
    const b = el('button', '삭제'); b.type = 'button'; b.onclick = () => { basket.splice(i, 1); renderBasket(); }; li.append(b); return li;
  }));
  $('sim-status').textContent = basket.length ? basket.length + '개 산업 입력됨. "파급효과 계산"을 누르세요.' : '시나리오를 추가하세요.';
}
$('scenario').onsubmit = e => {
  e.preventDefault();
  if (!current) { $('sim-status').textContent = '먼저 위에서 자료를 불러오세요.'; return; }
  const s = sectors.find(x => x.code === $('sector').value);
  const amount = Number($('amount').value) * Number($('amount-unit').value);
  if (!s || !Number.isFinite(amount) || amount === 0) { $('sim-status').textContent = '산업과 0이 아닌 금액을 확인하세요.'; return; }
  const ex = basket.find(x => x.code === s.code); ex ? ex.amount += amount : basket.push({ ...s, amount });
  renderBasket();
};
$('clear').onclick = () => { basket = []; renderBasket(); $('sim-result').hidden = true; };
$('run').onclick = runSim;
async function runSim() {
  if (!current) { $('sim-status').textContent = '먼저 위에서 자료를 불러오세요.'; return; }
  if (!basket.length) { $('sim-status').textContent = '시나리오를 먼저 추가하세요.'; return; }
  $('sim-status').textContent = '계산 중…';
  try {
    const r = await py('simulate', basket.map(s => ({ code: s.code, amount: s.amount })));
    $('sim-result').hidden = false;
    cards($('sim-cards'), [
      ['최종수요 변화', F.amt(r.demand), '백만원'], ['생산유발액', F.amt(r.production), '백만원'],
      ['부가가치유발액', F.amt(r.valueAdded), '백만원'], ['수입유발액', F.amt(r.imports), '백만원'],
      ['생산유발 승수', F.f3(r.multiplier), '배 (생산유발액 ÷ 수요)'], ['부가가치유발 승수', F.f3(r.vaMultiplier), '배'],
    ]);
    const sp = r.split, tot = Math.abs(sp.initial) + Math.abs(sp.direct) + Math.abs(sp.indirect);
    $('sim-split').replaceChildren(...[['최초효과', sp.initial, '#0f5c55'], ['직접효과', sp.direct, '#3d8c80'], ['간접효과', sp.indirect, '#c4621d']].map(([n, v, c]) => {
      const d = el('div', `${n} ${F.amt(v)}`); d.style.background = c; d.style.flex = String(Math.abs(v) / tot); d.title = `${n}: ${F.amt(v)} 백만원`; return d;
    }));
    bars($('sim-bars'), r.rows.slice(0, 15), 'production', 'amt', '백만원');
    table('sim-table', [
      { key: 'code', label: '코드', fmt: 'text' }, { key: 'name', label: '산업', fmt: 'text' },
      { key: 'initial', label: '최초효과', unit: '백만원', fmt: 'amt' }, { key: 'direct', label: '직접효과', unit: '백만원', fmt: 'amt' },
      { key: 'indirect', label: '간접효과', unit: '백만원', fmt: 'amt' }, { key: 'production', label: '생산유발', unit: '백만원', fmt: 'amt' },
      { key: 'valueAdded', label: '부가가치유발', unit: '백만원', fmt: 'amt' }, { key: 'imports', label: '수입유발', unit: '백만원', fmt: 'amt' },
    ], r.rows, { sort: 'production' });
    $('sim-status').textContent = '계산 완료 (' + LEVELS[current].name + ' 기준)';
  } catch (e) { $('sim-status').textContent = '계산 실패: ' + e.message; }
}
$('sim-csv').onclick = () => csv('sim-table', '수요충격');

// ---------- ④ 연관효과 ----------
const TYPE_CLASS = { '중간재형(핵심)': 't1', '최종수요형': 't2', '기반산업형': 't3', '독립형': 't4' };
const TYPE_COLOR = { '중간재형(핵심)': '#c4621d', '최종수요형': '#2e6fc4', '기반산업형': '#2b8a4b', '독립형': '#8a9593' };
async function loadLinks() {
  const d = await cached('link', () => py('linkages'));
  drawScatter(d.rows);
  const cnt = {}; d.rows.forEach(r => cnt[r.type] = (cnt[r.type] || 0) + 1);
  cards($('link-types'), [
    ['중간재형(핵심): 영향력≥1, 감응도≥1', (cnt['중간재형(핵심)'] || 0) + '개', '파급도 크고 다른 산업에 원료도 많이 공급'],
    ['최종수요형: 영향력≥1, 감응도<1', (cnt['최종수요형'] || 0) + '개', '수요가 늘면 경제 전체를 끌어올림'],
    ['기반산업형: 영향력<1, 감응도≥1', (cnt['기반산업형'] || 0) + '개', '경기 확장 시 공급 병목 가능'],
    ['독립형: 둘 다 <1', (cnt['독립형'] || 0) + '개', '다른 산업과 연결이 약함'],
  ]);
  table('link-table', [
    { key: 'code', label: '코드', fmt: 'text' }, { key: 'name', label: '산업', fmt: 'text' }, { key: 'type', label: '유형', fmt: 'tag' },
    { key: 'backward', label: '영향력계수', unit: '무단위', fmt: 'f3' }, { key: 'forward', label: '감응도계수', unit: '무단위', fmt: 'f3' },
    { key: 'prodMult', label: '생산유발계수(열합)', unit: '배', fmt: 'f3' }, { key: 'vaMult', label: '부가가치유발계수', unit: '배', fmt: 'f3' },
    { key: 'impMult', label: '수입유발계수', unit: '배', fmt: 'f3' },
  ], d.rows, { sort: tables['link-table']?.sort || 'backward', filter: r => match($('link-search').value.trim(), r.code, r.name) });
}
$('link-search').oninput = () => { if (tables['link-table']) { drawTable('link-table'); cache[current]?.link && drawScatter(cache[current].link.rows); } };
$('link-csv').onclick = () => csv('link-table', '연관효과');
function drawScatter(rows) {
  const svg = $('scatter'), W = 720, H = 460, m = { l: 56, r: 20, t: 20, b: 46 };
  const xs = rows.map(r => r.backward), ys = rows.map(r => r.forward);
  // 감응도계수는 도소매·전력 등 일부 산업이 매우 커서 세로축을 로그 눈금으로 그린다
  const x0 = Math.min(0.5, ...xs) * 0.95, x1 = Math.max(1.5, ...xs) * 1.03;
  const ly0 = Math.log2(Math.min(0.5, ...ys) * 0.9), ly1 = Math.log2(Math.max(2, ...ys) * 1.15);
  const X = v => m.l + (v - x0) / (x1 - x0) * (W - m.l - m.r), Y = v => H - m.b - (Math.log2(v) - ly0) / (ly1 - ly0) * (H - m.t - m.b);
  const ns = 'http://www.w3.org/2000/svg';
  const mk = (tag, attrs, text) => { const e = document.createElementNS(ns, tag); for (const k in attrs) e.setAttribute(k, attrs[k]); if (text) e.textContent = text; return e; };
  const q = $('link-search').value.trim();
  const kids = [];
  const ticks = (a, b) => { const step = (b - a) > 3 ? 1 : 0.25; const t = []; for (let v = Math.ceil(a / step) * step; v <= b; v += step) t.push(+v.toFixed(2)); return t; };
  ticks(x0, x1).forEach(v => { kids.push(mk('line', { x1: X(v), x2: X(v), y1: m.t, y2: H - m.b, stroke: '#eef2f1' }), mk('text', { x: X(v), y: H - m.b + 16, 'text-anchor': 'middle', 'font-size': 11, fill: '#5b6b69' }, String(v))); });
  [0.125, 0.25, 0.5, 1, 2, 4, 8, 16, 32].filter(v => Math.log2(v) >= ly0 && Math.log2(v) <= ly1).forEach(v => { kids.push(mk('line', { x1: m.l, x2: W - m.r, y1: Y(v), y2: Y(v), stroke: '#eef2f1' }), mk('text', { x: m.l - 6, y: Y(v) + 4, 'text-anchor': 'end', 'font-size': 11, fill: '#5b6b69' }, String(v))); });
  kids.push(mk('line', { x1: X(1), x2: X(1), y1: m.t, y2: H - m.b, stroke: '#1d2b2a', 'stroke-dasharray': '4 3' }));
  kids.push(mk('line', { x1: m.l, x2: W - m.r, y1: Y(1), y2: Y(1), stroke: '#1d2b2a', 'stroke-dasharray': '4 3' }));
  kids.push(mk('text', { x: (W + m.l) / 2, y: H - 8, 'text-anchor': 'middle', 'font-size': 12, fill: '#1d2b2a' }, '영향력계수 (후방연관, 무단위) →'));
  kids.push(mk('text', { x: 14, y: (H - m.b + m.t) / 2, 'text-anchor': 'middle', 'font-size': 12, fill: '#1d2b2a', transform: `rotate(-90 14 ${(H - m.b + m.t) / 2})` }, '감응도계수 (전방연관, 무단위, 로그 눈금) →'));
  [['중간재형(핵심)', W - m.r - 4, m.t + 14, 'end'], ['기반산업형', m.l + 6, m.t + 14, 'start'], ['최종수요형', W - m.r - 4, H - m.b - 8, 'end'], ['독립형', m.l + 6, H - m.b - 8, 'start']]
    .forEach(([t, x, y, a]) => kids.push(mk('text', { x, y, 'text-anchor': a, 'font-size': 12, fill: TYPE_COLOR[t], 'font-weight': 600 }, t)));
  const big = Math.max(...rows.map(r => r.output));
  rows.forEach(r => {
    const hit = q && match(q, r.code, r.name);
    const c = mk('circle', { cx: X(r.backward), cy: Y(r.forward), r: hit ? 7 : 3 + 6 * Math.sqrt(r.output / big), fill: TYPE_COLOR[r.type], 'fill-opacity': q && !hit ? 0.15 : 0.7, stroke: hit ? '#1d2b2a' : '#fff', 'stroke-width': hit ? 2 : 0.6 });
    c.append(mk('title', {}, `${r.code} ${r.name}\n영향력 ${F.f3(r.backward)} · 감응도 ${F.f3(r.forward)}`));
    c.onmouseenter = () => $('link-hover').textContent = `${r.code} ${r.name} — 영향력계수 ${F.f3(r.backward)}, 감응도계수 ${F.f3(r.forward)}, 유형 ${r.type} (원 크기 = 총산출)`;
    kids.push(c);
  });
  if (rows.length <= 40 || q) rows.filter(r => rows.length <= 40 || match(q, r.code, r.name)).slice(0, 40).forEach(r =>
    kids.push(mk('text', { x: X(r.backward) + 6, y: Y(r.forward) - 5, 'font-size': 10, fill: '#33413f' }, r.name.length > 10 ? r.name.slice(0, 10) + '…' : r.name)));
  svg.replaceChildren(...kids);
}

// ---------- ⑤ 가격 파급 ----------
function togglePriceInputs() {
  const need = ['import_one', 'sector'].includes($('price-mode').value);
  $('price-search-wrap').style.visibility = need ? '' : 'hidden';
  $('price-sector-wrap').style.visibility = need ? '' : 'hidden';
}
$('price-mode').onchange = togglePriceInputs;
$('price-search').oninput = () => fill($('price-sector'), sectors.filter(s => match($('price-search').value.trim(), s.code, s.name)));
$('price-run').onclick = runPrice;
async function runPrice() {
  if (!current) { $('price-status').textContent = '먼저 위에서 자료를 불러오세요.'; return; }
  const mode = $('price-mode').value, rate = Number($('price-rate').value), code = $('price-sector').value;
  if (!Number.isFinite(rate)) { $('price-status').textContent = '상승률을 숫자로 입력하세요.'; return; }
  if (['import_one', 'sector'].includes(mode) && !code) { $('price-status').textContent = '대상 산업을 고르세요.'; return; }
  $('price-status').textContent = '계산 중…';
  try {
    const r = await py('price', { mode, rate, code });
    const target = ['import_one', 'sector'].includes(mode) ? (sectors.find(s => s.code === code) || {}).name : '';
    const label = { import_one: `수입 ${target} 가격 ${rate}% 상승`, import_all: `모든 수입품 가격 ${rate}% 상승`, sector: `국산 ${target} 가격 ${rate}% 인상`, wage: `임금 ${rate}% 상승`, va: `부가가치 ${rate}% 상승` }[mode];
    $('price-result').hidden = false;
    cards($('price-cards'), [
      ['충격', label, LEVELS[current].name + ' 기준'],
      ['소비자물가 영향(근사)', F.pct(r.avgConsumption), '% · 민간소비 지출액 가중평균'],
      ['생산자물가 영향(근사)', F.pct(r.avgOutput), '% · 총산출 가중평균'],
    ]);
    bars($('price-bars'), r.rows.slice(0, 15), 'change', 'pct', '%');
    table('price-table', [
      { key: 'code', label: '코드', fmt: 'text' }, { key: 'name', label: '산업', fmt: 'text' },
      { key: 'change', label: '가격 상승률', unit: '%', fmt: 'f4' },
    ], r.rows, { sort: 'change' });
    $('price-status').textContent = '계산 완료. 소비자물가 영향은 수입 소비재 직접 가격 상승을 포함하지 않는 국내생산품 기준 근사치입니다.';
  } catch (e) { $('price-status').textContent = '계산 실패: ' + e.message; }
}

// ---------- ⑥ 최종수요 항목 ----------
async function loadItems() {
  const d = await cached('items', () => py('demand_items'));
  table('items-table', [
    { key: 'name', label: '최종수요 항목', fmt: 'text' }, { key: 'demand', label: '최종수요액', unit: '백만원', fmt: 'int' },
    { key: 'production', label: '생산유발액', unit: '백만원', fmt: 'int' }, { key: 'valueAdded', label: '부가가치유발액', unit: '백만원', fmt: 'int' },
    { key: 'imports', label: '수입유발액', unit: '백만원', fmt: 'int' }, { key: 'prodCoef', label: '생산유발계수', unit: '배', fmt: 'f3' },
    { key: 'vaCoef', label: '부가가치유발계수', unit: '배', fmt: 'f3' }, { key: 'impCoef', label: '수입유발계수', unit: '배', fmt: 'f3' },
  ], d.items, { sort: null });
  table('dep-table', [
    { key: 'code', label: '코드', fmt: 'text' }, { key: 'name', label: '산업', fmt: 'text' },
    ...d.itemNames.map(n => ({ key: n, label: n, unit: '%', fmt: 'pct' })),
  ], d.dependency, { sort: tables['dep-table']?.sort || '수출', filter: r => match($('dep-search').value.trim(), r.code, r.name) });
}
$('dep-search').oninput = () => tables['dep-table'] && drawTable('dep-table');
$('dep-csv').onclick = () => csv('dep-table', '최종수요의존도');

// ---------- ⑦ 분류 비교·분류표 ----------
async function loadClassification() {
  try {
    classRows = await (await fetch('./data/classification.json')).json();
    fillCmp(); drawMap();
  } catch (e) { $('cmp-status').textContent = '분류표를 불러오지 못했습니다: ' + e.message; }
}
function fillCmp() {
  const q = $('cmp-search').value.trim();
  fill($('cmp-sector'), classRows.filter(r => match(q, r[0], r[1])).map(r => ({ code: r[0], name: r[1] })));
}
$('cmp-search').oninput = fillCmp;
function drawMap() {
  const rows = classRows.map(r => ({ b: r[0], bn: r[1], s: r[2], sn: r[3], m: r[4], mn: r[5], l: r[6], ln: r[7] }));
  table('map-table', [
    { key: 'b', label: '기본부문', fmt: 'text' }, { key: 'bn', label: '기본부문명', fmt: 'text' },
    { key: 's', label: '소분류', fmt: 'text' }, { key: 'sn', label: '소분류명', fmt: 'text' },
    { key: 'm', label: '중분류', fmt: 'text' }, { key: 'mn', label: '중분류명', fmt: 'text' },
    { key: 'l', label: '대분류', fmt: 'text' }, { key: 'ln', label: '대분류명', fmt: 'text' },
  ], rows, { sort: 'b', dir: 1, filter: r => match($('map-search').value.trim(), r.b, r.bn, r.s, r.sn, r.m, r.mn, r.l, r.ln) });
}
$('map-search').oninput = () => tables['map-table'] && drawTable('map-table');
$('cmp-run').onclick = async () => {
  const code = $('cmp-sector').value; const row = classRows.find(r => r[0] === code);
  if (!row) { $('cmp-status').textContent = '기본부문 산업을 고르세요.'; return; }
  if (busy) return; busy = true; setButtons(true);
  try {
    if (!worker) startWorker();
    for (const lv of ['large', 'mid', 'small', 'basic']) {
      if (loadedLevels.has(lv)) continue;
      $('cmp-status').textContent = LEVELS[lv].name + ' 불러오는 중…' + (lv === 'basic' ? ' (기본부문은 파일이 커서 30초 이상 걸릴 수 있습니다)' : '');
      const buf = await fetchBuffer(lv);
      await send('load', { label: lv, name: LEVELS[lv].name, buffer: buf }, [buf]);
      loadedLevels.add(lv); markLoaded();
    }
    const r = await py('compare', { large: row[6], mid: row[4], small: row[2], basic: row[0] });
    if (current) { await py('use', current); const i = await py('info'); setStatus(`준비 완료 · ${LEVELS[current].name} ${i.n}개 부문 (비교용으로 다른 분류도 불러와 두었습니다. 위에서 바로 전환할 수 있습니다)`); }
    const order = { large: 0, mid: 1, small: 2, basic: 3 };
    const rows = r.rows.sort((a, b) => order[a.label] - order[b.label]).map(x => ({ ...x, level: LEVELS[x.label].name }));
    table('cmp-table', [
      { key: 'level', label: '분류', fmt: 'text' }, { key: 'n', label: '부문 수', fmt: 'int' }, { key: 'code', label: '코드', fmt: 'text' },
      { key: 'name', label: '산업', fmt: 'text' }, { key: 'output', label: '총산출', unit: '백만원', fmt: 'int' },
      { key: 'prodMult', label: '생산유발계수', unit: '배', fmt: 'f3' }, { key: 'vaMult', label: '부가가치유발계수', unit: '배', fmt: 'f3' },
      { key: 'impMult', label: '수입유발계수', unit: '배', fmt: 'f3' }, { key: 'backward', label: '영향력계수', unit: '무단위', fmt: 'f3' },
      { key: 'forward', label: '감응도계수', unit: '무단위', fmt: 'f3' },
    ], rows, { sort: null });
    const b = rows.find(x => x.label === 'basic'), l = rows.find(x => x.label === 'large');
    $('cmp-status').textContent = b && l ? `"${b.name}"의 생산유발계수는 기본부문 ${F.f3(b.prodMult)}배, 대분류("${l.name}") ${F.f3(l.prodMult)}배로 ${F.pct(Math.abs(l.prodMult / b.prodMult - 1) * 100)}% 차이가 납니다. 분석 목적에 맞는 분류 수준을 고르는 것이 중요합니다.` : '비교 완료';
    if (!current) { setStatus('비교용으로 4개 분류를 모두 불러왔습니다. 위에서 분석할 분류를 고르고 "선택한 분류 불러오기"를 누르세요.'); }
  } catch (e) { $('cmp-status').textContent = '비교 실패: ' + e.message; }
  finally { busy = false; setButtons(false); }
};

loadClassification();
togglePriceInputs();
renderBasket();
