/* 화면 동작: Worker(Pyodide) 호출 → 결과 표시.  계산은 모두 model.py 에서 수행한다. */
'use strict';

const LEVELS = [['large', '대분류', '33개 부문'], ['mid', '중분류', '83개 부문'], ['small', '소분류', '165개 부문'], ['basic', '기본부문', '380개 부문']];
const LABEL = Object.fromEntries(LEVELS.map(([k, n]) => [k, n]));
const FILES = { large: 'data/io-large.xlsx', mid: 'data/io-mid.xlsx', small: 'data/io-small.xlsx', basic: 'data/io-basic.xlsx' };
const $ = (s, r = document) => r.querySelector(s);
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const fmt = (n, d = 1) => (n == null || !isFinite(n)) ? '–' : Number(n).toLocaleString('ko-KR', { minimumFractionDigits: d, maximumFractionDigits: d });
const css = (v) => getComputedStyle(document.documentElement).getPropertyValue(v).trim();

const S = { tab: 'data', level: null, loaded: {}, tables: {}, ready: false, busy: false, logs: [],
  q: '', sort: 'output', sortDir: -1, sel: null, mat: { kind: 'L', rq: '', cq: '' },
  rankMetric: 'prodMult', shocks: [], price: { code: null, pct: 10 }, fdIdx: 3, cmp: { large: 'C09', lv: 'basic' } };
let charts = [];
const killCharts = () => { charts.forEach((c) => c.destroy()); charts = []; };
const mk = (el, cfg) => { Chart.defaults.color = css('--mute'); Chart.defaults.borderColor = css('--line'); const c = new Chart(el, cfg); charts.push(c); return c; };

/* ------------------------------ Worker 통신 ------------------------------ */
const worker = new Worker('worker.js');
const pending = new Map(); let seq = 0;
worker.onmessage = (e) => {
  const m = e.data;
  if (m.type === 'progress') return log(m.msg);
  const p = pending.get(m.id); if (!p) return; pending.delete(m.id);
  m.error ? p.reject(new Error(m.error)) : p.resolve(m.result);
};
worker.onerror = (e) => log('오류: ' + (e.message || '워커를 시작하지 못했습니다'));
const send = (msg, transfer) => new Promise((resolve, reject) => { const id = ++seq; pending.set(id, { resolve, reject }); worker.postMessage({ id, ...msg }, transfer || []); });
const py = (fn, ...args) => send({ cmd: 'call', fn, args });

function log(msg) {
  S.logs.push(msg); if (S.logs.length > 60) S.logs.shift();
  const el = $('#log'); if (el) { el.textContent = S.logs.join('\n'); el.scrollTop = el.scrollHeight; }
}

async function ensureReady() {
  if (S.ready) return;
  await send({ cmd: 'init' }); S.ready = true; log('Python 준비 완료');
}

async function loadLevel(level, buffer) {
  if (S.busy) return;
  S.busy = true; render();
  try {
    await ensureReady();
    const meta = buffer ? await send({ cmd: 'loadBuffer', level, buffer }, [buffer]) : await send({ cmd: 'loadUrl', level, url: FILES[level] });
    S.loaded[level] = meta;
    S.tables[level] = await py('sector_table', level);
    S.level = S.level && S.loaded[S.level] ? S.level : level;
    if (level === S.level) { S.shocks = []; S.sel = null; S.price.code = null; }
  } catch (err) { log('오류: ' + err.message); alert('불러오기 실패: ' + err.message); }
  S.busy = false; render();
}
async function loadAll() { for (const [k] of LEVELS) if (!S.loaded[k]) await loadLevel(k); }

/* ------------------------------ 공통 UI ------------------------------ */
const TABS = [['data', '① 자료 불러오기'], ['explore', '② 산업·시트 탐색'], ['matrix', '③ 행렬 조회'], ['key', '④ 구조·핵심산업'],
  ['sim', '⑤ 수요충격 시나리오'], ['price', '⑥ 가격 파급'], ['fd', '⑦ 최종수요 항목별'], ['cmp', '⑧ 분류 수준 비교']];
function renderTabs() {
  $('#tabs').innerHTML = TABS.map(([k, n]) => `<button role="tab" aria-selected="${S.tab === k}" data-k="${k}">${n}</button>`).join('');
}
$('#tabs').onclick = (e) => { const k = e.target.dataset.k; if (k) { S.tab = k; render(); } };

function renderLevelBar() {
  const bar = $('#levelBar'); const any = Object.keys(S.loaded).length;
  if (S.tab === 'data' || !any) { bar.innerHTML = ''; return; }
  bar.innerHTML = '<span class="badge mute" style="margin:0">분석 대상</span><div class="seg">' + LEVELS.map(([k, n]) => `<button data-l="${k}" class="${S.level === k ? 'on' : ''}" ${S.loaded[k] ? '' : 'disabled'}>${n}</button>`).join('') + '</div>' +
    (S.level && S.level !== 'large' ? '<span class="badge">취업·고용 지표는 상위 대분류 취업계수를 적용한 추정치</span>' : '');
  bar.onclick = (e) => { const l = e.target.dataset.l; if (l && S.loaded[l]) { S.level = l; S.shocks = []; S.sel = null; S.price.code = null; render(); } };
}

function render() {
  killCharts(); renderTabs(); renderLevelBar();
  const v = $('#view');
  const needData = S.tab !== 'data' && !(S.level && S.tables[S.level]);
  if (needData) { v.innerHTML = '<div class="card empty">먼저 <b>① 자료 불러오기</b>에서 투입산출표를 불러와 주세요.</div>'; return; }
  ({ data: viewData, explore: viewExplore, matrix: viewMatrix, key: viewKey, sim: viewSim, price: viewPrice, fd: viewFd, cmp: viewCmp })[S.tab](v);
}
const T = () => S.tables[S.level];
const rowsOf = () => T().rows;
const sectorLabel = (r) => `${r.code} · ${r.name}`;
const emptyNote = () => S.level !== 'large' ? '<span class="badge">추정</span>' : '';

/* ------------------------------ ① 자료 ------------------------------ */
function viewData(v) {
  const loadedKeys = Object.keys(S.loaded);
  v.innerHTML = `
  <div class="card"><h2>투입산출표 불러오기</h2>
    <p class="sub">GitHub 저장소의 <code>data/</code> 폴더에 있는 한국은행 엑셀을 브라우저로 내려받아 Python(openpyxl·numpy; openpyxl은 PyPI에서 micropip으로 설치)으로 읽고 계산합니다. 첫 실행에는 Python 환경 내려받기에 수십 초가 걸릴 수 있고, 기본부문표(약 12MB)는 더 오래 걸립니다.</p>
    <div class="grid2" style="grid-template-columns:repeat(auto-fit,minmax(220px,1fr))">${LEVELS.map(([k, n, d]) => `
      <div class="lv ${S.loaded[k] ? 'done' : ''}"><b>${n}</b><small>${d} · ${S.loaded[k] ? '불러옴 ✓' : '미로딩'}</small>
        <button class="btn ${S.loaded[k] ? 'ghost' : ''}" data-load="${k}" ${S.busy ? 'disabled' : ''}>${S.loaded[k] ? '다시 불러오기' : '엑셀 불러오기'}</button></div>`).join('')}
    </div>
    <div class="controls" style="margin-top:12px">
      <button class="btn ghost" id="all" ${S.busy ? 'disabled' : ''}>4개 분류 모두 불러오기</button>
      <label class="f">또는 내 엑셀 올리기(같은 양식)
        <select id="upl">${LEVELS.map(([k, n]) => `<option value="${k}">${n}</option>`).join('')}</select>
        <input type="file" id="file" accept=".xlsx" ${S.busy ? 'disabled' : ''}></label>
    </div>
    ${S.busy ? '<p class="sub">⏳ 처리 중입니다. 화면은 계속 사용할 수 있습니다.</p>' : ''}
    <div class="log" id="log">${esc(S.logs.join('\n')) || '대기 중'}</div>
  </div>
  ${loadedKeys.map((k) => metaCard(k)).join('')}`;
  v.querySelectorAll('[data-load]').forEach((b) => b.onclick = () => loadLevel(b.dataset.load));
  $('#all').onclick = loadAll;
  $('#file').onchange = (e) => { const f = e.target.files[0]; if (f) f.arrayBuffer().then((buf) => loadLevel($('#upl').value, buf)); };
}

function metaCard(k) {
  const m = S.loaded[k];
  const chk = (m.checks || []).map((c) => c.maxDiff == null ? `<li>${esc(c.name)}: ${esc(c.note || '')}</li>` :
    `<li>${esc(c.name)}: 공식 시트와 최대 차이 <b>${c.maxDiff.toExponential(1)}</b> ${c.maxDiff < 1e-8 ? '<span class="badge ok">일치</span>' : '<span class="badge">차이 있음</span>'}</li>`).join('');
  return `<div class="card"><h2>${m.label} <span class="badge mute">${m.n}개 부문</span></h2>
    <p class="sub">총산출 합계 ${fmt(m.totalOutput / 1e6, 1)}조원(백만원 ÷ 1,000,000) · 수급균형 검증 오차 ${m.balanceError.toExponential(1)} (L·최종수요 ≈ 총산출)</p>
    <ul style="margin:0 0 8px;padding-left:18px">${chk}</ul>
    <h3>엑셀 시트 목록</h3>
    <div class="tscroll"><table><thead><tr><th class="l">시트</th><th class="l">내용</th><th class="l">단위</th><th>행×열</th></tr></thead><tbody>
    ${(m.catalog || []).map((s) => `<tr><td class="l">${esc(s.sheet)}</td><td class="l" style="white-space:normal">${esc(s.desc)}</td><td class="l">${esc(s.unit)}</td><td>${s.rows}×${s.cols}</td></tr>`).join('')}
    </tbody></table></div></div>`;
}

/* ------------------------------ ② 산업·시트 탐색 ------------------------------ */
const COLS = [['output', '총산출(억원)', (r) => fmt(r.output / 100, 0)], ['vaRate', '부가가치율(%)', (r) => fmt(r.vaRate * 100, 1)],
  ['interRate', '중간투입률(%)', (r) => fmt(r.interRate * 100, 1)], ['impDep', '수입의존도(%)', (r) => fmt(r.impDep * 100, 1)],
  ['exportRate', '수출률(%)', (r) => fmt(r.exportRate * 100, 1)], ['prodMult', '생산유발', (r) => fmt(r.prodMult, 3)],
  ['vaMult', '부가가치유발', (r) => fmt(r.vaMult, 3)], ['impMult', '수입유발', (r) => fmt(r.impMult, 3)],
  ['infl', '영향력', (r) => fmt(r.infl, 2)], ['sens', '감응도', (r) => fmt(r.sens, 2)], ['empMult', '취업유발(명/10억)', (r) => fmt(r.empMult, 1)]];

function viewExplore(v) {
  v.innerHTML = `<div class="card"><h2>${LABEL[S.level]} 산업 목록 · 구조 지표</h2>
    <p class="sub">코드·산업명·상위분류로 검색하고 열 제목을 눌러 정렬하세요. 행을 누르면 아래에 투입·판매 구조가 나옵니다. 금액은 <b>억원</b>, 비율은 <b>%</b>, 유발계수는 <b>최종수요 1원당 원</b>, 취업유발은 <b>최종수요 10억원당 명</b>${emptyNote()}입니다.</p>
    <div class="controls"><input type="search" id="q" placeholder="산업명·코드 검색" value="${esc(S.q)}" style="min-width:240px"><span id="cnt" class="sub" style="margin:0"></span></div>
    <div class="tscroll" id="tw"></div></div><div id="detail"></div>`;
  const draw = () => {
    const q = S.q.trim().toLowerCase();
    let rows = rowsOf().filter((r) => !q || [r.code, r.name, r.large, r.mid, r.small].some((t) => (t || '').toLowerCase().includes(q)));
    rows = rows.slice().sort((a, b) => S.sortDir * ((a[S.sort] ?? 0) - (b[S.sort] ?? 0) || 0));
    $('#cnt').textContent = `${rows.length}개 부문`;
    $('#tw').innerHTML = `<table><thead><tr><th class="l">코드</th><th class="l">산업</th><th class="l">대분류</th>${COLS.map(([k, n]) => `<th data-s="${k}" class="${S.sort === k ? 'sorted' : ''}">${n}</th>`).join('')}</tr></thead><tbody>` +
      rows.slice(0, 400).map((r) => `<tr class="click ${S.sel === r.code ? 'sel' : ''}" data-c="${esc(r.code)}"><td class="l">${esc(r.code)}</td><td class="l">${esc(r.name)}</td><td class="l" style="color:var(--mute)">${esc(r.large)}</td>${COLS.map(([, , f]) => `<td>${f(r)}</td>`).join('')}</tr>`).join('') + '</tbody></table>';
    $('#tw').querySelectorAll('th[data-s]').forEach((th) => th.onclick = () => { S.sortDir = S.sort === th.dataset.s ? -S.sortDir : -1; S.sort = th.dataset.s; draw(); });
    $('#tw').querySelectorAll('tr.click').forEach((tr) => tr.onclick = () => { S.sel = tr.dataset.c; draw(); showDetail(); });
  };
  $('#q').oninput = (e) => { S.q = e.target.value; draw(); };
  draw(); if (S.sel) showDetail();
}

async function showDetail() {
  const el = $('#detail'); if (!el) return;
  const d = await py('sector_detail', S.level, S.sel, 10);
  const costTot = d.cost.reduce((a, b) => a + b[1], 0) || 1;
  const fdTot = d.finalDemand.reduce((a, b) => a + b[1], 0) || 1;
  const bars = (arr, tot) => arr.map(([n, a]) => `<tr><td class="l">${esc(n)}</td><td>${fmt(a / 100, 0)}</td><td>${fmt(a / tot * 100, 1)}%</td><td class="l"><span class="bar" style="width:${Math.max(0, a / tot * 120)}px"></span></td></tr>`).join('');
  const partners = (arr, key) => arr.map((p) => `<tr><td class="l">${esc(p.name)}</td><td>${fmt(p.amount / 100, 0)}</td><td>${fmt(p.share * 100, 1)}%</td></tr>`).join('');
  el.innerHTML = `<div class="card"><h2>${esc(d.name)} <span class="badge mute">${esc(d.code)}</span></h2>
    <p class="sub">총산출 ${fmt(d.output / 100, 0)}억원 · 중간수요(판매) ${fmt(d.intermediateSales / 100, 0)}억원. 표의 금액 단위는 억원입니다.</p>
    <div class="grid2"><div><h3>투입 구조 (비용 구성, 총투입 대비)</h3><table><thead><tr><th class="l">항목</th><th>억원</th><th>비중</th><th class="l"></th></tr></thead><tbody>${bars(d.cost, costTot)}</tbody></table></div>
    <div><h3>최종수요 구성 (총산출 기준 판매처)</h3><table><thead><tr><th class="l">항목</th><th>억원</th><th>비중</th><th class="l"></th></tr></thead><tbody>${bars(d.finalDemand, fdTot)}</tbody></table></div></div>
    <div class="grid3"><div><h3>주요 공급 산업 (후방연쇄)</h3><table><thead><tr><th class="l">산업</th><th>억원</th><th>투입 비중</th></tr></thead><tbody>${partners(d.suppliers)}</tbody></table></div>
    <div><h3>주요 판매 산업 (전방연쇄)</h3><table><thead><tr><th class="l">산업</th><th>억원</th><th>중간수요 비중</th></tr></thead><tbody>${partners(d.buyers)}</tbody></table></div>
    <div><h3>이 산업 최종수요 1원의 생산유발</h3><table><thead><tr><th class="l">유발 산업</th><th>계수</th></tr></thead><tbody>${d.spill.map((p) => `<tr><td class="l">${esc(p.name)}</td><td>${fmt(p.coef, 4)}</td></tr>`).join('')}</tbody></table></div></div></div>`;
  el.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
}

/* ------------------------------ ③ 행렬 조회 ------------------------------ */
const KINDS = [['Z', '총거래표 (백만원)'], ['D', '국산거래표 (백만원)'], ['M', '수입거래표 (백만원)'], ['A', '총투입계수 A (원/원)'], ['Ad', '국산투입계수 Ad (원/원)'], ['Am', '수입투입계수 Am (원/원)'], ['L', '생산유발계수 L (원/원)']];
function viewMatrix(v) {
  v.innerHTML = `<div class="card"><h2>투입산출표 시트(행렬) 조회</h2>
    <p class="sub">행(공급 산업)과 열(구입 산업)을 각각 검색해 부분 표를 봅니다. 쉼표로 여러 개 입력할 수 있고(예: <code>반도체, 전자</code>), 비우면 총산출 상위 부문이 나옵니다. 거래표는 <b>백만원</b>, 계수표는 <b>원/원</b>(열 산업이 1원 생산하기 위해 행 산업 제품이 얼마 필요한가)입니다.</p>
    <div class="controls"><label class="f">표 <select id="k">${KINDS.map(([k, n]) => `<option value="${k}" ${k === S.mat.kind ? 'selected' : ''}>${n}</option>`).join('')}</select></label>
    <label class="f">행 검색 <input type="search" id="rq" value="${esc(S.mat.rq)}"></label><label class="f">열 검색 <input type="search" id="cq" value="${esc(S.mat.cq)}"></label>
    <button class="btn" id="go">조회</button></div><div id="mv"></div></div>`;
  const run = async () => {
    S.mat = { kind: $('#k').value, rq: $('#rq').value, cq: $('#cq').value };
    const m = await py('matrix_view', S.level, S.mat.kind, S.mat.rq, S.mat.cq, 25);
    const isCoef = ['A', 'Ad', 'Am', 'L'].includes(S.mat.kind);
    const f = (x) => isCoef ? fmt(x, 4) : fmt(x, 0);
    $('#mv').innerHTML = `<p class="sub">${esc(m.title)} · 단위 ${esc(m.unit)} · 행 ${m.rows.length}${m.rowMatches != null ? `/${m.rowMatches}` : ''}개 × 열 ${m.cols.length}${m.colMatches != null ? `/${m.colMatches}` : ''}개 표시 (최대 ${m.limit})</p>
      <div class="tscroll wide"><table><thead><tr><th class="l">행 \\ 열</th>${m.cols.map((c) => `<th title="${esc(c[0])}">${esc(c[1])}</th>`).join('')}</tr></thead><tbody>
      ${m.rows.map((r, i) => `<tr><td class="l"><b>${esc(r[1])}</b> <small style="color:var(--mute)">${esc(r[0])}</small></td>${m.data[i].map((x) => `<td>${f(x)}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`;
  };
  $('#go').onclick = run; $('#k').onchange = run; ['rq', 'cq'].forEach((id) => $('#' + id).onkeydown = (e) => e.key === 'Enter' && run());
  run();
}

/* ------------------------------ ④ 구조·핵심산업 ------------------------------ */
const RANKM = { prodMult: ['생산유발계수', 3], vaMult: ['부가가치유발계수', 3], impMult: ['수입유발계수', 3], infl: ['영향력계수', 2], sens: ['감응도계수', 2],
  vaRate: ['부가가치율', 3], impDep: ['수입의존도', 3], exportRate: ['수출률', 3], empMult: ['취업유발계수(명/10억원)', 1] };
function viewKey(v) {
  const rows = rowsOf().filter((r) => r.output > 0); const m = S.rankMetric; const [mn, dg] = RANKM[m];
  const key = rows.filter((r) => r.infl > 1 && r.sens > 1);
  const top = rows.slice().sort((a, b) => b[m] - a[m]).slice(0, 20);
  v.innerHTML = `<div class="card"><h2>영향력·감응도 사분면 (핵심 산업 분류)</h2>
    <p class="sub">영향력계수 = 열합(후방연쇄)/전 산업 평균, 감응도계수 = 행합(전방연쇄)/전 산업 평균 (무차원, 평균=1). 원 크기 = 총산출. 오른쪽 위(둘 다 1 초과)는 다른 산업을 끌어올리면서 동시에 영향을 많이 받는 <b>핵심 산업</b>입니다.</p>
    <div class="chartbox" style="height:480px"><canvas id="sc"></canvas></div>
    <div class="insight">핵심 산업 ${key.length}개: ${key.sort((a, b) => b.output - a.output).slice(0, 8).map((r) => esc(r.name)).join(', ')}${key.length > 8 ? ' 등' : ''}</div></div>
  <div class="card"><h2>지표별 상위 20 ${m === 'empMult' ? emptyNote() : ''}</h2>
    <div class="controls"><label class="f">지표 <select id="rm">${Object.entries(RANKM).map(([k, [n]]) => `<option value="${k}" ${k === m ? 'selected' : ''}>${n}</option>`).join('')}</select></label></div>
    <div class="chartbox" style="height:${top.length * 24 + 50}px"><canvas id="rk"></canvas></div></div>`;
  const guide = { id: 'g', afterDraw(ch) { const { ctx, chartArea: a, scales: { x, y } } = ch; ctx.save(); ctx.setLineDash([5, 4]); ctx.strokeStyle = css('--mute');
    ctx.beginPath(); ctx.moveTo(x.getPixelForValue(1), a.top); ctx.lineTo(x.getPixelForValue(1), a.bottom); ctx.moveTo(a.left, y.getPixelForValue(1)); ctx.lineTo(a.right, y.getPixelForValue(1)); ctx.stroke(); ctx.restore(); } };
  const maxO = Math.max(...rows.map((r) => r.output));
  mk($('#sc'), { type: 'bubble', plugins: [guide], data: { datasets: [
    { label: '핵심 산업', data: rows.filter((r) => r.infl > 1 && r.sens > 1).map((r) => ({ x: r.infl, y: r.sens, r: 3 + 14 * Math.sqrt(r.output / maxO), r0: r })), backgroundColor: css('--accent2') + 'bb' },
    { label: '기타', data: rows.filter((r) => !(r.infl > 1 && r.sens > 1)).map((r) => ({ x: r.infl, y: r.sens, r: 3 + 14 * Math.sqrt(r.output / maxO), r0: r })), backgroundColor: css('--accent') + '66' }] },
    options: { maintainAspectRatio: false, plugins: { tooltip: { callbacks: { label: (c) => { const r = c.raw.r0; return [r.name, `영향력 ${fmt(r.infl, 2)} · 감응도 ${fmt(r.sens, 2)}`, `총산출 ${fmt(r.output / 100, 0)}억원`]; } } } },
      scales: { x: { title: { display: true, text: '영향력계수 (평균=1)' } }, y: { title: { display: true, text: '감응도계수 (평균=1)' } } } } });
  mk($('#rk'), { type: 'bar', data: { labels: top.map((r) => r.name), datasets: [{ data: top.map((r) => r[m]), backgroundColor: css('--accent') }] },
    options: { indexAxis: 'y', maintainAspectRatio: false, plugins: { legend: { display: false }, tooltip: { callbacks: { label: (c) => `${mn}: ${fmt(c.raw, dg)}` } } }, scales: { y: { ticks: { autoSkip: false, font: { size: 11 } } } } } });
  $('#rm').onchange = (e) => { S.rankMetric = e.target.value; render(); };
}

/* ------------------------------ 산업 선택 입력 ------------------------------ */
function pickerHtml(id, value) {
  const dl = `<datalist id="dl-${id}">${rowsOf().map((r) => `<option value="${esc(sectorLabel(r))}"></option>`).join('')}</datalist>`;
  const cur = rowsOf().find((r) => r.code === value);
  return `<input type="text" id="${id}" list="dl-${id}" value="${esc(cur ? sectorLabel(cur) : '')}" placeholder="산업 검색 후 선택" style="min-width:260px">${dl}`;
}
function parsePick(el) { const c = el.value.split(' · ')[0].trim(); return rowsOf().find((r) => r.code === c)?.code || null; }
const topSector = () => rowsOf().slice().sort((a, b) => b.output - a.output)[0].code;

/* ------------------------------ ⑤ 시나리오 ------------------------------ */
function viewSim(v) {
  if (!S.shocks.length) S.shocks = [{ code: topSector(), amount: 1000 }];
  v.innerHTML = `<div class="card"><h2>수요충격 시나리오 (최종수요 증감)</h2>
    <p class="sub">산업별 <b>국산품 최종수요</b> 증감액(<b>억원</b>, 음수 가능)을 입력하면 L=(I−A<sub>d</sub>)<sup>−1</sup>로 총산출·부가가치·중간재 수입·취업 유발을 계산합니다. 결과 금액 단위는 억원, 취업은 명(전일제 환산)${emptyNote()}입니다. 수입유발은 중간재 수입만 포함합니다.</p>
    <div id="shocks"></div><div class="controls"><button class="btn ghost" id="add">+ 산업 추가</button><button class="btn" id="run">분석 실행</button></div></div><div id="simout"></div>`;
  const drawShocks = () => {
    $('#shocks').innerHTML = S.shocks.map((s, i) => `<div class="shock">${pickerHtml('p' + i, s.code)}<label class="f"><input type="number" id="a${i}" value="${s.amount}" step="100" style="width:130px"> 억원</label><button class="btn ghost" data-rm="${i}">삭제</button></div>`).join('');
    $('#shocks').querySelectorAll('[data-rm]').forEach((b) => b.onclick = () => { collect(); S.shocks.splice(+b.dataset.rm, 1); if (!S.shocks.length) S.shocks = [{ code: topSector(), amount: 1000 }]; drawShocks(); });
  };
  const collect = () => { S.shocks = S.shocks.map((s, i) => ({ code: parsePick($('#p' + i)) || s.code, amount: +$('#a' + i).value || 0 })); };
  $('#add').onclick = () => { collect(); S.shocks.push({ code: topSector(), amount: 1000 }); drawShocks(); };
  $('#run').onclick = async () => { collect(); const r = await py('simulate', S.level, S.shocks); showSim(r); };
  drawShocks(); $('#run').click();
}
function showSim(r) {
  const unit = '억원';
  $('#simout').innerHTML = `<div class="card"><h2>결과</h2>
    <div class="res"><div><span>입력 최종수요</span><b>${fmt(r.demand, 0)}${unit}</b></div><div><span>총산출(생산) 유발액</span><b>${fmt(r.output, 0)}${unit}</b></div>
    <div><span>부가가치 유발액</span><b>${fmt(r.va, 0)}${unit}</b></div><div><span>수입(중간재) 유발액</span><b>${fmt(r.imp, 0)}${unit}</b></div>
    <div><span>취업 유발${r.employmentEstimated ? ' (추정)' : ''}</span><b>${fmt(r.jobs, 0)}명</b></div><div><span>임금근로자 유발${r.employmentEstimated ? ' (추정)' : ''}</span><b>${fmt(r.wage, 0)}명</b></div></div>
    <div class="insight">승수: 생산 ${fmt(r.mult.output, 3)} · 부가가치 ${fmt(r.mult.va, 3)} · 수입 ${fmt(r.mult.imp, 3)} (최종수요 1원당 원), 취업 ${fmt(r.mult.jobsPer10bn, 2)}명/10억원</div>
    <div class="grid2"><div class="chartbox" style="height:420px"><canvas id="c1"></canvas></div>
    <div><h3>대분류별 파급 (상위 15)</h3><div class="tscroll"><table><thead><tr><th class="l">대분류</th><th>생산(억원)</th><th>부가가치(억원)</th><th>취업(명)</th></tr></thead><tbody>
    ${r.groups.map((g) => `<tr><td class="l">${esc(g.name)}</td><td>${fmt(g.output, 0)}</td><td>${fmt(g.va, 0)}</td><td>${fmt(g.jobs, 0)}</td></tr>`).join('')}</tbody></table></div></div></div>
    <h3>산업별 파급 상위 25</h3><div class="tscroll"><table><thead><tr><th class="l">산업</th><th>직접수요(억원)</th><th>생산(억원)</th><th>부가가치(억원)</th><th>수입(억원)</th><th>취업(명)</th></tr></thead><tbody>
    ${r.rows.map((x) => `<tr><td class="l">${esc(x.name)}</td><td>${fmt(x.direct, 0)}</td><td>${fmt(x.output, 0)}</td><td>${fmt(x.va, 0)}</td><td>${fmt(x.imp, 0)}</td><td>${fmt(x.jobs, 0)}</td></tr>`).join('')}</tbody></table></div></div>`;
  const top = r.rows.slice(0, 15);
  mk($('#c1'), { type: 'bar', data: { labels: top.map((x) => x.name), datasets: [{ label: '생산유발액(억원)', data: top.map((x) => x.output), backgroundColor: css('--accent') }, { label: '부가가치유발액(억원)', data: top.map((x) => x.va), backgroundColor: css('--accent2') }] },
    options: { indexAxis: 'y', maintainAspectRatio: false, plugins: { legend: { position: 'bottom' }, title: { display: true, text: '산업별 유발액 상위 15 (억원)' } }, scales: { y: { ticks: { autoSkip: false, font: { size: 11 } } } } } });
}

/* ------------------------------ ⑥ 가격 파급 ------------------------------ */
function viewPrice(v) {
  if (!S.price.code) S.price.code = (rowsOf().find((r) => /전력|전기/.test(r.name)) || rowsOf()[0]).code;
  v.innerHTML = `<div class="card"><h2>비용(가격) 파급 분석</h2>
    <p class="sub">한 산업의 제품가격(예: 전력요금)이 오를 때 국산 투입계수(A<sub>d</sub>)를 통해 다른 산업 제품가격이 얼마나 오르는지 계산합니다. 입력·출력 단위는 <b>%</b>이며, 부가가치율 등 다른 비용은 고정, 수입품 가격은 불변이라고 가정한 레온티에프 가격모형입니다.</p>
    <div class="controls">${pickerHtml('pp', S.price.code)}<label class="f"><input type="number" id="pct" value="${S.price.pct}" step="1" style="width:90px"> % 상승</label><button class="btn" id="go">분석 실행</button></div><div id="pout"></div></div>`;
  const run = async () => {
    S.price.code = parsePick($('#pp')) || S.price.code; S.price.pct = +$('#pct').value || 0;
    const r = await py('price_shock', S.level, S.price.code, S.price.pct);
    $('#pout').innerHTML = `<div class="res"><div><span>충격</span><b>${esc(r.name)} +${fmt(r.pct, 1)}%</b></div>
      <div><span>민간소비 가중 물가 상승(%)</span><b>${fmt(r.consumerAvg, 3)}%</b></div><div><span>최종수요 가중 물가 상승(%)</span><b>${fmt(r.finalDemandAvg, 3)}%</b></div></div>
      <div class="chartbox" style="height:${r.rows.length * 24 + 50}px"><canvas id="pc"></canvas></div>`;
    mk($('#pc'), { type: 'bar', data: { labels: r.rows.map((x) => x.name), datasets: [{ data: r.rows.map((x) => x.dp), backgroundColor: css('--accent2') }] },
      options: { indexAxis: 'y', maintainAspectRatio: false, plugins: { legend: { display: false }, title: { display: true, text: '가격 상승률(%) 상위 산업' } }, scales: { y: { ticks: { autoSkip: false, font: { size: 11 } } } } } });
  };
  $('#go').onclick = run; run();
}

/* ------------------------------ ⑦ 최종수요 항목별 ------------------------------ */
async function viewFd(v) {
  const r = await py('fd_effects', S.level);
  const metrics = [['생산유발', 'output'], ['부가가치유발', 'va'], ['취업유발' + (r.employmentEstimated ? '(추정)' : ''), 'jobs'], ['수입유발(중간+최종)', null]];
  const val = (x, k) => k ? x[k] : x.impInter + x.impFinal;
  const gi = S.fdIdx; const gname = r.rows[gi].group;
  const big = rowsOf().filter((x) => x.output > 0).sort((a, b) => b.output - a.output).slice(0, Math.max(10, Math.floor(rowsOf().length * 0.5)));
  const topSh = big.slice().sort((a, b) => b.fdShare[gi] - a.fdShare[gi]).slice(0, 15);
  v.innerHTML = `<div class="card"><h2>최종수요 항목별 유발효과</h2>
    <p class="sub">민간소비·정부소비·투자(고정자본형성+재고+귀중품)·수출이 각각 유발한 총산출·부가가치·수입·취업입니다. 금액 단위는 <b>억원</b>, 취업은 <b>명</b>입니다. 항목별 합계는 전체 총산출과 일치합니다(수급균형).</p>
    <div class="tscroll"><table><thead><tr><th class="l">항목</th><th>최종수요(억원)</th><th>생산유발(억원)</th><th>부가가치(억원)</th><th>수입 중간재(억원)</th><th>수입 최종재(억원)</th><th>취업(명)</th></tr></thead><tbody>
    ${r.rows.map((x) => `<tr><td class="l">${x.group}</td><td>${fmt(x.demand, 0)}</td><td>${fmt(x.output, 0)}</td><td>${fmt(x.va, 0)}</td><td>${fmt(x.impInter, 0)}</td><td>${fmt(x.impFinal, 0)}</td><td>${fmt(x.jobs, 0)}</td></tr>`).join('')}</tbody></table></div>
    <div class="chartbox" style="height:300px;margin-top:10px"><canvas id="f1"></canvas></div></div>
  <div class="card"><h2>산업별 ${gname} 의존도</h2><p class="sub">각 산업 총산출 중 해당 최종수요가 유발한 몫(%). 총산출 상위 ${big.length}개 부문 중 상위 15.</p>
    <div class="controls"><label class="f">최종수요 <select id="gi">${r.rows.map((x, i) => `<option value="${i}" ${i === gi ? 'selected' : ''}>${x.group}</option>`).join('')}</select></label></div>
    <div class="chartbox" style="height:${topSh.length * 24 + 50}px"><canvas id="f2"></canvas></div></div>`;
  const cols = [css('--accent'), '#8a63b8', '#c9892b', css('--accent2')];
  mk($('#f1'), { type: 'bar', data: { labels: metrics.map((m) => m[0]), datasets: r.rows.map((x, i) => ({ label: x.group, backgroundColor: cols[i],
      data: metrics.map(([, k]) => { const tot = r.rows.reduce((a, y) => a + val(y, k), 0); return tot ? val(x, k) / tot * 100 : 0; }) })) },
    options: { indexAxis: 'y', maintainAspectRatio: false, plugins: { title: { display: true, text: '항목별 구성비 (%)' } }, scales: { x: { stacked: true, max: 100 }, y: { stacked: true } } } });
  mk($('#f2'), { type: 'bar', data: { labels: topSh.map((x) => x.name), datasets: [{ data: topSh.map((x) => x.fdShare[gi] * 100), backgroundColor: cols[gi] }] },
    options: { indexAxis: 'y', maintainAspectRatio: false, plugins: { legend: { display: false } }, scales: { x: { title: { display: true, text: '%' } }, y: { ticks: { autoSkip: false, font: { size: 11 } } } } } });
  $('#gi').onchange = (e) => { S.fdIdx = +e.target.value; render(); };
}

/* ------------------------------ ⑧ 분류 수준 비교 ------------------------------ */
async function viewCmp(v) {
  const n = Object.keys(S.loaded).length;
  if (n < 2) { v.innerHTML = '<div class="card"><h2>분류 수준 비교</h2><p class="sub">대·중·소·기본부문 표를 2개 이상 불러오면 같은 경제를 서로 다른 해상도로 본 결과를 비교합니다.</p><button class="btn" id="la">나머지 분류 모두 불러오기</button></div>'; $('#la').onclick = loadAll; return; }
  const [cmp, opts] = await Promise.all([py('compare_levels'), py('large_options')]);
  const dd = await py('drilldown', S.cmp.large);
  const ddLv = dd.find((d) => d.level === S.cmp.lv) || dd[dd.length - 1];
  v.innerHTML = `<div class="card"><h2>분류 수준에 따른 집계 차이</h2>
    <p class="sub">총산출 가중평균 유발계수(무차원)와 핵심 산업 수. 분류가 거칠수록 산업 내부 이질성이 평균에 묻혀 계수가 달라집니다. 총산출 합계는 모두 같아야 합니다.</p>
    <div class="tscroll"><table><thead><tr><th class="l">분류</th><th>부문 수</th><th>총산출(조원)</th><th>생산유발(가중)</th><th>부가가치유발(가중)</th><th>수입유발(가중)</th><th>취업유발(가중, 명/10억)${S.level !== 'large' ? '·추정' : ''}</th><th>핵심 산업 수</th><th>최대 생산유발</th></tr></thead><tbody>
    ${cmp.map((c) => `<tr><td class="l">${c.label}</td><td>${c.n}</td><td>${fmt(c.output / 1e6, 1)}</td><td>${fmt(c.prodMultW, 4)}</td><td>${fmt(c.vaMultW, 4)}</td><td>${fmt(c.impMultW, 4)}</td><td>${fmt(c.empMultW, 2)}</td><td>${c.keyCount}</td><td>${fmt(c.maxProd, 3)}</td></tr>`).join('')}</tbody></table></div>
    <div class="chartbox" style="height:240px;margin-top:10px"><canvas id="cc"></canvas></div></div>
  <div class="card"><h2>대분류 드릴다운</h2><p class="sub">대분류 하나가 하위 분류에서 어떻게 쪼개지는지 봅니다. 총산출 단위는 억원입니다.</p>
    <div class="controls"><label class="f">대분류 <select id="lg">${opts.map((o) => `<option value="${esc(o.code)}" ${o.code === S.cmp.large ? 'selected' : ''}>${esc(o.name)}</option>`).join('')}</select></label>
    <label class="f">하위 분류 <select id="dl">${dd.map((d) => `<option value="${d.level}" ${ddLv && d.level === ddLv.level ? 'selected' : ''}>${d.label} (${d.n}개)</option>`).join('')}</select></label></div>
    <div class="tscroll" style="margin-bottom:8px"><table><thead><tr><th class="l">분류</th><th>부문</th><th>총산출(억원)</th><th>생산유발(가중)</th><th>부가가치유발(가중)</th><th>수입유발(가중)</th></tr></thead><tbody>
    ${dd.map((d) => `<tr><td class="l">${d.label}</td><td>${d.n}</td><td>${fmt(d.output / 100, 0)}</td><td>${fmt(d.prodMultW, 4)}</td><td>${fmt(d.vaMultW, 4)}</td><td>${fmt(d.impMultW, 4)}</td></tr>`).join('')}</tbody></table></div>
    ${ddLv ? `<div class="tscroll"><table><thead><tr><th class="l">${ddLv.label} 부문</th><th>총산출(억원)</th><th>생산유발</th><th>부가가치유발</th><th>수입유발</th><th>영향력</th><th>감응도</th></tr></thead><tbody>
    ${ddLv.rows.map((x) => `<tr><td class="l">${esc(x.name)}</td><td>${fmt(x.output / 100, 0)}</td><td>${fmt(x.prodMult, 3)}</td><td>${fmt(x.vaMult, 3)}</td><td>${fmt(x.impMult, 3)}</td><td>${fmt(x.infl, 2)}</td><td>${fmt(x.sens, 2)}</td></tr>`).join('')}</tbody></table></div>` : ''}
    ${n < 4 ? '<p class="sub" style="margin-top:8px">불러오지 않은 분류는 ① 탭에서 추가로 불러올 수 있습니다.</p>' : ''}</div>`;
  mk($('#cc'), { type: 'bar', data: { labels: cmp.map((c) => c.label), datasets: [{ label: '생산유발(가중)', data: cmp.map((c) => c.prodMultW), backgroundColor: css('--accent') }, { label: '수입유발(가중)', data: cmp.map((c) => c.impMultW), backgroundColor: css('--accent2') }] },
    options: { maintainAspectRatio: false, scales: { y: { beginAtZero: true } } } });
  $('#lg').onchange = (e) => { S.cmp.large = e.target.value; render(); };
  $('#dl').onchange = (e) => { S.cmp.lv = e.target.value; render(); };
}

render();
