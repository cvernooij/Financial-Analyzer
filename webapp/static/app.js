/* ─── State ──────────────────────────────────────────────────────────────────── */
let rawData        = null;   // Originele server-response (ongefiltered)
let currentSession = null;
let activeCharts   = {};
let searchTimer    = null;
let miniTimer      = null;
let selectedYears  = [];     // Welke jaren momenteel geselecteerd zijn (resultaten filter)

// Jaar-selectie tussenstap
let pendingTicker  = null;
let pendingName    = null;
let selectedYearsForAnalysis = [];   // Jaren gekozen voor analyse

const HISTORY_KEY  = 'finanalyse_history';
const FAVS_KEY     = 'finanalyse_favorites';

/* ─── Kleuren (voor dark mode) ───────────────────────────────────────────────── */
const COLORS = [
  { bg: 'rgba(79,142,247,0.75)',  line: '#4f8ef7' },
  { bg: 'rgba(34,197,94,0.75)',   line: '#22c55e' },
  { bg: 'rgba(251,191,36,0.75)',  line: '#fbbf24' },
  { bg: 'rgba(244,63,94,0.75)',   line: '#f43f5e' },
  { bg: 'rgba(129,140,248,0.75)', line: '#818cf8' },
  { bg: 'rgba(20,184,166,0.75)',  line: '#14b8a6' },
];

/* ─── Boot ────────────────────────────────────────────────────────────────────── */
document.addEventListener('DOMContentLoaded', () => {
  setupSearch();
  setupMiniSearch();
  setupUpload();
  setupTabs();
  renderFavsHome();
  renderHistoryPanel();
});

/* ─── Search ──────────────────────────────────────────────────────────────────── */
function setupSearch() {
  const inp = document.getElementById('search-input');
  const btn = document.getElementById('search-btn');
  inp.addEventListener('input', () => {
    clearTimeout(searchTimer);
    const q = inp.value.trim();
    if (q.length < 2) { closeDropdown('search-dropdown'); return; }
    searchTimer = setTimeout(() => fetchSuggestions(q, 'search-dropdown'), 280);
  });
  inp.addEventListener('keydown', e => {
    if (e.key === 'Enter') { const q = inp.value.trim(); if (q) runTicker(q, q); }
    if (e.key === 'Escape') closeDropdown('search-dropdown');
  });
  btn.addEventListener('click', () => { const q = inp.value.trim(); if (q) runTicker(q, q); });
  document.addEventListener('click', e => {
    if (!e.target.closest('#panel-search') && !e.target.closest('.input-card'))
      closeDropdown('search-dropdown');
  });
}

function setupMiniSearch() {
  const inp = document.getElementById('mini-search-input');
  inp.addEventListener('input', () => {
    clearTimeout(miniTimer);
    const q = inp.value.trim();
    if (q.length < 2) { closeDropdown('mini-search-dropdown'); return; }
    miniTimer = setTimeout(() => fetchSuggestions(q, 'mini-search-dropdown'), 280);
  });
  inp.addEventListener('keydown', e => {
    if (e.key === 'Enter') { const q = inp.value.trim(); if (q) runTicker(q, q); }
    if (e.key === 'Escape') closeDropdown('mini-search-dropdown');
  });
  document.addEventListener('click', e => {
    if (!e.target.closest('.header-mini-search')) closeDropdown('mini-search-dropdown');
  });
}

async function fetchSuggestions(q, ddId) {
  try {
    const r = await fetch(`/api/search?q=${encodeURIComponent(q)}`);
    const d = await r.json();
    renderDropdown(d.results || [], ddId);
  } catch { /* silent */ }
}

function renderDropdown(results, ddId) {
  const dd = document.getElementById(ddId);
  if (!results.length) { closeDropdown(ddId); return; }
  dd.innerHTML = results.map(r => `
    <div class="dropdown-item" onclick="selectResult('${esc(r.symbol)}','${esc(r.name)}')">
      <span class="dropdown-ticker">${esc(r.symbol)}</span>
      <span class="dropdown-name">${esc(r.name)}</span>
      <span class="dropdown-exchange">${esc(r.exchange)}</span>
    </div>`).join('');
  dd.classList.remove('hidden');
}

function closeDropdown(id) {
  const el = document.getElementById(id);
  if (el) el.classList.add('hidden');
}

function selectResult(ticker, name) {
  document.getElementById('search-input').value = name;
  closeDropdown('search-dropdown');
  closeDropdown('mini-search-dropdown');
  runTicker(ticker, name);
}

function quickSearch(name) {
  document.getElementById('search-input').value = name;
  runTicker(name, name);
}

/* ─── Upload ──────────────────────────────────────────────────────────────────── */
function setupUpload() {
  const zone  = document.getElementById('upload-zone');
  const input = document.getElementById('file-input');
  zone.addEventListener('dragover', e => { e.preventDefault(); zone.classList.add('drag-over'); });
  zone.addEventListener('dragleave', () => zone.classList.remove('drag-over'));
  zone.addEventListener('drop', e => {
    e.preventDefault(); zone.classList.remove('drag-over');
    if (e.dataTransfer.files.length) runFile(e.dataTransfer.files[0]);
  });
  input.addEventListener('change', () => { if (input.files.length) runFile(input.files[0]); });
}

/* ─── API calls ───────────────────────────────────────────────────────────────── */
async function runTicker(ticker, displayName) {
  // Stap 1: haal beschikbare jaren op
  showLoading(`Beschikbare jaren ophalen voor ${displayName}…`);
  try {
    const r = await fetch(`/api/years/${encodeURIComponent(ticker)}`);
    const d = await r.json();
    if (!r.ok) throw new Error(d.detail || 'Onbekende fout');
    pendingTicker = ticker;
    pendingName   = displayName;
    showYearSelect(d.years);
  } catch (e) {
    showError('Fout bij ophalen jaren', e.message, true);
  }
}

function showYearSelect(years) {
  hide('loading-section'); hide('input-section'); hide('error-section'); hide('upload-section');
  show('year-select-section');
  // Alle jaren standaard aangevinkt
  selectedYearsForAnalysis = [...years];
  document.getElementById('year-checkboxes').innerHTML = years.map(yr => `
    <label class="year-pill checked" id="ypre-${yr}">
      <input type="checkbox" value="${yr}" checked onchange="onYearPreToggle(${yr}, this.checked)">
      ${yr}
    </label>`).join('');
  validateYearSelect();
}

function onYearPreToggle(yr, checked) {
  if (checked) {
    if (!selectedYearsForAnalysis.includes(yr)) selectedYearsForAnalysis.push(yr);
  } else {
    selectedYearsForAnalysis = selectedYearsForAnalysis.filter(y => y !== yr);
  }
  document.getElementById(`ypre-${yr}`)?.classList.toggle('checked', checked);
  validateYearSelect();
}

function validateYearSelect() {
  const btn   = document.getElementById('start-analysis-btn');
  const err   = document.getElementById('year-select-error');
  const valid = selectedYearsForAnalysis.length >= 2;
  btn.disabled = !valid;
  err.classList.toggle('hidden', valid);
}

async function startAnalysis() {
  // Stap 2: draai analyse met geselecteerde jaren
  showLoading(`Data ophalen voor ${pendingName}…`);
  try {
    const r = await fetch('/api/analyze/ticker', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ ticker: pendingTicker, years: selectedYearsForAnalysis }),
    });
    const d = await r.json();
    if (!r.ok) throw new Error(d.detail || 'Onbekende fout');
    currentSession = d.session_id;
    addToHistory(d.company, pendingTicker, d.session_id);
    renderResults(d);
  } catch (e) {
    showError('Analyse mislukt', e.message, true);
  }
}

async function runFile(file) {
  showLoading(`Bestand verwerken: ${file.name}…`);
  const fd = new FormData();
  fd.append('file', file);
  try {
    const r = await fetch('/api/analyze/file', { method: 'POST', body: fd });
    const d = await r.json();
    if (!r.ok) throw new Error(d.detail || 'Onbekende fout');
    currentSession = d.session_id;
    addToHistory(d.company, d.ticker || file.name, d.session_id);
    renderResults(d);
  } catch (e) {
    showError('Upload mislukt', e.message, false);
  }
}

/* ─── Visibility ──────────────────────────────────────────────────────────────── */
function showLoading(msg) {
  hide('input-section'); hide('upload-section'); hide('results-section'); hide('error-section');
  hide('year-select-section');
  show('loading-section');
  document.getElementById('loading-msg').textContent = msg;
}

function showInput() {
  hide('results-section'); hide('loading-section'); hide('error-section'); hide('upload-section');
  hide('year-select-section');
  show('input-section');
  hide('header-mini-search');
  hide('history-btn');
  closePanels();
  destroyCharts();
}

function showUpload() {
  hide('input-section'); hide('error-section'); hide('loading-section'); hide('results-section');
  show('upload-section');
}

function showError(title, msg, showPdfBtn = true) {
  hide('loading-section'); hide('input-section'); hide('upload-section');
  document.getElementById('error-title').textContent = title;
  document.getElementById('error-msg').textContent   = msg;
  const pdfBtn = document.getElementById('upload-fallback-btn');
  pdfBtn.classList.toggle('hidden', !showPdfBtn);
  show('error-section');
}

function show(id) { const el = document.getElementById(id); if (el) el.classList.remove('hidden'); }
function hide(id) { const el = document.getElementById(id); if (el) el.classList.add('hidden'); }

/* ─── Year filter ─────────────────────────────────────────────────────────────── */
function buildYearFilter(years) {
  selectedYears = [...years];
  const bar = document.getElementById('year-filter-bar');
  bar.innerHTML = `<span class="year-filter-label">Jaren:</span>` +
    years.map(yr => `
      <label class="year-pill checked" id="ypill-${yr}">
        <input type="checkbox" value="${yr}" checked onchange="onYearToggle(${yr}, this.checked)">
        ${yr}
      </label>`).join('');
}

function onYearToggle(yr, checked) {
  if (checked) {
    if (!selectedYears.includes(yr)) selectedYears.push(yr);
  } else {
    selectedYears = selectedYears.filter(y => y !== yr);
  }
  document.getElementById(`ypill-${yr}`)?.classList.toggle('checked', checked);
  if (selectedYears.length < 2) return; // minimaal 2 jaar
  rerender();
}

function filteredData() {
  if (!rawData) return null;
  const d = rawData;
  const indices = d.years.map((yr, i) => selectedYears.includes(yr) ? i : -1).filter(i => i >= 0);
  if (!indices.length) return d;

  function fa(arr) { return arr ? indices.map(i => arr[i] ?? null) : arr; }
  function fc(cat) {
    const r = {};
    for (const [k, v] of Object.entries(cat || {})) r[k] = fa(v);
    return r;
  }

  return {
    ...d,
    years:            indices.map(i => d.years[i]),
    income_statement: fc(d.income_statement),
    balance_sheet:    fc(d.balance_sheet),
    cash_flow:        fc(d.cash_flow),
    horizontal: {
      income_statement: fc(d.horizontal?.income_statement),
      balance_sheet:    fc(d.horizontal?.balance_sheet),
      cash_flow:        fc(d.horizontal?.cash_flow),
    },
    vertical: {
      income_statement: fc(d.vertical?.income_statement),
      balance_sheet:    fc(d.vertical?.balance_sheet),
      cash_flow:        fc(d.vertical?.cash_flow),
    },
    ratios:      fc(d.ratios),
    commentary:  (d.commentary || []).filter(c => selectedYears.includes(c.year)),
  };
}

function rerender() {
  const d = filteredData();
  if (!d) return;
  destroyCharts();
  renderKPIs(d);
  renderCharts(d);
  renderIncome(d);
  renderBalance(d);
  renderCashflow(d);
  renderGrowth(d);
  renderVertical(d);
  renderRatios(d);
  renderCommentary(d);
}

/* ─── Render results ──────────────────────────────────────────────────────────── */
function renderResults(d) {
  rawData = d;
  hide('loading-section'); hide('input-section'); hide('error-section'); hide('upload-section');
  show('results-section');
  show('header-mini-search');
  show('history-btn');
  document.getElementById('mini-search-input').value = '';

  // Header
  document.getElementById('co-avatar').textContent   = (d.company || '?').substring(0, 2).toUpperCase();
  document.getElementById('co-name').textContent     = d.company;
  document.getElementById('co-ticker').textContent   = d.ticker;
  document.getElementById('co-currency').textContent = d.currency;
  document.getElementById('co-unit').textContent     = d.unit_label;

  document.getElementById('export-excel-btn').onclick = () =>
    window.location.href = `/api/export/${d.session_id}`;
  document.getElementById('export-pdf-btn').onclick = () =>
    window.open(`/api/export/${d.session_id}/print`, '_blank');

  // Favoriete knop
  updateFavBtn(d.ticker);

  // Jaar filter
  buildYearFilter(d.years);

  // Render alles
  rerender();
  renderHistoryPanel();
  switchTab('overview');
}

/* ─── Commentary ──────────────────────────────────────────────────────────────── */
function renderCommentary(d) {
  const items = d.commentary || [];
  const sec   = document.getElementById('commentary-section');
  if (!items.length) { sec.classList.add('hidden'); return; }
  sec.classList.remove('hidden');
  const icons = { good: '✓', warning: '⚡', danger: '⚠' };
  sec.innerHTML = items.map(c =>
    `<div class="commentary-item ${esc(c.type)}">
       <span class="commentary-icon">${icons[c.type] || '•'}</span>
       <span>${esc(c.text)}</span>
     </div>`
  ).join('');
}

/* ─── KPI Cards ───────────────────────────────────────────────────────────────── */
function renderKPIs(d) {
  const is_  = d.income_statement;
  const bs   = d.balance_sheet;
  const rat  = d.ratios;
  const hor  = d.horizontal?.income_statement || {};
  const yr   = d.years[d.years.length - 1];

  const kpis = [
    { label: 'Omzet',           value: fmtNum(last(is_.revenue)),          change: last(hor.revenue)    },
    { label: 'Nettoresultaat',  value: fmtNum(last(is_.net_income)),        change: last(hor.net_income) },
    { label: 'Bruto Marge',     value: fmtPct1(last(rat.gross_margin)),     change: null },
    { label: 'Netto Marge',     value: fmtPct1(last(rat.net_margin)),       change: null },
    { label: 'EBITDA Marge',    value: fmtPct1(last(rat.ebitda_margin)),    change: null },
    { label: 'Current Ratio',   value: fmtFixed(last(rat.current_ratio),2), change: null },
    { label: 'ROE',             value: fmtPct1(last(rat.roe)),              change: null },
    { label: 'Eigen Vermogen',  value: fmtNum(last(bs.equity)),             change: last(d.horizontal?.balance_sheet?.equity) },
  ];

  document.getElementById('kpi-grid').innerHTML = kpis.map(k => {
    let chgHtml = '';
    if (k.change !== null && k.change !== undefined) {
      const cls   = k.change > 0 ? 'up' : k.change < 0 ? 'down' : 'neutral';
      const arrow = k.change > 0 ? '▲' : k.change < 0 ? '▼' : '–';
      chgHtml = `<div class="kpi-change ${cls}">${arrow} ${Math.abs(k.change).toFixed(1)}% t.o.v. vorig jaar</div>`;
    }
    return `<div class="kpi-card">
      <div class="kpi-label">${esc(k.label)} (${yr})</div>
      <div class="kpi-value">${k.value}</div>
      ${chgHtml}
    </div>`;
  }).join('');
}

/* ─── Charts ──────────────────────────────────────────────────────────────────── */
function renderCharts(d) {
  const yrs = d.years.map(String);
  const is_ = d.income_statement;
  const cf  = d.cash_flow;
  const rat = d.ratios;
  const bs  = d.balance_sheet;

  makeBarChart('chart-revenue', yrs, [
    { label: 'Omzet',          data: is_.revenue,   ...COLORS[0] },
    { label: 'Nettoresultaat', data: is_.net_income, ...COLORS[1] },
    { label: 'EBITDA',         data: is_.ebitda,     ...COLORS[2] },
  ], d.unit_label);

  makeLineChart('chart-margins', yrs, [
    { label: 'Bruto Marge %',        data: rat.gross_margin,     ...COLORS[0] },
    { label: 'Operationele Marge %', data: rat.operating_margin, ...COLORS[1] },
    { label: 'Netto Marge %',        data: rat.net_margin,       ...COLORS[2] },
    { label: 'EBITDA Marge %',       data: rat.ebitda_margin,    ...COLORS[3] },
  ], '%');

  makeBarChart('chart-liquidity', yrs, [
    { label: 'Current Ratio', data: rat.current_ratio, ...COLORS[0] },
    { label: 'Quick Ratio',   data: rat.quick_ratio,   ...COLORS[1] },
    { label: 'Cash Ratio',    data: rat.cash_ratio,    ...COLORS[2] },
  ], 'Ratio');

  makeBarChart('chart-cashflow', yrs, [
    { label: 'Operationele CF', data: cf.operating_cf, ...COLORS[0] },
    { label: 'Vrije CF',        data: cf.free_cf,      ...COLORS[1] },
    { label: 'Investing CF',    data: cf.investing_cf,  ...COLORS[3] },
  ], d.unit_label);

  makeLineChart('chart-solvency', yrs, [
    { label: 'Debt/Equity',        data: rat.debt_to_equity,    ...COLORS[3] },
    { label: 'Netto Schuld/EBITDA',data: rat.net_debt_to_ebitda,...COLORS[2] },
    { label: 'Equity Ratio %',     data: rat.equity_ratio,      ...COLORS[1] },
  ], 'Ratio / %');

  // Donut: vermogensstructuur laatste jaar
  const lastIdx = d.years.length - 1;
  const debt  = bs.total_debt?.[lastIdx];
  const eq    = bs.equity?.[lastIdx];
  const other = bs.total_liabilities?.[lastIdx];
  makeDoughnut('chart-capital', d.years[lastIdx],
    ['Eigen Vermogen', 'Totale Schuld', 'Overig vreemd vermogen'],
    [eq, debt, other ? Math.max(0, other - (debt || 0)) : null],
    [COLORS[1].line, COLORS[3].line, COLORS[2].line]);
}

function makeBarChart(id, labels, datasets, yLabel) {
  const ctx = document.getElementById(id)?.getContext('2d');
  if (!ctx) return;
  activeCharts[id] = new Chart(ctx, {
    type: 'bar',
    data: {
      labels,
      datasets: datasets.map(ds => ({
        label: ds.label, data: ds.data,
        backgroundColor: ds.bg, borderColor: ds.line,
        borderWidth: 1.5, borderRadius: 5, borderSkipped: false,
      })),
    },
    options: chartOpts(yLabel),
  });
}

function makeLineChart(id, labels, datasets, yLabel) {
  const ctx = document.getElementById(id)?.getContext('2d');
  if (!ctx) return;
  activeCharts[id] = new Chart(ctx, {
    type: 'line',
    data: {
      labels,
      datasets: datasets.map(ds => ({
        label: ds.label, data: ds.data,
        borderColor: ds.line, backgroundColor: ds.line + '20',
        borderWidth: 2.5, pointRadius: 5, pointHoverRadius: 7,
        tension: 0.35, fill: false,
      })),
    },
    options: chartOpts(yLabel),
  });
}

function makeDoughnut(id, year, labels, data, colors) {
  const ctx = document.getElementById(id)?.getContext('2d');
  if (!ctx) return;
  const clean = labels.filter((_, i) => data[i] != null && data[i] > 0);
  const vals  = data.filter(v => v != null && v > 0);
  const cols  = colors.filter((_, i) => data[i] != null && data[i] > 0);
  if (!vals.length) return;
  activeCharts[id] = new Chart(ctx, {
    type: 'doughnut',
    data: {
      labels: clean,
      datasets: [{ data: vals, backgroundColor: cols, borderColor: 'rgba(0,0,0,0.3)', borderWidth: 2 }],
    },
    options: {
      responsive: true, maintainAspectRatio: false,
      plugins: {
        legend: { position: 'bottom', labels: { color: '#8899b8', font: { size: 11 }, padding: 12 } },
        tooltip: {
          backgroundColor: '#1d2840', titleColor: '#dce8f8', bodyColor: '#8899b8',
          callbacks: { label: ctx => `${ctx.label}: ${fmtNum(ctx.parsed)}` },
        },
        title: { display: true, text: `Vermogensstructuur ${year}`, color: '#8899b8', font: { size: 11 } },
      },
    },
  });
}

function chartOpts(yLabel) {
  return {
    responsive: true,
    maintainAspectRatio: false,
    interaction: { mode: 'index', intersect: false },
    plugins: {
      legend: {
        position: 'bottom',
        labels: { font: { size: 11, family: 'Inter' }, usePointStyle: true, padding: 14, color: '#8899b8' },
      },
      tooltip: {
        backgroundColor: '#1d2840', borderColor: '#2a3f60', borderWidth: 1,
        titleFont: { size: 12, weight: '700', family: 'Inter' }, titleColor: '#dce8f8',
        bodyFont:  { size: 11, family: 'Inter' }, bodyColor: '#8899b8', padding: 12,
        callbacks: {
          label: ctx => {
            const v = ctx.parsed.y;
            if (v === null || v === undefined) return `${ctx.dataset.label}: N/A`;
            return `${ctx.dataset.label}: ${v.toLocaleString('nl-NL', { maximumFractionDigits: 2 })}`;
          },
        },
      },
    },
    scales: {
      x: {
        grid: { display: false },
        ticks: { font: { size: 11, family: 'Inter' }, color: '#8899b8' },
        border: { color: '#1e2e45' },
      },
      y: {
        title: { display: !!yLabel, text: yLabel, font: { size: 10, family: 'Inter' }, color: '#8899b8' },
        grid: { color: 'rgba(42,63,96,0.35)' },
        ticks: { font: { size: 11, family: 'Inter' }, color: '#8899b8' },
        border: { color: '#1e2e45' },
      },
    },
  };
}

function destroyCharts() {
  Object.values(activeCharts).forEach(c => c.destroy());
  activeCharts = {};
}

/* ─── Financial tables ────────────────────────────────────────────────────────── */
function renderIncome(d) {
  const rows = [
    { label: 'Omzet (Revenue)',           key: 'revenue',          bold: true  },
    { label: '  Kostprijs verkopen',      key: 'cogs',             bold: false },
    { label: 'Brutowinst',                key: 'gross_profit',     bold: true  },
    { label: '  Bedrijfsresultaat (EBIT)',key: 'operating_income', bold: false },
    { label: '  EBITDA',                  key: 'ebitda',           bold: false },
    { label: '  Rentelasten',             key: 'interest_expense', bold: false },
    { label: '  Resultaat v. belasting',  key: 'pretax_income',    bold: false },
    { label: '  Belastingen',             key: 'tax',              bold: false },
    { label: 'Nettoresultaat',            key: 'net_income',       bold: true  },
    { label: '  Afschrijvingen (D&A)',    key: 'depreciation',     bold: false },
  ];
  setHtml('income-container', buildFinSection('Winst & Verliesrekening', d, 'income_statement', rows));
}

function renderBalance(d) {
  const rows = [
    { label: 'ACTIVA',                       key: null,                 section: true },
    { label: 'Totaal activa',                key: 'total_assets',       bold: true  },
    { label: '  Vlottende activa',           key: 'current_assets',     bold: false },
    { label: '    Liquide middelen',         key: 'cash',               bold: false },
    { label: '    Voorraden',                key: 'inventory',          bold: false },
    { label: '    Handelsvorderingen',       key: 'receivables',        bold: false },
    { label: 'PASSIVA',                      key: null,                 section: true },
    { label: 'Totaal vreemd vermogen',       key: 'total_liabilities',  bold: true  },
    { label: '  Kortlopende schulden',       key: 'current_liabilities',bold: false },
    { label: '  Totale schuld',             key: 'total_debt',          bold: false },
    { label: '  Langlopende schuld',        key: 'long_term_debt',      bold: false },
    { label: 'Eigen vermogen',              key: 'equity',              bold: true  },
  ];
  setHtml('balance-container', buildFinSection('Balansoverzicht', d, 'balance_sheet', rows));
}

function renderCashflow(d) {
  const rows = [
    { label: 'Kasstroom bedrijfsactiviteiten',     key: 'operating_cf', bold: true  },
    { label: 'Kasstroom investeringsactiviteiten', key: 'investing_cf', bold: false },
    { label: 'Kasstroom financieringsactiviteiten',key: 'financing_cf', bold: false },
    { label: 'Investeringen (CapEx)',              key: 'capex',        bold: false },
    { label: 'Vrije kasstroom (FCF)',              key: 'free_cf',      bold: true  },
  ];
  setHtml('cashflow-container', buildFinSection('Kasstroomoverzicht', d, 'cash_flow', rows));
}

function buildFinSection(title, d, cat, rows) {
  const yrs  = d.years;
  const vals = d[cat];
  const hdr  = yrs.map(y => `<th>${y}</th>`).join('');
  const body = rows.map((r, i) => {
    if (r.section) return `<tr class="row-section-hdr"><td colspan="${yrs.length + 1}">${r.label}</td></tr>`;
    const data  = r.key ? (vals[r.key] || []) : [];
    const cells = yrs.map((_, j) => {
      const v = data[j];
      return `<td>${v !== null && v !== undefined ? fmtNum(v) : '<span style="color:var(--text-muted)">N/A</span>'}</td>`;
    }).join('');
    const cls = r.bold ? 'row-highlight' : (i % 2 === 0 ? '' : 'row-alt');
    return `<tr class="${cls}"><td>${r.label}</td>${cells}</tr>`;
  }).join('');

  return `<div class="table-section">
    <div class="table-section-title">${title}<span class="table-section-sub">${d.unit_label}</span></div>
    <div class="table-wrap">
      <table class="fin-table">
        <thead><tr><th>Omschrijving</th>${hdr}</tr></thead>
        <tbody>${body}</tbody>
      </table>
    </div>
  </div>`;
}

/* ─── Groei-analyse ───────────────────────────────────────────────────────────── */
function renderGrowth(d) {
  const sections = [
    { title: 'WINST & VERLIES', cat: 'income_statement', items: [
      ['Omzet','revenue'],['Brutowinst','gross_profit'],
      ['Bedrijfsresultaat','operating_income'],['EBITDA','ebitda'],['Nettoresultaat','net_income'],
    ]},
    { title: 'BALANS', cat: 'balance_sheet', items: [
      ['Totaal activa','total_assets'],['Eigen vermogen','equity'],['Totale schuld','total_debt'],
    ]},
    { title: 'CASHFLOW', cat: 'cash_flow', items: [
      ['Operationele CF','operating_cf'],['Vrije kasstroom','free_cf'],['CapEx','capex'],
    ]},
  ];
  const yrs = d.years;
  const hdr = yrs.map((y, i) => `<th>${i === 0 ? y + ' (basis)' : y}</th>`).join('');
  const tables = sections.map(sec => {
    const body = sec.items.map(([lbl, key], ri) => {
      const vals = d.horizontal?.[sec.cat]?.[key] || [];
      const cells = yrs.map((_, i) => {
        const v = vals[i];
        if (i === 0 || v === null || v === undefined) return `<td><span class="cell-neu">–</span></td>`;
        const cls   = v > 0 ? 'cell-pos' : v < 0 ? 'cell-neg' : 'cell-neu';
        const arrow = v > 0 ? '▲ ' : '▼ ';
        return `<td><span class="${cls}">${arrow}${Math.abs(v).toFixed(1)}%</span></td>`;
      }).join('');
      return `<tr class="${ri % 2 ? 'row-alt' : ''}"><td>${lbl}</td>${cells}</tr>`;
    }).join('');
    return `<div class="table-section">
      <div class="table-section-title">${sec.title}<span class="table-section-sub">jaar-op-jaar groei</span></div>
      <div class="table-wrap">
        <table class="fin-table"><thead><tr><th>Omschrijving</th>${hdr}</tr></thead><tbody>${body}</tbody></table>
      </div>
    </div>`;
  }).join('');
  setHtml('growth-container', tables);
}

/* ─── Verticale analyse ───────────────────────────────────────────────────────── */
function renderVertical(d) {
  const sections = [
    { title: 'WINST & VERLIES (% van omzet)', cat: 'income_statement', items: [
      ['Omzet','revenue'],['Kostprijs','cogs'],['Brutowinst','gross_profit'],
      ['Bedrijfsresultaat','operating_income'],['EBITDA','ebitda'],
      ['Rentelasten','interest_expense'],['Nettoresultaat','net_income'],
    ]},
    { title: 'BALANS (% van omzet)', cat: 'balance_sheet', items: [
      ['Totaal activa','total_assets'],['Vlottende activa','current_assets'],
      ['Liquide middelen','cash'],['Eigen vermogen','equity'],['Totale schuld','total_debt'],
    ]},
    { title: 'CASHFLOW (% van omzet)', cat: 'cash_flow', items: [
      ['Operationele CF','operating_cf'],['Vrije kasstroom','free_cf'],['CapEx','capex'],
    ]},
  ];
  const yrs = d.years;
  const hdr = yrs.map(y => `<th>${y}</th>`).join('');
  const tables = sections.map(sec => {
    const body = sec.items.map(([lbl, key], ri) => {
      const vals = d.vertical?.[sec.cat]?.[key] || [];
      const cells = yrs.map((_, i) => {
        const v = vals[i];
        return v !== null && v !== undefined ? `<td>${v.toFixed(1)}%</td>` : `<td>–</td>`;
      }).join('');
      return `<tr class="${ri % 2 ? 'row-alt' : ''}"><td>${lbl}</td>${cells}</tr>`;
    }).join('');
    return `<div class="table-section">
      <div class="table-section-title">${sec.title}</div>
      <div class="table-wrap">
        <table class="fin-table"><thead><tr><th>Omschrijving</th>${hdr}</tr></thead><tbody>${body}</tbody></table>
      </div>
    </div>`;
  }).join('');
  setHtml('vertical-container', tables);
}

/* ─── Ratio-analyse ───────────────────────────────────────────────────────────── */
function renderRatios(d) {
  const rat = d.ratios;
  const yrs = d.years;
  const groups = [
    { title: 'LIQUIDITEIT', rows: [
      { name: 'Current Ratio',  key: 'current_ratio',  fmt: 'num', bench: '> 1.5', low: false, desc: 'Vlottende activa / kortlopende schulden' },
      { name: 'Quick Ratio',   key: 'quick_ratio',   fmt: 'num', bench: '> 1.0', low: false, desc: '(Vlottende activa − voorraden) / kortlopende schulden' },
      { name: 'Cash Ratio',    key: 'cash_ratio',    fmt: 'num', bench: '> 0.3', low: false, desc: 'Liquide middelen / kortlopende schulden' },
    ]},
    { title: 'RENTABILITEIT', rows: [
      { name: 'Bruto Marge',        key: 'gross_margin',     fmt: 'pct', bench: '> 30%', low: false, desc: 'Brutowinst / omzet' },
      { name: 'Operationele Marge', key: 'operating_margin', fmt: 'pct', bench: '> 10%', low: false, desc: 'EBIT / omzet' },
      { name: 'Netto Marge',        key: 'net_margin',       fmt: 'pct', bench: '> 5%',  low: false, desc: 'Nettoresultaat / omzet' },
      { name: 'EBITDA Marge',       key: 'ebitda_margin',    fmt: 'pct', bench: '> 15%', low: false, desc: 'EBITDA / omzet' },
      { name: 'ROE',                key: 'roe',              fmt: 'pct', bench: '> 10%', low: false, desc: 'Nettoresultaat / eigen vermogen' },
      { name: 'ROA',                key: 'roa',              fmt: 'pct', bench: '> 5%',  low: false, desc: 'Nettoresultaat / totaal activa' },
      { name: 'ROIC',               key: 'roic',             fmt: 'pct', bench: '> 8%',  low: false, desc: 'EBIT / (eigen vermogen + schuld)' },
    ]},
    { title: 'SOLVABILITEIT', rows: [
      { name: 'Debt / Equity',         key: 'debt_to_equity',    fmt: 'num', bench: '< 2.0', low: true,  desc: 'Totale schuld / eigen vermogen' },
      { name: 'Debt / Assets',         key: 'debt_to_assets',    fmt: 'num', bench: '< 0.6', low: true,  desc: 'Totale schuld / totaal activa' },
      { name: 'Equity Ratio',          key: 'equity_ratio',      fmt: 'pct', bench: '> 30%', low: false, desc: 'Eigen vermogen / totaal activa' },
      { name: 'Interest Coverage',     key: 'interest_coverage', fmt: 'num', bench: '> 3.0', low: false, desc: 'EBIT / |rentelasten|' },
      { name: 'Netto Schuld / EBITDA', key: 'net_debt_to_ebitda',fmt: 'num', bench: '< 3.0', low: true,  desc: 'Netto schuld / EBITDA' },
    ]},
    { title: 'CASHFLOW & EFFICIENCY', rows: [
      { name: 'FCF Marge',           key: 'fcf_margin',       fmt: 'pct', bench: '> 5%',  low: false, desc: 'Vrije kasstroom / omzet' },
      { name: 'CF / Nettoresultaat', key: 'cf_to_net_income', fmt: 'num', bench: '> 1.0', low: false, desc: 'Kwaliteit winst: operationele CF / nettoresultaat' },
      { name: 'Asset Turnover',      key: 'asset_turnover',   fmt: 'num', bench: '> 0.5', low: false, desc: 'Omzet / totaal activa' },
    ]},
  ];

  const hdr = yrs.map(y => `<th>${y}</th>`).join('');
  const html = groups.map(grp => {
    const tbody = grp.rows.map(row => {
      const vals = rat[row.key] || [];
      const cells = yrs.map((_, i) => {
        const v = vals[i];
        if (v === null || v === undefined) return `<td>–</td>`;
        return `<td>${row.fmt === 'pct' ? fmtPct1(v) : fmtFixed(v, 2)}</td>`;
      }).join('');
      const latest = [...vals].reverse().find(v => v !== null && v !== undefined);
      let status = `<td><span class="status-pill status-na">n.b.</span></td>`;
      if (latest !== undefined) {
        const benchNum = parseFloat(row.bench.replace(/[^0-9.]/g, ''));
        const good = row.low ? latest <= benchNum : latest >= benchNum;
        status = `<td><span class="status-pill ${good ? 'status-good' : 'status-bad'}">${good ? 'GOED' : 'AANDACHT'}</span></td>`;
      }
      return `<tr>
        <td><div>${row.name}</div><div class="ratio-desc">${row.desc}</div></td>
        ${cells}
        <td class="bench-col">${row.bench}</td>
        ${status}
      </tr>`;
    }).join('');
    return `<div class="ratio-group">
      <div class="ratio-group-title">${grp.title}</div>
      <div class="ratio-table-wrap">
        <table class="ratio-table">
          <thead><tr><th>Ratio</th>${hdr}<th>Benchmark</th><th>Status</th></tr></thead>
          <tbody>${tbody}</tbody>
        </table>
      </div>
    </div>`;
  }).join('');
  setHtml('ratios-container', html);
}

/* ─── Tabs ────────────────────────────────────────────────────────────────────── */
function setupTabs() {
  document.querySelectorAll('.tab-btn').forEach(btn =>
    btn.addEventListener('click', () => switchTab(btn.dataset.tab)));
}
function switchTab(tab) {
  document.querySelectorAll('.tab-btn').forEach(b => b.classList.toggle('active', b.dataset.tab === tab));
  document.querySelectorAll('.tab-pane').forEach(p => p.classList.toggle('hidden', p.id !== `tab-${tab}`));
}

/* ─── Favorieten ──────────────────────────────────────────────────────────────── */
function getFavs()  { try { return JSON.parse(localStorage.getItem(FAVS_KEY)) || []; } catch { return []; } }
function saveFavs(f){ localStorage.setItem(FAVS_KEY, JSON.stringify(f)); }

function toggleFavorite() {
  if (!rawData) return;
  const { ticker, company } = rawData;
  const favs = getFavs();
  const idx  = favs.findIndex(f => f.ticker === ticker);
  if (idx >= 0) favs.splice(idx, 1);
  else favs.push({ ticker, company });
  saveFavs(favs);
  updateFavBtn(ticker);
  renderFavsHome();
  renderFavsPanel();
}

function updateFavBtn(ticker) {
  const btn = document.getElementById('fav-btn');
  if (!btn) return;
  const isFav = getFavs().some(f => f.ticker === ticker);
  btn.classList.toggle('is-fav', isFav);
  btn.title = isFav ? 'Verwijder uit favorieten' : 'Toevoegen aan favorieten';
}

function renderFavsHome() {
  const favs = getFavs();
  const el   = document.getElementById('favs-home');
  if (!el) return;
  if (!favs.length) { el.classList.add('hidden'); return; }
  el.classList.remove('hidden');
  el.innerHTML = `<div class="favs-home-title">⭐ Favorieten</div>
    <div class="favs-chips">${favs.map(f => `
      <span class="fav-chip" onclick="quickSearch('${esc(f.ticker)}')">
        ${esc(f.company || f.ticker)}
        <button class="fav-chip-remove" onclick="event.stopPropagation();removeFav('${esc(f.ticker)}')" title="Verwijderen">✕</button>
      </span>`).join('')}
    </div>`;
}

function removeFav(ticker) {
  saveFavs(getFavs().filter(f => f.ticker !== ticker));
  renderFavsHome();
  renderFavsPanel();
  if (rawData?.ticker === ticker) updateFavBtn(ticker);
}

function renderFavsPanel() {
  const favs = getFavs();
  const el   = document.getElementById('favs-list');
  if (!el) return;
  if (!favs.length) { el.innerHTML = `<div class="panel-empty">Nog geen favorieten opgeslagen.</div>`; return; }
  el.innerHTML = favs.map(f => `
    <div class="panel-item">
      <div class="panel-item-info">
        <div class="panel-item-company">${esc(f.company || f.ticker)}</div>
        <div class="panel-item-meta">${esc(f.ticker)}</div>
      </div>
      <div class="panel-item-actions">
        <button class="panel-btn panel-btn-blue" onclick="quickSearch('${esc(f.ticker)}');closePanels()">Analyseer</button>
        <button class="panel-btn panel-btn-red"  onclick="removeFav('${esc(f.ticker)}')">✕</button>
      </div>
    </div>`).join('');
}

function toggleFavsPanel() {
  renderFavsPanel();
  const panel   = document.getElementById('favs-panel');
  const overlay = document.getElementById('panel-overlay');
  const open    = !panel.classList.contains('hidden');
  closePanels();
  if (!open) { panel.classList.remove('hidden'); overlay.classList.remove('hidden'); }
}

/* ─── Geschiedenis ────────────────────────────────────────────────────────────── */
function getHistory()  { try { return JSON.parse(localStorage.getItem(HISTORY_KEY)) || []; } catch { return []; } }

function addToHistory(company, ticker, sessionId) {
  const hist    = getHistory().filter(h => h.ticker !== ticker);
  const date    = new Date().toLocaleDateString('nl-NL', { day:'2-digit', month:'short', year:'numeric' });
  hist.unshift({ company, ticker, sessionId, date });
  localStorage.setItem(HISTORY_KEY, JSON.stringify(hist.slice(0, 20)));
}

function renderHistoryPanel() {
  const hist = getHistory();
  const el   = document.getElementById('history-list');
  if (!el) return;
  if (!hist.length) { el.innerHTML = `<div class="panel-empty">Nog geen analyses uitgevoerd.</div>`; return; }

  // Actieve sessies in dit tabblad
  el.innerHTML = hist.map(h => {
    const canDownload = h.sessionId && currentSession; // vereenvoudigd: sessie van huidige run
    return `
    <div class="panel-item">
      <div class="panel-item-info">
        <div class="panel-item-company">${esc(h.company)}</div>
        <div class="panel-item-meta">${esc(h.ticker)} · ${esc(h.date)}</div>
      </div>
      <div class="panel-item-actions">
        <button class="panel-btn panel-btn-blue" onclick="quickSearch('${esc(h.ticker)}');closePanels()">Heranalyse</button>
        ${h.sessionId === currentSession
          ? `<button class="panel-btn panel-btn-blue" onclick="window.location.href='/api/export/${esc(h.sessionId)}'">Excel</button>`
          : ''}
      </div>
    </div>`;
  }).join('');
}

function toggleHistoryPanel() {
  renderHistoryPanel();
  const panel   = document.getElementById('history-panel');
  const overlay = document.getElementById('panel-overlay');
  const open    = !panel.classList.contains('hidden');
  closePanels();
  if (!open) { panel.classList.remove('hidden'); overlay.classList.remove('hidden'); }
}

function closePanels() {
  document.getElementById('history-panel')?.classList.add('hidden');
  document.getElementById('favs-panel')?.classList.add('hidden');
  document.getElementById('panel-overlay')?.classList.add('hidden');
}

/* ─── Utilities ───────────────────────────────────────────────────────────────── */
function last(arr) {
  if (!arr || !arr.length) return null;
  return [...arr].reverse().find(v => v !== null && v !== undefined) ?? null;
}
function fmtNum(v) {
  if (v === null || v === undefined) return 'N/A';
  return v.toLocaleString('nl-NL', { minimumFractionDigits: 1, maximumFractionDigits: 1 });
}
function fmtFixed(v, dec = 2) {
  if (v === null || v === undefined) return 'N/A';
  return v.toFixed(dec);
}
function fmtPct1(v) {
  if (v === null || v === undefined) return 'N/A';
  return v.toFixed(1) + '%';
}
function esc(s) {
  return String(s || '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&#39;');
}
function setHtml(id, html) {
  const el = document.getElementById(id);
  if (el) el.innerHTML = html;
}
