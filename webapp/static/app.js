/* ─── State ──────────────────────────────────────────────────────────────────── */
let rawData        = null;   // Originele server-response (ongefiltered)
let currentSession = null;
let activeCharts   = {};
let searchTimer    = null;
let miniTimer      = null;
let selectedYears  = [];     // Welke jaren momenteel geselecteerd zijn (resultaten filter)
let currentLang    = 'nl';   // Actieve taal: 'nl' of 'en'

// Jaar-selectie tussenstap
let pendingTicker  = null;
let pendingName    = null;
let selectedYearsForAnalysis = [];   // Jaren gekozen voor analyse

const HISTORY_KEY  = 'finanalyse_history';
const FAVS_KEY     = 'finanalyse_favorites';

/* ─── i18n Labels ────────────────────────────────────────────────────────────── */
const LABELS = {
  nl: {
    // Tabs
    tab_overview: 'Overzicht', tab_income: 'Winst & Verlies', tab_balance: 'Balans',
    tab_cashflow: 'Cashflow', tab_growth: 'Groei-analyse',
    tab_vertical: 'Verticale analyse', tab_ratios: "Ratio's",
    history: 'Geschiedenis', favorites: 'Favorieten',
    // Income rows
    revenue: 'Omzet (Revenue)', cogs: '  Kostprijs verkopen', gross_profit: 'Brutowinst',
    selling_general_admin: '  Alg. & Adm. kosten (SG&A)',
    research_development: '  R&D kosten',
    selling_marketing: '  Marketing & Verkoopkosten',
    operating_income: '  Bedrijfsresultaat (EBIT)', ebitda: '  EBITDA',
    interest_expense: '  Rentelasten', pretax_income: '  Resultaat v. belasting',
    tax: '  Belastingen', net_income: 'Nettoresultaat',
    depreciation: '  Afschrijvingen (D&A)',
    // Balance
    assets_hdr: 'ACTIVA', liab_hdr: 'PASSIVA',
    total_assets: 'Totaal activa', current_assets: '  Vlottende activa',
    cash: '    Liquide middelen', inventory: '    Voorraden',
    receivables: '    Handelsvorderingen',
    total_liabilities: 'Totaal vreemd vermogen', current_liabilities: '  Kortlopende schulden',
    total_debt: '  Totale schuld', long_term_debt: '  Langlopende schuld', equity: 'Eigen vermogen',
    // Cashflow
    operating_cf: 'Kasstroom bedrijfsactiviteiten', investing_cf: 'Kasstroom investeringsactiviteiten',
    financing_cf: 'Kasstroom financieringsactiviteiten', capex: 'Investeringen (CapEx)',
    free_cf: 'Vrije kasstroom (FCF)',
    // Analysis headers
    sec_income: 'WINST & VERLIES', sec_balance: 'BALANS', sec_cashflow: 'CASHFLOW',
    sec_opex: 'OPERATIONELE KOSTENSTRUCTUUR',
    yoy_sub: 'jaar-op-jaar groei', pct_sub: '% van omzet', abs_sub: 'absoluut',
    basis_lbl: '(basis)', index_lbl: 'Index (basis = eerste jaar = 100)',
    // KPI labels
    kpi_revenue: 'Omzet', kpi_net_income: 'Nettoresultaat', kpi_gross_margin: 'Bruto Marge',
    kpi_net_margin: 'Netto Marge', kpi_ebitda_margin: 'EBITDA Marge',
    kpi_current_ratio: 'Current Ratio', kpi_roe: 'ROE', kpi_equity: 'Eigen Vermogen',
    kpi_change_suffix: 't.o.v. vorig jaar',
    // Table headers
    th_description: 'Omschrijving', th_benchmark: 'Benchmark', th_status: 'Status', th_ratio: 'Ratio',
    // Ratio groups
    grp_liquidity: 'LIQUIDITEIT', grp_profitability: 'RENTABILITEIT',
    grp_solvency: 'SOLVABILITEIT', grp_cashflow: 'CASHFLOW & EFFICIENCY',
    // Ratio names
    current_ratio: 'Current Ratio', quick_ratio: 'Quick Ratio', cash_ratio: 'Cash Ratio',
    gross_margin: 'Bruto Marge', operating_margin: 'Operationele Marge', net_margin: 'Netto Marge',
    ebitda_margin: 'EBITDA Marge', roe: 'ROE', roa: 'ROA', roic: 'ROIC',
    debt_to_equity: 'Debt / Equity', debt_to_assets: 'Debt / Assets', equity_ratio: 'Equity Ratio',
    interest_coverage: 'Interest Coverage', net_debt_to_ebitda: 'Netto Schuld / EBITDA',
    fcf_margin: 'FCF Marge', cf_to_net_income: 'CF / Nettoresultaat', asset_turnover: 'Asset Turnover',
    // Ratio descriptions
    desc_current_ratio: 'Vlottende activa / kortlopende schulden',
    desc_quick_ratio: '(Vlottende activa − voorraden) / kortlopende schulden',
    desc_cash_ratio: 'Liquide middelen / kortlopende schulden',
    desc_gross_margin: 'Brutowinst / omzet', desc_operating_margin: 'EBIT / omzet',
    desc_net_margin: 'Nettoresultaat / omzet', desc_ebitda_margin: 'EBITDA / omzet',
    desc_roe: 'Nettoresultaat / eigen vermogen', desc_roa: 'Nettoresultaat / totaal activa',
    desc_roic: 'EBIT / (eigen vermogen + schuld)',
    desc_debt_to_equity: 'Totale schuld / eigen vermogen',
    desc_debt_to_assets: 'Totale schuld / totaal activa',
    desc_equity_ratio: 'Eigen vermogen / totaal activa',
    desc_interest_coverage: 'EBIT / |rentelasten|',
    desc_net_debt_to_ebitda: 'Netto schuld / EBITDA', desc_fcf_margin: 'Vrije kasstroom / omzet',
    desc_cf_to_net_income: 'Kwaliteit winst: operationele CF / nettoresultaat',
    desc_asset_turnover: 'Omzet / totaal activa',
    // Status
    status_good: 'GOED', status_attention: 'AANDACHT', status_na: 'n.b.',
    // Export
    export_excel: 'Excel', export_pdf: 'PDF', new_analysis: '+ Nieuwe analyse',
  },
  en: {
    // Tabs
    tab_overview: 'Overview', tab_income: 'Income Statement', tab_balance: 'Balance Sheet',
    tab_cashflow: 'Cash Flow', tab_growth: 'Growth Analysis',
    tab_vertical: 'Vertical Analysis', tab_ratios: 'Ratios',
    history: 'History', favorites: 'Favorites',
    // Income rows
    revenue: 'Revenue', cogs: '  Cost of Goods Sold', gross_profit: 'Gross Profit',
    selling_general_admin: '  General & Admin. (SG&A)',
    research_development: '  Research & Development',
    selling_marketing: '  Marketing & Selling',
    operating_income: '  Operating Income (EBIT)', ebitda: '  EBITDA',
    interest_expense: '  Interest Expense', pretax_income: '  Income Before Tax',
    tax: '  Tax Provision', net_income: 'Net Income',
    depreciation: '  Depreciation & Amortization',
    // Balance
    assets_hdr: 'ASSETS', liab_hdr: 'LIABILITIES & EQUITY',
    total_assets: 'Total Assets', current_assets: '  Current Assets',
    cash: '    Cash & Equivalents', inventory: '    Inventory',
    receivables: '    Accounts Receivable',
    total_liabilities: 'Total Liabilities', current_liabilities: '  Current Liabilities',
    total_debt: '  Total Debt', long_term_debt: '  Long-Term Debt', equity: "Shareholders' Equity",
    // Cashflow
    operating_cf: 'Operating Cash Flow', investing_cf: 'Investing Cash Flow',
    financing_cf: 'Financing Cash Flow', capex: 'Capital Expenditure (CapEx)',
    free_cf: 'Free Cash Flow (FCF)',
    // Analysis headers
    sec_income: 'INCOME STATEMENT', sec_balance: 'BALANCE SHEET', sec_cashflow: 'CASH FLOW',
    sec_opex: 'OPERATING COST BREAKDOWN',
    yoy_sub: 'year-on-year growth', pct_sub: '% of revenue', abs_sub: 'absolute',
    basis_lbl: '(base)', index_lbl: 'Index (base = first year = 100)',
    // KPI labels
    kpi_revenue: 'Revenue', kpi_net_income: 'Net Income', kpi_gross_margin: 'Gross Margin',
    kpi_net_margin: 'Net Margin', kpi_ebitda_margin: 'EBITDA Margin',
    kpi_current_ratio: 'Current Ratio', kpi_roe: 'ROE', kpi_equity: "Shareholders' Equity",
    kpi_change_suffix: 'vs. prior year',
    // Table headers
    th_description: 'Description', th_benchmark: 'Benchmark', th_status: 'Status', th_ratio: 'Ratio',
    // Ratio groups
    grp_liquidity: 'LIQUIDITY', grp_profitability: 'PROFITABILITY',
    grp_solvency: 'SOLVENCY', grp_cashflow: 'CASH FLOW & EFFICIENCY',
    // Ratio names
    current_ratio: 'Current Ratio', quick_ratio: 'Quick Ratio', cash_ratio: 'Cash Ratio',
    gross_margin: 'Gross Margin', operating_margin: 'Operating Margin', net_margin: 'Net Margin',
    ebitda_margin: 'EBITDA Margin', roe: 'ROE', roa: 'ROA', roic: 'ROIC',
    debt_to_equity: 'Debt / Equity', debt_to_assets: 'Debt / Assets', equity_ratio: 'Equity Ratio',
    interest_coverage: 'Interest Coverage', net_debt_to_ebitda: 'Net Debt / EBITDA',
    fcf_margin: 'FCF Margin', cf_to_net_income: 'CF / Net Income', asset_turnover: 'Asset Turnover',
    // Ratio descriptions
    desc_current_ratio: 'Current assets / current liabilities',
    desc_quick_ratio: '(Current assets − inventory) / current liabilities',
    desc_cash_ratio: 'Cash & equivalents / current liabilities',
    desc_gross_margin: 'Gross profit / revenue', desc_operating_margin: 'EBIT / revenue',
    desc_net_margin: 'Net income / revenue', desc_ebitda_margin: 'EBITDA / revenue',
    desc_roe: 'Net income / shareholders equity', desc_roa: 'Net income / total assets',
    desc_roic: 'EBIT / (equity + debt)',
    desc_debt_to_equity: 'Total debt / shareholders equity',
    desc_debt_to_assets: 'Total debt / total assets',
    desc_equity_ratio: 'Equity / total assets',
    desc_interest_coverage: 'EBIT / |interest expense|',
    desc_net_debt_to_ebitda: 'Net debt / EBITDA', desc_fcf_margin: 'Free cash flow / revenue',
    desc_cf_to_net_income: 'Earnings quality: operating CF / net income',
    desc_asset_turnover: 'Revenue / total assets',
    // Status
    status_good: 'GOOD', status_attention: 'ATTENTION', status_na: 'n/a',
    // Export
    export_excel: 'Excel', export_pdf: 'PDF', new_analysis: '+ New Analysis',
  }
};

function t(key) { return (LABELS[currentLang] || LABELS.nl)[key] || LABELS.nl[key] || key; }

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

  _updateExportBtns(d.session_id);

  // Favoriete knop
  updateFavBtn(d.ticker);

  // Jaar filter
  buildYearFilter(d.years);

  // Render alles
  rerender();
  updateI18n();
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
  sec.innerHTML = items.map(c => {
    const text = c[currentLang] || c.nl || c.text || '';
    return `<div class="commentary-item ${esc(c.type)}">
       <span class="commentary-icon">${icons[c.type] || '•'}</span>
       <span>${esc(text)}</span>
     </div>`;
  }).join('');
}

/* ─── KPI Cards ───────────────────────────────────────────────────────────────── */
function renderKPIs(d) {
  const is_  = d.income_statement;
  const bs   = d.balance_sheet;
  const rat  = d.ratios;
  const hor  = d.horizontal?.income_statement || {};
  const yr   = d.years[d.years.length - 1];

  const kpis = [
    { label: t('kpi_revenue'),       value: fmtNum(last(is_.revenue)),          change: last(hor.revenue)    },
    { label: t('kpi_net_income'),    value: fmtNum(last(is_.net_income)),        change: last(hor.net_income) },
    { label: t('kpi_gross_margin'),  value: fmtPct1(last(rat.gross_margin)),     change: null },
    { label: t('kpi_net_margin'),    value: fmtPct1(last(rat.net_margin)),       change: null },
    { label: t('kpi_ebitda_margin'), value: fmtPct1(last(rat.ebitda_margin)),    change: null },
    { label: t('kpi_current_ratio'), value: fmtFixed(last(rat.current_ratio),2), change: null },
    { label: t('kpi_roe'),           value: fmtPct1(last(rat.roe)),              change: null },
    { label: t('kpi_equity'),        value: fmtNum(last(bs.equity)),             change: last(d.horizontal?.balance_sheet?.equity) },
  ];

  document.getElementById('kpi-grid').innerHTML = kpis.map(k => {
    let chgHtml = '';
    if (k.change !== null && k.change !== undefined) {
      const cls   = k.change > 0 ? 'up' : k.change < 0 ? 'down' : 'neutral';
      const arrow = k.change > 0 ? '▲' : k.change < 0 ? '▼' : '–';
      chgHtml = `<div class="kpi-change ${cls}">${arrow} ${Math.abs(k.change).toFixed(1)}% ${t('kpi_change_suffix')}</div>`;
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
  const is_ = d.income_statement;
  function optRow(key) {
    const vals = is_[key] || [];
    return vals.some(v => v !== null) ? [{ label: t(key), key, bold: false }] : [];
  }
  const rows = [
    { label: t('revenue'),          key: 'revenue',          bold: true  },
    { label: t('cogs'),             key: 'cogs',             bold: false },
    { label: t('gross_profit'),     key: 'gross_profit',     bold: true  },
    ...optRow('selling_general_admin'),
    ...optRow('research_development'),
    ...optRow('selling_marketing'),
    { label: t('operating_income'), key: 'operating_income', bold: false },
    { label: t('ebitda'),           key: 'ebitda',           bold: false },
    { label: t('interest_expense'), key: 'interest_expense', bold: false },
    { label: t('pretax_income'),    key: 'pretax_income',    bold: false },
    { label: t('tax'),              key: 'tax',              bold: false },
    { label: t('net_income'),       key: 'net_income',       bold: true  },
    { label: t('depreciation'),     key: 'depreciation',     bold: false },
  ];
  setHtml('income-container', buildFinSection(t('tab_income'), d, 'income_statement', rows));
}

function renderBalance(d) {
  const rows = [
    { label: t('assets_hdr'),          key: null,                  section: true },
    { label: t('total_assets'),        key: 'total_assets',        bold: true  },
    { label: t('current_assets'),      key: 'current_assets',      bold: false },
    { label: t('cash'),                key: 'cash',                bold: false },
    { label: t('inventory'),           key: 'inventory',           bold: false },
    { label: t('receivables'),         key: 'receivables',         bold: false },
    { label: t('liab_hdr'),            key: null,                  section: true },
    { label: t('total_liabilities'),   key: 'total_liabilities',   bold: true  },
    { label: t('current_liabilities'), key: 'current_liabilities', bold: false },
    { label: t('total_debt'),          key: 'total_debt',          bold: false },
    { label: t('long_term_debt'),      key: 'long_term_debt',      bold: false },
    { label: t('equity'),              key: 'equity',              bold: true  },
  ];
  setHtml('balance-container', buildFinSection(t('tab_balance'), d, 'balance_sheet', rows));
}

function renderCashflow(d) {
  const rows = [
    { label: t('operating_cf'), key: 'operating_cf', bold: true  },
    { label: t('investing_cf'), key: 'investing_cf', bold: false },
    { label: t('financing_cf'), key: 'financing_cf', bold: false },
    { label: t('capex'),        key: 'capex',        bold: false },
    { label: t('free_cf'),      key: 'free_cf',      bold: true  },
  ];
  setHtml('cashflow-container', buildFinSection(t('tab_cashflow'), d, 'cash_flow', rows));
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
        <thead><tr><th>${t('th_description')}</th>${hdr}</tr></thead>
        <tbody>${body}</tbody>
      </table>
    </div>
  </div>`;
}

/* ─── Groei-analyse ───────────────────────────────────────────────────────────── */
function renderGrowth(d) {
  const sections = [
    { titleKey: 'sec_income', cat: 'income_statement', items: [
      ['revenue'],['gross_profit'],['operating_income'],['ebitda'],['net_income'],
    ]},
    { titleKey: 'sec_balance', cat: 'balance_sheet', items: [
      ['total_assets'],['equity'],['total_debt'],
    ]},
    { titleKey: 'sec_cashflow', cat: 'cash_flow', items: [
      ['operating_cf'],['free_cf'],['capex'],
    ]},
  ];
  const yrs = d.years;
  const n = yrs.length;

  function calcIndex(absVals) {
    const base = absVals.find(v => v !== null && v !== undefined);
    if (!base) return absVals.map(() => null);
    return absVals.map(v => v !== null && v !== undefined ? Math.round(v / base * 10) / 10 : null);
  }

  // Kolomkoppen: Jaar0 | Jaar1 | YoY%'1 | Jaar2 | YoY%'2 | ... | [idx sectie]
  function absHdr(i) { return `<th class="col-abs">${yrs[i]}${i===0 ? `<br><small>${t('basis_lbl')}</small>` : ''}</th>`; }
  function yoyHdr(i) { return `<th class="col-yoy">YoY%<br><small>'${String(yrs[i]).slice(2)}</small></th>`; }

  const mainHdrs = yrs.map((_, i) => absHdr(i) + (i > 0 ? yoyHdr(i) : '')).join('');
  const idxHdrs  = yrs.map(y => `<th class="col-idx">${y}</th>`).join('');

  const tables = sections.map(sec => {
    const body = sec.items.map(([key], ri) => {
      const absVals = (d[sec.cat] || {})[key] || [];
      const yoyVals = (d.horizontal?.[sec.cat] || {})[key] || [];
      const idxVals = calcIndex(absVals);

      const mainCells = yrs.map((_, i) => {
        const av = absVals[i];
        const absCell = av !== null && av !== undefined
          ? `<td class="col-abs">${fmtNum(av)}</td>`
          : `<td class="col-abs"><span class="cell-neu">–</span></td>`;
        if (i === 0) return absCell;
        const yv = yoyVals[i];
        const yoyCell = (yv !== null && yv !== undefined)
          ? (() => { const cls = yv > 0 ? 'cell-pos' : yv < 0 ? 'cell-neg' : 'cell-neu'; const arrow = yv > 0 ? '▲ ' : '▼ '; return `<td class="col-yoy"><span class="${cls}">${arrow}${Math.abs(yv).toFixed(1)}%</span></td>`; })()
          : `<td class="col-yoy"><span class="cell-neu">–</span></td>`;
        return absCell + yoyCell;
      }).join('');

      const idxCells = idxVals.map((iv, i) => {
        if (iv === null) return `<td class="col-idx"><span class="cell-neu">–</span></td>`;
        const cls = i === 0 ? '' : iv > 100 ? ' class="cell-pos"' : iv < 100 ? ' class="cell-neg"' : '';
        return `<td class="col-idx"><span${cls}>${iv.toFixed(1)}</span></td>`;
      }).join('');

      const rowCls = ri % 2 ? 'row-alt' : '';
      return `<tr class="${rowCls}"><td>${t(key)}</td>${mainCells}<td class="col-sep"></td>${idxCells}</tr>`;
    }).join('');

    return `<div class="table-section">
      <div class="table-section-title">${t(sec.titleKey)}<span class="table-section-sub">${t('yoy_sub')}</span></div>
      <div class="table-wrap">
        <table class="fin-table growth-table">
          <thead>
            <tr>
              <th rowspan="1">${t('th_description')}</th>
              ${mainHdrs}
              <th class="col-sep"></th>
              <th colspan="${n}" class="col-idx-hdr">${t('index_lbl')}</th>
            </tr>
          </thead>
          <tbody>${body}</tbody>
        </table>
      </div>
    </div>`;
  }).join('');
  setHtml('growth-container', tables);
}

/* ─── Verticale analyse ───────────────────────────────────────────────────────── */
function renderVertical(d) {
  const yrs = d.years;
  const n = yrs.length;

  // Kolom-headers: per jaar 2 kolommen (absoluut | %)
  const yearHeaders = yrs.map(y =>
    `<th colspan="2" class="col-yr-hdr">${y}</th>`
  ).join('');
  const subHeaders = yrs.map(() =>
    `<th class="col-abs">${t('abs_sub')}</th><th class="col-yoy">${t('pct_sub')}</th>`
  ).join('');

  function makeRow(lbl, cat, key, bold, ri) {
    const absVals = (d[cat] || {})[key] || [];
    const pctVals = (d.vertical?.[cat] || {})[key] || [];
    const cells = yrs.map((_, i) => {
      const av = absVals[i], pv = pctVals[i];
      const absTd = av !== null && av !== undefined ? `<td class="col-abs">${fmtNum(av)}</td>` : `<td class="col-abs">–</td>`;
      const pctTd = pv !== null && pv !== undefined ? `<td class="col-yoy">${pv.toFixed(1)}%</td>` : `<td class="col-yoy">–</td>`;
      return absTd + pctTd;
    }).join('');
    const cls = bold ? 'row-highlight' : (ri % 2 ? 'row-alt' : '');
    return `<tr class="${cls}"><td>${lbl}</td>${cells}</tr>`;
  }

  function makeOpexRow(key, ri) {
    const absVals = (d.income_statement || {})[key] || [];
    if (!absVals.some(v => v !== null && v !== undefined)) return '';
    return makeRow(t(key), 'income_statement', key, false, ri);
  }

  function sectionHdr(label, colspan) {
    return `<tr class="row-section-hdr"><td colspan="${colspan}">${label}</td></tr>`;
  }

  const totalCols = 1 + 2 * n;

  // W&V sectie
  let riIdx = 0;
  const incomeRows = [
    makeRow(t('revenue'),         'income_statement', 'revenue',         true,  riIdx++),
    makeRow(t('cogs'),            'income_statement', 'cogs',            false, riIdx++),
    makeRow(t('gross_profit'),    'income_statement', 'gross_profit',    true,  riIdx++),
  ];
  // Kostenuitsplitsing
  const opexRows = ['selling_general_admin','research_development','selling_marketing']
    .map(k => makeOpexRow(k, riIdx++)).filter(Boolean);
  if (opexRows.length) {
    incomeRows.push(sectionHdr(`&nbsp;&nbsp;&nbsp;${t('sec_opex')}`, totalCols));
    incomeRows.push(...opexRows);
  }
  incomeRows.push(
    makeRow(t('operating_income'), 'income_statement', 'operating_income', true,  riIdx++),
    makeRow(t('ebitda'),           'income_statement', 'ebitda',           false, riIdx++),
    makeRow(t('interest_expense'), 'income_statement', 'interest_expense', false, riIdx++),
    makeRow(t('net_income'),       'income_statement', 'net_income',       true,  riIdx++),
  );

  riIdx = 0;
  const balanceRows = [
    makeRow(t('total_assets'),      'balance_sheet', 'total_assets',     true,  riIdx++),
    makeRow(t('current_assets'),    'balance_sheet', 'current_assets',   false, riIdx++),
    makeRow(t('cash'),              'balance_sheet', 'cash',             false, riIdx++),
    makeRow(t('equity'),            'balance_sheet', 'equity',           true,  riIdx++),
    makeRow(t('total_debt'),        'balance_sheet', 'total_debt',       false, riIdx++),
  ];

  riIdx = 0;
  const cfRows = [
    makeRow(t('operating_cf'), 'cash_flow', 'operating_cf', true,  riIdx++),
    makeRow(t('free_cf'),      'cash_flow', 'free_cf',      false, riIdx++),
    makeRow(t('capex'),        'cash_flow', 'capex',        false, riIdx++),
  ];

  function buildTable(titleKey, rows) {
    return `<div class="table-section">
      <div class="table-section-title">${t(titleKey)}<span class="table-section-sub">${t('pct_sub')}</span></div>
      <div class="table-wrap">
        <table class="fin-table vertical-table">
          <thead>
            <tr><th rowspan="2">${t('th_description')}</th>${yearHeaders}</tr>
            <tr>${subHeaders}</tr>
          </thead>
          <tbody>${rows.join('')}</tbody>
        </table>
      </div>
    </div>`;
  }

  const html = buildTable('sec_income', incomeRows)
             + buildTable('sec_balance', balanceRows)
             + buildTable('sec_cashflow', cfRows);
  setHtml('vertical-container', html);
}

/* ─── Ratio-analyse ───────────────────────────────────────────────────────────── */
function renderRatios(d) {
  const rat = d.ratios;
  const yrs = d.years;
  const groups = [
    { titleKey: 'grp_liquidity', rows: [
      { key: 'current_ratio',  fmt: 'num', bench: '> 1.5', low: false },
      { key: 'quick_ratio',    fmt: 'num', bench: '> 1.0', low: false },
      { key: 'cash_ratio',     fmt: 'num', bench: '> 0.3', low: false },
    ]},
    { titleKey: 'grp_profitability', rows: [
      { key: 'gross_margin',     fmt: 'pct', bench: '> 30%', low: false },
      { key: 'operating_margin', fmt: 'pct', bench: '> 10%', low: false },
      { key: 'net_margin',       fmt: 'pct', bench: '> 5%',  low: false },
      { key: 'ebitda_margin',    fmt: 'pct', bench: '> 15%', low: false },
      { key: 'roe',              fmt: 'pct', bench: '> 10%', low: false },
      { key: 'roa',              fmt: 'pct', bench: '> 5%',  low: false },
      { key: 'roic',             fmt: 'pct', bench: '> 8%',  low: false },
    ]},
    { titleKey: 'grp_solvency', rows: [
      { key: 'debt_to_equity',    fmt: 'num', bench: '< 2.0', low: true  },
      { key: 'debt_to_assets',    fmt: 'num', bench: '< 0.6', low: true  },
      { key: 'equity_ratio',      fmt: 'pct', bench: '> 30%', low: false },
      { key: 'interest_coverage', fmt: 'num', bench: '> 3.0', low: false },
      { key: 'net_debt_to_ebitda',fmt: 'num', bench: '< 3.0', low: true  },
    ]},
    { titleKey: 'grp_cashflow', rows: [
      { key: 'fcf_margin',       fmt: 'pct', bench: '> 5%',  low: false },
      { key: 'cf_to_net_income', fmt: 'num', bench: '> 1.0', low: false },
      { key: 'asset_turnover',   fmt: 'num', bench: '> 0.5', low: false },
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
      let status = `<td><span class="status-pill status-na">${t('status_na')}</span></td>`;
      if (latest !== undefined) {
        const benchNum = parseFloat(row.bench.replace(/[^0-9.]/g, ''));
        const good = row.low ? latest <= benchNum : latest >= benchNum;
        status = `<td><span class="status-pill ${good ? 'status-good' : 'status-bad'}">${good ? t('status_good') : t('status_attention')}</span></td>`;
      }
      return `<tr>
        <td><div>${t(row.key)}</div><div class="ratio-desc">${t('desc_' + row.key)}</div></td>
        ${cells}
        <td class="bench-col">${row.bench}</td>
        ${status}
      </tr>`;
    }).join('');
    return `<div class="ratio-group">
      <div class="ratio-group-title">${t(grp.titleKey)}</div>
      <div class="ratio-table-wrap">
        <table class="ratio-table">
          <thead><tr><th>${t('th_ratio')}</th>${hdr}<th>${t('th_benchmark')}</th><th>${t('th_status')}</th></tr></thead>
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

/* ─── Taal ────────────────────────────────────────────────────────────────────── */
function switchLang(lang) {
  if (lang === currentLang) return;
  currentLang = lang;
  document.getElementById('lang-nl-btn')?.classList.toggle('active', lang === 'nl');
  document.getElementById('lang-en-btn')?.classList.toggle('active', lang === 'en');
  updateI18n();
  if (rawData) {
    destroyCharts();
    rerender();
    if (currentSession) _updateExportBtns(currentSession);
  }
}

function updateI18n() {
  // Vertaal data-i18n elementen in de HTML
  document.querySelectorAll('[data-i18n]').forEach(el => {
    const key = el.getAttribute('data-i18n');
    if (LABELS[currentLang]?.[key]) el.textContent = LABELS[currentLang][key];
  });
  // Tab labels
  document.querySelectorAll('.tab-btn [data-i18n]').forEach(el => {
    const key = el.getAttribute('data-i18n');
    if (LABELS[currentLang]?.[key]) el.textContent = LABELS[currentLang][key];
  });
}

function _updateExportBtns(sessionId) {
  document.getElementById('export-excel-btn').onclick = () =>
    window.location.href = `/api/export/${sessionId}?lang=${currentLang}`;
  document.getElementById('export-pdf-btn').onclick = () =>
    window.open(`/api/export/${sessionId}/print?lang=${currentLang}`, '_blank');
}
