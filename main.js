import { parseReport, analyze, secToHm, fmtNum, hmsToSec } from './parser.js';
import { generateInsights } from './insights.js';
import { buildAllCharts, buildComparisonCharts, renderHeatmap } from './charts.js';
import { exportSingleReport, exportComparison } from './excel.js';

// ============== STATE ==============
const state = {
  // Single report
  report: null,         // { meta, rows, dataRange, minDate, maxDate }
  analysis: null,       // analyze(rows) output
  charts: {},
  // Multi-file compare
  reports: [],          // array of report objects
  analyses: [],
  compareCharts: {},
  // UI state (resettable)
  currentTab: 'single',
  currentSubTab: 'overview',
  defaults: {
    sortKey: 'Time',
    sortAsc: false,
    filter: 'all',
    search: '',
    assetSortKey: 'visits',
    assetSortAsc: false,
    assetSearch: '',
    qualityFilter: 'all'
  },
  ui: null  // current copy of UI controls
};
state.ui = { ...state.defaults };

// ============== LAYOUT ==============
const app = document.getElementById('app');
app.innerHTML = `
  <header>
    <div class="brand">
      <div class="brand-mark">F</div>
      <div>
        <h1>Fleet Intelligence</h1>
        <div class="subtitle" id="report-subtitle">Awaiting data import</div>
      </div>
    </div>
    <div class="header-actions" id="header-actions" style="display:none;">
      <button class="btn danger" id="btn-reset" title="Restore default sort/filter/view">
        <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M3 12a9 9 0 1 0 3-6.7L3 8"/><path d="M3 3v5h5"/></svg>
        Reset View
      </button>
      <button class="btn" id="btn-export">
        <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg>
        Export Excel
      </button>
      <button class="btn theme-toggle" id="btn-theme" title="Toggle light/dark mode">
        <svg id="icon-moon" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79z"/></svg>
        <svg id="icon-sun" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" style="display:none;"><circle cx="12" cy="12" r="5"/><line x1="12" y1="1" x2="12" y2="3"/><line x1="12" y1="21" x2="12" y2="23"/><line x1="4.22" y1="4.22" x2="5.64" y2="5.64"/><line x1="18.36" y1="18.36" x2="19.78" y2="19.78"/><line x1="1" y1="12" x2="3" y2="12"/><line x1="21" y1="12" x2="23" y2="12"/><line x1="4.22" y1="19.78" x2="5.64" y2="18.36"/><line x1="18.36" y1="5.64" x2="19.78" y2="4.22"/></svg>
      </button>
    </div>
  </header>

  <div class="tabs-main">
    <button class="tab-main active" data-maintab="single">
      <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/></svg>
      Single Report
    </button>
    <button class="tab-main" data-maintab="compare">
      <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="3" width="7" height="7"/><rect x="14" y="3" width="7" height="7"/><rect x="14" y="14" width="7" height="7"/><rect x="3" y="14" width="7" height="7"/></svg>
      Compare Reports <span class="tab-badge" id="compare-count" style="display:none;">0</span>
    </button>
  </div>

  <input type="file" id="file-input" accept=".csv" style="display:none" />
  <input type="file" id="file-input-multi" accept=".csv" multiple style="display:none" />

  <!-- =============== SINGLE REPORT TAB =============== -->
  <div id="maintab-single">
    <div class="dropzone-wrap" id="dropzone-wrap">
      <div class="dropzone" id="dropzone">
        <svg class="dropzone-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5">
          <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/>
          <polyline points="17 8 12 3 7 8"/>
          <line x1="12" y1="3" x2="12" y2="15"/>
        </svg>
        <h2>Drop your schedule report here</h2>
        <p>Import a zone activity CSV exported from your fleet system. Auto-detects the standard schedule report format with IN/OUT events, durations, and distances per asset.</p>
        <button class="btn primary" style="margin: 0 auto;" id="btn-pick-single">Choose CSV file</button>
        <div class="file-types">.csv  ·  schedule report format</div>
      </div>
    </div>

    <div class="tabs" id="tabs-single" style="display:none;">
      <button class="tab active" data-pane="overview">Overview</button>
      <button class="tab" data-pane="patterns">Time Patterns</button>
      <button class="tab" data-pane="assets">Assets</button>
      <button class="tab" data-pane="quality">Data Quality</button>
      <button class="tab" data-pane="log">Activity Log</button>
    </div>

    <main id="dashboard" style="display:none;">
      <div class="zone-banner">
        <div>
          <div class="zone-name" id="zone-name">—</div>
          <div class="zone-period" id="zone-period">—</div>
        </div>
        <div style="display:flex;gap:24px;">
          <div>
            <div class="kpi-label">Total events</div>
            <div style="font-family:'JetBrains Mono',monospace;margin-top:4px;" id="zone-events">—</div>
          </div>
          <div>
            <div class="kpi-label">Days covered</div>
            <div style="font-family:'JetBrains Mono',monospace;margin-top:4px;" id="zone-days">—</div>
          </div>
        </div>
      </div>

      <div class="pane active" id="pane-overview">
        <div class="kpi-grid" id="kpi-grid"></div>
        <div class="card" style="margin-bottom:24px;">
          <h3>Auto-generated insights <span class="hint">Patterns detected in this report</span></h3>
          <div class="insight-list" id="insights"></div>
        </div>
        <div class="grid-2">
          <div class="card"><h3>Daily Activity <span class="hint">IN vs OUT events per day</span></h3><div class="chart-wrap"><canvas id="chart-daily"></canvas></div></div>
          <div class="card"><h3>Visits by Day of Week</h3><div class="chart-wrap"><canvas id="chart-dow"></canvas></div></div>
        </div>
      </div>

      <div class="pane" id="pane-patterns">
        <div class="grid-2 equal">
          <div class="card"><h3>Activity by Hour of Day <span class="hint">Reveals route schedules</span></h3><div class="chart-wrap"><canvas id="chart-hour"></canvas></div></div>
          <div class="card"><h3>Visit Duration Distribution <span class="hint">How long assets stay</span></h3><div class="chart-wrap"><canvas id="chart-duration"></canvas></div></div>
        </div>
        <div class="card" style="margin-bottom:24px;">
          <h3>Activity Heatmap <span class="hint">Day × Hour — darker = more activity</span></h3>
          <div id="heatmap"></div>
          <div class="heatmap-axis" id="heatmap-axis"></div>
        </div>
        <div class="card"><h3>Cumulative Activity Over Period</h3><div class="chart-wrap"><canvas id="chart-cumulative"></canvas></div></div>
      </div>

      <div class="pane" id="pane-assets">
        <div class="grid-2 equal">
          <div class="card"><h3>Top 15 Most Active Assets <span class="hint">By event count</span></h3><div class="chart-wrap tall"><canvas id="chart-top"></canvas></div></div>
          <div class="card"><h3>Top 15 Highest Mileage <span class="hint">Cumulative miles</span></h3><div class="chart-wrap tall"><canvas id="chart-miles"></canvas></div></div>
        </div>
        <div class="card">
          <h3>Per-Asset Summary <span class="hint">Click column to sort</span></h3>
          <div class="controls">
            <input type="text" class="search-input" id="asset-search" placeholder="Filter asset ID..." />
            <span style="margin-left:auto;font-family:'JetBrains Mono',monospace;font-size:11px;color:var(--text-dim);" id="asset-count">— assets</span>
          </div>
          <div class="table-wrap">
            <table id="asset-table">
              <thead><tr>
                <th data-sort="asset">Asset</th>
                <th data-sort="visits" class="num">Visits</th>
                <th data-sort="days" class="num">Days Active</th>
                <th data-sort="totalMin" class="num">Total Time</th>
                <th data-sort="avgMin" class="num">Avg Visit</th>
                <th data-sort="miles" class="num">Miles</th>
                <th data-sort="firstSeen">First Seen</th>
                <th data-sort="lastSeen">Last Seen</th>
              </tr></thead>
              <tbody id="asset-body"></tbody>
            </table>
          </div>
        </div>
      </div>

      <div class="pane" id="pane-quality">
        <div class="kpi-grid" id="quality-kpi-grid"></div>
        <div class="card" style="margin-bottom:24px;">
          <h3>Data Quality Issues <span class="hint">Records flagged for review</span></h3>
          <div class="controls">
            <span class="pill active" data-quality="all">All issues</span>
            <span class="pill" data-quality="orphan">Orphans</span>
            <span class="pill" data-quality="driveby">Drive-bys</span>
            <span class="pill" data-quality="stuck">Stuck visits</span>
            <span style="margin-left:auto;font-family:'JetBrains Mono',monospace;font-size:11px;color:var(--text-dim);" id="quality-count">— rows</span>
          </div>
          <div class="table-wrap">
            <table>
              <thead><tr><th>Asset</th><th>Time</th><th>Direction</th><th>Visit Duration</th><th>Issue</th></tr></thead>
              <tbody id="quality-body"></tbody>
            </table>
          </div>
        </div>
      </div>

      <div class="pane" id="pane-log">
        <div class="card">
          <h3>Activity Log <span class="hint">Every event in the report</span></h3>
          <div class="controls">
            <input type="text" class="search-input" id="search" placeholder="Search asset ID..." />
            <span class="pill active" data-filter="all">All</span>
            <span class="pill" data-filter="IN">IN only</span>
            <span class="pill" data-filter="OUT">OUT only</span>
            <span style="margin-left:auto;font-family:'JetBrains Mono',monospace;font-size:11px;color:var(--text-dim);" id="row-count">— rows</span>
          </div>
          <div class="table-wrap">
            <table id="data-table">
              <thead><tr>
                <th data-sort="Asset">Asset</th>
                <th data-sort="Time">Time</th>
                <th data-sort="IN/OUT">Direction</th>
                <th data-sort="Time In Zone">Time in Zone</th>
                <th data-sort="Duration">Duration</th>
                <th data-sort="Distance (Miles)" class="num">Distance (mi)</th>
              </tr></thead>
              <tbody id="data-body"></tbody>
            </table>
          </div>
        </div>
      </div>
    </main>
  </div>

  <!-- =============== COMPARE TAB =============== -->
  <div id="maintab-compare" style="display:none;">
    <main>
      <div class="card" style="margin-bottom:20px;">
        <h3>Loaded Reports <span class="hint">Drop multiple files — distinguished by date range</span></h3>
        <div class="file-list" id="file-list">
          <div class="empty-state">No reports loaded. Drop CSV files below to begin.</div>
        </div>
        <div class="compare-dropzone" id="compare-dropzone">
          <p>Drop CSV files here, or click to choose multiple files</p>
          <div class="file-types">Up to 5 reports for comparison</div>
        </div>
      </div>

      <div id="compare-content" style="display:none;">
        <div class="card" style="margin-bottom:20px;">
          <h3>Side-by-side Summary</h3>
          <div class="table-wrap" style="max-height: none;">
            <table id="compare-table">
              <thead id="compare-thead"></thead>
              <tbody id="compare-tbody"></tbody>
            </table>
          </div>
        </div>

        <div class="card" style="margin-bottom:20px;">
          <h3>Hourly Pattern Comparison</h3>
          <div class="chart-wrap"><canvas id="cmp-hour"></canvas></div>
        </div>

        <div class="grid-2 equal">
          <div class="card">
            <h3>Day of Week Comparison</h3>
            <div class="chart-wrap"><canvas id="cmp-dow"></canvas></div>
          </div>
          <div class="card">
            <h3>Key Metrics Comparison</h3>
            <div class="chart-wrap"><canvas id="cmp-kpi"></canvas></div>
          </div>
        </div>
      </div>
    </main>
  </div>
`;

// ============== THEME ==============
const savedTheme = window.matchMedia && window.matchMedia('(prefers-color-scheme: light)').matches ? 'light' : 'dark';
document.documentElement.setAttribute('data-theme', savedTheme);
updateThemeIcon();

document.getElementById('btn-theme').addEventListener('click', () => {
  const cur = document.documentElement.getAttribute('data-theme');
  document.documentElement.setAttribute('data-theme', cur === 'dark' ? 'light' : 'dark');
  updateThemeIcon();
  if (state.report) rebuildSingleCharts();
  if (state.reports.length) rebuildCompareCharts();
});
function updateThemeIcon() {
  const dark = document.documentElement.getAttribute('data-theme') === 'dark';
  document.getElementById('icon-moon').style.display = dark ? '' : 'none';
  document.getElementById('icon-sun').style.display = dark ? 'none' : '';
}

// ============== MAIN TABS ==============
document.querySelectorAll('.tab-main').forEach(tab => {
  tab.addEventListener('click', () => {
    document.querySelectorAll('.tab-main').forEach(t => t.classList.remove('active'));
    tab.classList.add('active');
    state.currentTab = tab.dataset.maintab;
    document.getElementById('maintab-single').style.display = state.currentTab === 'single' ? '' : 'none';
    document.getElementById('maintab-compare').style.display = state.currentTab === 'compare' ? '' : 'none';
  });
});

// ============== SUB TABS ==============
document.querySelectorAll('#tabs-single .tab').forEach(tab => {
  tab.addEventListener('click', () => {
    document.querySelectorAll('#tabs-single .tab').forEach(t => t.classList.remove('active'));
    document.querySelectorAll('#dashboard .pane').forEach(p => p.classList.remove('active'));
    tab.classList.add('active');
    document.getElementById('pane-' + tab.dataset.pane).classList.add('active');
    state.currentSubTab = tab.dataset.pane;
  });
});

// ============== FILE HANDLING — SINGLE ==============
const fileInput = document.getElementById('file-input');
const dropzone = document.getElementById('dropzone');
dropzone.addEventListener('click', () => fileInput.click());

fileInput.addEventListener('change', e => {
  if (e.target.files.length) loadSingle(e.target.files[0]);
});

['dragenter', 'dragover'].forEach(evt =>
  dropzone.addEventListener(evt, e => { e.preventDefault(); dropzone.classList.add('drag'); })
);
['dragleave', 'drop'].forEach(evt =>
  dropzone.addEventListener(evt, e => { e.preventDefault(); dropzone.classList.remove('drag'); })
);
dropzone.addEventListener('drop', e => {
  if (e.dataTransfer.files.length) loadSingle(e.dataTransfer.files[0]);
});

function loadSingle(file) {
  const reader = new FileReader();
  reader.onload = ev => {
    try {
      state.report = parseReport(ev.target.result, file.name);
      state.analysis = analyze(state.report.rows);
      state.ui = { ...state.defaults };
      showSingleDashboard();
    } catch (e) {
      alert(e.message);
    }
  };
  reader.readAsText(file);
}

// ============== FILE HANDLING — MULTI ==============
const fileInputMulti = document.getElementById('file-input-multi');
const compareDropzone = document.getElementById('compare-dropzone');
compareDropzone.addEventListener('click', () => fileInputMulti.click());
fileInputMulti.addEventListener('change', e => {
  Array.from(e.target.files).forEach(loadIntoCompare);
  e.target.value = ''; // allow re-selecting same files later
});
['dragenter', 'dragover'].forEach(evt =>
  compareDropzone.addEventListener(evt, e => { e.preventDefault(); compareDropzone.classList.add('drag'); })
);
['dragleave', 'drop'].forEach(evt =>
  compareDropzone.addEventListener(evt, e => { e.preventDefault(); compareDropzone.classList.remove('drag'); })
);
compareDropzone.addEventListener('drop', e => {
  Array.from(e.dataTransfer.files).forEach(loadIntoCompare);
});

function loadIntoCompare(file) {
  if (state.reports.length >= 5) {
    alert('Maximum 5 reports for comparison. Remove one first.');
    return;
  }
  const reader = new FileReader();
  reader.onload = ev => {
    try {
      const report = parseReport(ev.target.result, file.name);
      const analysis = analyze(report.rows);
      // Pair them, then sort the paired list by minDate, then unzip
      const pairs = state.reports.map((r, i) => ({ r, a: state.analyses[i] }));
      pairs.push({ r: report, a: analysis });
      pairs.sort((x, y) => x.r.minDate - y.r.minDate);
      state.reports = pairs.map(p => p.r);
      state.analyses = pairs.map(p => p.a);
      renderCompare();
    } catch (e) {
      alert(`${file.name}: ${e.message}`);
    }
  };
  reader.readAsText(file);
}

function removeReport(idx) {
  state.reports.splice(idx, 1);
  state.analyses.splice(idx, 1);
  renderCompare();
}

// ============== RENDER — SINGLE DASHBOARD ==============
function showSingleDashboard() {
  document.getElementById('dropzone-wrap').style.display = 'none';
  document.getElementById('dashboard').style.display = 'block';
  document.getElementById('tabs-single').style.display = 'flex';
  document.getElementById('header-actions').style.display = 'flex';
  document.getElementById('report-subtitle').textContent = state.report.meta.zone || 'Fleet activity report';

  document.getElementById('zone-name').textContent = state.report.meta.zone || 'Activity Zone';
  document.getElementById('zone-period').textContent = `${state.report.dataRange} · Generated ${state.report.meta.generated}`;
  document.getElementById('zone-events').textContent = fmtNum(state.report.rows.length);
  document.getElementById('zone-days').textContent = state.analysis.kpi.daysCovered;

  renderKPIs();
  renderQualityKPIs();
  document.getElementById('insights').innerHTML = renderInsightsHTML(generateInsights(state.report.rows, state.analysis));
  rebuildSingleCharts();
  renderHeatmap(document.getElementById('heatmap'), document.getElementById('heatmap-axis'), state.report.rows);
  renderAssetTable();
  renderQuality();
  applyLogFilters();
}

function renderKPIs() {
  const k = state.analysis.kpi;
  document.getElementById('kpi-grid').innerHTML = `
    <div class="kpi"><div class="kpi-label">Active Assets</div><div class="kpi-value">${k.activeAssets}</div><div class="kpi-sub">${state.analysis.assetSummary.filter(a => a.days >= 5).length} active 5+ days</div></div>
    <div class="kpi green"><div class="kpi-label">Zone Visits</div><div class="kpi-value">${fmtNum(k.visits)}</div><div class="kpi-sub">${(k.visits / k.activeAssets).toFixed(1)} per asset average</div></div>
    <div class="kpi blue"><div class="kpi-label">Fleet Distance</div><div class="kpi-value">${fmtNum(k.fleetMiles)}<span class="kpi-unit">mi</span></div><div class="kpi-sub">${(k.fleetMiles / k.activeAssets).toFixed(0)} mi per asset avg</div></div>
    <div class="kpi"><div class="kpi-label">Median Visit</div><div class="kpi-value">${secToHm(k.medianSec)}</div><div class="kpi-sub">Half of visits shorter</div></div>
    <div class="kpi warn"><div class="kpi-label">Peak Hour</div><div class="kpi-value">${String(k.peakHour).padStart(2, '0')}:00</div><div class="kpi-sub">${k.peakHourCount} arrivals in this hour</div></div>
  `;
}

function renderQualityKPIs() {
  const k = state.analysis.kpi;
  const q = state.analysis.qualityIssues;
  document.getElementById('quality-kpi-grid').innerHTML = `
    <div class="kpi green"><div class="kpi-label">Data Health Score</div><div class="kpi-value">${k.cleanRate.toFixed(1)}<span class="kpi-unit">%</span></div><div class="kpi-sub">${fmtNum(state.report.rows.length - q.length)} of ${fmtNum(state.report.rows.length)} clean</div></div>
    <div class="kpi warn"><div class="kpi-label">Orphan IN Events</div><div class="kpi-value">${q.filter(x => x._issue === 'orphan' && x['IN/OUT'] === 'IN').length}</div><div class="kpi-sub">No matching OUT</div></div>
    <div class="kpi warn"><div class="kpi-label">Orphan OUT Events</div><div class="kpi-value">${q.filter(x => x._issue === 'orphan' && x['IN/OUT'] === 'OUT').length}</div><div class="kpi-sub">No matching IN</div></div>
    <div class="kpi red"><div class="kpi-label">Drive-by Visits</div><div class="kpi-value">${q.filter(x => x._issue === 'driveby').length}</div><div class="kpi-sub">Under 2 min — likely GPS noise</div></div>
    <div class="kpi red"><div class="kpi-label">Stuck Visits</div><div class="kpi-value">${q.filter(x => x._issue === 'stuck').length}</div><div class="kpi-sub">Over 12 hrs — possibly missed exit</div></div>
  `;
}

function renderInsightsHTML(insights) {
  const iconFor = type => {
    if (type === 'good') return '<polyline points="20 6 9 17 4 12"/>';
    if (type === 'warn') return '<path d="M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z"/><line x1="12" y1="9" x2="12" y2="13"/><line x1="12" y1="17" x2="12.01" y2="17"/>';
    if (type === 'alert') return '<circle cx="12" cy="12" r="10"/><line x1="12" y1="8" x2="12" y2="12"/><line x1="12" y1="16" x2="12.01" y2="16"/>';
    return '<circle cx="12" cy="12" r="10"/><line x1="12" y1="16" x2="12" y2="12"/><line x1="12" y1="8" x2="12.01" y2="8"/>';
  };
  return insights.map(i => `
    <div class="insight ${i.type}">
      <svg class="insight-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">${iconFor(i.type)}</svg>
      <div class="insight-body">${i.text}</div>
    </div>
  `).join('');
}

function rebuildSingleCharts() {
  Object.values(state.charts).forEach(c => c.destroy());
  state.charts = buildAllCharts({
    daily: document.getElementById('chart-daily'),
    dow: document.getElementById('chart-dow'),
    hour: document.getElementById('chart-hour'),
    duration: document.getElementById('chart-duration'),
    cumulative: document.getElementById('chart-cumulative'),
    top: document.getElementById('chart-top'),
    miles: document.getElementById('chart-miles')
  }, state.report.rows, state.analysis);
  // Heatmap also uses theme colors
  if (state.report) {
    renderHeatmap(document.getElementById('heatmap'), document.getElementById('heatmap-axis'), state.report.rows);
  }
}

// ============== ASSET TABLE ==============
function renderAssetTable() {
  const filtered = state.analysis.assetSummary.filter(a =>
    !state.ui.assetSearch || a.asset.toLowerCase().includes(state.ui.assetSearch.toLowerCase())
  );
  filtered.sort((a, b) => {
    let av = a[state.ui.assetSortKey], bv = b[state.ui.assetSortKey];
    if (typeof av === 'string') return state.ui.assetSortAsc ? av.localeCompare(bv) : bv.localeCompare(av);
    return state.ui.assetSortAsc ? av - bv : bv - av;
  });
  document.getElementById('asset-count').textContent = `${filtered.length} assets`;
  document.getElementById('asset-body').innerHTML = filtered.map(a => `
    <tr>
      <td class="asset">${a.asset}</td>
      <td class="num">${a.visits}</td>
      <td class="num">${a.days}</td>
      <td class="num">${secToHm(a.totalMin * 60)}</td>
      <td class="num">${secToHm(a.avgMin * 60)}</td>
      <td class="num">${a.miles.toFixed(1)}</td>
      <td>${a.firstSeen}</td>
      <td>${a.lastSeen}</td>
    </tr>
  `).join('');
  document.querySelectorAll('#asset-table th').forEach(th => {
    th.classList.remove('sorted', 'asc');
    if (th.dataset.sort === state.ui.assetSortKey) {
      th.classList.add('sorted');
      if (state.ui.assetSortAsc) th.classList.add('asc');
    }
  });
}

// ============== QUALITY TABLE ==============
function renderQuality() {
  let filtered = state.analysis.qualityIssues;
  if (state.ui.qualityFilter !== 'all') {
    filtered = filtered.filter(q => q._issue === state.ui.qualityFilter);
  }
  document.getElementById('quality-count').textContent = `${filtered.length} rows`;
  document.getElementById('quality-body').innerHTML = filtered.slice(0, 300).map(q => `
    <tr>
      <td class="asset">${q.Asset}</td>
      <td>${q.Time instanceof Date ? q.Time.toISOString().slice(0, 19).replace('T', ' ') : q.Time}</td>
      <td><span class="tag ${q['IN/OUT'] === 'IN' ? 'in' : 'out'}">${q['IN/OUT']}</span></td>
      <td>${q['Time In Zone'] || '—'}</td>
      <td><span class="tag warn">${q._issueLabel}</span></td>
    </tr>
  `).join('');
  if (filtered.length > 300) {
    document.getElementById('quality-body').innerHTML += `<tr><td colspan="5" class="empty-state">Showing first 300 of ${filtered.length} rows.</td></tr>`;
  }
  // Update active pill
  document.querySelectorAll('[data-quality]').forEach(p => {
    p.classList.toggle('active', p.dataset.quality === state.ui.qualityFilter);
  });
}

// ============== ACTIVITY LOG ==============
function applyLogFilters() {
  let data = state.report.rows.filter(r => {
    if (state.ui.filter !== 'all' && r['IN/OUT'] !== state.ui.filter) return false;
    if (state.ui.search && !r.Asset.toLowerCase().includes(state.ui.search.toLowerCase())) return false;
    return true;
  });
  data.sort((a, b) => {
    let av = a[state.ui.sortKey], bv = b[state.ui.sortKey];
    if (state.ui.sortKey === 'Time') { av = a._date; bv = b._date; }
    if (state.ui.sortKey === 'Time In Zone' || state.ui.sortKey === 'Duration') { av = hmsToSec(av); bv = hmsToSec(bv); }
    if (typeof av === 'string') return state.ui.sortAsc ? av.localeCompare(bv) : bv.localeCompare(av);
    return state.ui.sortAsc ? av - bv : bv - av;
  });
  state._filteredLog = data;

  document.getElementById('row-count').textContent = `${fmtNum(data.length)} rows`;
  const display = data.slice(0, 500);
  let html = display.map(r => `
    <tr>
      <td class="asset">${r.Asset}</td>
      <td>${r.Time}</td>
      <td><span class="tag ${r['IN/OUT'] === 'IN' ? 'in' : 'out'}">${r['IN/OUT']}</span></td>
      <td>${r['Time In Zone'] || '—'}</td>
      <td>${r.Duration || '—'}</td>
      <td class="num">${r['Distance (Miles)'].toFixed(1)}</td>
    </tr>
  `).join('');
  if (data.length > 500) {
    html += `<tr><td colspan="6" class="empty-state">Showing first 500 of ${fmtNum(data.length)} rows.</td></tr>`;
  }
  document.getElementById('data-body').innerHTML = html;

  document.querySelectorAll('#data-table th').forEach(th => {
    th.classList.remove('sorted', 'asc');
    if (th.dataset.sort === state.ui.sortKey) {
      th.classList.add('sorted');
      if (state.ui.sortAsc) th.classList.add('asc');
    }
  });
  // Reflect pills + inputs
  document.querySelectorAll('[data-filter]').forEach(p => {
    p.classList.toggle('active', p.dataset.filter === state.ui.filter);
  });
  document.getElementById('search').value = state.ui.search;
  document.getElementById('asset-search').value = state.ui.assetSearch;
}

// ============== COMPARE RENDER ==============
function renderCompare() {
  const list = document.getElementById('file-list');
  const badge = document.getElementById('compare-count');
  badge.textContent = state.reports.length;
  badge.style.display = state.reports.length ? '' : 'none';

  if (!state.reports.length) {
    list.innerHTML = '<div class="empty-state">No reports loaded. Drop CSV files below to begin.</div>';
    document.getElementById('compare-content').style.display = 'none';
    return;
  }

  list.innerHTML = state.reports.map((r, i) => `
    <div class="file-card s${(i % 5) + 1}">
      <div class="file-info">
        <div class="file-name">${r.meta.zone || r.meta.filename || 'Report ' + (i + 1)}</div>
        <div class="file-meta">
          <span><span class="label">Period:</span> ${r.dataRange}</span>
          <span><span class="label">Events:</span> ${fmtNum(r.rows.length)}</span>
          <span><span class="label">Assets:</span> ${state.analyses[i].kpi.activeAssets}</span>
          <span><span class="label">File:</span> ${r.meta.filename}</span>
        </div>
      </div>
      <button class="btn-icon" onclick="window._removeReport(${i})" title="Remove">
        <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>
      </button>
    </div>
  `).join('');

  if (state.reports.length < 1) {
    document.getElementById('compare-content').style.display = 'none';
    return;
  }
  document.getElementById('compare-content').style.display = 'block';
  renderCompareTable();
  rebuildCompareCharts();
}
window._removeReport = removeReport;

function renderCompareTable() {
  const reports = state.reports;
  const analyses = state.analyses;
  const head = `<tr>
    <th>Metric</th>
    ${reports.map((r, i) => `<th>Report ${i + 1}<br><small style="color:var(--text-dim);font-weight:normal;">${r.dataRange}</small></th>`).join('')}
  </tr>`;
  document.getElementById('compare-thead').innerHTML = head;

  const rows = [
    ['Zone', reports.map(r => r.meta.zone || '—')],
    ['Total events', analyses.map(a => fmtNum(a.kpi.totalEvents))],
    ['Active assets', analyses.map(a => a.kpi.activeAssets)],
    ['Days covered', analyses.map(a => a.kpi.daysCovered)],
    ['Completed visits', analyses.map(a => fmtNum(a.kpi.visits))],
    ['Fleet miles', analyses.map(a => fmtNum(a.kpi.fleetMiles))],
    ['Median visit', analyses.map(a => secToHm(a.kpi.medianSec))],
    ['Avg visit', analyses.map(a => secToHm(a.kpi.avgSec))],
    ['Peak hour', analyses.map(a => `${String(a.kpi.peakHour).padStart(2, '0')}:00`)],
    ['Data health', analyses.map(a => `${a.kpi.cleanRate.toFixed(1)}%`)],
    ['Quality issues', analyses.map(a => a.qualityIssues.length)]
  ];
  document.getElementById('compare-tbody').innerHTML = rows.map(([label, vals]) => `
    <tr>
      <td style="color:var(--text-muted);font-weight:600;">${label}</td>
      ${vals.map(v => `<td class="num">${v}</td>`).join('')}
    </tr>
  `).join('');
}

function rebuildCompareCharts() {
  Object.values(state.compareCharts).forEach(c => c.destroy());
  if (!state.reports.length) return;
  state.compareCharts = buildComparisonCharts({
    hour: document.getElementById('cmp-hour'),
    dow: document.getElementById('cmp-dow'),
    kpi: document.getElementById('cmp-kpi')
  }, state.reports, state.analyses);
}

// ============== RESET ==============
document.getElementById('btn-reset').addEventListener('click', () => {
  state.ui = { ...state.defaults };
  if (state.currentTab === 'single' && state.report) {
    // Re-render everything to default
    applyLogFilters();
    renderAssetTable();
    renderQuality();
    // Switch back to overview tab
    document.querySelectorAll('#tabs-single .tab').forEach(t => t.classList.remove('active'));
    document.querySelectorAll('#dashboard .pane').forEach(p => p.classList.remove('active'));
    document.querySelector('#tabs-single .tab[data-pane="overview"]').classList.add('active');
    document.getElementById('pane-overview').classList.add('active');
    state.currentSubTab = 'overview';
  }
});

// ============== EXPORT ==============
document.getElementById('btn-export').addEventListener('click', () => {
  if (state.currentTab === 'single' && state.report) {
    exportSingleReport(state.report, state.analysis, state._filteredLog);
  } else if (state.currentTab === 'compare' && state.reports.length) {
    exportComparison(state.reports, state.analyses);
  } else {
    alert('Load a report first.');
  }
});

// ============== WIRING — log + asset + quality controls ==============
document.addEventListener('input', e => {
  if (e.target.id === 'search') {
    state.ui.search = e.target.value;
    if (state.report) applyLogFilters();
  } else if (e.target.id === 'asset-search') {
    state.ui.assetSearch = e.target.value;
    if (state.report) renderAssetTable();
  }
});

document.addEventListener('click', e => {
  // Log filter pills
  if (e.target.matches('[data-filter]')) {
    state.ui.filter = e.target.dataset.filter;
    if (state.report) applyLogFilters();
  }
  // Quality pills
  if (e.target.matches('[data-quality]')) {
    state.ui.qualityFilter = e.target.dataset.quality;
    if (state.report) renderQuality();
  }
  // Sort headers in log
  if (e.target.matches('#data-table th[data-sort]')) {
    const k = e.target.dataset.sort;
    if (state.ui.sortKey === k) state.ui.sortAsc = !state.ui.sortAsc;
    else { state.ui.sortKey = k; state.ui.sortAsc = false; }
    if (state.report) applyLogFilters();
  }
  // Sort headers in asset table
  if (e.target.matches('#asset-table th[data-sort]')) {
    const k = e.target.dataset.sort;
    if (state.ui.assetSortKey === k) state.ui.assetSortAsc = !state.ui.assetSortAsc;
    else { state.ui.assetSortKey = k; state.ui.assetSortAsc = false; }
    if (state.report) renderAssetTable();
  }
});
