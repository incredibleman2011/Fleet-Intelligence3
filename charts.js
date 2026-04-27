import Chart from 'chart.js/auto';

function getCSS(varName) {
  return getComputedStyle(document.documentElement).getPropertyValue(varName).trim();
}

function chartDefaults() {
  return {
    responsive: true,
    maintainAspectRatio: false,
    plugins: {
      legend: { labels: { color: getCSS('--text-muted'), font: { family: 'JetBrains Mono', size: 13 } } },
      tooltip: {
        backgroundColor: getCSS('--bg-card'),
        borderColor: getCSS('--border-bright'),
        borderWidth: 1,
        titleColor: getCSS('--text'),
        bodyColor: getCSS('--text'),
        titleFont: { family: 'Bricolage Grotesque', weight: '600' },
        bodyFont: { family: 'JetBrains Mono', size: 13 },
        padding: 10
      }
    },
    scales: {
      x: {
        ticks: { color: getCSS('--text-muted'), font: { family: 'JetBrains Mono', size: 12 } },
        grid: { color: getCSS('--grid') }
      },
      y: {
        ticks: { color: getCSS('--text-muted'), font: { family: 'JetBrains Mono', size: 12 } },
        grid: { color: getCSS('--grid') },
        beginAtZero: true
      }
    }
  };
}

export function buildAllCharts(canvases, rows, analysis) {
  const cd = chartDefaults();
  const accent = getCSS('--accent');
  const inC = getCSS('--in');
  const outC = getCSS('--out');
  const info = getCSS('--info');
  const charts = {};

  // Daily
  const dayMap = analysis.dayMap;
  const days = Object.keys(dayMap).sort();
  charts.daily = new Chart(canvases.daily, {
    type: 'bar',
    data: {
      labels: days.map(d => d.slice(5)),
      datasets: [
        { label: 'IN', data: days.map(d => dayMap[d].in), backgroundColor: inC, borderRadius: 3 },
        { label: 'OUT', data: days.map(d => dayMap[d].out), backgroundColor: outC, borderRadius: 3 }
      ]
    },
    options: { ...cd, scales: { ...cd.scales, x: { ...cd.scales.x, stacked: true }, y: { ...cd.scales.y, stacked: true } } }
  });

  // Day of Week
  const dowNames = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
  charts.dow = new Chart(canvases.dow, {
    type: 'bar',
    data: {
      labels: dowNames,
      datasets: [{
        data: analysis.kpi.dowCounts,
        backgroundColor: analysis.kpi.dowCounts.map((_, i) => i === 0 || i === 6 ? getCSS('--text-dim') : accent),
        borderRadius: 3
      }]
    },
    options: { ...cd, plugins: { ...cd.plugins, legend: { display: false } } }
  });

  // Hour
  charts.hour = new Chart(canvases.hour, {
    type: 'line',
    data: {
      labels: Array.from({ length: 24 }, (_, i) => `${String(i).padStart(2, '0')}:00`),
      datasets: [{
        data: analysis.kpi.hourCounts,
        borderColor: accent,
        backgroundColor: getCSS('--accent-soft'),
        fill: true,
        tension: 0.35,
        pointRadius: 3,
        pointBackgroundColor: accent
      }]
    },
    options: { ...cd, plugins: { ...cd.plugins, legend: { display: false } } }
  });

  // Duration histogram
  const buckets = [0, 2, 5, 10, 15, 30, 60, 120, 240, 480, 720, 99999];
  const labels = ['<2m', '2-5m', '5-10m', '10-15m', '15-30m', '30-60m', '1-2h', '2-4h', '4-8h', '8-12h', '12h+'];
  const counts = Array(labels.length).fill(0);
  analysis.kpi.visitDurations.forEach(s => {
    const min = s / 60;
    for (let i = 0; i < buckets.length - 1; i++) {
      if (min >= buckets[i] && min < buckets[i + 1]) { counts[i]++; break; }
    }
  });
  charts.duration = new Chart(canvases.duration, {
    type: 'bar',
    data: {
      labels,
      datasets: [{
        data: counts,
        backgroundColor: counts.map((_, i) => i === 0 ? outC : (i >= 9 ? getCSS('--warn') : info)),
        borderRadius: 3
      }]
    },
    options: { ...cd, plugins: { ...cd.plugins, legend: { display: false } } }
  });

  // Cumulative
  const cumIn = [], cumOut = [], cumLabels = [];
  let cIn = 0, cOut = 0;
  days.forEach(d => {
    cIn += dayMap[d].in; cOut += dayMap[d].out;
    cumIn.push(cIn); cumOut.push(cOut); cumLabels.push(d.slice(5));
  });
  charts.cumulative = new Chart(canvases.cumulative, {
    type: 'line',
    data: {
      labels: cumLabels,
      datasets: [
        { label: 'Cumulative IN', data: cumIn, borderColor: inC, backgroundColor: 'transparent', tension: 0.2, pointRadius: 2 },
        { label: 'Cumulative OUT', data: cumOut, borderColor: outC, backgroundColor: 'transparent', tension: 0.2, pointRadius: 2 }
      ]
    },
    options: cd
  });

  // Top assets by visits
  const topAssets = [...analysis.assetSummary].sort((a, b) => b.visits - a.visits).slice(0, 15);
  charts.top = new Chart(canvases.top, {
    type: 'bar',
    data: {
      labels: topAssets.map(a => a.asset),
      datasets: [{ data: topAssets.map(a => a.visits), backgroundColor: info, borderRadius: 3 }]
    },
    options: { ...cd, indexAxis: 'y', plugins: { ...cd.plugins, legend: { display: false } } }
  });

  // Top mileage
  const topMiles = [...analysis.assetSummary].sort((a, b) => b.miles - a.miles).slice(0, 15);
  charts.miles = new Chart(canvases.miles, {
    type: 'bar',
    data: {
      labels: topMiles.map(a => a.asset),
      datasets: [{ data: topMiles.map(a => Math.round(a.miles)), backgroundColor: accent, borderRadius: 3 }]
    },
    options: { ...cd, indexAxis: 'y', plugins: { ...cd.plugins, legend: { display: false } } }
  });

  return charts;
}

// Comparison chart for the multi-file tab
export function buildComparisonCharts(canvases, reports, analyses) {
  const cd = chartDefaults();
  const seriesColors = [
    getCSS('--series-1'), getCSS('--series-2'), getCSS('--series-3'),
    getCSS('--series-4'), getCSS('--series-5')
  ];
  const charts = {};

  // Hourly comparison
  charts.hour = new Chart(canvases.hour, {
    type: 'line',
    data: {
      labels: Array.from({ length: 24 }, (_, i) => `${String(i).padStart(2, '0')}:00`),
      datasets: reports.map((r, i) => ({
        label: r.dataRange,
        data: analyses[i].kpi.hourCounts,
        borderColor: seriesColors[i % seriesColors.length],
        backgroundColor: 'transparent',
        tension: 0.35,
        pointRadius: 2,
        borderWidth: 2
      }))
    },
    options: cd
  });

  // Day of week comparison
  const dowNames = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
  charts.dow = new Chart(canvases.dow, {
    type: 'bar',
    data: {
      labels: dowNames,
      datasets: reports.map((r, i) => ({
        label: r.dataRange,
        data: analyses[i].kpi.dowCounts,
        backgroundColor: seriesColors[i % seriesColors.length],
        borderRadius: 3
      }))
    },
    options: cd
  });

  // KPI bars: assets, visits, miles
  charts.kpi = new Chart(canvases.kpi, {
    type: 'bar',
    data: {
      labels: ['Active Assets', 'Visits', 'Fleet Miles', 'Quality Issues'],
      datasets: reports.map((r, i) => ({
        label: r.dataRange,
        data: [
          analyses[i].kpi.activeAssets,
          analyses[i].kpi.visits,
          Math.round(analyses[i].kpi.fleetMiles),
          analyses[i].qualityIssues.length
        ],
        backgroundColor: seriesColors[i % seriesColors.length],
        borderRadius: 3
      }))
    },
    options: cd
  });

  return charts;
}

export function renderHeatmap(container, axisContainer, rows) {
  const dowNames = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
  const grid = Array.from({ length: 7 }, () => Array(24).fill(0));
  rows.forEach(r => { grid[r._date.getDay()][r._date.getHours()]++; });
  const max = Math.max(...grid.flat()) || 1;
  const accent = getCSS('--accent');
  const accentRGB = hexToRgb(accent);
  const grid_color = getCSS('--grid');

  let html = '';
  for (let d = 0; d < 7; d++) {
    html += `<div class="heatmap-row"><div class="heatmap-label">${dowNames[d]}</div>`;
    for (let h = 0; h < 24; h++) {
      const v = grid[d][h];
      const intensity = v / max;
      const bg = v === 0 ? grid_color : `rgba(${accentRGB.r}, ${accentRGB.g}, ${accentRGB.b}, ${0.15 + intensity * 0.85})`;
      html += `<div class="heatmap-cell" title="${dowNames[d]} ${String(h).padStart(2, '0')}:00 — ${v} events" style="background:${bg}"></div>`;
    }
    html += '</div>';
  }
  container.innerHTML = html;

  let axisHtml = '<div></div>';
  for (let h = 0; h < 24; h++) {
    axisHtml += `<div>${h % 3 === 0 ? String(h).padStart(2, '0') : ''}</div>`;
  }
  axisContainer.innerHTML = axisHtml;
}

function hexToRgb(hex) {
  hex = hex.replace('#', '');
  if (hex.length === 3) hex = hex.split('').map(c => c + c).join('');
  return {
    r: parseInt(hex.substr(0, 2), 16),
    g: parseInt(hex.substr(2, 2), 16),
    b: parseInt(hex.substr(4, 2), 16)
  };
}
