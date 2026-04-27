import Papa from 'papaparse';

const HEADER_COLS = ['Asset', 'Time', 'IN/OUT', 'Time In Zone', 'Duration', 'Duration Total', 'Distance (Miles)'];

export function hmsToSec(s) {
  if (!s) return 0;
  const parts = s.split(':').map(Number);
  if (parts.length !== 3 || parts.some(isNaN)) return 0;
  return parts[0] * 3600 + parts[1] * 60 + parts[2];
}

export function secToHm(s) {
  if (!s || !isFinite(s)) return '—';
  const h = Math.floor(s / 3600);
  const m = Math.floor((s % 3600) / 60);
  return h > 0 ? `${h}h ${m}m` : `${m}m`;
}

export function fmtNum(n) {
  return Math.round(n).toLocaleString('en-US');
}

export function parseReport(text, filename = '') {
  const lines = text.split(/\r?\n/);
  const meta = { generated: '', tz: '', period: '', zone: '', filename };
  let dataStartIdx = -1;

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i].trim();
    if (!line) continue;
    if (line.startsWith('"Date Created"')) {
      const next = lines[i + 1];
      if (next) {
        const parts = Papa.parse(next).data[0] || [];
        meta.generated = parts[0] || '';
        meta.tz = parts[1] || '';
      }
    } else if (line.startsWith('"Report Run"')) {
      const parts = Papa.parse(line).data[0] || [];
      meta.period = `${parts[1] || ''} → ${parts[2] || ''}`.replace(/From |To /g, '');
    } else if (line.startsWith('"Zone:')) {
      meta.zone = line.replace(/^"Zone:\s*/, '').replace(/"$/, '');
    } else if (line.startsWith('"Asset"')) {
      dataStartIdx = i + 1;
      break;
    }
  }

  if (dataStartIdx === -1) {
    throw new Error('Could not find the data section. Make sure this is a schedule report CSV.');
  }

  const dataText = HEADER_COLS.join(',') + '\n' + lines.slice(dataStartIdx).join('\n');
  const parsed = Papa.parse(dataText, { header: true, skipEmptyLines: true, dynamicTyping: false });

  const rows = parsed.data
    .filter(r => r.Asset && r.Time)
    .map(r => ({
      Asset: String(r.Asset).replace(/^'|'$/g, ''),
      Time: r.Time,
      'IN/OUT': r['IN/OUT'],
      'Time In Zone': r['Time In Zone'] || '',
      Duration: r.Duration || '',
      'Duration Total': r['Duration Total'] || '',
      'Distance (Miles)': parseFloat(r['Distance (Miles)']) || 0,
      _date: new Date(r.Time),
      _visitSec: hmsToSec(r['Time In Zone']),
      _durationSec: hmsToSec(r.Duration)
    }));

  if (!rows.length) throw new Error('No data rows found in the report.');

  // Derive actual date range from data (more accurate than the header sometimes)
  const dates = rows.map(r => r._date.getTime());
  const minDate = new Date(Math.min(...dates));
  const maxDate = new Date(Math.max(...dates));
  const dataRange = `${minDate.toISOString().slice(0, 10)} → ${maxDate.toISOString().slice(0, 10)}`;

  return { meta, rows, dataRange, minDate, maxDate };
}

// Compute per-asset summary, KPIs, and quality issues from parsed rows
export function analyze(rows) {
  const byAsset = {};
  rows.forEach(r => {
    if (!byAsset[r.Asset]) byAsset[r.Asset] = {
      asset: r.Asset, ins: 0, outs: 0, visits: 0, totalSec: 0,
      miles: 0, days: new Set(), firstSeen: r._date, lastSeen: r._date
    };
    const a = byAsset[r.Asset];
    if (r['IN/OUT'] === 'IN') a.ins++; else a.outs++;
    if (r['IN/OUT'] === 'OUT' && r._visitSec > 0) {
      a.visits++;
      a.totalSec += r._visitSec;
    }
    a.miles = Math.max(a.miles, r['Distance (Miles)']);
    a.days.add(r._date.toDateString());
    if (r._date < a.firstSeen) a.firstSeen = r._date;
    if (r._date > a.lastSeen) a.lastSeen = r._date;
  });

  const assetSummary = Object.values(byAsset).map(a => ({
    asset: a.asset,
    visits: a.visits || a.ins,
    days: a.days.size,
    totalMin: a.totalSec / 60,
    avgMin: a.visits ? (a.totalSec / 60 / a.visits) : 0,
    miles: a.miles,
    firstSeen: a.firstSeen.toISOString().slice(0, 16).replace('T', ' '),
    lastSeen: a.lastSeen.toISOString().slice(0, 16).replace('T', ' '),
    ins: a.ins,
    outs: a.outs,
    imbalance: a.ins - a.outs
  }));

  const outs = rows.filter(r => r['IN/OUT'] === 'OUT');
  const visitDurations = outs.map(r => r._visitSec).filter(d => d > 0).sort((a, b) => a - b);
  const median = visitDurations.length ? visitDurations[Math.floor(visitDurations.length / 2)] : 0;
  const avg = visitDurations.length ? visitDurations.reduce((a, b) => a + b, 0) / visitDurations.length : 0;
  const fleetMiles = assetSummary.reduce((s, a) => s + a.miles, 0);

  const hourCounts = Array(24).fill(0);
  rows.filter(r => r['IN/OUT'] === 'IN').forEach(r => hourCounts[r._date.getHours()]++);
  const peakHour = hourCounts.indexOf(Math.max(...hourCounts));

  const dowCounts = Array(7).fill(0);
  rows.forEach(r => dowCounts[r._date.getDay()]++);

  const dayMap = {};
  rows.forEach(r => {
    const d = r._date.toISOString().slice(0, 10);
    if (!dayMap[d]) dayMap[d] = { in: 0, out: 0 };
    if (r['IN/OUT'] === 'IN') dayMap[d].in++;
    else dayMap[d].out++;
  });

  // Quality issues
  const qualityIssues = [];
  rows.forEach(r => {
    if (r['IN/OUT'] === 'OUT' && r._visitSec > 0 && r._visitSec < 120) {
      qualityIssues.push({ ...r, _issue: 'driveby', _issueLabel: 'Drive-by (<2 min)' });
    }
    if (r['IN/OUT'] === 'OUT' && r._visitSec > 12 * 3600) {
      qualityIssues.push({ ...r, _issue: 'stuck', _issueLabel: 'Stuck (>12 hrs)' });
    }
  });
  assetSummary.forEach(a => {
    if (a.imbalance > 0) {
      const events = rows.filter(r => r.Asset === a.asset).sort((x, y) => x._date - y._date);
      let depth = 0;
      events.forEach(e => {
        if (e['IN/OUT'] === 'IN') depth++;
        else depth--;
        if (depth > 1 && e['IN/OUT'] === 'IN') {
          qualityIssues.push({ ...e, _issue: 'orphan', _issueLabel: 'Orphan IN (no exit)' });
        }
      });
    } else if (a.imbalance < 0) {
      qualityIssues.push({
        Asset: a.asset, Time: a.firstSeen, 'IN/OUT': 'OUT',
        'Time In Zone': '', _issue: 'orphan', _issueLabel: 'Orphan OUT (no entry)'
      });
    }
  });

  const days = new Set(rows.map(r => r._date.toDateString()));

  return {
    assetSummary,
    qualityIssues,
    dayMap,
    kpi: {
      activeAssets: assetSummary.length,
      visits: visitDurations.length,
      totalEvents: rows.length,
      daysCovered: days.size,
      fleetMiles,
      medianSec: median,
      avgSec: avg,
      peakHour,
      peakHourCount: hourCounts[peakHour],
      hourCounts,
      dowCounts,
      visitDurations,
      cleanRate: ((rows.length - qualityIssues.length) / rows.length) * 100
    }
  };
}
