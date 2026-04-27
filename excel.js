import * as XLSX from 'xlsx';
import { secToHm } from './parser.js';

export function exportSingleReport(report, analysis, filteredData = null) {
  const { meta, rows } = report;
  const { kpi, assetSummary, qualityIssues, dayMap } = analysis;
  const wb = XLSX.utils.book_new();

  // Summary
  const summaryData = [
    ['Fleet Zone Activity Report'],
    [''],
    ['Zone', meta.zone],
    ['Period', meta.period],
    ['Generated', meta.generated],
    ['Timezone', meta.tz],
    [''],
    ['SUMMARY METRICS'],
    ['Total events', rows.length],
    ['Active assets', kpi.activeAssets],
    ['Completed visits', kpi.visits],
    ['Fleet distance (mi)', Math.round(kpi.fleetMiles)],
    ['Median visit duration', secToHm(kpi.medianSec)],
    ['Average visit duration', secToHm(kpi.avgSec)],
    ['Peak hour', `${String(kpi.peakHour).padStart(2, '0')}:00`],
    ['Peak hour event count', kpi.peakHourCount],
    [''],
    ['DATA QUALITY'],
    ['Clean records', rows.length - qualityIssues.length],
    ['Flagged records', qualityIssues.length],
    ['Clean percentage', `${kpi.cleanRate.toFixed(1)}%`],
    ['Drive-by visits (<2 min)', qualityIssues.filter(q => q._issue === 'driveby').length],
    ['Stuck visits (>12 hrs)', qualityIssues.filter(q => q._issue === 'stuck').length],
    ['Orphan events', qualityIssues.filter(q => q._issue === 'orphan').length]
  ];
  const ws1 = XLSX.utils.aoa_to_sheet(summaryData);
  ws1['!cols'] = [{ wch: 30 }, { wch: 30 }];
  XLSX.utils.book_append_sheet(wb, ws1, 'Summary');

  // Per-asset
  const assetData = [['Asset', 'Visits', 'Days Active', 'Total Time (min)', 'Avg Visit (min)', 'Miles', 'IN Events', 'OUT Events', 'Imbalance', 'First Seen', 'Last Seen']];
  [...assetSummary].sort((a, b) => b.visits - a.visits).forEach(a => {
    assetData.push([
      a.asset, a.visits, a.days, Math.round(a.totalMin),
      Math.round(a.avgMin * 10) / 10, Math.round(a.miles * 10) / 10,
      a.ins, a.outs, a.imbalance, a.firstSeen, a.lastSeen
    ]);
  });
  const ws2 = XLSX.utils.aoa_to_sheet(assetData);
  ws2['!cols'] = [{ wch: 12 }, { wch: 8 }, { wch: 12 }, { wch: 16 }, { wch: 14 }, { wch: 10 }, { wch: 10 }, { wch: 11 }, { wch: 11 }, { wch: 18 }, { wch: 18 }];
  XLSX.utils.book_append_sheet(wb, ws2, 'Asset Summary');

  // Hourly
  const hourData = [['Hour', 'Events']];
  kpi.hourCounts.forEach((c, i) => hourData.push([`${String(i).padStart(2, '0')}:00`, c]));
  const ws3 = XLSX.utils.aoa_to_sheet(hourData);
  ws3['!cols'] = [{ wch: 10 }, { wch: 10 }];
  XLSX.utils.book_append_sheet(wb, ws3, 'Hourly');

  // Daily
  const dailyData = [['Date', 'IN', 'OUT', 'Total']];
  Object.keys(dayMap).sort().forEach(d => {
    dailyData.push([d, dayMap[d].in, dayMap[d].out, dayMap[d].in + dayMap[d].out]);
  });
  const ws4 = XLSX.utils.aoa_to_sheet(dailyData);
  ws4['!cols'] = [{ wch: 12 }, { wch: 8 }, { wch: 8 }, { wch: 8 }];
  XLSX.utils.book_append_sheet(wb, ws4, 'Daily');

  // Quality
  const qData = [['Asset', 'Time', 'Direction', 'Visit Duration', 'Issue']];
  qualityIssues.forEach(q => {
    qData.push([
      q.Asset,
      q.Time instanceof Date ? q.Time.toISOString().slice(0, 19).replace('T', ' ') : q.Time,
      q['IN/OUT'], q['Time In Zone'] || '', q._issueLabel
    ]);
  });
  const ws5 = XLSX.utils.aoa_to_sheet(qData);
  ws5['!cols'] = [{ wch: 12 }, { wch: 20 }, { wch: 10 }, { wch: 14 }, { wch: 22 }];
  XLSX.utils.book_append_sheet(wb, ws5, 'Quality Issues');

  // Activity log
  const cleanData = [['Asset', 'Time', 'Direction', 'Time In Zone', 'Duration', 'Duration Total', 'Distance (mi)']];
  rows.forEach(r => {
    cleanData.push([r.Asset, r.Time, r['IN/OUT'], r['Time In Zone'], r.Duration, r['Duration Total'], r['Distance (Miles)']]);
  });
  const ws6 = XLSX.utils.aoa_to_sheet(cleanData);
  ws6['!cols'] = [{ wch: 12 }, { wch: 20 }, { wch: 10 }, { wch: 14 }, { wch: 12 }, { wch: 14 }, { wch: 12 }];
  XLSX.utils.book_append_sheet(wb, ws6, 'Activity Log');

  // Filtered view
  if (filteredData && filteredData.length !== rows.length) {
    const fData = [['Asset', 'Time', 'Direction', 'Time In Zone', 'Duration', 'Distance (mi)']];
    filteredData.forEach(r => {
      fData.push([r.Asset, r.Time, r['IN/OUT'], r['Time In Zone'], r.Duration, r['Distance (Miles)']]);
    });
    const ws7 = XLSX.utils.aoa_to_sheet(fData);
    XLSX.utils.book_append_sheet(wb, ws7, 'Filtered View');
  }

  const safeName = (meta.zone || 'fleet').replace(/[^a-z0-9]/gi, '_').toLowerCase();
  XLSX.writeFile(wb, `${safeName}_analysis_${new Date().toISOString().slice(0, 10)}.xlsx`);
}

export function exportComparison(reports, analyses) {
  const wb = XLSX.utils.book_new();

  // Comparison summary
  const compData = [['Metric', ...reports.map(r => r.dataRange)]];
  const metrics = [
    ['Zone', reports.map(r => r.meta.zone)],
    ['Total events', analyses.map(a => a.kpi.totalEvents)],
    ['Active assets', analyses.map(a => a.kpi.activeAssets)],
    ['Days covered', analyses.map(a => a.kpi.daysCovered)],
    ['Completed visits', analyses.map(a => a.kpi.visits)],
    ['Fleet miles', analyses.map(a => Math.round(a.kpi.fleetMiles))],
    ['Median visit', analyses.map(a => secToHm(a.kpi.medianSec))],
    ['Peak hour', analyses.map(a => `${String(a.kpi.peakHour).padStart(2, '0')}:00`)],
    ['Clean rate %', analyses.map(a => a.kpi.cleanRate.toFixed(1))],
    ['Quality issues', analyses.map(a => a.qualityIssues.length)]
  ];
  metrics.forEach(([label, vals]) => compData.push([label, ...vals]));
  const ws1 = XLSX.utils.aoa_to_sheet(compData);
  ws1['!cols'] = [{ wch: 22 }, ...reports.map(() => ({ wch: 28 }))];
  XLSX.utils.book_append_sheet(wb, ws1, 'Comparison');

  // One sheet per report
  reports.forEach((r, i) => {
    const a = analyses[i];
    const data = [
      [`Report ${i + 1}: ${r.meta.zone}`],
      [r.dataRange],
      [''],
      ['Asset', 'Visits', 'Days', 'Total Min', 'Avg Min', 'Miles']
    ];
    [...a.assetSummary].sort((x, y) => y.visits - x.visits).forEach(asset => {
      data.push([asset.asset, asset.visits, asset.days, Math.round(asset.totalMin), Math.round(asset.avgMin * 10) / 10, Math.round(asset.miles * 10) / 10]);
    });
    const ws = XLSX.utils.aoa_to_sheet(data);
    ws['!cols'] = [{ wch: 14 }, { wch: 8 }, { wch: 8 }, { wch: 12 }, { wch: 10 }, { wch: 10 }];
    const sheetName = `R${i + 1}_${r.dataRange.replace(/[^0-9]/g, '').slice(0, 16)}`.slice(0, 31);
    XLSX.utils.book_append_sheet(wb, ws, sheetName);
  });

  XLSX.writeFile(wb, `fleet_comparison_${new Date().toISOString().slice(0, 10)}.xlsx`);
}
