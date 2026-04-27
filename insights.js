import { secToHm } from './parser.js';

export function generateInsights(rows, analysis) {
  const insights = [];
  const { kpi, qualityIssues, assetSummary } = analysis;

  // 1. Peak hour
  insights.push({
    type: 'info',
    text: `Busiest hour is <strong>${String(kpi.peakHour).padStart(2, '0')}:00</strong> with <strong>${kpi.peakHourCount} arrivals</strong>. ${detectScheduleType(kpi.hourCounts)}`
  });

  // 2. Day-of-week pattern
  const dow = kpi.dowCounts;
  const weekendActivity = dow[0] + dow[6];
  const weekdayAvg = (dow[1] + dow[2] + dow[3] + dow[4] + dow[5]) / 5;
  if (weekendActivity < weekdayAvg * 0.1) {
    insights.push({
      type: 'good',
      text: `<strong>Weekday-only operation</strong> detected — only ${weekendActivity} weekend events vs ${Math.round(weekdayAvg)} weekday average. Consistent with school/business schedule.`
    });
  } else if (weekendActivity > weekdayAvg) {
    insights.push({
      type: 'warn',
      text: `Significant weekend activity: <strong>${weekendActivity} events</strong> on Sat/Sun. Worth investigating if unexpected.`
    });
  }

  // 3. Most active asset
  const topAsset = [...assetSummary].sort((a, b) => b.visits - a.visits)[0];
  if (topAsset) {
    insights.push({
      type: 'info',
      text: `Most active asset: <strong>${topAsset.asset}</strong> with ${topAsset.visits} visits across ${topAsset.days} days (${Math.round(topAsset.miles)} miles total).`
    });
  }

  // 4. Mileage outlier
  const milesArr = assetSummary.map(a => a.miles).sort((a, b) => b - a);
  if (milesArr.length > 5 && milesArr[0] > milesArr[Math.floor(milesArr.length / 2)] * 5) {
    const topMiler = [...assetSummary].sort((a, b) => b.miles - a.miles)[0];
    insights.push({
      type: 'warn',
      text: `<strong>Mileage outlier:</strong> Asset <strong>${topMiler.asset}</strong> logged ${Math.round(topMiler.miles)} mi — ${(topMiler.miles / milesArr[Math.floor(milesArr.length / 2)]).toFixed(1)}× the fleet median.`
    });
  }

  // 5. Idle assets
  const idle = assetSummary.filter(a => a.days === 1).length;
  if (idle > 0) {
    insights.push({
      type: 'warn',
      text: `<strong>${idle} asset${idle > 1 ? 's' : ''}</strong> appeared on only one day. Consider whether these are inactive, retired, or were tracked elsewhere.`
    });
  }

  // 6. Quality summary
  const qPct = (qualityIssues.length / rows.length * 100);
  if (qPct < 5) {
    insights.push({
      type: 'good',
      text: `Data quality is <strong>excellent</strong> — only ${qPct.toFixed(1)}% of events flagged. Clean for analysis.`
    });
  } else if (qPct < 15) {
    insights.push({
      type: 'info',
      text: `<strong>${qPct.toFixed(1)}% of events</strong> flagged with quality issues — mostly drive-bys (under 2 min). Review the Data Quality tab.`
    });
  } else {
    insights.push({
      type: 'alert',
      text: `<strong>${qPct.toFixed(1)}% of events</strong> have quality issues — high. Investigate GPS/geofence calibration.`
    });
  }

  // 7. Visit duration insight
  if (kpi.avgSec > kpi.medianSec * 2) {
    insights.push({
      type: 'info',
      text: `Median visit is <strong>${secToHm(kpi.medianSec)}</strong> but average is <strong>${secToHm(kpi.avgSec)}</strong> — distribution is heavily right-skewed (a few very long stays pulling the average up).`
    });
  }

  return insights;
}

function detectScheduleType(hourCounts) {
  const peaks = hourCounts.map((c, i) => ({ c, i })).sort((a, b) => b.c - a.c).slice(0, 2);
  const total = hourCounts.reduce((s, x) => s + x, 0);
  if (peaks.length === 2 && peaks[1].c > total / 24 * 2 && Math.abs(peaks[0].i - peaks[1].i) >= 4) {
    return `Secondary peak at <strong>${String(peaks[1].i).padStart(2, '0')}:00</strong> suggests AM/PM route pattern.`;
  }
  return '';
}
