/* =====================================================================
   HOORA HUB — REPORT EXPORTER (MARKDOWN, EXCEL .XLSX, PRINT)
   Produces the exact 6-section Hoora HUB daily report format.
   ===================================================================== */

(function (global) {
  'use strict';

  const { fmtInt, fmtMin, fmtDec2 } = global.HooraCalc;

  function generateMarkdown(report) {
    const dateLabel = report.reportDate || '[DATE NOT SET]';
    const occText = report.occupancy !== null ? `${fmtDec2(report.occupancy)}%` : 'N/A';
    const av = report.available;
    const bk = report.bookings;

    const hubLines = report.hubs.map((h) =>
      `| ${h.hub} | ${fmtInt(h.active)} | ${fmtInt(h.onLeave)} | ${fmtInt(h.total)} |`
    ).join('\n');

    const reportLines = report.hubReportRows.map((r) => {
      const timeStr = fmtMin(r.time);
      const bkStr = r.bookings === null ? '' : fmtInt(r.bookings);
      const avgStr = r.avg === null ? '' : fmtDec2(r.avg);
      return `| ${r.label} | ${timeStr} | ${bkStr} | ${avgStr} |`;
    }).join('\n');

    const recLine = `${bk.rescheduled.total.count} + ${bk.cancelled.total.count} + ${bk.completed.count} = ${bk.classifiedTotalCount} (Received: ${bk.received.count}${bk.isReconciled ? ' ✓ Reconciled' : ` ⚠ Diff: ${bk.reconciliationDiff}`})`;

    const sourceLine = report.isLiveMetabase
      ? 'Calculated automatically using all 3 live Hoora Metabase links and my established calculation methodology.'
      : 'Calculated using all 3 uploaded Excel files and my established calculation methodology.';

    return `# HUB – ${dateLabel}

${sourceLine}

**ALL TIME VALUES IN MINUTES**

## 1. Hub-wise Active Partner Count

| Hub | Active Partners | On Leave | Total Partners |
|---|---:|---:|---:|
${hubLines}
| **Total** | **${fmtInt(report.totalActivePartners)}** | **${fmtInt(report.totalOnLeave)}** | **${fmtInt(report.totalPartners)}** |

**Total Active Partners = ${fmtInt(report.totalActivePartners)}**${report.partnerSource === 'screenshot' ? ' _(Source: Updated Screenshot Override)_' : ''}

## 2. Complete HUB Report

| Particulars | Time | Bookings | Avg Booking Time |
|---|---:|---:|---:|
${reportLines}

## 3. Occupancy

# ${occText}

Calculation:

${fmtMin(bk.completed.time)} ÷ ${fmtMin(av.availableWorkingTime)} × 100 = **${occText}**

## 4. Available Working Time – Full Calculation

| Calculation | Value |
|---|---:|
| Total Active Partners | ${fmtInt(av.totalActivePartners)} |
| Detail Summary Rows | ${fmtInt(av.detailSummaryRows)} |
| Zero Online Time Rows | ${fmtInt(av.zeroOnlineRows)} |
| Non-zero Online Time Rows | ${fmtInt(av.nonZeroOnlineRows)} |
| Missing Partners | ${fmtInt(av.missingPartners)} |
| Missing Partner Time (Missing Partners × 600) | ${fmtMin(av.missingPartnerTime)} |
| Capped Online Time | ${fmtMin(av.cappedOnlineTime)} |
| **Subtotal** | **${fmtMin(av.subtotal)}** |
| Off Hour Logic – Off Hours Mins | ${fmtMin(av.offHourLogicTotal)} |
| Detail Summary – Total Off Hours Mins | ${fmtMin(av.detailOffHoursTotal)} |
| Off Hour Difference | ${fmtMin(av.offHoursDifference)} |
| **Total Working Time (Available)** | **${fmtMin(av.availableWorkingTime)}** |

### Calculation formula

Available Working Time:

(Capped Online Time + Missing Partner Time) − (Off Hour Logic Total − Detail Summary Total Off Hours)

= ${fmtMin(av.subtotal)} − ${fmtMin(av.offHoursDifference)}

= **${fmtMin(av.availableWorkingTime)} minutes**

## 5. Booking Verification

| Particulars | Bookings |
|---|---:|
| Rescheduled | ${fmtInt(bk.rescheduled.total.count)} |
| Cancelled | ${fmtInt(bk.cancelled.total.count)} |
| Completed | ${fmtInt(bk.completed.count)} |
| **Total** | **${fmtInt(bk.classifiedTotalCount)}** |

Reconciliation: ${recLine}

## 6. Final Summary

| Metric | Value |
|---|---:|
| Active Partners | ${fmtInt(report.totalActivePartners)} |
| Total Working Time | ${fmtMin(report.totalWorkingTimeN)} min |
| Available Working Time | ${fmtMin(av.availableWorkingTime)} min |
| Received Bookings | ${fmtInt(bk.received.count)} |
| Rescheduled | ${fmtInt(bk.rescheduled.total.count)} |
| Cancelled | ${fmtInt(bk.cancelled.total.count)} |
| Completed | ${fmtInt(bk.completed.count)} |
| Occupancy | ${occText} |`;
  }

  function exportExcel(report) {
    if (!global.XLSX) {
      alert('SheetJS library not loaded.');
      return;
    }
    const wb = global.XLSX.utils.book_new();
    const av = report.available;
    const bk = report.bookings;
    const dateLabel = report.reportDate || 'Report';
    const occText = report.occupancy !== null ? `${fmtDec2(report.occupancy)}%` : 'N/A';

    // Sheet 1: Complete HUB Report (all 6 sections neatly laid out)
    const s1 = [
      [`HUB – ${dateLabel}`],
      ['Calculated using all 3 uploaded Excel files | ALL TIME VALUES IN MINUTES'],
      [],
      ['1. Hub-wise Active Partner Count'],
      ['Hub', 'Active Partners', 'On Leave', 'Total Partners'],
      ...report.hubs.map((h) => [h.hub, h.active, h.onLeave, h.total]),
      ['Total', report.totalActivePartners, report.totalOnLeave, report.totalPartners],
      [],
      ['2. Complete HUB Report'],
      ['Particulars', 'Time (Mins)', 'Bookings', 'Avg Booking Time (Mins)'],
      ...report.hubReportRows.map((r) => [r.label, r.time, r.bookings ?? '', r.avg ?? '']),
      [],
      ['3. Occupancy'],
      ['Occupancy (%)', occText, `${bk.completed.time} / ${av.availableWorkingTime} * 100`],
      [],
      ['5. Booking Verification'],
      ['Particulars', 'Bookings'],
      ['Rescheduled', bk.rescheduled.total.count],
      ['Cancelled', bk.cancelled.total.count],
      ['Completed', bk.completed.count],
      ['Total', bk.classifiedTotalCount],
      ['Received Bookings (Source)', bk.received.count],
      ['Status', bk.isReconciled ? 'Reconciled' : `Mismatch (Diff: ${bk.reconciliationDiff})`],
      [],
      ['6. Final Summary'],
      ['Metric', 'Value'],
      ['Active Partners', report.totalActivePartners],
      ['Total Working Time (Mins)', report.totalWorkingTimeN],
      ['Available Working Time (Mins)', av.availableWorkingTime],
      ['Received Bookings', bk.received.count],
      ['Rescheduled', bk.rescheduled.total.count],
      ['Cancelled', bk.cancelled.total.count],
      ['Completed', bk.completed.count],
      ['Occupancy', occText]
    ];
    const ws1 = global.XLSX.utils.aoa_to_sheet(s1);
    ws1['!cols'] = [{ wch: 40 }, { wch: 18 }, { wch: 14 }, { wch: 24 }];
    global.XLSX.utils.book_append_sheet(wb, ws1, 'HUB Daily Report');

    // Sheet 2: Available Working Time Breakdown
    const s2 = [
      ['4. Available Working Time – Full Calculation'],
      ['Calculation', 'Value'],
      ['Total Active Partners', av.totalActivePartners],
      ['Detail Summary Rows', av.detailSummaryRows],
      ['Zero Online Time Rows', av.zeroOnlineRows],
      ['Non-zero Online Time Rows', av.nonZeroOnlineRows],
      ['Missing Partners', av.missingPartners],
      ['Missing Partner Time (Missing Partners × 600)', av.missingPartnerTime],
      ['Capped Online Time (MIN(Online Time, 600))', av.cappedOnlineTime],
      ['Subtotal', av.subtotal],
      ['Off Hour Logic – Off Hours Mins', av.offHourLogicTotal],
      ['Detail Summary – Total Off Hours Mins', av.detailOffHoursTotal],
      ['Off Hour Difference', av.offHoursDifference],
      ['Total Working Time (Available)', av.availableWorkingTime],
      [],
      ['Raw Uncapped Online Time Sum', av.uncappedOnlineTime],
      ['Rows Capped at 600 mins', av.cappedRowCount]
    ];
    const ws2 = global.XLSX.utils.aoa_to_sheet(s2);
    ws2['!cols'] = [{ wch: 46 }, { wch: 18 }];
    global.XLSX.utils.book_append_sheet(wb, ws2, 'Available Time Calc');

    // Sheet 3: Audit Checks
    const s3 = [
      ['Verification Check', 'Status', 'Detail'],
      ...report.checks.map((c) => [c.name, c.status.toUpperCase(), c.detail])
    ];
    const ws3 = global.XLSX.utils.aoa_to_sheet(s3);
    ws3['!cols'] = [{ wch: 36 }, { wch: 12 }, { wch: 76 }];
    global.XLSX.utils.book_append_sheet(wb, ws3, 'Audit Checks');

    const safeDate = dateLabel.replace(/[^a-zA-Z0-9_-]+/g, '_');
    global.XLSX.writeFile(wb, `Hoora_HUB_Report_${safeDate}.xlsx`);
  }

  function exportAllDatesExcel(summaryRows) {
    if (!global.XLSX) {
      alert('SheetJS library not loaded.');
      return;
    }
    const wb = global.XLSX.utils.book_new();
    const header = [
      'Date', 'Source', 'Active Partners', 'Total Working Time (Mins)',
      'Available Working Time (Mins)', 'Received Bookings', 'Rescheduled',
      'Cancelled', 'Completed', 'Completed Time (Mins)', 'Occupancy (%)', 'Reconciled'
    ];
    const body = (summaryRows || []).map((r) => [
      r.label,
      r.source,
      r.activePartners,
      r.totalWorkingTimeN,
      r.availableWorkingTime,
      r.receivedCount,
      r.rescheduledCount,
      r.cancelledCount,
      r.completedCount,
      r.completedTime,
      r.occupancy !== null ? `${fmtDec2(r.occupancy)}%` : 'N/A',
      r.isReconciled ? 'Yes' : 'No'
    ]);
    const ws = global.XLSX.utils.aoa_to_sheet([
      ['Hoora HUB — Date-wise Performance Summary (All time values in minutes)'],
      [],
      header,
      ...body
    ]);
    ws['!cols'] = header.map((h) => ({ wch: Math.max(15, h.length + 3) }));
    global.XLSX.utils.book_append_sheet(wb, ws, 'Date-wise Summary');
    global.XLSX.writeFile(wb, 'Hoora_HUB_Date_Wise_Summary.xlsx');
  }

  global.HooraExport = {
    generateMarkdown,
    exportExcel,
    exportAllDatesExcel
  };
})(window);
