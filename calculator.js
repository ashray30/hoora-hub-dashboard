/* =====================================================================
   HOORA HUB — EXACT CALCULATION & VERIFICATION ENGINE
   Strictly implements every formula and data-accuracy rule.
   All time values in raw minutes. Averages & occupancy to 2 decimals.
   ===================================================================== */

(function (global) {
  'use strict';

  const REQUIRED_HUBS = ['Bengaluru', 'Delhi NCR', 'Hyderabad', 'Mumbai', 'Nagpur'];
  const PARTNER_DAY_MINS = 600;

  function round2(val) {
    if (!Number.isFinite(val)) return 0;
    return Math.round((val + Number.EPSILON) * 100) / 100;
  }

  function safeAvg(time, count) {
    if (!Number.isFinite(time) || !Number.isFinite(count) || count <= 0) return null;
    return round2(time / count);
  }

  function fmtInt(val) {
    if (val === null || val === undefined || !Number.isFinite(val)) return '—';
    return Math.round(val).toLocaleString('en-IN');
  }

  function fmtMin(val) {
    if (val === null || val === undefined || !Number.isFinite(val)) return '—';
    // Show raw integer if whole number, otherwise up to 2 decimals
    const rounded = round2(val);
    if (Number.isInteger(rounded)) return rounded.toLocaleString('en-IN');
    return rounded.toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }

  function fmtDec2(val) {
    if (val === null || val === undefined || !Number.isFinite(val)) return '—';
    return val.toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }

  /**
   * Compute the full Hoora HUB Daily Report from normalized parsed inputs.
   *
   * @param {Object} input
   *   - reportDate: string (e.g. '27 Dec 2026') or ''
   *   - reportDateSource: string
   *   - partnerSource: 'excel' | 'screenshot'
   *   - hubRows: [{ hub, active, onLeave, total }]  (for active source)
   *   - excelHubRows: [{ hub, active, onLeave, total }] (for discrepancy check)
   *   - onlineRows: number[]  (each row's Online Time (Available + Booked) Mins)
   *   - detailOffHoursTotal: number (SUM of Total Off Hours Mins from File 2; 0 if zero)
   *   - offHourLogicTotal: number (SUM of Off Hours Min from File 3)
   *   - bookings: {
   *       received: { count, time },
   *       receivedExplicit: boolean,
   *       rescheduled: {
   *         customer: { count, time },
   *         hoora: { count, time },
   *         spPm: { count, time },
   *       },
   *       cancelled: {
   *         customer: { count, time },
   *         hoora: { count, time },
   *         spPm: { count, time },
   *       },
   *       completed: { count, time },
   *       unclassified: { count, time, samples: [] },
   *       duplicateIds: string[]
   *     }
   *   - warnings: Array<{ level: 'error'|'warn'|'info', title, detail }>
   *   - fileStatus: { partnerLoaded, detailLoaded, offHourLoaded }
   */
  function calculateReport(input) {
    const warnings = [...(input.warnings || [])];
    const hasPartner = !!(input.hubRows && input.hubRows.length > 0 && (input.fileStatus?.partnerLoaded || input.partnerSource === 'screenshot'));
    const hasDetail = !!input.fileStatus?.detailLoaded;
    const hasOffHour = !!input.fileStatus?.offHourLoaded;

    // 1. Hub-wise Partner Count (always preserve required 5 hubs in order)
    const hubMap = new Map();
    REQUIRED_HUBS.forEach((hub) => {
      hubMap.set(hub, { hub, active: 0, onLeave: 0, total: 0, found: false });
    });

    (input.hubRows || []).forEach((row) => {
      if (!row || !row.hub) return;
      if (hubMap.has(row.hub)) {
        const entry = hubMap.get(row.hub);
        entry.active += Number(row.active) || 0;
        entry.onLeave += Number(row.onLeave) || 0;
        entry.total += row.total !== undefined && row.total !== null && Number.isFinite(Number(row.total))
          ? Number(row.total)
          : (Number(row.active) || 0) + (Number(row.onLeave) || 0);
        entry.found = true;
      } else {
        warnings.push({
          level: 'warn',
          title: `Unexpected hub found: "${row.hub}"`,
          detail: `This hub is not in the standard 5-hub list (${REQUIRED_HUBS.join(', ')}). Active: ${row.active}, On Leave: ${row.onLeave}. It was excluded from the 5-hub total — check source data.`
        });
      }
    });

    const hubs = REQUIRED_HUBS.map((h) => {
      const e = hubMap.get(h);
      // Ensure total = active + onLeave if Excel had blank total
      if (e.total === 0 && (e.active > 0 || e.onLeave > 0)) {
        e.total = e.active + e.onLeave;
      }
      return e;
    });

    const totalActivePartners = hubs.reduce((s, h) => s + h.active, 0);
    const totalOnLeave = hubs.reduce((s, h) => s + h.onLeave, 0);
    const totalPartners = hubs.reduce((s, h) => s + h.total, 0);
    const totalWorkingTimeN = totalActivePartners * PARTNER_DAY_MINS;

    // Discrepancy check: Screenshot override vs Excel active partners
    if (input.partnerSource === 'screenshot' && input.excelHubRows && input.excelHubRows.length > 0) {
      const excelActive = input.excelHubRows
        .filter((r) => REQUIRED_HUBS.includes(r.hub))
        .reduce((s, r) => s + (Number(r.active) || 0), 0);
      if (excelActive !== totalActivePartners) {
        warnings.push({
          level: 'info',
          title: 'Screenshot override active (Excel file ignored for partner count)',
          detail: `Using Screenshot/Override active partner count (${totalActivePartners}) instead of Excel File 1 (${excelActive}). Difference: ${totalActivePartners - excelActive >= 0 ? '+' : ''}${totalActivePartners - excelActive} partners. Sources are NOT mixed.`
        });
      }
    }

    // 2. Available Working Time — Exact 7-Step Methodology
    const rawOnlineRows = Array.isArray(input.onlineRows) ? input.onlineRows : [];
    const detailSummaryRows = rawOnlineRows.length;
    let zeroOnlineRows = 0;
    let nonZeroOnlineRows = 0;
    let cappedOnlineTime = 0;
    let uncappedOnlineTime = 0;
    let cappedRowCount = 0;
    const cappedSamples = [];

    rawOnlineRows.forEach((val, idx) => {
      const n = Number(val);
      const safe = Number.isFinite(n) ? n : 0;
      if (safe <= 0) {
        zeroOnlineRows += 1;
      } else {
        nonZeroOnlineRows += 1;
      }
      uncappedOnlineTime += safe;
      if (safe > PARTNER_DAY_MINS) {
        cappedRowCount += 1;
        if (cappedSamples.length < 25) {
          cappedSamples.push({
            rowIndex: idx + 1,
            label: (input.onlineRowLabels && input.onlineRowLabels[idx]) || `Row ${idx + 1}`,
            raw: round2(safe),
            capped: PARTNER_DAY_MINS,
            trimmed: round2(safe - PARTNER_DAY_MINS)
          });
        }
        cappedOnlineTime += PARTNER_DAY_MINS;
      } else {
        cappedOnlineTime += Math.max(0, safe);
      }
    });

    cappedOnlineTime = round2(cappedOnlineTime);
    uncappedOnlineTime = round2(uncappedOnlineTime);

    const missingPartners = totalActivePartners - nonZeroOnlineRows;
    const missingPartnerTime = missingPartners * PARTNER_DAY_MINS;
    const subtotal = round2(cappedOnlineTime + missingPartnerTime);

    const offHourLogicTotal = round2(Number.isFinite(Number(input.offHourLogicTotal)) ? Number(input.offHourLogicTotal) : 0);
    // Strict Rule 11: if Detail Summary Total Off Hours Mins is zero, retain zero
    const detailOffHoursTotal = round2(Number.isFinite(Number(input.detailOffHoursTotal)) ? Number(input.detailOffHoursTotal) : 0);
    const offHoursDifference = round2(offHourLogicTotal - detailOffHoursTotal);
    const availableWorkingTime = round2(subtotal - offHoursDifference);

    if (hasPartner && hasDetail && missingPartners < 0) {
      warnings.push({
        level: 'warn',
        title: `Negative Missing Partners (${missingPartners})`,
        detail: `Non-zero Online Time rows (${nonZeroOnlineRows}) exceed Total Active Partners (${totalActivePartners}). Check if duplicate partner rows exist in Detail Summary or if the active partner count needs an updated screenshot override.`
      });
    }

    if (hasDetail && cappedRowCount > 0) {
      warnings.push({
        level: 'info',
        title: `${cappedRowCount} row(s) capped at 600 mins`,
        detail: `Raw Online Time sum was ${fmtMin(uncappedOnlineTime)} mins; applying MIN(Online Time, 600) trimmed ${fmtMin(uncappedOnlineTime - cappedOnlineTime)} mins to give ${fmtMin(cappedOnlineTime)} mins.`
      });
    }

    if (hasDetail && detailOffHoursTotal === 0) {
      warnings.push({
        level: 'info',
        title: 'Detail Summary Total Off Hours Mins is 0',
        detail: `Retained strictly as 0 per methodology. Off Hour Difference = ${fmtMin(offHourLogicTotal)} − 0 = ${fmtMin(offHoursDifference)} mins.`
      });
    }

    if (hasPartner && hasDetail && hasOffHour && availableWorkingTime <= 0) {
      warnings.push({
        level: 'error',
        title: `Available Working Time is non-positive (${fmtMin(availableWorkingTime)} mins)`,
        detail: 'Cannot compute a valid occupancy percentage. Verify Online Time, Off Hour Logic, and Active Partner counts.'
      });
    }

    // 3. Booking Classification & Totals
    const b = input.bookings || {};
    const resCust = normBucket(b.rescheduled?.customer);
    const resHoora = normBucket(b.rescheduled?.hoora);
    const resSpPm = normBucket(b.rescheduled?.spPm);
    const resTotal = {
      count: resCust.count + resHoora.count + resSpPm.count,
      time: round2(resCust.time + resHoora.time + resSpPm.time)
    };

    const canCust = normBucket(b.cancelled?.customer);
    const canHoora = normBucket(b.cancelled?.hoora);
    const canSpPm = normBucket(b.cancelled?.spPm);
    const canTotal = {
      count: canCust.count + canHoora.count + canSpPm.count,
      time: round2(canCust.time + canHoora.time + canSpPm.time)
    };

    const completed = normBucket(b.completed);
    const unclassified = {
      count: Number(b.unclassified?.count) || 0,
      time: round2(Number(b.unclassified?.time) || 0),
      samples: b.unclassified?.samples || []
    };

    const classifiedTotalCount = resTotal.count + canTotal.count + completed.count;
    const classifiedTotalTime = round2(resTotal.time + canTotal.time + completed.time);

    const received = b.receivedExplicit
      ? normBucket(b.received)
      : { count: classifiedTotalCount + unclassified.count, time: round2(classifiedTotalTime + unclassified.time) };

    const reconciliationDiff = received.count - classifiedTotalCount;
    const isReconciled = hasDetail && reconciliationDiff === 0 && unclassified.count === 0;

    if (hasDetail && unclassified.count > 0) {
      warnings.push({
        level: 'warn',
        title: `${unclassified.count} unclassified booking row(s) (${fmtMin(unclassified.time)} mins)`,
        detail: `Could not map status/reason to Rescheduled, Cancelled, or Completed (Customer / Hoora / SP & PM Side). Review samples in the Validation tab — nothing was forced into another bucket.`
      });
    }

    if (hasDetail && reconciliationDiff !== 0) {
      warnings.push({
        level: 'error',
        title: `Booking reconciliation mismatch (diff: ${reconciliationDiff > 0 ? '+' : ''}${reconciliationDiff})`,
        detail: `Rescheduled (${resTotal.count}) + Cancelled (${canTotal.count}) + Completed (${completed.count}) = ${classifiedTotalCount}, while Total Received = ${received.count}. Investigate source statuses and filters.`
      });
    }

    if (b.duplicateIds && b.duplicateIds.length > 0) {
      warnings.push({
        level: 'warn',
        title: `${b.duplicateIds.length} duplicate Booking ID(s) detected`,
        detail: `Examples: ${b.duplicateIds.slice(0, 8).join(', ')}. Verify no bookings are double-counted in File 2.`
      });
    }

    // 4. Occupancy = (Completed Working Time ÷ Available Working Time) × 100
    const occupancy = (hasPartner && hasDetail && hasOffHour && availableWorkingTime > 0)
      ? round2((completed.time / availableWorkingTime) * 100)
      : null;

    // 5. Complete HUB Report rows (Exact Section 2 order)
    const hubReportRows = [
      { key: 'total_n', label: `Total Working Time (${fmtInt(totalActivePartners)} Partners)`, time: totalWorkingTimeN, bookings: null, avg: null, style: 'highlight' },
      { key: 'available', label: 'Total Working Time (Available)', time: availableWorkingTime, bookings: null, avg: null, style: 'highlight-accent' },
      { key: 'received', label: 'Total Working Time (Received)', time: received.time, bookings: received.count, avg: safeAvg(received.time, received.count), style: 'group' },
      { key: 'res_total', label: 'Total Booking Reschedule', time: resTotal.time, bookings: resTotal.count, avg: safeAvg(resTotal.time, resTotal.count), style: 'group-amber' },
      { key: 'res_cust', label: 'Customer Side', time: resCust.time, bookings: resCust.count, avg: safeAvg(resCust.time, resCust.count), style: 'sub', group: 'rescheduled' },
      { key: 'res_hoora', label: 'Hoora Side', time: resHoora.time, bookings: resHoora.count, avg: safeAvg(resHoora.time, resHoora.count), style: 'sub', group: 'rescheduled' },
      { key: 'res_sppm', label: 'SP & PM Side', time: resSpPm.time, bookings: resSpPm.count, avg: safeAvg(resSpPm.time, resSpPm.count), style: 'sub', group: 'rescheduled' },
      { key: 'can_total', label: 'Total Working Time (Cancelled)', time: canTotal.time, bookings: canTotal.count, avg: safeAvg(canTotal.time, canTotal.count), style: 'group-rose' },
      { key: 'can_cust', label: 'Customer Side', time: canCust.time, bookings: canCust.count, avg: safeAvg(canCust.time, canCust.count), style: 'sub', group: 'cancelled' },
      { key: 'can_hoora', label: 'Hoora Side', time: canHoora.time, bookings: canHoora.count, avg: safeAvg(canHoora.time, canHoora.count), style: 'sub', group: 'cancelled' },
      { key: 'can_sppm', label: 'SP & PM Side', time: canSpPm.time, bookings: canSpPm.count, avg: safeAvg(canSpPm.time, canSpPm.count), style: 'sub', group: 'cancelled' },
      { key: 'completed', label: 'Total Working Time (Completed)', time: completed.time, bookings: completed.count, avg: safeAvg(completed.time, completed.count), style: 'group-emerald' }
    ];

    // 6. Independent Audit Checks
    const checks = [
      {
        name: 'All 3 Source Files Loaded',
        status: (hasPartner && hasDetail && hasOffHour) ? 'pass' : 'pending',
        detail: `Partner Count: ${input.partnerSource === 'screenshot' ? 'Screenshot Override' : (hasPartner ? 'Loaded' : 'Missing')} | Modified V1: ${hasDetail ? 'Loaded' : 'Missing'} | Off Hour Logic: ${hasOffHour ? 'Loaded' : 'Missing'}`
      },
      {
        name: 'Reporting Date Identified',
        status: input.reportDate ? 'pass' : 'warn',
        detail: input.reportDate ? `${input.reportDate} (source: ${input.reportDateSource || 'Manual'})` : 'Date not detected from filenames or data — please confirm manually.'
      },
      {
        name: 'Active Partner Source Isolation',
        status: 'pass',
        detail: input.partnerSource === 'screenshot'
          ? 'Using updated Screenshot/Override table exclusively (Excel File 1 not mixed).'
          : 'Using Excel File 1 Active Partners (Available/Booked) column exclusively.'
      },
      {
        name: 'Total Working Time Formula',
        status: hasPartner ? 'pass' : 'pending',
        detail: `${fmtInt(totalActivePartners)} × 600 = ${fmtInt(totalWorkingTimeN)} minutes`
      },
      {
        name: 'Online Time 600-Min Cap Applied',
        status: hasDetail ? 'pass' : 'pending',
        detail: `${cappedRowCount} row(s) exceeded 600 mins and were capped at 600. Capped total = ${fmtMin(cappedOnlineTime)} mins (Raw: ${fmtMin(uncappedOnlineTime)} mins).`
      },
      {
        name: 'Missing Partners Consistency',
        status: (!hasPartner || !hasDetail) ? 'pending' : (missingPartners >= 0 ? 'pass' : 'warn'),
        detail: `${fmtInt(totalActivePartners)} Active − ${fmtInt(nonZeroOnlineRows)} Non-zero Rows = ${fmtInt(missingPartners)} Missing (${fmtMin(missingPartnerTime)} mins)`
      },
      {
        name: 'Off Hours Difference Verification',
        status: (hasDetail && hasOffHour) ? 'pass' : 'pending',
        detail: `${fmtMin(offHourLogicTotal)} − ${fmtMin(detailOffHoursTotal)} = ${fmtMin(offHoursDifference)} mins`
      },
      {
        name: 'Available Working Time Formula Check',
        status: (!hasPartner || !hasDetail || !hasOffHour) ? 'pending' : (availableWorkingTime > 0 ? 'pass' : 'fail'),
        detail: `(${fmtMin(cappedOnlineTime)} + ${fmtMin(missingPartnerTime)}) − (${fmtMin(offHourLogicTotal)} − ${fmtMin(detailOffHoursTotal)}) = ${fmtMin(subtotal)} − ${fmtMin(offHoursDifference)} = ${fmtMin(availableWorkingTime)} mins`
      },
      {
        name: 'Booking Reconciliation Check',
        status: !hasDetail ? 'pending' : (isReconciled ? 'pass' : 'fail'),
        detail: `${resTotal.count} + ${canTotal.count} + ${completed.count} = ${classifiedTotalCount} vs ${received.count} Received (diff: ${reconciliationDiff})`
      },
      {
        name: 'Occupancy Formula (Completed ÷ Available)',
        status: occupancy === null ? 'pending' : (occupancy >= 0 && occupancy <= 100 ? 'pass' : 'warn'),
        detail: occupancy !== null
          ? `${fmtMin(completed.time)} ÷ ${fmtMin(availableWorkingTime)} × 100 = ${fmtDec2(occupancy)}%`
          : 'Waiting for all 3 files to calculate valid occupancy.'
      }
    ];

    return {
      isComplete: hasPartner && hasDetail && hasOffHour,
      reportDate: input.reportDate || '',
      reportDateSource: input.reportDateSource || '',
      partnerSource: input.partnerSource || 'excel',
      hubs,
      totalActivePartners,
      totalOnLeave,
      totalPartners,
      totalWorkingTimeN,
      available: {
        totalActivePartners,
        detailSummaryRows,
        zeroOnlineRows,
        nonZeroOnlineRows,
        missingPartners,
        missingPartnerTime,
        cappedOnlineTime,
        uncappedOnlineTime,
        cappedRowCount,
        cappedSamples,
        subtotal,
        offHourLogicTotal,
        detailOffHoursTotal,
        offHoursDifference,
        availableWorkingTime
      },
      bookings: {
        received,
        rescheduled: { customer: resCust, hoora: resHoora, spPm: resSpPm, total: resTotal },
        cancelled: { customer: canCust, hoora: canHoora, spPm: canSpPm, total: canTotal },
        completed,
        unclassified,
        classifiedTotalCount,
        classifiedTotalTime,
        reconciliationDiff,
        isReconciled
      },
      occupancy,
      hubReportRows,
      checks,
      warnings,
      fileStatus: { partnerLoaded: hasPartner, detailLoaded: hasDetail, offHourLoaded: hasOffHour }
    };
  }

  function normBucket(b) {
    return {
      count: Number.isFinite(Number(b?.count)) ? Number(b.count) : 0,
      time: round2(Number.isFinite(Number(b?.time)) ? Number(b.time) : 0)
    };
  }

  global.HooraCalc = {
    REQUIRED_HUBS,
    PARTNER_DAY_MINS,
    round2,
    safeAvg,
    fmtInt,
    fmtMin,
    fmtDec2,
    calculateReport
  };
})(window);
