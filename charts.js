/* =====================================================================
   HOORA HUB — CRISP INLINE SVG VISUALIZATIONS
   Zero external dependencies. Theme-aware via CSS custom properties.
   ===================================================================== */

(function (global) {
  'use strict';

  const { fmtInt, fmtMin, fmtDec2 } = global.HooraCalc;

  function escapeXml(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  /**
   * Radial Occupancy Gauge
   */
  function renderOccupancyGauge(container, occupancy, completedMins, availableMins) {
    if (!container) return;
    const valid = occupancy !== null && Number.isFinite(occupancy);
    const pct = valid ? Math.max(0, Math.min(100, occupancy)) : 0;
    const radius = 78;
    const circumference = 2 * Math.PI * radius;
    const arcSpan = circumference * 0.75; // 270 deg gauge
    const dashFilled = (pct / 100) * arcSpan;

    let color = 'var(--accent)';
    let label = 'Awaiting Data';
    if (valid) {
      if (occupancy >= 60) { color = 'var(--emerald)'; label = 'Strong Utilization'; }
      else if (occupancy >= 35) { color = 'var(--accent)'; label = 'Moderate Utilization'; }
      else if (occupancy >= 20) { color = 'var(--amber)'; label = 'Below Target'; }
      else { color = 'var(--rose)'; label = 'Low Utilization'; }
    }

    container.innerHTML = `
      <div class="gauge-wrap">
        <svg viewBox="0 0 210 185" class="gauge-svg" role="img" aria-label="Occupancy Gauge ${valid ? fmtDec2(occupancy) + '%' : 'pending'}">
          <defs>
            <linearGradient id="occGrad" x1="0%" y1="0%" x2="100%" y2="0%">
              <stop offset="0%" stop-color="${color}" stop-opacity="0.75" />
              <stop offset="100%" stop-color="${color}" stop-opacity="1" />
            </linearGradient>
          </defs>
          <circle
            cx="105" cy="105" r="${radius}"
            fill="none"
            stroke="var(--surface-3)"
            stroke-width="16"
            stroke-linecap="round"
            stroke-dasharray="${arcSpan} ${circumference}"
            transform="rotate(135 105 105)"
          />
          <circle
            cx="105" cy="105" r="${radius}"
            fill="none"
            stroke="url(#occGrad)"
            stroke-width="16"
            stroke-linecap="round"
            stroke-dasharray="${dashFilled} ${circumference}"
            transform="rotate(135 105 105)"
            style="transition: stroke-dasharray 0.5s ease;"
          />
          <text x="105" y="102" text-anchor="middle" class="gauge-value">${valid ? fmtDec2(occupancy) + '%' : '—'}</text>
          <text x="105" y="124" text-anchor="middle" class="gauge-sublabel">${escapeXml(label)}</text>
          <text x="105" y="168" text-anchor="middle" class="gauge-formula">
            ${valid ? `${fmtMin(completedMins)} ÷ ${fmtMin(availableMins)} min` : 'Upload all 3 Excel files'}
          </text>
        </svg>
      </div>
    `;
  }

  /**
   * Available Working Time Waterfall Bar Chart
   */
  function renderWaterfallChart(container, av) {
    if (!container) return;
    if (!av) {
      container.innerHTML = '<div class="empty-chart">Upload files to view Available Working Time waterfall.</div>';
      return;
    }

    const bars = [
      { label: 'Capped Online', start: 0, value: Math.max(0, av.cappedOnlineTime), raw: av.cappedOnlineTime, color: 'var(--accent)' },
      { label: '+ Missing Partner', start: Math.max(0, av.cappedOnlineTime), value: av.missingPartnerTime, raw: av.missingPartnerTime, color: av.missingPartnerTime >= 0 ? 'var(--violet)' : 'var(--rose)' },
      { label: 'Subtotal', start: 0, value: Math.max(0, av.subtotal), raw: av.subtotal, color: '#475569' },
      { label: '− Off Hrs Diff', start: Math.max(0, av.subtotal - Math.max(0, av.offHoursDifference)), value: -av.offHoursDifference, raw: -av.offHoursDifference, color: av.offHoursDifference >= 0 ? 'var(--amber)' : 'var(--emerald)' },
      { label: 'Available Time', start: 0, value: Math.max(0, av.availableWorkingTime), raw: av.availableWorkingTime, color: 'var(--emerald)' }
    ];

    const maxVal = Math.max(
      av.totalActivePartners * 600,
      av.subtotal,
      av.availableWorkingTime,
      av.cappedOnlineTime,
      1000
    ) * 1.12;

    const chartW = 540;
    const chartH = 220;
    const padL = 18;
    const padR = 18;
    const padT = 30;
    const padB = 46;
    const plotW = chartW - padL - padR;
    const plotH = chartH - padT - padB;
    const colW = plotW / bars.length;
    const barW = Math.min(64, colW * 0.56);

    const yOf = (v) => padT + plotH - (Math.max(0, Math.min(maxVal, v)) / maxVal) * plotH;

    let svgBars = '';
    bars.forEach((b, i) => {
      const x = padL + i * colW + (colW - barW) / 2;
      const absTop = b.label.startsWith('+') || b.label.startsWith('−')
        ? Math.max(b.start, b.start + Math.abs(b.value))
        : b.value;
      const absBot = b.label.startsWith('+') || b.label.startsWith('−')
        ? b.start
        : 0;

      const y1 = yOf(absTop);
      const y2 = yOf(absBot);
      const h = Math.max(3, y2 - y1);
      const valText = (b.label.startsWith('+') && b.raw >= 0 ? '+' : '') + fmtMin(b.raw);

      svgBars += `
        <rect x="${x.toFixed(1)}" y="${y1.toFixed(1)}" width="${barW.toFixed(1)}" height="${h.toFixed(1)}" rx="6" fill="${b.color}" opacity="0.92" />
        <text x="${(x + barW / 2).toFixed(1)}" y="${(y1 - 8).toFixed(1)}" text-anchor="middle" class="wf-value">${escapeXml(valText)}</text>
        <text x="${(x + barW / 2).toFixed(1)}" y="${(chartH - 22).toFixed(1)}" text-anchor="middle" class="wf-label">${escapeXml(b.label)}</text>
      `;
    });

    // Reference dashed line for Total Working Time (N * 600)
    const refVal = av.totalActivePartners * 600;
    const refY = yOf(refVal);
    const refLine = refVal > 0 ? `
      <line x1="${padL}" y1="${refY.toFixed(1)}" x2="${chartW - padR}" y2="${refY.toFixed(1)}" stroke="var(--text-soft)" stroke-width="1" stroke-dasharray="4 4" opacity="0.65" />
      <text x="${chartW - padR}" y="${(refY - 5).toFixed(1)}" text-anchor="end" class="wf-ref">N×600 = ${fmtInt(refVal)} min</text>
    ` : '';

    container.innerHTML = `
      <svg viewBox="0 0 ${chartW} ${chartH}" class="chart-svg" role="img" aria-label="Available Working Time Waterfall">
        <line x1="${padL}" y1="${padT + plotH}" x2="${chartW - padR}" y2="${padT + plotH}" stroke="var(--border-strong)" stroke-width="1" />
        ${refLine}
        ${svgBars}
      </svg>
    `;
  }

  /**
   * Hub-wise Active vs On Leave Horizontal Stacked Bar Chart
   */
  function renderHubPartnerChart(container, hubs) {
    if (!container) return;
    const maxTotal = Math.max(...hubs.map((h) => Math.max(h.total, h.active + h.onLeave)), 1);

    container.innerHTML = `
      <div class="hub-bars">
        ${hubs.map((h) => {
          const activePct = (h.active / maxTotal) * 100;
          const leavePct = (h.onLeave / maxTotal) * 100;
          return `
            <div class="hub-bar-row">
              <div class="hub-bar-meta">
                <span class="hub-name">${escapeXml(h.hub)}</span>
                <span class="hub-nums"><strong>${fmtInt(h.active)}</strong> active · ${fmtInt(h.onLeave)} leave</span>
              </div>
              <div class="hub-track">
                <div class="hub-seg hub-seg-active" style="width:${activePct.toFixed(1)}%" title="Active: ${h.active}"></div>
                <div class="hub-seg hub-seg-leave" style="width:${leavePct.toFixed(1)}%" title="On Leave: ${h.onLeave}"></div>
              </div>
            </div>
          `;
        }).join('')}
        <div class="chart-legend">
          <span><i class="dot dot-active"></i> Active Partners</span>
          <span><i class="dot dot-leave"></i> On Leave</span>
        </div>
      </div>
    `;
  }

  /**
   * Booking Breakdown Chart (Count & Working Time mins)
   */
  function renderBookingChart(container, bookings) {
    if (!container) return;
    if (!bookings || bookings.received.count === 0) {
      container.innerHTML = '<div class="empty-chart">Upload Detail Summary (Modified V1) to view booking breakdown.</div>';
      return;
    }

    const total = Math.max(bookings.received.count, 1);
    const items = [
      {
        label: 'Completed',
        count: bookings.completed.count,
        time: bookings.completed.time,
        color: 'var(--emerald)',
        sub: ''
      },
      {
        label: 'Rescheduled',
        count: bookings.rescheduled.total.count,
        time: bookings.rescheduled.total.time,
        color: 'var(--amber)',
        sub: `Cust: ${bookings.rescheduled.customer.count} · Hoora: ${bookings.rescheduled.hoora.count} · SP&PM: ${bookings.rescheduled.spPm.count}`
      },
      {
        label: 'Cancelled',
        count: bookings.cancelled.total.count,
        time: bookings.cancelled.total.time,
        color: 'var(--rose)',
        sub: `Cust: ${bookings.cancelled.customer.count} · Hoora: ${bookings.cancelled.hoora.count} · SP&PM: ${bookings.cancelled.spPm.count}`
      }
    ];

    if (bookings.unclassified.count > 0) {
      items.push({
        label: 'Unclassified',
        count: bookings.unclassified.count,
        time: bookings.unclassified.time,
        color: '#64748b',
        sub: 'Needs status/reason review'
      });
    }

    container.innerHTML = `
      <div class="booking-split">
        <div class="stacked-strip" role="img" aria-label="Booking Share">
          ${items.map((it) => {
            const pct = (it.count / total) * 100;
            return `<div class="strip-seg" style="width:${pct.toFixed(2)}%;background:${it.color}" title="${it.label}: ${it.count} (${pct.toFixed(1)}%)"></div>`;
          }).join('')}
        </div>
        <div class="booking-bars">
          ${items.map((it) => {
            const pct = (it.count / total) * 100;
            return `
              <div class="bk-row">
                <div class="bk-head">
                  <span class="bk-label"><i class="dot" style="background:${it.color}"></i> ${escapeXml(it.label)}</span>
                  <span class="bk-val"><strong>${fmtInt(it.count)}</strong> (${pct.toFixed(1)}%) · ${fmtMin(it.time)} min</span>
                </div>
                <div class="bk-track"><div class="bk-fill" style="width:${pct.toFixed(1)}%;background:${it.color}"></div></div>
                ${it.sub ? `<div class="bk-sub">${escapeXml(it.sub)}</div>` : ''}
              </div>
            `;
          }).join('')}
        </div>
      </div>
    `;
  }

  /**
   * Multi-Date Occupancy & Completed Time Trend SVG Chart
   */
  function renderDateTrendChart(container, rows) {
    if (!container) return;
    const valid = (rows || []).filter((r) => r.occupancy !== null && Number.isFinite(r.occupancy));
    if (!valid.length) {
      container.innerHTML = '<div class="empty-chart">Load multi-date Excel files or save daily reports to view date-wise occupancy trends.</div>';
      return;
    }

    const sorted = [...valid].sort((a, b) => a.iso.localeCompare(b.iso));
    const W = 680;
    const H = 220;
    const padL = 44;
    const padR = 26;
    const padT = 28;
    const padB = 46;
    const plotW = W - padL - padR;
    const plotH = H - padT - padB;

    const maxOcc = Math.max(35, ...sorted.map((r) => r.occupancy)) * 1.18;
    const xOf = (i) => sorted.length === 1 ? padL + plotW / 2 : padL + (i / (sorted.length - 1)) * plotW;
    const yOf = (v) => padT + plotH - (Math.max(0, v) / maxOcc) * plotH;

    // Horizontal grid lines
    let grid = '';
    const steps = 4;
    for (let i = 0; i <= steps; i++) {
      const val = (maxOcc / steps) * i;
      const y = yOf(val);
      grid += `
        <line x1="${padL}" y1="${y.toFixed(1)}" x2="${W - padR}" y2="${y.toFixed(1)}" stroke="var(--border)" stroke-width="1" stroke-dasharray="${i === 0 ? '' : '3 3'}" />
        <text x="${padL - 8}" y="${(y + 4).toFixed(1)}" text-anchor="end" class="wf-ref">${val.toFixed(0)}%</text>
      `;
    }

    const pts = sorted.map((r, i) => `${xOf(i).toFixed(1)},${yOf(r.occupancy).toFixed(1)}`).join(' ');
    const areaPts = sorted.length > 1
      ? `${xOf(0).toFixed(1)},${(padT + plotH).toFixed(1)} ${pts} ${xOf(sorted.length - 1).toFixed(1)},${(padT + plotH).toFixed(1)}`
      : '';

    const nodes = sorted.map((r, i) => {
      const x = xOf(i);
      const y = yOf(r.occupancy);
      const shortDate = r.label.replace(/\s+20\d{2}$/, '');
      return `
        <g>
          <circle cx="${x.toFixed(1)}" cy="${y.toFixed(1)}" r="5.5" fill="var(--accent)" stroke="var(--surface)" stroke-width="2" />
          <text x="${x.toFixed(1)}" y="${(y - 11).toFixed(1)}" text-anchor="middle" class="wf-value">${fmtDec2(r.occupancy)}%</text>
          <text x="${x.toFixed(1)}" y="${(H - 22).toFixed(1)}" text-anchor="middle" class="wf-label">${escapeXml(shortDate)}</text>
          <text x="${x.toFixed(1)}" y="${(H - 8).toFixed(1)}" text-anchor="middle" class="wf-ref">${fmtInt(r.completedCount)} done</text>
        </g>
      `;
    }).join('');

    container.innerHTML = `
      <svg viewBox="0 0 ${W} ${H}" class="chart-svg" role="img" aria-label="Date-wise Occupancy Trend">
        ${grid}
        ${areaPts ? `<polygon points="${areaPts}" fill="var(--accent)" opacity="0.12" />` : ''}
        ${sorted.length > 1 ? `<polyline points="${pts}" fill="none" stroke="var(--accent)" stroke-width="2.5" stroke-linejoin="round" stroke-linecap="round" />` : ''}
        ${nodes}
      </svg>
    `;
  }

  global.HooraCharts = {
    renderOccupancyGauge,
    renderWaterfallChart,
    renderHubPartnerChart,
    renderBookingChart,
    renderDateTrendChart
  };
})(window);
