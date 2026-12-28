/* =====================================================================
   HOORA HUB — MAIN APPLICATION CONTROLLER
   Supports multi-date Excel auto-filtering, saved daily history,
   screenshot override, column mapping, exact 6-section report & exports.
   ===================================================================== */

(function () {
  'use strict';

  const { REQUIRED_HUBS, fmtInt, fmtMin, fmtDec2, calculateReport } = window.HooraCalc;
  const P = window.HooraParser;
  const C = window.HooraCharts;
  const E = window.HooraExport;
  const S = window.HooraSample;

  const HISTORY_KEY = 'hoora_hub_daily_history_v1';

  const state = {
    isDemo: false,
    isLiveMetabase: false,
    proxyAvailable: false,
    proxyMode: '',
    metabaseFetching: false,
    files: {
      partner: null,
      detail: null,
      offHour: null
    },
    mappings: {
      partner: null,
      detail: null,
      offHour: null
    },
    extracted: {
      partner: null,
      detail: null,
      offHour: null
    },
    selectedDateIso: '',     // 'YYYY-MM-DD' or '__ALL__' or ''
    viewingSavedIso: null,   // set when showing an archived snapshot
    history: {},             // { 'YYYY-MM-DD': { iso, label, savedAt, report } }
    overrideEnabled: false,
    overrideHubs: REQUIRED_HUBS.map((hub) => ({ hub, active: 0, onLeave: 0 })),
    screenshotUrl: null,
    report: null,
    activeView: 'overview'
  };

  const VIEW_TITLES = {
    overview: 'Overview & Upload',
    report: 'Full Daily Report',
    history: 'Date History & Trends',
    inspector: 'Data Inspector & Mapping',
    audit: 'Validation & Audit'
  };

  const $ = (id) => document.getElementById(id);

  function esc(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  let toastTimer = null;
  function showToast(msg) {
    const el = $('toast');
    if (!el) return;
    el.textContent = msg;
    el.classList.add('show');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => el.classList.remove('show'), 2900);
  }

  /* ---------------- HISTORY STORAGE ---------------- */
  function loadHistory() {
    try {
      const raw = localStorage.getItem(HISTORY_KEY);
      state.history = raw ? JSON.parse(raw) : {};
    } catch {
      state.history = {};
    }
  }

  function persistHistory() {
    try {
      localStorage.setItem(HISTORY_KEY, JSON.stringify(state.history));
    } catch {
      showToast('Could not save history (browser storage full).');
    }
  }

  function saveSnapshotForDate(iso, report, silent) {
    if (!iso || iso === '__ALL__' || !/^\d{4}-\d{2}-\d{2}$/.test(iso) || !report) return;
    if (!report.isComplete) {
      if (!silent) showToast('Upload all 3 files before saving this date.');
      return;
    }
    state.history[iso] = {
      iso,
      label: P.isoToDisplay(iso),
      savedAt: new Date().toISOString(),
      report: JSON.parse(JSON.stringify(report))
    };
    persistHistory();
    if (!silent) showToast(`Saved ${P.isoToDisplay(iso)} report to Date History!`);
  }

  /* ---------------- THEME ---------------- */
  function initTheme() {
    const saved = localStorage.getItem('hoora_hub_theme') || 'light';
    applyTheme(saved);
    $('themeToggle').addEventListener('click', () => {
      const next = document.documentElement.getAttribute('data-theme') === 'dark' ? 'light' : 'dark';
      applyTheme(next);
      localStorage.setItem('hoora_hub_theme', next);
    });
  }

  function applyTheme(theme) {
    if (theme === 'dark') {
      document.documentElement.setAttribute('data-theme', 'dark');
      $('themeToggle').textContent = '☀️';
    } else {
      document.documentElement.removeAttribute('data-theme');
      $('themeToggle').textContent = '🌙';
    }
  }

  /* ---------------- NAVIGATION ---------------- */
  function switchView(view) {
    state.activeView = view;
    document.querySelectorAll('.nav-item').forEach((btn) => {
      btn.classList.toggle('active', btn.dataset.view === view);
    });
    document.querySelectorAll('.view').forEach((sec) => {
      sec.classList.toggle('active', sec.id === `view-${view}`);
    });
    $('pageTitle').textContent = VIEW_TITLES[view] || 'Hoora HUB';
    $('sidebar').classList.remove('open');
  }

  /* ---------------- DISCOVER LIVE DATES ACROSS FILES ---------------- */
  function getLiveAvailableDates() {
    const set = new Set();
    ['partner', 'detail', 'offHour'].forEach((k) => {
      const wb = state.files[k];
      if (!wb) return;
      const ext = state.extracted[k];
      (ext?.availableDates || []).forEach((iso) => set.add(iso));
    });
    return Array.from(set).sort((a, b) => b.localeCompare(a)); // newest first
  }

  /* ---------------- FILE INGESTION ---------------- */
  async function handleBulkFiles(fileList) {
    const files = Array.from(fileList || []).filter((f) => /\.(xlsx|xls|csv)$/i.test(f.name));
    if (!files.length) {
      showToast('Please select .xlsx, .xls, or .csv files.');
      return;
    }

    if (state.isDemo) {
      clearAllData(true);
    }

    state.viewingSavedIso = null;
    let placed = 0;
    const unmatched = [];

    for (const file of files) {
      try {
        const wb = await P.readWorkbook(file);
        const slot = P.classifyWorkbook(wb);
        if (slot !== 'unknown') {
          assignWorkbook(slot, wb);
          placed++;
        } else {
          unmatched.push(wb);
        }
      } catch (err) {
        console.error(err);
        showToast(`Failed to read ${file.name}: ${err.message}`);
      }
    }

    if (unmatched.length > 0) {
      const emptySlots = ['partner', 'detail', 'offHour'].filter((k) => !state.files[k]);
      if (unmatched.length === 1 && emptySlots.length === 1) {
        assignWorkbook(emptySlots[0], unmatched[0]);
        placed++;
        showToast(`Assigned "${unmatched[0].fileName}" to remaining slot. Verify mapping in Data Inspector.`);
      } else {
        showToast(`Loaded ${placed} file(s). Could not auto-identify: ${unmatched.map((u) => u.fileName).join(', ')}. Drop into the matching slot card.`);
      }
    }

    autoSelectLatestLiveDate();
    reExtractAll();
    recomputeAndRender();

    if (placed > 0) {
      const liveDates = getLiveAvailableDates();
      if (liveDates.length > 1) {
        showToast(`Loaded ${placed} file(s) with ${liveDates.length} dates — showing ${P.isoToDisplay(state.selectedDateIso)}. Switch dates anytime!`);
      } else {
        showToast(`Loaded ${placed} file(s) and updated dashboard!`);
      }
    }
  }

  async function handleSlotFile(slot, file) {
    if (!file) return;
    if (state.isDemo) {
      clearAllData(true);
    }
    state.viewingSavedIso = null;
    try {
      const wb = await P.readWorkbook(file);
      assignWorkbook(slot, wb);
      autoSelectLatestLiveDate();
      reExtractAll();
      recomputeAndRender();
      showToast(`Loaded "${file.name}" into ${slotLabel(slot)}.`);
    } catch (err) {
      console.error(err);
      showToast(`Error reading ${file.name}: ${err.message}`);
    }
  }

  function slotLabel(slot) {
    if (slot === 'partner') return 'File 1 (Partner Count)';
    if (slot === 'detail') return 'File 2 (Modified V1)';
    return 'File 3 (Off Hour Logic)';
  }

  function assignWorkbook(slot, wb) {
    state.files[slot] = wb;
    state.mappings[slot] = null;
    reExtract(slot);
  }

  function autoSelectLatestLiveDate() {
    const pDates = state.extracted.partner?.availableDates || [];
    const dDates = state.extracted.detail?.availableDates || [];
    const oDates = state.extracted.offHour?.availableDates || [];

    // Prefer the latest date present in ALL loaded cards so the report is immediately complete
    const loadedSets = [
      state.files.partner ? new Set(pDates) : null,
      state.files.detail ? new Set(dDates) : null,
      state.files.offHour ? new Set(oDates) : null
    ].filter(Boolean);

    const liveDates = getLiveAvailableDates();
    if (!liveDates.length) return;

    const commonDates = loadedSets.length > 1
      ? liveDates.filter((iso) => loadedSets.every((st) => st.has(iso)))
      : liveDates;

    const bestDefault = commonDates[0] || liveDates[0];
    if (!state.selectedDateIso || (state.selectedDateIso !== '__ALL__' && !liveDates.includes(state.selectedDateIso))) {
      state.selectedDateIso = bestDefault;
    } else if (state.isLiveMetabase && state.selectedDateIso !== '__ALL__' && commonDates.length && !commonDates.includes(state.selectedDateIso)) {
      state.selectedDateIso = bestDefault;
    }
  }

  /* ---------------- LIVE METABASE AUTO-FETCH ---------------- */
  function setMbCardStatus(slot, status, metaText) {
    const dotId = slot === 'partner' ? 'mbDotPartner' : (slot === 'detail' ? 'mbDotDetail' : 'mbDotOffHour');
    const metaId = slot === 'partner' ? 'mbMetaPartner' : (slot === 'detail' ? 'mbMetaDetail' : 'mbMetaOffHour');
    const dot = $(dotId);
    const meta = $(metaId);
    if (dot) dot.className = `mb-dot ${status}`;
    if (meta) meta.textContent = metaText;
  }

  async function detectProxy() {
    if (window.location.protocol === 'file:') {
      state.proxyAvailable = false;
      $('mbStatusPill').className = 'mb-status-pill offline';
      $('mbStatusPill').textContent = 'File Mode';
      $('mbOfflineHint').classList.remove('hidden');
      $('mbOfflineHint').innerHTML = 'To auto-fetch live from your 3 Metabase links without uploading Excel files, double-click <strong>Start Hoora HUB Dashboard.bat</strong> (or deploy this folder to Netlify). You can still upload Excel files below right now.';
      $('uploadFallback').open = true;
      return false;
    }
    try {
      const res = await fetch('/api/metabase?health=1', { cache: 'no-store' });
      if (!res.ok) throw new Error('Health check failed');
      const data = await res.json();
      state.proxyAvailable = !!data.ok;
      state.proxyMode = data.mode || 'proxy';
      $('mbStatusPill').className = 'mb-status-pill live';
      $('mbStatusPill').textContent = data.mode === 'vercel-function' ? 'Live Proxy (Vercel)' : (data.mode === 'netlify-function' ? 'Live Proxy (Netlify)' : 'Live Proxy Ready');
      $('mbOfflineHint').classList.add('hidden');
      return true;
    } catch {
      state.proxyAvailable = false;
      $('mbStatusPill').className = 'mb-status-pill offline';
      $('mbStatusPill').textContent = 'Proxy Offline';
      $('mbOfflineHint').classList.remove('hidden');
      $('mbOfflineHint').innerHTML = 'Could not reach the hosted <code>/api/metabase</code> function. Check the Vercel deployment and function logs, or upload Excel files below.';
      $('uploadFallback').open = true;
      return false;
    }
  }

  async function fetchLiveMetabase(forceRefresh) {
    if (state.metabaseFetching) return;
    if (!state.proxyAvailable) {
      const ok = await detectProxy();
      if (!ok) {
        showToast('Start "Start Hoora HUB Dashboard.bat" to auto-fetch live Metabase data.');
        return;
      }
    }

    state.metabaseFetching = true;
    state.isDemo = false;
    state.viewingSavedIso = null;
    const dateRange = $('mbDateRange')?.value || 'past7days';
    const chipP = $('mbChipPartner');
    if (chipP) chipP.href = `https://metabase.admin.hoora.in/public/question/e03c8502-2d9f-4ac7-85c5-d746eb9986b0?date=${encodeURIComponent(dateRange)}`;

    const btn = $('btnFetchMetabase');
    if (btn) btn.disabled = true;
    $('mbStatusPill').className = 'mb-status-pill loading';
    $('mbStatusPill').textContent = 'Syncing 3 links…';

    setMbCardStatus('partner', 'loading', 'Fetching live…');
    setMbCardStatus('detail', 'loading', 'Fetching live (~15–25s)…');
    setMbCardStatus('offHour', 'loading', 'Fetching live…');

    const fetchOne = async (slot, fileName, sheetName) => {
      const q = new URLSearchParams({ card: slot });
      if (slot === 'partner') q.set('date', dateRange);
      if (forceRefresh) q.set('refresh', '1');
      const res = await fetch(`/api/metabase?${q.toString()}`, { cache: 'no-store' });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || `HTTP ${res.status}`);
      const wb = P.jsonToWorkbook(data.rows, fileName, sheetName);
      state.files[slot] = wb;
      state.mappings[slot] = null;
      reExtract(slot);
      const t = new Date(data.fetchedAt).toLocaleTimeString('en-IN', { hour: '2-digit', minute: '2-digit' });
      setMbCardStatus(slot, 'ok', `${data.rowCount} rows · ${t}${data.cached ? ' (cached)' : ''}`);
      return data;
    };

    const results = await Promise.allSettled([
      fetchOne('partner', 'Metabase: Partner Count', 'Partner Count'),
      fetchOne('detail', 'Metabase: Modified V1', 'Modified V1'),
      fetchOne('offHour', 'Metabase: Off Hour Logic', 'Off Hour Logic')
    ]);

    const okCount = results.filter((r) => r.status === 'fulfilled').length;
    results.forEach((r, idx) => {
      if (r.status === 'rejected') {
        const slot = ['partner', 'detail', 'offHour'][idx];
        setMbCardStatus(slot, 'err', `Error: ${r.reason?.message?.slice(0, 40) || 'failed'}`);
        console.error(`Metabase ${slot} error:`, r.reason);
      }
    });

    state.metabaseFetching = false;
    if (btn) btn.disabled = false;

    if (okCount > 0) {
      state.isLiveMetabase = true;
      autoSelectLatestLiveDate();
      reExtractAll();
      recomputeAndRender();
      const nowStr = new Date().toLocaleTimeString('en-IN', { hour: '2-digit', minute: '2-digit', second: '2-digit' });
      $('mbStatusPill').className = okCount === 3 ? 'mb-status-pill live' : 'mb-status-pill loading';
      $('mbStatusPill').textContent = okCount === 3 ? `Synced ${nowStr}` : `Partial (${okCount}/3)`;
      $('mbSubText').textContent = okCount === 3
        ? `Live Metabase data synced at ${nowStr}. Switch dates in the top bar anytime!`
        : `${okCount}/3 Metabase links loaded. Check red card(s) above or retry.`;
      $('uploadFallback').open = false;
      showToast(okCount === 3
        ? `Live Metabase synced! Showing ${P.isoToDisplay(state.selectedDateIso)}.`
        : `Loaded ${okCount}/3 Metabase links.`);
    } else {
      $('mbStatusPill').className = 'mb-status-pill offline';
      $('mbStatusPill').textContent = 'Sync Failed';
      showToast('Failed to fetch from Metabase. Check console or upload Excel manually.');
    }
  }

  function reExtract(slot) {
    const wb = state.files[slot];
    if (!wb) {
      state.extracted[slot] = null;
      return;
    }
    const filterIso = (state.selectedDateIso && state.selectedDateIso !== '__ALL__') ? state.selectedDateIso : '';
    if (slot === 'partner') {
      state.extracted.partner = P.extractPartnerData(wb, state.mappings.partner, filterIso);
    } else if (slot === 'detail') {
      state.extracted.detail = P.extractDetailData(wb, state.mappings.detail, filterIso);
    } else if (slot === 'offHour') {
      state.extracted.offHour = P.extractOffHourData(wb, state.mappings.offHour, filterIso);
    }
  }

  function reExtractAll() {
    reExtract('partner');
    reExtract('detail');
    reExtract('offHour');
  }

  function clearSlot(slot) {
    state.files[slot] = null;
    state.mappings[slot] = null;
    state.extracted[slot] = null;
    const inp = $(`input-${slot}`);
    if (inp) inp.value = '';
    recomputeAndRender();
  }

  function clearAllData(silent) {
    state.isDemo = false;
    state.isLiveMetabase = false;
    state.files = { partner: null, detail: null, offHour: null };
    state.mappings = { partner: null, detail: null, offHour: null };
    state.extracted = { partner: null, detail: null, offHour: null };
    state.selectedDateIso = '';
    state.viewingSavedIso = null;
    state.overrideEnabled = false;
    $('overrideToggle').checked = false;
    $('overrideBody').classList.add('hidden');
    $('overrideStatusLabel').textContent = 'Using Excel File 1';
    state.overrideHubs = REQUIRED_HUBS.map((hub) => ({ hub, active: 0, onLeave: 0 }));
    if ($('bulkFileInput')) $('bulkFileInput').value = '';
    ['partner', 'detail', 'offHour'].forEach((k) => { if ($(`input-${k}`)) $(`input-${k}`).value = ''; });
    clearScreenshot();
    renderOverrideInputs();
    recomputeAndRender();
    if (!silent) showToast('Cleared current session (saved Date History kept).');
  }

  /* ---------------- SWITCH DATE (LIVE FILTER OR SAVED SNAPSHOT) ---------------- */
  function selectDate(iso) {
    if (!iso) return;
    if (iso === '__ALL__') {
      state.selectedDateIso = '__ALL__';
      state.viewingSavedIso = null;
      reExtractAll();
      recomputeAndRender();
      showToast('Showing combined data across all dates.');
      return;
    }

    const liveDates = getLiveAvailableDates();
    const hasLiveData = state.files.partner || state.files.detail || state.files.offHour;

    if (hasLiveData && liveDates.includes(iso)) {
      state.selectedDateIso = iso;
      state.viewingSavedIso = null;
      reExtractAll();
      recomputeAndRender();
      showToast(`Fetched live data for ${P.isoToDisplay(iso)}!`);
    } else if (state.history[iso]) {
      state.selectedDateIso = iso;
      state.viewingSavedIso = iso;
      recomputeAndRender();
      showToast(`Loaded saved report for ${P.isoToDisplay(iso)}.`);
    } else if (hasLiveData) {
      // Calendar pick for a date not in live list: still filter live files (will honestly show 0 matched rows / warnings!)
      state.selectedDateIso = iso;
      state.viewingSavedIso = null;
      reExtractAll();
      recomputeAndRender();
      showToast(`No saved snapshot for ${P.isoToDisplay(iso)} — checked live Excel files.`);
    } else {
      state.selectedDateIso = iso;
      state.viewingSavedIso = null;
      recomputeAndRender();
      showToast(`No data found for ${P.isoToDisplay(iso)}. Upload Excel files for this date.`);
    }
  }

  /* ---------------- DEMO DATA (3 REAL DATES: 25, 26, 27 DEC 2026) ---------------- */
  function loadDemoData() {
    const { partnerWb, detailWb, offHourWb } = S.buildDemoParsedState();
    state.isDemo = true;
    state.isLiveMetabase = false;
    state.viewingSavedIso = null;
    state.selectedDateIso = S.DEMO_DATE_ISO;
    state.overrideEnabled = false;
    $('overrideToggle').checked = false;
    $('overrideBody').classList.add('hidden');
    $('overrideStatusLabel').textContent = 'Using Excel File 1';
    state.files = { partner: partnerWb, detail: detailWb, offHour: offHourWb };
    state.mappings = { partner: null, detail: null, offHour: null };
    reExtractAll();
    recomputeAndRender();
    showToast('Loaded 3-day demo (25–27 Dec 2026). Pick any date from the top dropdown!');
  }

  /* ---------------- BUILD DATE-WISE SUMMARY FOR ALL AVAILABLE DATES ---------------- */
  function buildDateSummaryRows() {
    const liveDates = getLiveAvailableDates();
    const map = new Map();

    // 1. Saved history reports
    Object.values(state.history).forEach((entry) => {
      const r = entry.report;
      map.set(entry.iso, {
        iso: entry.iso,
        label: entry.label || P.isoToDisplay(entry.iso),
        source: 'Saved',
        activePartners: r.totalActivePartners,
        totalWorkingTimeN: r.totalWorkingTimeN,
        availableWorkingTime: r.available.availableWorkingTime,
        receivedCount: r.bookings.received.count,
        rescheduledCount: r.bookings.rescheduled.total.count,
        cancelledCount: r.bookings.cancelled.total.count,
        completedCount: r.bookings.completed.count,
        completedTime: r.bookings.completed.time,
        occupancy: r.occupancy,
        isReconciled: r.bookings.isReconciled
      });
    });

    // 2. Live multi-date Excel dates (override saved if same date)
    if (state.files.partner || state.files.detail || state.files.offHour) {
      liveDates.forEach((iso) => {
        const p = state.files.partner ? P.extractPartnerData(state.files.partner, state.mappings.partner, iso) : null;
        const d = state.files.detail ? P.extractDetailData(state.files.detail, state.mappings.detail, iso) : null;
        const o = state.files.offHour ? P.extractOffHourData(state.files.offHour, state.mappings.offHour, iso) : null;

        const hubRows = state.overrideEnabled
          ? state.overrideHubs.map((h) => ({ hub: h.hub, active: h.active, onLeave: h.onLeave, total: h.active + h.onLeave }))
          : (p?.hubRows || []);

        const r = calculateReport({
          reportDate: P.isoToDisplay(iso),
          reportDateSource: 'Live Excel',
          partnerSource: state.overrideEnabled ? 'screenshot' : 'excel',
          hubRows,
          excelHubRows: p?.hubRows || [],
          onlineRows: d?.onlineRows || [],
          onlineRowLabels: d?.onlineRowLabels || [],
          detailOffHoursTotal: d?.detailOffHoursTotal ?? 0,
          offHourLogicTotal: o?.offHourLogicTotal ?? 0,
          bookings: d?.bookings,
          warnings: [],
          fileStatus: {
            partnerLoaded: !!state.files.partner,
            detailLoaded: !!state.files.detail,
            offHourLoaded: !!state.files.offHour
          }
        });

        map.set(iso, {
          iso,
          label: P.isoToDisplay(iso),
          source: state.isDemo ? 'Demo' : 'Live',
          activePartners: r.totalActivePartners,
          totalWorkingTimeN: r.totalWorkingTimeN,
          availableWorkingTime: r.available.availableWorkingTime,
          receivedCount: r.bookings.received.count,
          rescheduledCount: r.bookings.rescheduled.total.count,
          cancelledCount: r.bookings.cancelled.total.count,
          completedCount: r.bookings.completed.count,
          completedTime: r.bookings.completed.time,
          occupancy: r.occupancy,
          isReconciled: r.bookings.isReconciled
        });
      });
    }

    return Array.from(map.values()).sort((a, b) => b.iso.localeCompare(a.iso)); // newest first
  }

  /* ---------------- SCREENSHOT OVERRIDE ---------------- */
  function renderOverrideInputs() {
    const tbody = $('overrideInputsBody');
    if (!tbody) return;
    tbody.innerHTML = state.overrideHubs.map((h, i) => `
      <tr>
        <td><strong>${esc(h.hub)}</strong></td>
        <td class="num"><input type="number" min="0" step="1" class="num-input" data-ov-idx="${i}" data-ov-field="active" value="${h.active}" /></td>
        <td class="num"><input type="number" min="0" step="1" class="num-input" data-ov-idx="${i}" data-ov-field="onLeave" value="${h.onLeave}" /></td>
        <td class="num"><strong>${fmtInt(h.active + h.onLeave)}</strong></td>
      </tr>
    `).join('') + `
      <tr class="row-total">
        <td>Total</td>
        <td class="num">${fmtInt(state.overrideHubs.reduce((s, r) => s + r.active, 0))}</td>
        <td class="num">${fmtInt(state.overrideHubs.reduce((s, r) => s + r.onLeave, 0))}</td>
        <td class="num">${fmtInt(state.overrideHubs.reduce((s, r) => s + r.active + r.onLeave, 0))}</td>
      </tr>
    `;

    tbody.querySelectorAll('.num-input').forEach((inp) => {
      inp.addEventListener('input', () => {
        const idx = Number(inp.dataset.ovIdx);
        const field = inp.dataset.ovField;
        state.overrideHubs[idx][field] = Math.max(0, parseInt(inp.value, 10) || 0);
        const row = inp.closest('tr');
        row.querySelectorAll('td')[3].innerHTML = `<strong>${fmtInt(state.overrideHubs[idx].active + state.overrideHubs[idx].onLeave)}</strong>`;
        const footCells = tbody.querySelectorAll('tr.row-total td');
        footCells[1].textContent = fmtInt(state.overrideHubs.reduce((s, r) => s + r.active, 0));
        footCells[2].textContent = fmtInt(state.overrideHubs.reduce((s, r) => s + r.onLeave, 0));
        footCells[3].textContent = fmtInt(state.overrideHubs.reduce((s, r) => s + r.active + r.onLeave, 0));
        if (state.overrideEnabled) recomputeAndRender();
      });
    });
  }

  function handleScreenshotFile(file) {
    if (!file || !file.type.startsWith('image/')) return;
    if (state.screenshotUrl) URL.revokeObjectURL(state.screenshotUrl);
    state.screenshotUrl = URL.createObjectURL(file);
    $('screenshotPreview').src = state.screenshotUrl;
    $('screenshotEmpty').classList.add('hidden');
    $('screenshotPreviewWrap').classList.remove('hidden');
    if (!state.overrideEnabled) {
      seedOverrideFromExcel();
      state.overrideEnabled = true;
      $('overrideToggle').checked = true;
      $('overrideBody').classList.remove('hidden');
      $('overrideStatusLabel').textContent = 'Using Screenshot Override';
      recomputeAndRender();
    }
    showToast('Screenshot attached. Confirm active partner counts in the table.');
  }

  function clearScreenshot() {
    if (state.screenshotUrl) {
      URL.revokeObjectURL(state.screenshotUrl);
      state.screenshotUrl = null;
    }
    $('screenshotPreview').src = '';
    $('screenshotEmpty').classList.remove('hidden');
    $('screenshotPreviewWrap').classList.add('hidden');
    if ($('screenshotInput')) $('screenshotInput').value = '';
  }

  function seedOverrideFromExcel() {
    const excel = state.extracted.partner?.hubRows || [];
    if (!excel.length) return;
    const isAllZero = state.overrideHubs.every((h) => h.active === 0 && h.onLeave === 0);
    if (!isAllZero) return;
    state.overrideHubs = REQUIRED_HUBS.map((hub) => {
      const m = excel.find((r) => r.hub === hub);
      return { hub, active: m ? Math.round(m.active) : 0, onLeave: m ? Math.round(m.onLeave) : 0 };
    });
    renderOverrideInputs();
  }

  /* ---------------- RESOLVE REPORT DATE ---------------- */
  function resolveReportingDate() {
    if (state.viewingSavedIso && state.history[state.viewingSavedIso]) {
      return { date: state.history[state.viewingSavedIso].label, iso: state.viewingSavedIso, source: 'Saved Date History' };
    }
    if (state.selectedDateIso === '__ALL__') {
      const liveDates = getLiveAvailableDates();
      return {
        date: liveDates.length ? `All Dates (${liveDates.length} days)` : 'All Dates',
        iso: '__ALL__',
        source: 'Combined across all dates in uploaded files'
      };
    }
    if (state.selectedDateIso && /^\d{4}-\d{2}-\d{2}$/.test(state.selectedDateIso)) {
      return {
        date: P.isoToDisplay(state.selectedDateIso),
        iso: state.selectedDateIso,
        source: state.isDemo ? 'Demo multi-date Excel filter' : 'Date filter applied to Excel files'
      };
    }
    const candidates = [
      state.extracted.detail?.dateInfo,
      state.extracted.partner?.dateInfo,
      state.extracted.offHour?.dateInfo
    ].filter(Boolean);
    if (!candidates.length) return { date: '', iso: '', source: 'Not detected — select or upload files' };
    return candidates[0];
  }

  /* ---------------- COMPUTE & RENDER ALL ---------------- */
  function recomputeAndRender() {
    const dateInfo = resolveReportingDate();
    let report;

    if (state.viewingSavedIso && state.history[state.viewingSavedIso]) {
      report = state.history[state.viewingSavedIso].report;
    } else {
      const pExt = state.extracted.partner;
      const dExt = state.extracted.detail;
      const oExt = state.extracted.offHour;

      const warnings = [
        ...(pExt?.warnings || []),
        ...(dExt?.warnings || []),
        ...(oExt?.warnings || [])
      ];

      // Honest check: if filtering by a specific date, note any loaded file that lacks a Date column
      const isSpecificFilter = Boolean(state.selectedDateIso && state.selectedDateIso !== '__ALL__');
      const dateFilterChecks = [];
      if (isSpecificFilter) {
        if (state.files.partner && !state.overrideEnabled) {
          const fi = pExt?.dateFilterInfo;
          dateFilterChecks.push(fi?.hasDateCol ? `Partner Count: ${fi.matchedRows}/${fi.totalRows} rows` : 'Partner Count: no Date col (all rows used)');
          if (!fi?.hasDateCol) {
            warnings.push({
              level: 'info',
              title: 'File 1 has no Date column',
              detail: `Cannot filter File 1 by ${P.isoToDisplay(state.selectedDateIso)} — using all rows in File 1. If it contains a Date column under another name, map it in Data Inspector.`
            });
          }
        }
        if (state.files.detail) {
          const fi = dExt?.dateFilterInfo;
          dateFilterChecks.push(fi?.onlineHasDateCol ? `Online Time: ${fi.onlineMatchedRows}/${fi.onlineTotalRows}` : 'Online Time: no Date col');
          dateFilterChecks.push(fi?.bookingHasDateCol ? `Bookings: ${fi.bookingMatchedRows}/${fi.bookingTotalRows}` : 'Bookings: no Date col');
          if (!fi?.onlineHasDateCol || !fi?.bookingHasDateCol) {
            warnings.push({
              level: 'info',
              title: 'File 2 sheet missing Date column',
              detail: `Online Time Date col: ${fi?.onlineHasDateCol ? 'Found' : 'Missing'} | Bookings Date col: ${fi?.bookingHasDateCol ? 'Found' : 'Missing'}. Map in Data Inspector if present.`
            });
          }
        }
        if (state.files.offHour) {
          const fi = oExt?.dateFilterInfo;
          dateFilterChecks.push(fi?.hasDateCol ? `Off Hour Logic: ${fi.matchedRows}/${fi.totalRows}` : 'Off Hour Logic: no Date col');
          if (!fi?.hasDateCol) {
            warnings.push({
              level: 'info',
              title: 'File 3 has no Date column',
              detail: `Cannot filter File 3 by ${P.isoToDisplay(state.selectedDateIso)} — using all rows in File 3.`
            });
          }
        }
      }

      const useOverride = state.overrideEnabled;
      const hubRows = useOverride
        ? state.overrideHubs.map((h) => ({ hub: h.hub, active: h.active, onLeave: h.onLeave, total: h.active + h.onLeave }))
        : (pExt?.hubRows || []);

      report = calculateReport({
        reportDate: dateInfo.date,
        reportDateSource: dateInfo.source,
        partnerSource: useOverride ? 'screenshot' : 'excel',
        hubRows,
        excelHubRows: pExt?.hubRows || [],
        onlineRows: dExt?.onlineRows || [],
        onlineRowLabels: dExt?.onlineRowLabels || [],
        detailOffHoursTotal: dExt?.detailOffHoursTotal ?? 0,
        offHourLogicTotal: oExt?.offHourLogicTotal ?? 0,
        bookings: dExt?.bookings,
        warnings,
        fileStatus: {
          partnerLoaded: !!state.files.partner,
          detailLoaded: !!state.files.detail,
          offHourLoaded: !!state.files.offHour
        }
      });

      // Add dedicated Date-wise Filtering Audit check
      if (isSpecificFilter && (state.files.partner || state.files.detail || state.files.offHour)) {
        const allFiltered = [
          (!state.files.partner || state.overrideEnabled || pExt?.dateFilterInfo?.hasDateCol),
          (!state.files.detail || (dExt?.dateFilterInfo?.onlineHasDateCol && dExt?.dateFilterInfo?.bookingHasDateCol)),
          (!state.files.offHour || oExt?.dateFilterInfo?.hasDateCol)
        ].every(Boolean);
        report.checks.splice(2, 0, {
          name: `Date-wise Filtering (${P.isoToDisplay(state.selectedDateIso)})`,
          status: allFiltered ? 'pass' : 'warn',
          detail: dateFilterChecks.join(' | ') || 'No date-column rows filtered.'
        });
      }

      // Auto-archive live (non-demo!) complete single-date reports into local Date History
      if (!state.isDemo && report.isComplete && dateInfo.iso && dateInfo.iso !== '__ALL__' && /^\d{4}-\d{2}-\d{2}$/.test(dateInfo.iso)) {
        saveSnapshotForDate(dateInfo.iso, report, true);
      }
    }

    state.report = report;
    state.report.isLiveMetabase = state.isLiveMetabase;

    const summaryRows = buildDateSummaryRows();
    renderHeaderAndSidebar(report, dateInfo, summaryRows);
    renderUploadCards();
    renderKPIsAndCharts(report);
    renderFullReport(report);
    renderHistory(summaryRows);
    renderInspector();
    renderAudit(report);
  }

  function renderDateSelector(summaryRows) {
    const sel = $('dateFilterSelect');
    const cal = $('dateCalendarInput');
    const pill = $('dateFilterBadge');
    const saveBtn = $('btnSaveSnapshot');

    const liveDates = getLiveAvailableDates();
    const opts = [];

    if (summaryRows.length > 0) {
      summaryRows.forEach((r) => {
        opts.push(`<option value="${r.iso}">${esc(r.label)} · ${esc(r.source)}${r.occupancy !== null ? ` (${fmtDec2(r.occupancy)}%)` : ''}</option>`);
      });
      if (liveDates.length > 1) {
        opts.push(`<option value="__ALL__">All Live Dates Combined (${liveDates.length} days)</option>`);
      }
    } else {
      opts.push('<option value="">No dates available</option>');
    }

    // Add selected calendar date if not in list
    if (state.selectedDateIso && state.selectedDateIso !== '__ALL__' && !summaryRows.some((r) => r.iso === state.selectedDateIso)) {
      opts.unshift(`<option value="${state.selectedDateIso}">${esc(P.isoToDisplay(state.selectedDateIso))} · Custom</option>`);
    }

    sel.innerHTML = opts.join('');
    sel.value = state.selectedDateIso || (summaryRows[0]?.iso || '');
    cal.value = (state.selectedDateIso && state.selectedDateIso !== '__ALL__' && /^\d{4}-\d{2}-\d{2}$/.test(state.selectedDateIso))
      ? state.selectedDateIso
      : '';

    // Filter status pill
    if (state.viewingSavedIso) {
      pill.className = 'date-filter-pill saved';
      pill.textContent = 'Saved Snapshot';
      pill.classList.remove('hidden');
    } else if (state.selectedDateIso && state.selectedDateIso !== '__ALL__' && (state.files.partner || state.files.detail || state.files.offHour)) {
      const counts = [
        state.files.partner ? (state.extracted.partner?.dateFilterInfo?.hasDateCol ? 1 : 0) : null,
        state.files.detail ? (state.extracted.detail?.dateFilterInfo?.bookingHasDateCol && state.extracted.detail?.dateFilterInfo?.onlineHasDateCol ? 1 : 0) : null,
        state.files.offHour ? (state.extracted.offHour?.dateFilterInfo?.hasDateCol ? 1 : 0) : null
      ].filter((v) => v !== null);
      const okCount = counts.reduce((a, b) => a + b, 0);
      pill.className = okCount === counts.length ? 'date-filter-pill' : 'date-filter-pill warn';
      pill.textContent = `Filtered ${okCount}/${counts.length} file(s)`;
      pill.classList.remove('hidden');
    } else {
      pill.classList.add('hidden');
    }

    // Show manual Save Date button if live complete report & single date
    const canSave = !state.viewingSavedIso && !state.isDemo && state.report?.isComplete && state.selectedDateIso && state.selectedDateIso !== '__ALL__';
    saveBtn.classList.toggle('hidden', !canSave);
  }

  function renderHeaderAndSidebar(report, dateInfo, summaryRows) {
    $('demoBanner').classList.toggle('hidden', !state.isDemo);
    renderDateSelector(summaryRows);

    $('reportDateSource').textContent = (state.files.partner || state.files.detail || state.files.offHour || state.viewingSavedIso)
      ? dateInfo.source
      : 'No files loaded';

    // Sidebar upload checklist
    const s1 = $('sideStatusPartner');
    s1.className = 'status-row ' + (report.partnerSource === 'screenshot' ? 'override' : (report.fileStatus.partnerLoaded ? 'ok' : ''));
    s1.querySelector('span').textContent = report.partnerSource === 'screenshot' ? '1. Partner (Screenshot)' : '1. Partner Count';

    $('sideStatusDetail').className = 'status-row ' + (report.fileStatus.detailLoaded ? 'ok' : '');
    $('sideStatusOffHour').className = 'status-row ' + (report.fileStatus.offHourLoaded ? 'ok' : '');

    // History badge
    const hBadge = $('historyBadge');
    if (summaryRows.length > 0) {
      hBadge.textContent = summaryRows.length;
      hBadge.classList.remove('hidden');
    } else {
      hBadge.classList.add('hidden');
    }

    // Audit badge for errors/warnings
    const issueCount = report.warnings.filter((w) => w.level === 'error' || w.level === 'warn').length;
    const badge = $('auditBadge');
    if (issueCount > 0) {
      badge.textContent = issueCount;
      badge.classList.remove('hidden');
    } else {
      badge.classList.add('hidden');
    }
  }

  function renderUploadCards() {
    const pExt = state.extracted.partner;
    const dExt = state.extracted.detail;
    const oExt = state.extracted.offHour;

    const filterTag = (fi) => (fi?.filtered ? ` [${fi.matchedRows}/${fi.totalRows} rows for date]` : '');

    const configs = [
      {
        slot: 'partner',
        loaded: !!state.files.partner,
        override: state.overrideEnabled,
        info: state.files.partner
          ? `${state.files.partner.fileName}${filterTag(pExt?.dateFilterInfo)} · ${fmtInt(pExt?.hubRows?.reduce((s, h) => s + h.active, 0) || 0)} active`
          : 'No file uploaded yet'
      },
      {
        slot: 'detail',
        loaded: !!state.files.detail,
        override: false,
        info: state.files.detail
          ? `${state.files.detail.fileName} · ${fmtInt(dExt?.onlineRows?.length || 0)} online · ${fmtInt(state.report?.bookings?.received?.count || 0)} bookings${dExt?.dateFilterInfo?.bookingFiltered ? ' [filtered]' : ''}`
          : 'No file uploaded yet'
      },
      {
        slot: 'offHour',
        loaded: !!state.files.offHour,
        override: false,
        info: state.files.offHour
          ? `${state.files.offHour.fileName}${filterTag(oExt?.dateFilterInfo)} · SUM = ${fmtMin(oExt?.offHourLogicTotal || 0)} min`
          : 'No file uploaded yet'
      }
    ];

    configs.forEach((c) => {
      const card = $(`slot-${c.slot}`);
      const badge = $(`badge-${c.slot}`);
      const info = $(`info-${c.slot}`);
      const clearBtn = $(`clear-${c.slot}`);

      card.classList.toggle('loaded', c.loaded || c.override);
      if (c.override) {
        badge.className = 'slot-badge override';
        badge.textContent = 'Screenshot';
      } else if (c.loaded) {
        badge.className = 'slot-badge loaded';
        badge.textContent = 'Loaded ✓';
      } else {
        badge.className = 'slot-badge';
        badge.textContent = 'Missing';
      }
      info.textContent = c.override ? 'Override active (Excel ignored for totals)' : c.info;
      clearBtn.classList.toggle('hidden', !c.loaded);
    });
  }

  function renderKPIsAndCharts(report) {
    const anyPartner = report.fileStatus.partnerLoaded;
    const anyDetail = report.fileStatus.detailLoaded;
    const all3 = report.isComplete;

    $('kpiActive').textContent = anyPartner ? fmtInt(report.totalActivePartners) : '—';
    $('kpiActiveSub').textContent = report.partnerSource === 'screenshot'
      ? 'Screenshot override · 5 hubs'
      : (anyPartner ? `${fmtInt(report.totalOnLeave)} on leave · 5 hubs` : '5 hubs combined');

    $('kpiTotalTime').textContent = anyPartner ? `${fmtInt(report.totalWorkingTimeN)} min` : '—';

    $('kpiAvailable').textContent = all3 ? `${fmtMin(report.available.availableWorkingTime)} min` : '—';
    $('kpiAvailableSub').textContent = all3
      ? `Sub ${fmtMin(report.available.subtotal)} − OH ${fmtMin(report.available.offHoursDifference)}`
      : 'Capped + Missing − Off Hrs';

    $('kpiReceived').textContent = anyDetail ? fmtInt(report.bookings.received.count) : '—';
    $('kpiReceivedSub').textContent = !anyDetail
      ? 'Reconciliation pending'
      : (report.bookings.isReconciled ? '✓ Reconciled' : `⚠ Diff: ${report.bookings.reconciliationDiff}`);

    $('kpiCompleted').textContent = anyDetail ? `${fmtMin(report.bookings.completed.time)} min` : '—';
    $('kpiCompletedSub').textContent = anyDetail ? `${fmtInt(report.bookings.completed.count)} bookings completed` : 'Bookings completed';

    $('kpiOccupancy').textContent = report.occupancy !== null ? `${fmtDec2(report.occupancy)}%` : '—';

    const serious = report.warnings.filter((w) => w.level === 'error' || w.level === 'warn');
    const strip = $('overviewAlertStrip');
    if (serious.length > 0) {
      strip.classList.remove('hidden');
      strip.innerHTML = serious.slice(0, 4).map((w) => `
        <div class="alert-item ${w.level}">
          <div><strong>${w.level === 'error' ? '⛔' : '⚠️'} ${esc(w.title)}</strong> — ${esc(w.detail)}</div>
          <button class="btn btn-xs btn-ghost" data-jump-audit="1">View Audit</button>
        </div>
      `).join('');
      strip.querySelectorAll('[data-jump-audit]').forEach((b) => {
        b.addEventListener('click', () => switchView('audit'));
      });
    } else {
      strip.classList.add('hidden');
      strip.innerHTML = '';
    }

    C.renderOccupancyGauge($('chartGauge'), report.occupancy, report.bookings.completed.time, report.available.availableWorkingTime);
    C.renderWaterfallChart($('chartWaterfall'), all3 ? report.available : null);
    C.renderHubPartnerChart($('chartHubs'), report.hubs);
    C.renderBookingChart($('chartBookings'), anyDetail ? report.bookings : null);

    $('hubChartChip').textContent = report.partnerSource === 'screenshot' ? 'Screenshot Override' : 'Excel Partner Count';
    $('bookingChartChip').textContent = anyDetail ? `${fmtInt(report.bookings.received.count)} Total Bookings` : 'Count & Minutes';
  }

  /* ---------------- DATE HISTORY & TRENDS VIEW ---------------- */
  function renderHistory(summaryRows) {
    C.renderDateTrendChart($('chartDateTrend'), summaryRows);
    $('trendChip').textContent = summaryRows.length ? `${summaryRows.length} Date(s)` : 'No Dates';

    const wrap = $('historyTableWrap');
    if (!summaryRows.length) {
      wrap.innerHTML = '<div class="empty-chart" style="border:none">Upload multi-date Excel files (or complete daily uploads) to populate Date History & Trends. Try clicking <strong>Load Demo</strong> to preview 3 consecutive dates!</div>';
      return;
    }

    wrap.innerHTML = `
      <table class="data-table compact">
        <thead>
          <tr>
            <th>Date</th>
            <th>Source</th>
            <th class="num">Active Partners</th>
            <th class="num">Total Time (Min)</th>
            <th class="num">Available Time (Min)</th>
            <th class="num">Received</th>
            <th class="num">Resched.</th>
            <th class="num">Cancelled</th>
            <th class="num">Completed</th>
            <th class="num">Occupancy</th>
            <th class="num">Action</th>
          </tr>
        </thead>
        <tbody>
          ${summaryRows.map((r) => `
            <tr class="history-row ${state.selectedDateIso === r.iso ? 'active-date' : ''}" data-pick-date="${r.iso}">
              <td><strong>${esc(r.label)}</strong></td>
              <td><span class="src-tag ${r.source.toLowerCase()}">${esc(r.source)}</span></td>
              <td class="num">${fmtInt(r.activePartners)}</td>
              <td class="num">${fmtInt(r.totalWorkingTimeN)}</td>
              <td class="num">${fmtMin(r.availableWorkingTime)}</td>
              <td class="num">${fmtInt(r.receivedCount)}</td>
              <td class="num">${fmtInt(r.rescheduledCount)}</td>
              <td class="num">${fmtInt(r.cancelledCount)}</td>
              <td class="num">${fmtInt(r.completedCount)}</td>
              <td class="num"><strong>${r.occupancy !== null ? fmtDec2(r.occupancy) + '%' : '—'}</strong></td>
              <td class="num">
                <button class="btn btn-xs btn-outline" data-view-date="${r.iso}">View Report</button>
                ${state.history[r.iso] ? `<button class="btn btn-xs btn-ghost" data-del-date="${r.iso}" title="Delete saved snapshot">✕</button>` : ''}
              </td>
            </tr>
          `).join('')}
        </tbody>
      </table>
    `;

    wrap.querySelectorAll('[data-pick-date]').forEach((row) => {
      row.addEventListener('click', (e) => {
        if (e.target.closest('[data-del-date]')) return;
        const iso = row.dataset.pickDate;
        selectDate(iso);
        if (e.target.closest('[data-view-date]')) switchView('report');
      });
    });

    wrap.querySelectorAll('[data-del-date]').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        const iso = btn.dataset.delDate;
        delete state.history[iso];
        persistHistory();
        if (state.viewingSavedIso === iso) state.viewingSavedIso = null;
        recomputeAndRender();
        showToast(`Deleted saved snapshot for ${P.isoToDisplay(iso)}.`);
      });
    });
  }

  /* ---------------- EXACT 6-SECTION DAILY REPORT ---------------- */
  function renderFullReport(report) {
    const emptyEl = $('reportEmptyState');
    const contentEl = $('reportContent');

    if (!report.fileStatus.partnerLoaded && !report.fileStatus.detailLoaded && !report.fileStatus.offHourLoaded) {
      emptyEl.classList.remove('hidden');
      contentEl.classList.add('hidden');
      return;
    }

    emptyEl.classList.add('hidden');
    contentEl.classList.remove('hidden');

    const dateLabel = report.reportDate || '[DATE NOT SET]';
    const occText = report.occupancy !== null ? `${fmtDec2(report.occupancy)}%` : 'N/A';
    const av = report.available;
    const bk = report.bookings;

    const hubRowsHtml = report.hubs.map((h) => `
      <tr>
        <td>${esc(h.hub)}</td>
        <td class="num">${fmtInt(h.active)}</td>
        <td class="num">${fmtInt(h.onLeave)}</td>
        <td class="num">${fmtInt(h.total)}</td>
      </tr>
    `).join('');

    const styleClass = (st) => {
      if (st === 'highlight') return 'row-highlight';
      if (st === 'highlight-accent') return 'row-accent';
      if (st === 'group-amber') return 'row-amber';
      if (st === 'group-rose') return 'row-rose';
      if (st === 'group-emerald') return 'row-emerald';
      if (st === 'group') return 'row-highlight';
      if (st === 'sub') return 'row-sub';
      return '';
    };

    const reportRowsHtml = report.hubReportRows.map((r) => `
      <tr class="${styleClass(r.style)}">
        <td>${esc(r.label)}</td>
        <td class="num">${fmtMin(r.time)}</td>
        <td class="num">${r.bookings === null ? '' : fmtInt(r.bookings)}</td>
        <td class="num">${r.avg === null ? '' : fmtDec2(r.avg)}</td>
      </tr>
    `).join('');

    contentEl.innerHTML = `
      <div class="rpt-header">
        <h1 class="rpt-title">HUB – ${esc(dateLabel)}</h1>
        <div class="rpt-meta">${report.isLiveMetabase ? 'Calculated automatically using all 3 live Hoora Metabase links and your established calculation methodology.' : 'Calculated using all 3 uploaded Excel files and your established calculation methodology.'}</div>
        <div class="rpt-units">ALL TIME VALUES IN MINUTES</div>
      </div>

      <section class="rpt-section">
        <h2>1. Hub-wise Active Partner Count</h2>
        <table class="data-table">
          <thead>
            <tr>
              <th>Hub</th>
              <th class="num">Active Partners</th>
              <th class="num">On Leave</th>
              <th class="num">Total Partners</th>
            </tr>
          </thead>
          <tbody>
            ${hubRowsHtml}
            <tr class="row-total">
              <td>Total</td>
              <td class="num">${fmtInt(report.totalActivePartners)}</td>
              <td class="num">${fmtInt(report.totalOnLeave)}</td>
              <td class="num">${fmtInt(report.totalPartners)}</td>
            </tr>
          </tbody>
        </table>
        <div class="rpt-note"><strong>Total Active Partners = ${fmtInt(report.totalActivePartners)}</strong>${report.partnerSource === 'screenshot' ? ' (Source: Updated Screenshot Override — Excel File 1 excluded)' : ''}</div>
      </section>

      <section class="rpt-section">
        <h2>2. Complete HUB Report</h2>
        <table class="data-table">
          <thead>
            <tr>
              <th>Particulars</th>
              <th class="num">Time</th>
              <th class="num">Bookings</th>
              <th class="num">Avg Booking Time</th>
            </tr>
          </thead>
          <tbody>
            ${reportRowsHtml}
          </tbody>
        </table>
      </section>

      <section class="rpt-section">
        <h2>3. Occupancy</h2>
        <div class="rpt-occ-box">
          <div class="rpt-occ-num">${esc(occText)}</div>
          <div class="rpt-occ-calc">
            <div>Calculation:</div>
            <div>${fmtMin(bk.completed.time)} ÷ ${fmtMin(av.availableWorkingTime)} × 100 = <strong>${esc(occText)}</strong></div>
          </div>
        </div>
      </section>

      <section class="rpt-section">
        <h2>4. Available Working Time – Full Calculation</h2>
        <table class="data-table">
          <thead>
            <tr>
              <th>Calculation</th>
              <th class="num">Value</th>
            </tr>
          </thead>
          <tbody>
            <tr><td>Total Active Partners</td><td class="num">${fmtInt(av.totalActivePartners)}</td></tr>
            <tr><td>Detail Summary Rows</td><td class="num">${fmtInt(av.detailSummaryRows)}</td></tr>
            <tr><td>Zero Online Time Rows</td><td class="num">${fmtInt(av.zeroOnlineRows)}</td></tr>
            <tr><td>Non-zero Online Time Rows</td><td class="num">${fmtInt(av.nonZeroOnlineRows)}</td></tr>
            <tr><td>Missing Partners</td><td class="num">${fmtInt(av.missingPartners)}</td></tr>
            <tr><td>Missing Partner Time (Missing Partners × 600)</td><td class="num">${fmtMin(av.missingPartnerTime)}</td></tr>
            <tr><td>Capped Online Time</td><td class="num">${fmtMin(av.cappedOnlineTime)}</td></tr>
            <tr class="row-highlight"><td>Subtotal</td><td class="num">${fmtMin(av.subtotal)}</td></tr>
            <tr><td>Off Hour Logic – Off Hours Mins</td><td class="num">${fmtMin(av.offHourLogicTotal)}</td></tr>
            <tr><td>Detail Summary – Total Off Hours Mins</td><td class="num">${fmtMin(av.detailOffHoursTotal)}</td></tr>
            <tr><td>Off Hour Difference</td><td class="num">${fmtMin(av.offHoursDifference)}</td></tr>
            <tr class="row-accent"><td>Total Working Time (Available)</td><td class="num">${fmtMin(av.availableWorkingTime)}</td></tr>
          </tbody>
        </table>
        <div class="rpt-formula-box">
          <div><strong>Calculation formula:</strong></div>
          <div>(Capped Online Time + Missing Partner Time) − (Off Hour Logic Total − Detail Summary Total Off Hours)</div>
          <div>= (${fmtMin(av.cappedOnlineTime)} + ${fmtMin(av.missingPartnerTime)}) − (${fmtMin(av.offHourLogicTotal)} − ${fmtMin(av.detailOffHoursTotal)})</div>
          <div>= ${fmtMin(av.subtotal)} − ${fmtMin(av.offHoursDifference)}</div>
          <div>= <strong>${fmtMin(av.availableWorkingTime)} minutes</strong></div>
        </div>
      </section>

      <section class="rpt-section">
        <h2>5. Booking Verification</h2>
        <table class="data-table">
          <thead>
            <tr>
              <th>Particulars</th>
              <th class="num">Bookings</th>
            </tr>
          </thead>
          <tbody>
            <tr><td>Rescheduled</td><td class="num">${fmtInt(bk.rescheduled.total.count)}</td></tr>
            <tr><td>Cancelled</td><td class="num">${fmtInt(bk.cancelled.total.count)}</td></tr>
            <tr><td>Completed</td><td class="num">${fmtInt(bk.completed.count)}</td></tr>
            <tr class="row-total"><td>Total</td><td class="num">${fmtInt(bk.classifiedTotalCount)}</td></tr>
          </tbody>
        </table>
        <div class="rpt-note">
          Reconciliation: <strong>${bk.rescheduled.total.count} + ${bk.cancelled.total.count} + ${bk.completed.count} = ${bk.classifiedTotalCount}</strong> (Total Received Bookings = <strong>${bk.received.count}</strong>)
        </div>
        <div class="recon-pill ${bk.isReconciled ? 'pass' : 'fail'}">
          ${bk.isReconciled ? '✓ Reconciled — Zero Discrepancy' : `⚠ Mismatch Detected (Diff: ${bk.reconciliationDiff}${bk.unclassified.count ? `, Unclassified: ${bk.unclassified.count}` : ''})`}
        </div>
      </section>

      <section class="rpt-section" style="margin-bottom:0">
        <h2>6. Final Summary</h2>
        <table class="data-table">
          <thead>
            <tr>
              <th>Metric</th>
              <th class="num">Value</th>
            </tr>
          </thead>
          <tbody>
            <tr><td>Active Partners</td><td class="num">${fmtInt(report.totalActivePartners)}</td></tr>
            <tr><td>Total Working Time</td><td class="num">${fmtMin(report.totalWorkingTimeN)} min</td></tr>
            <tr class="row-accent"><td>Available Working Time</td><td class="num">${fmtMin(av.availableWorkingTime)} min</td></tr>
            <tr><td>Received Bookings</td><td class="num">${fmtInt(bk.received.count)}</td></tr>
            <tr><td>Rescheduled</td><td class="num">${fmtInt(bk.rescheduled.total.count)}</td></tr>
            <tr><td>Cancelled</td><td class="num">${fmtInt(bk.cancelled.total.count)}</td></tr>
            <tr><td>Completed</td><td class="num">${fmtInt(bk.completed.count)}</td></tr>
            <tr class="row-emerald"><td>Occupancy</td><td class="num">${esc(occText)}</td></tr>
          </tbody>
        </table>
      </section>
    `;
  }

  /* ---------------- DATA INSPECTOR & LIVE MAPPING ---------------- */
  function renderInspector() {
    const container = $('inspectorContainer');
    const slots = [
      { key: 'partner', title: 'File 1: Detail Summary of Hub – Partner Count' },
      { key: 'detail', title: 'File 2: Detail Summary of Hub – Modified V1' },
      { key: 'offHour', title: 'File 3: Off Hour Logic' }
    ];

    container.innerHTML = slots.map(({ key, title }) => {
      const wb = state.files[key];
      if (!wb) {
        return `
          <div class="card">
            <div class="card-head">
              <div><h3 class="card-title">${esc(title)}</h3><p class="card-sub">No file uploaded yet.</p></div>
              <span class="chip">Missing</span>
            </div>
          </div>`;
      }

      const ext = state.extracted[key];
      const map = ext.mapping;

      if (key === 'partner') {
        const sheet = wb.sheets[map.sheetIdx] || wb.sheets[0];
        return `
          <div class="card">
            <div class="card-head">
              <div>
                <h3 class="card-title">${esc(title)}</h3>
                <p class="card-sub">${esc(wb.fileName)} · ${ext.availableDates.length} date(s) · Skipped total rows: ${ext.skippedRows}</p>
              </div>
              <span class="chip">Active Partners</span>
            </div>
            <div class="mapping-grid">
              ${makeSelect('partner', 'sheetIdx', 'Worksheet', wb.sheets.map((s, i) => ({ v: i, t: `${s.name} (${s.rowCount} rows)` })), map.sheetIdx)}
              ${makeSelect('partner', 'mode', 'Table Layout', [{ v: 'aggregated', t: 'Hub Summary Table' }, { v: 'partner_rows', t: 'Individual Partner Rows' }], map.mode)}
              ${makeColSelect('partner', 'dateCol', 'Date Column (for filtering)', sheet.headers, map.dateCol)}
              ${makeColSelect('partner', 'hubCol', 'Hub / City Column', sheet.headers, map.hubCol)}
              ${map.mode === 'aggregated' ? `
                ${makeColSelect('partner', 'activeCol', 'Active Partners Column', sheet.headers, map.activeCol)}
                ${makeColSelect('partner', 'onLeaveCol', 'On Leave Column', sheet.headers, map.onLeaveCol)}
                ${makeColSelect('partner', 'totalCol', 'Total Partners Column', sheet.headers, map.totalCol)}
              ` : makeColSelect('partner', 'statusCol', 'Partner Status Column', sheet.headers, map.statusCol)}
            </div>
            ${renderPreviewTable(sheet)}
          </div>`;
      }

      if (key === 'detail') {
        const oSheet = wb.sheets[map.onlineSheetIdx] || wb.sheets[0];
        const bSheet = wb.sheets[map.bookingSheetIdx] || wb.sheets[0];
        return `
          <div class="card">
            <div class="card-head">
              <div>
                <h3 class="card-title">${esc(title)}</h3>
                <p class="card-sub">${esc(wb.fileName)} · ${ext.availableDates.length} date(s) · Online rows: ${ext.onlineRows.length} · Off Hrs SUM: ${fmtMin(ext.detailOffHoursTotal)}</p>
              </div>
              <span class="chip">Online Time &amp; Bookings</span>
            </div>
            <div class="mapping-grid">
              ${makeSelect('detail', 'onlineSheetIdx', 'Online Time Worksheet', wb.sheets.map((s, i) => ({ v: i, t: `${s.name} (${s.rowCount} rows)` })), map.onlineSheetIdx)}
              ${makeColSelect('detail', 'onlineDateCol', 'Online Time Date Col', oSheet.headers, map.onlineDateCol)}
              ${makeColSelect('detail', 'onlineTimeCol', 'Online Time (Mins) Col', oSheet.headers, map.onlineTimeCol)}
              ${makeColSelect('detail', 'offHoursCol', 'Total Off Hours Mins Col', oSheet.headers, map.offHoursCol)}
              ${makeSelect('detail', 'bookingSheetIdx', 'Bookings Worksheet', wb.sheets.map((s, i) => ({ v: i, t: `${s.name} (${s.rowCount} rows)` })), map.bookingSheetIdx)}
              ${makeColSelect('detail', 'bookingDateCol', 'Bookings Date Col', bSheet.headers, map.bookingDateCol)}
              ${makeSelect('detail', 'layout', 'Booking Layout', [{ v: 'rows', t: 'Booking-Level Rows' }, { v: 'wide', t: 'Wide Pre-Aggregated Summary' }], map.layout)}
              ${map.layout === 'rows' ? `
                ${makeColSelect('detail', 'statusCol', 'Booking Status Col', bSheet.headers, map.statusCol)}
                ${makeColSelect('detail', 'reasonCol', 'Reason / Side Col', bSheet.headers, map.reasonCol)}
                ${makeColSelect('detail', 'durationCol', 'Booking Time (Mins) Col', bSheet.headers, map.durationCol)}
                ${makeColSelect('detail', 'bookingIdCol', 'Booking ID Col (optional)', bSheet.headers, map.bookingIdCol)}
              ` : ''}
            </div>
            <div style="margin-bottom:8px;font-size:12px;font-weight:700;color:var(--text-soft)">Preview — Online Time Sheet ("${esc(oSheet.name)}")</div>
            ${renderPreviewTable(oSheet)}
            ${map.bookingSheetIdx !== map.onlineSheetIdx ? `
              <div style="margin:14px 0 8px;font-size:12px;font-weight:700;color:var(--text-soft)">Preview — Bookings Sheet ("${esc(bSheet.name)}")</div>
              ${renderPreviewTable(bSheet)}
            ` : ''}
          </div>`;
      }

      const sheet = wb.sheets[map.sheetIdx] || wb.sheets[0];
      return `
        <div class="card">
          <div class="card-head">
            <div>
              <h3 class="card-title">${esc(title)}</h3>
              <p class="card-sub">${esc(wb.fileName)} · ${ext.availableDates.length} date(s) · Rows summed: ${ext.rowCount} · SUM = ${fmtMin(ext.offHourLogicTotal)}</p>
            </div>
            <span class="chip">Off Hours</span>
          </div>
          <div class="mapping-grid">
            ${makeSelect('offHour', 'sheetIdx', 'Worksheet', wb.sheets.map((s, i) => ({ v: i, t: `${s.name} (${s.rowCount} rows)` })), map.sheetIdx)}
            ${makeColSelect('offHour', 'dateCol', 'Date Column (for filtering)', sheet.headers, map.dateCol)}
            ${makeColSelect('offHour', 'offHourCol', 'Off Hours Min Column', sheet.headers, map.offHourCol)}
            ${makeColSelect('offHour', 'labelCol', 'Label / Partner Column', sheet.headers, map.labelCol)}
          </div>
          ${renderPreviewTable(sheet)}
        </div>`;
    }).join('');

    container.querySelectorAll('select[data-map-slot]').forEach((sel) => {
      sel.addEventListener('change', () => {
        const slot = sel.dataset.mapSlot;
        const field = sel.dataset.mapField;
        const current = { ...(state.extracted[slot]?.mapping || {}) };
        const raw = sel.value;
        current[field] = (field === 'mode' || field === 'layout') ? raw : Number(raw);
        if (field === 'sheetIdx') {
          state.mappings[slot] = { sheetIdx: current.sheetIdx };
        } else if (field === 'onlineSheetIdx') {
          delete current.onlineTimeCol;
          delete current.offHoursCol;
          delete current.onlineDateCol;
          delete current.partnerLabelCol;
          state.mappings[slot] = current;
        } else if (field === 'bookingSheetIdx') {
          delete current.statusCol;
          delete current.reasonCol;
          delete current.durationCol;
          delete current.bookingDateCol;
          delete current.bookingIdCol;
          delete current.hubCol;
          state.mappings[slot] = current;
        } else {
          state.mappings[slot] = current;
        }
        reExtract(slot);
        autoSelectLatestLiveDate();
        reExtractAll();
        recomputeAndRender();
        showToast('Column mapping updated — report recalculated.');
      });
    });
  }

  function makeSelect(slot, field, label, options, selected) {
    return `
      <div class="map-field">
        <label>${esc(label)}</label>
        <select data-map-slot="${slot}" data-map-field="${field}">
          ${options.map((o) => `<option value="${esc(o.v)}" ${String(o.v) === String(selected) ? 'selected' : ''}>${esc(o.t)}</option>`).join('')}
        </select>
      </div>`;
  }

  function makeColSelect(slot, field, label, headers, selected) {
    const opts = [{ v: -1, t: '— None / Not Mapped —' }, ...headers.map((h, i) => ({ v: i, t: `${h}` }))];
    return makeSelect(slot, field, label, opts, selected);
  }

  function renderPreviewTable(sheet) {
    const start = sheet.headerRowIndex + 1;
    const rows = sheet.matrix.slice(start, start + 6);
    if (!sheet.headers.length) return '<div class="empty-chart">Sheet appears empty.</div>';
    return `
      <div class="preview-scroll">
        <table class="data-table compact">
          <thead><tr>${sheet.headers.map((h) => `<th>${esc(h)}</th>`).join('')}</tr></thead>
          <tbody>
            ${rows.map((r) => `<tr>${sheet.headers.map((_, i) => `<td>${esc(r[i] ?? '')}</td>`).join('')}</tr>`).join('')}
          </tbody>
        </table>
      </div>
      <div class="rpt-note">Showing first ${rows.length} of ${fmtInt(sheet.rowCount)} data row(s) (header detected at row ${sheet.headerRowIndex + 1}).</div>
    `;
  }

  /* ---------------- VALIDATION & AUDIT VIEW ---------------- */
  function renderAudit(report) {
    const av = report.available;
    const bk = report.bookings;

    const checksHtml = report.checks.map((c) => `
      <div class="check-row">
        <span class="check-badge ${c.status}">${c.status}</span>
        <div>
          <div class="check-name">${esc(c.name)}</div>
          <div class="check-detail">${esc(c.detail)}</div>
        </div>
      </div>
    `).join('');

    const warningsHtml = report.warnings.length ? `
      <div class="card">
        <div class="card-head">
          <h3 class="card-title">Warnings, Conflicts &amp; Notes (${report.warnings.length})</h3>
        </div>
        <div class="alert-strip" style="margin-bottom:0">
          ${report.warnings.map((w) => `
            <div class="alert-item ${w.level}">
              <div><strong>${w.level === 'error' ? '⛔' : w.level === 'warn' ? '⚠️' : 'ℹ️'} ${esc(w.title)}</strong><br/><span>${esc(w.detail)}</span></div>
            </div>
          `).join('')}
        </div>
      </div>` : '';

    const cappedHtml = av.cappedSamples.length ? `
      <div class="card">
        <div class="card-head">
          <div>
            <h3 class="card-title">600-Minute Cap Adjustments (${av.cappedRowCount} row(s))</h3>
            <p class="card-sub">Every individual row exceeding 600 minutes is capped at 600 before summing.</p>
          </div>
          <span class="chip">Trimmed: ${fmtMin(av.uncappedOnlineTime - av.cappedOnlineTime)} min</span>
        </div>
        <table class="data-table compact">
          <thead><tr><th>Partner / Row</th><th class="num">Raw Online (Min)</th><th class="num">Capped (Min)</th><th class="num">Trimmed (Min)</th></tr></thead>
          <tbody>
            ${av.cappedSamples.map((s) => `
              <tr>
                <td>${esc(s.label)}</td>
                <td class="num">${fmtMin(s.raw)}</td>
                <td class="num">${fmtMin(s.capped)}</td>
                <td class="num">${fmtMin(s.trimmed)}</td>
              </tr>
            `).join('')}
          </tbody>
        </table>
      </div>` : '';

    const unclassHtml = bk.unclassified.samples.length ? `
      <div class="card">
        <div class="card-head">
          <div>
            <h3 class="card-title">Unclassified Booking Rows (${bk.unclassified.count})</h3>
            <p class="card-sub">These rows were NOT forced into another category. Check status/reason spelling in File 2.</p>
          </div>
        </div>
        <table class="data-table compact">
          <thead><tr><th>Excel Row</th><th>Status</th><th>Reason / Side</th><th class="num">Duration (Min)</th></tr></thead>
          <tbody>
            ${bk.unclassified.samples.map((s) => `
              <tr>
                <td>${s.row}</td>
                <td>${esc(s.status)}</td>
                <td>${esc(s.reason)}</td>
                <td class="num">${fmtMin(s.duration)}</td>
              </tr>
            `).join('')}
          </tbody>
        </table>
      </div>` : '';

    $('auditContainer').innerHTML = `
      <div class="card">
        <div class="card-head">
          <div>
            <h3 class="card-title">Independent Formula &amp; Accuracy Audit (${report.checks.length} Checks)</h3>
            <p class="card-sub">Every Hoora rule, date filter, and reconciliation is verified independently before generating the report.</p>
          </div>
        </div>
        <div class="check-list">${checksHtml}</div>
      </div>
      ${warningsHtml}
      ${cappedHtml}
      ${unclassHtml}
    `;
  }

  /* ---------------- EVENT WIRING ---------------- */
  function bindEvents() {
    document.querySelectorAll('.nav-item').forEach((btn) => {
      btn.addEventListener('click', () => switchView(btn.dataset.view));
    });
    $('menuBtn').addEventListener('click', () => $('sidebar').classList.add('open'));
    $('sidebarClose').addEventListener('click', () => $('sidebar').classList.remove('open'));
    $('goUploadBtn').addEventListener('click', () => switchView('overview'));

    // Metabase live fetch controls
    $('btnFetchMetabase').addEventListener('click', () => fetchLiveMetabase(true));
    $('mbDateRange').addEventListener('change', () => {
      if (state.proxyAvailable) fetchLiveMetabase(true);
    });

    // Date controls
    $('dateFilterSelect').addEventListener('change', (e) => selectDate(e.target.value));
    $('dateCalendarInput').addEventListener('change', (e) => {
      if (e.target.value) selectDate(e.target.value);
    });
    $('btnSaveSnapshot').addEventListener('click', () => {
      saveSnapshotForDate(state.selectedDateIso, state.report, false);
      recomputeAndRender();
    });

    // History view controls
    $('btnExportAllDates').addEventListener('click', () => {
      const rows = buildDateSummaryRows();
      if (!rows.length) {
        showToast('No date-wise reports available to export.');
        return;
      }
      E.exportAllDatesExcel(rows);
      showToast('Exported Hoora_HUB_Date_Wise_Summary.xlsx!');
    });
    $('btnClearHistory').addEventListener('click', () => {
      state.history = {};
      persistHistory();
      state.viewingSavedIso = null;
      recomputeAndRender();
      showToast('Cleared saved Date History.');
    });

    // Topbar buttons
    $('btnLoadDemo').addEventListener('click', loadDemoData);
    $('btnSamplePack').addEventListener('click', () => {
      S.downloadSampleExcelPack();
      showToast('Downloading 3 multi-date sample .xlsx files (25–27 Dec 2026)...');
    });
    $('btnReset').addEventListener('click', () => clearAllData(false));
    $('demoDismissReset').addEventListener('click', () => clearAllData(false));

    // Bulk drop zone
    const bulkDrop = $('bulkDrop');
    const bulkInput = $('bulkFileInput');
    bulkDrop.addEventListener('click', (e) => {
      if (e.target === bulkInput) return;
      bulkInput.click();
    });
    bulkInput.addEventListener('change', (e) => handleBulkFiles(e.target.files));
    ['dragenter', 'dragover'].forEach((ev) => {
      bulkDrop.addEventListener(ev, (e) => { e.preventDefault(); bulkDrop.classList.add('dragover'); });
    });
    ['dragleave', 'drop'].forEach((ev) => {
      bulkDrop.addEventListener(ev, (e) => { e.preventDefault(); bulkDrop.classList.remove('dragover'); });
    });
    bulkDrop.addEventListener('drop', (e) => handleBulkFiles(e.dataTransfer.files));

    // Individual upload cards
    ['partner', 'detail', 'offHour'].forEach((slot) => {
      const card = $(`slot-${slot}`);
      const inp = $(`input-${slot}`);
      card.querySelector(`[data-browse="${slot}"]`).addEventListener('click', () => inp.click());
      card.querySelector(`[data-clear="${slot}"]`).addEventListener('click', () => clearSlot(slot));
      inp.addEventListener('change', (e) => handleSlotFile(slot, e.target.files[0]));
      ['dragenter', 'dragover'].forEach((ev) => {
        card.addEventListener(ev, (e) => { e.preventDefault(); card.classList.add('dragover'); });
      });
      ['dragleave', 'drop'].forEach((ev) => {
        card.addEventListener(ev, (e) => { e.preventDefault(); card.classList.remove('dragover'); });
      });
      card.addEventListener('drop', (e) => {
        if (e.dataTransfer.files[0]) handleSlotFile(slot, e.dataTransfer.files[0]);
      });
    });

    // Screenshot override
    $('overrideToggle').addEventListener('change', (e) => {
      state.overrideEnabled = e.target.checked;
      $('overrideBody').classList.toggle('hidden', !state.overrideEnabled);
      $('overrideStatusLabel').textContent = state.overrideEnabled ? 'Using Screenshot Override' : 'Using Excel File 1';
      if (state.overrideEnabled) seedOverrideFromExcel();
      recomputeAndRender();
    });
    $('screenshotBrowseBtn').addEventListener('click', () => $('screenshotInput').click());
    $('screenshotInput').addEventListener('change', (e) => handleScreenshotFile(e.target.files[0]));
    $('screenshotClearBtn').addEventListener('click', clearScreenshot);

    window.addEventListener('paste', (e) => {
      if (state.activeView !== 'overview') return;
      const items = e.clipboardData?.items || [];
      for (const item of items) {
        if (item.type.startsWith('image/')) {
          handleScreenshotFile(item.getAsFile());
          break;
        }
      }
    });

    // Report exports
    $('btnCopyMd').addEventListener('click', async () => {
      if (!state.report || (!state.report.fileStatus.partnerLoaded && !state.report.fileStatus.detailLoaded)) {
        showToast('Upload files first before copying.');
        return;
      }
      const md = E.generateMarkdown(state.report);
      try {
        await navigator.clipboard.writeText(md);
        showToast('Copied exact 6-section Markdown report!');
      } catch {
        const ta = document.createElement('textarea');
        ta.value = md;
        document.body.appendChild(ta);
        ta.select();
        document.execCommand('copy');
        ta.remove();
        showToast('Copied exact 6-section Markdown report!');
      }
    });
    $('btnExportExcel').addEventListener('click', () => {
      if (!state.report || (!state.report.fileStatus.partnerLoaded && !state.report.fileStatus.detailLoaded)) {
        showToast('Upload files first before exporting.');
        return;
      }
      E.exportExcel(state.report);
      showToast('Exported Hoora HUB Daily Report (.xlsx)!');
    });
    $('btnPrint').addEventListener('click', () => {
      switchView('report');
      setTimeout(() => window.print(), 120);
    });
  }

  /* ---------------- INIT ---------------- */
  async function init() {
    initTheme();
    loadHistory();
    renderOverrideInputs();
    bindEvents();
    recomputeAndRender();
    const hasProxy = await detectProxy();
    if (hasProxy) {
      fetchLiveMetabase(false);
    }
  }

  document.addEventListener('DOMContentLoaded', init);
})();
