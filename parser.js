/* =====================================================================
   HOORA HUB — INTELLIGENT EXCEL / CSV PARSER & AUTO-CLASSIFIER
   Reads .xlsx, .xls, .csv client-side via SheetJS (vendor/xlsx.full.min.js)
   Dynamically identifies sheets, header rows, columns, and dates.
   ===================================================================== */

(function (global) {
  'use strict';

  const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const MONTH_MAP = {
    jan: 0, january: 0, feb: 1, february: 1, mar: 2, march: 2, apr: 3, april: 3,
    may: 4, jun: 5, june: 5, jul: 6, july: 6, aug: 7, august: 7,
    sep: 8, sept: 8, september: 8, oct: 9, october: 9, nov: 10, november: 10, dec: 11, december: 11
  };

  function norm(s) {
    return String(s ?? '')
      .toLowerCase()
      .replace(/[\r\n\t]+/g, ' ')
      .replace(/[^a-z0-9+&/]+/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
  }

  function normTight(s) {
    return String(s ?? '').toLowerCase().replace(/[^a-z0-9]+/g, '');
  }

  function normalizeHub(raw) {
    const s = norm(raw);
    if (!s) return null;
    if (/^(bengaluru|bangalore|blr|bengaluru hub|bangalore hub|blr hub)/.test(s) || s.includes('bengaluru') || s.includes('bangalore')) return 'Bengaluru';
    if (s.includes('delhi') || s.includes('ncr') || s.includes('gurgaon') || s.includes('gurugram') || s.includes('noida') || s.includes('ghaziabad') || s.includes('faridabad')) return 'Delhi NCR';
    if (s.includes('hyderabad') || s === 'hyd' || s.startsWith('hyd ')) return 'Hyderabad';
    if (s.includes('mumbai') || s.includes('navi mumbai') || s.includes('thane') || s === 'bom') return 'Mumbai';
    if (s.includes('nagpur') || s === 'ngp' || s.startsWith('ngp ')) return 'Nagpur';
    return String(raw).trim();
  }

  function isTotalRowLabel(val) {
    const s = norm(val);
    if (!s) return false;
    return /^(grand total|total|sub total|subtotal|overall|sum|all hubs|all cities|summary total)$/.test(s)
      || /^grand total\b/.test(s)
      || /^total\s*(\(|$|-|:)/.test(s);
  }

  function parseNumber(val, opts) {
    if (val === null || val === undefined || val === '') return { value: 0, valid: false, convertedFromTime: false };
    if (typeof val === 'number') {
      if (!Number.isFinite(val)) return { value: 0, valid: false, convertedFromTime: false };
      // Detect Excel time fraction when caller expects minutes and value looks like hh:mm fraction
      if (opts?.isTimeFormat && val >= 0 && val < 2) {
        return { value: Math.round(val * 1440 * 100) / 100, valid: true, convertedFromTime: true };
      }
      return { value: val, valid: true, convertedFromTime: false };
    }
    const str = String(val).trim();
    if (!str || str === '-' || str === '—' || str.toLowerCase() === 'n/a' || str.toLowerCase() === 'na' || str.toLowerCase() === 'null') {
      return { value: 0, valid: false, convertedFromTime: false };
    }
    // HH:MM or HH:MM:SS format -> convert to minutes!
    const timeMatch = str.match(/^(\d{1,3}):(\d{1,2})(?::(\d{1,2}))?$/);
    if (timeMatch) {
      const h = parseInt(timeMatch[1], 10);
      const m = parseInt(timeMatch[2], 10);
      const sec = timeMatch[3] ? parseInt(timeMatch[3], 10) : 0;
      return { value: Math.round((h * 60 + m + sec / 60) * 100) / 100, valid: true, convertedFromTime: true };
    }
    // Strip commas, units like mins / min / hrs / %
    const isHours = /\b(hr|hrs|hour|hours)\b/i.test(str);
    const cleaned = str.replace(/,/g, '').replace(/\s*(mins?|minutes?|hrs?|hours?|%)\s*$/i, '').trim();
    const num = Number(cleaned);
    if (Number.isFinite(num)) {
      return { value: isHours ? num * 60 : num, valid: true, convertedFromTime: isHours };
    }
    const fallbackMatch = str.match(/-?\d+(\.\d+)?/);
    if (fallbackMatch) {
      const n = Number(fallbackMatch[0]);
      if (Number.isFinite(n)) return { value: n, valid: true, convertedFromTime: false };
    }
    return { value: 0, valid: false, convertedFromTime: false };
  }

  function formatDateDisplay(d) {
    if (!d || !(d instanceof Date) || isNaN(d.getTime())) return '';
    return `${String(d.getDate()).padStart(2, '0')} ${MONTHS[d.getMonth()]} ${d.getFullYear()}`;
  }

  function toIsoDate(d) {
    if (!d || !(d instanceof Date) || isNaN(d.getTime())) return '';
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  }

  function isoToDisplay(iso) {
    if (!iso || !/^\d{4}-\d{2}-\d{2}$/.test(iso)) return iso || '';
    const [y, m, d] = iso.split('-').map(Number);
    return formatDateDisplay(new Date(y, m - 1, d));
  }

  function extractIsoFromText(text) {
    if (!text) return null;
    const s = String(text);

    // YYYY-MM-DD or YYYY_MM_DD or YYYY/MM/DD
    let m = s.match(/(?:^|\D)(20\d{2})[-_/.](1[0-2]|0?[1-9])[-_/.](3[01]|[12]\d|0?[1-9])(?:\D|$)/);
    if (m) {
      const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
      if (!isNaN(d.getTime())) return toIsoDate(d);
    }

    // DD MMM YYYY or DD-MMM-YYYY or DD MMM YY
    m = s.match(/\b(3[01]|[12]\d|0?[1-9])[\s\-_/.,]*(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t|tember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)[\s\-_/.,']*(20\d{2}|\d{2})?\b/i);
    if (m) {
      const day = Number(m[1]);
      const mon = MONTH_MAP[m[2].toLowerCase()];
      let yr = m[3] ? Number(m[3]) : new Date().getFullYear();
      if (yr < 100) yr += 2000;
      if (mon !== undefined && day >= 1 && day <= 31) {
        const d = new Date(yr, mon, day);
        if (!isNaN(d.getTime())) return toIsoDate(d);
      }
    }

    // MMM DD YYYY
    m = s.match(/\b(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t|tember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)[\s\-_/.,]+(3[01]|[12]\d|0?[1-9])[\s\-_/.,']+(20\d{2}|\d{2})\b/i);
    if (m) {
      const mon = MONTH_MAP[m[1].toLowerCase()];
      const day = Number(m[2]);
      let yr = Number(m[3]);
      if (yr < 100) yr += 2000;
      if (mon !== undefined && day >= 1 && day <= 31) {
        const d = new Date(yr, mon, day);
        if (!isNaN(d.getTime())) return toIsoDate(d);
      }
    }

    // DD-MM-YYYY or DD/MM/YYYY or DD_MM_YYYY (Indian standard)
    m = s.match(/\b(3[01]|[12]\d|0?[1-9])[-_/.](1[0-2]|0?[1-9])[-_/.](20\d{2})\b/);
    if (m) {
      const d = new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
      if (!isNaN(d.getTime())) return toIsoDate(d);
    }

    return null;
  }

  function extractDateFromText(text) {
    const iso = extractIsoFromText(text);
    return iso ? isoToDisplay(iso) : null;
  }

  function extractIsoFromCell(val, fmtVal) {
    if (val instanceof Date && !isNaN(val.getTime())) return toIsoDate(val);
    if (typeof val === 'number' && val > 40000 && val < 65000 && global.XLSX?.SSF?.parse_date_code) {
      const dc = global.XLSX.SSF.parse_date_code(val);
      if (dc && dc.y >= 2020 && dc.y <= 2035) {
        return toIsoDate(new Date(dc.y, dc.m - 1, dc.d));
      }
    }
    return extractIsoFromText(String(val ?? '')) || (fmtVal ? extractIsoFromText(String(fmtVal)) : null);
  }

  function extractDateFromCell(val) {
    const iso = extractIsoFromCell(val);
    return iso ? isoToDisplay(iso) : null;
  }

  function findDateColumn(sheet) {
    if (!sheet || !sheet.headers) return -1;
    return findColumn(sheet.headers, [
      (h) => h === 'report date' || h === 'date',
      (h) => h.includes('booking date') || h.includes('service date') || h.includes('slot date') || h.includes('shift date') || h.includes('log date'),
      (h) => h.includes('date') && !h.includes('update') && !h.includes('birth') && !h.includes('join')
    ]);
  }

  function collectUniqueDatesFromSheet(sheet, dateCol) {
    const set = new Set();
    if (!sheet || dateCol < 0) return [];
    for (let r = sheet.headerRowIndex + 1; r < sheet.matrix.length; r++) {
      const rawVal = sheet.matrix[r]?.[dateCol];
      const fmtVal = sheet.formattedMatrix?.[r]?.[dateCol];
      const iso = extractIsoFromCell(rawVal, fmtVal);
      if (iso) set.add(iso);
    }
    return Array.from(set).sort((a, b) => b.localeCompare(a)); // newest first
  }

  /**
   * Read an uploaded File object into a structured workbook representation.
   */
  async function readWorkbook(file) {
    if (!global.XLSX) {
      throw new Error('SheetJS (xlsx.full.min.js) failed to load. Please ensure vendor/xlsx.full.min.js exists.');
    }
    const buf = await file.arrayBuffer();
    const wb = global.XLSX.read(buf, { type: 'array', cellDates: true, cellNF: true });
    const sheets = wb.SheetNames.map((name) => {
      const ws = wb.Sheets[name];
      const matrix = global.XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: true, blankrows: false });
      const formattedMatrix = global.XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: false, blankrows: false });
      const headerInfo = detectHeaderRow(matrix);
      return {
        name,
        matrix,
        formattedMatrix,
        headerRowIndex: headerInfo.index,
        headers: headerInfo.headers,
        rowCount: Math.max(0, matrix.length - headerInfo.index - 1)
      };
    });

    return {
      fileName: file.name,
      fileSize: file.size,
      sheets,
      detectedDate: extractDateFromText(file.name)
    };
  }

  /**
   * Convert a JSON array of objects (from Metabase public card API)
   * into the exact same workbook structure as readWorkbook().
   */
  function jsonToWorkbook(rows, fileName, sheetName) {
    const arr = Array.isArray(rows) ? rows : [];
    const headerSet = new Set();
    arr.forEach((obj) => {
      if (obj && typeof obj === 'object') {
        Object.keys(obj).forEach((k) => headerSet.add(k));
      }
    });
    const headers = Array.from(headerSet);
    const matrix = [
      headers,
      ...arr.map((obj) => headers.map((h) => (obj && obj[h] !== undefined && obj[h] !== null ? obj[h] : '')))
    ];
    return {
      fileName: fileName || 'Metabase Live Data',
      fileSize: 0,
      source: 'metabase',
      detectedDate: null,
      sheets: [{
        name: sheetName || 'Metabase Data',
        matrix,
        formattedMatrix: matrix.map((r) => r.map((v) => String(v ?? ''))),
        headerRowIndex: 0,
        headers,
        rowCount: arr.length
      }]
    };
  }

  /**
   * Find the real header row within the top 25 rows using keyword + density scoring.
   */
  function detectHeaderRow(matrix) {
    if (!matrix || matrix.length === 0) return { index: 0, headers: [] };

    const headerKeywords = [
      'hub', 'city', 'active', 'partner', 'leave', 'online', 'booked', 'available',
      'off hour', 'offhour', 'booking', 'status', 'reason', 'duration', 'time', 'min',
      'reschedule', 'cancel', 'complete', 'received', 'date', 'side', 'hoora', 'customer', 'sp', 'pm', 'id', 'name'
    ];

    let bestIdx = 0;
    let bestScore = -1;
    const scanLimit = Math.min(matrix.length, 25);

    for (let i = 0; i < scanLimit; i++) {
      const row = matrix[i] || [];
      const nonEmpty = row.filter((c) => String(c ?? '').trim() !== '');
      if (nonEmpty.length < 2) continue;

      let kwHits = 0;
      let textCells = 0;
      nonEmpty.forEach((cell) => {
        const s = String(cell ?? '').trim();
        if (s && isNaN(Number(s.replace(/[,%]/g, '')))) {
          textCells++;
          const ns = norm(s);
          if (headerKeywords.some((kw) => ns.includes(kw))) kwHits++;
        }
      });

      const score = kwHits * 5 + textCells * 1.5 + nonEmpty.length * 0.4 - i * 0.25;
      if (score > bestScore) {
        bestScore = score;
        bestIdx = i;
      }
    }

    const rawHeaders = matrix[bestIdx] || [];
    const seen = {};
    const headers = rawHeaders.map((h, idx) => {
      let label = String(h ?? '').replace(/[\r\n]+/g, ' ').replace(/\s+/g, ' ').trim();
      if (!label) label = `Column ${idx + 1}`;
      if (seen[label] !== undefined) {
        seen[label] += 1;
        label = `${label} (${seen[label]})`;
      } else {
        seen[label] = 0;
      }
      return label;
    });

    return { index: bestIdx, headers };
  }

  /**
   * Auto-detect which of the 3 Hoora file slots a workbook belongs to.
   * Returns 'partner' | 'detail' | 'offHour' | 'unknown'
   */
  function classifyWorkbook(wb) {
    const fn = norm(wb.fileName);
    const allText = norm([
      wb.fileName,
      ...wb.sheets.map((s) => s.name + ' ' + s.headers.join(' '))
    ].join(' '));

    const hasPartnerHeader = wb.sheets.some((s) =>
      s.headers.some((h) => norm(h).includes('active partners') || (norm(h).includes('available/booked')))
    );
    const hasOnlineHeader = wb.sheets.some((s) =>
      s.headers.some((h) => norm(h).includes('online time'))
    );
    const hasOffHourMin = wb.sheets.some((s) =>
      s.headers.some((h) => /^off\s*hours?\s*mins?$/.test(norm(h)) || norm(h).includes('off hours min'))
    );

    // Highest confidence: explicit filename cues
    if (fn.includes('partner count') || fn.includes('partner_count') || (fn.includes('partner') && !fn.includes('modified'))) {
      return 'partner';
    }
    if (fn.includes('off hour') || fn.includes('offhour') || fn.includes('off_hour')) {
      return 'offHour';
    }
    if (fn.includes('modified') || fn.includes('v1') || fn.includes('detail summary')) {
      return 'detail';
    }

    // Fallback: header cues
    if (hasPartnerHeader && !hasOnlineHeader) return 'partner';
    if (hasOnlineHeader) return 'detail';
    if (hasOffHourMin && !hasOnlineHeader && !hasPartnerHeader) return 'offHour';
    if (allText.includes('on leave') && allText.includes('hub')) return 'partner';
    if (allText.includes('reschedule') || allText.includes('cancelled')) return 'detail';
    if (allText.includes('off hour')) return 'offHour';

    return 'unknown';
  }

  /**
   * Utility: match the best header index from a list of candidate matcher functions/regexes.
   */
  function findColumn(headers, matchers, exclude) {
    for (const matcher of matchers) {
      for (let i = 0; i < headers.length; i++) {
        const h = norm(headers[i]);
        const ht = normTight(headers[i]);
        if (exclude && exclude.some((ex) => ex(h, ht, headers[i]))) continue;
        if (matcher(h, ht, headers[i])) return i;
      }
    }
    return -1;
  }

  function findDateInSheet(sheet) {
    if (!sheet) return null;
    // Check pre-header title rows
    for (let i = 0; i < sheet.headerRowIndex; i++) {
      const row = sheet.matrix[i] || [];
      for (const cell of row) {
        const d = extractDateFromCell(cell);
        if (d) return { date: d, source: `Sheet "${sheet.name}" title row ${i + 1}` };
      }
    }
    // Check date column
    const dateCol = findColumn(sheet.headers, [
      (h) => h === 'report date' || h === 'date',
      (h) => h.includes('booking date') || h.includes('service date') || h.includes('slot date'),
      (h) => h.includes('date') && !h.includes('update') && !h.includes('created') && !h.includes('birth')
    ]);
    if (dateCol >= 0) {
      const counts = {};
      for (let r = sheet.headerRowIndex + 1; r < Math.min(sheet.matrix.length, sheet.headerRowIndex + 200); r++) {
        const rawVal = sheet.matrix[r]?.[dateCol];
        const fmtVal = sheet.formattedMatrix?.[r]?.[dateCol];
        const d = extractDateFromCell(rawVal) || extractDateFromCell(fmtVal);
        if (d) counts[d] = (counts[d] || 0) + 1;
      }
      const sorted = Object.entries(counts).sort((a, b) => b[1] - a[1]);
      if (sorted.length > 0) {
        return { date: sorted[0][0], source: `Column "${sheet.headers[dateCol]}" in "${sheet.name}"` };
      }
    }
    return null;
  }

  /* -------------------------------------------------------------------
     FILE 1: DETAIL SUMMARY OF HUB — PARTNER COUNT
     ------------------------------------------------------------------- */
  function autoMapPartner(wb, override) {
    let sheetIdx = override?.sheetIdx ?? 0;
    if (override?.sheetIdx === undefined) {
      let bestScore = -1;
      wb.sheets.forEach((s, idx) => {
        const hText = s.headers.map(norm).join(' ');
        let score = 0;
        if (hText.includes('active partners')) score += 10;
        if (hText.includes('available/booked') || hText.includes('available booked')) score += 10;
        if (hText.includes('on leave')) score += 5;
        if (hText.includes('hub') || hText.includes('city')) score += 4;
        if (hText.includes('total partners')) score += 3;
        if (score > bestScore) { bestScore = score; sheetIdx = idx; }
      });
    }

    const sheet = wb.sheets[sheetIdx] || wb.sheets[0];
    const h = sheet.headers;

    const hubCol = override?.hubCol ?? findColumn(h, [
      (s) => s === 'hub' || s === 'hub name' || s === 'city',
      (s) => s.includes('hub') && !s.includes('id'),
      (s) => s.includes('city') || s.includes('location') || s.includes('region')
    ]);

    const activeCol = override?.activeCol ?? findColumn(h, [
      (s) => s.includes('active partners') && s.includes('available'),
      (s) => s.includes('active partners'),
      (s) => s.includes('active partner'),
      (s) => s.includes('available/booked') || s.includes('available booked'),
      (s) => s === 'active' || s.startsWith('active ')
    ], [(s) => s.includes('inactive') || s.includes('non') || s.includes('%')]);

    const onLeaveCol = override?.onLeaveCol ?? findColumn(h, [
      (s) => s.includes('on leave') || s.includes('leave count'),
      (s) => s === 'leave' || s.includes('leave') || s.includes('absent')
    ]);

    const totalCol = override?.totalCol ?? findColumn(h, [
      (s) => s.includes('total partners') || s.includes('total partner'),
      (s) => s === 'total' || s.includes('total count')
    ], [(s) => s.includes('working') || s.includes('time') || s.includes('booking') || s.includes('off hour')]);

    const statusCol = override?.statusCol ?? findColumn(h, [
      (s) => s === 'partner status' || s === 'status' || s.includes('availability')
    ]);

    const dateCol = override?.dateCol !== undefined ? override.dateCol : findDateColumn(sheet);

    // Detect mode: aggregated hub table vs partner-level rows
    const mode = override?.mode || (activeCol >= 0 ? 'aggregated' : (statusCol >= 0 ? 'partner_rows' : 'aggregated'));

    return { sheetIdx, mode, hubCol, activeCol, onLeaveCol, totalCol, statusCol, dateCol };
  }

  function extractPartnerData(wb, mappingOverride, targetDateIso) {
    const warnings = [];
    if (!wb || !wb.sheets.length) {
      return { hubRows: [], warnings, mapping: null, skippedRows: 0, mode: 'aggregated', availableDates: [], dateFilterInfo: { hasDateCol: false, filtered: false, matchedRows: 0, totalRows: 0 } };
    }

    const mapping = autoMapPartner(wb, mappingOverride);
    const sheet = wb.sheets[mapping.sheetIdx] || wb.sheets[0];
    const hubRows = [];
    let skippedRows = 0;
    let totalRows = 0;
    let matchedRows = 0;

    const availableDates = collectUniqueDatesFromSheet(sheet, mapping.dateCol);
    const shouldFilter = Boolean(targetDateIso && targetDateIso !== '__ALL__' && mapping.dateCol >= 0);

    if (mapping.hubCol < 0) {
      warnings.push({
        level: 'error',
        title: 'File 1: Hub/City column not found',
        detail: `Could not detect a Hub column in "${wb.fileName}" (sheet "${sheet.name}"). Go to Data Inspector to select the column manually.`
      });
    }
    if (mapping.mode === 'aggregated' && mapping.activeCol < 0) {
      warnings.push({
        level: 'error',
        title: 'File 1: "Active Partners (Available/Booked)" column not found',
        detail: `Headers found: ${sheet.headers.join(', ')}. Go to Data Inspector to map it manually.`
      });
    }

    const agg = new Map();

    for (let r = sheet.headerRowIndex + 1; r < sheet.matrix.length; r++) {
      const row = sheet.matrix[r] || [];
      const firstNonEmpty = row.find((c) => String(c ?? '').trim() !== '');
      if (firstNonEmpty === undefined) continue;

      const rawHub = mapping.hubCol >= 0 ? row[mapping.hubCol] : firstNonEmpty;
      if (!String(rawHub ?? '').trim()) continue;
      if (isTotalRowLabel(rawHub) || isTotalRowLabel(firstNonEmpty)) {
        skippedRows++;
        continue;
      }

      totalRows++;
      if (shouldFilter) {
        const rowIso = extractIsoFromCell(row[mapping.dateCol], sheet.formattedMatrix?.[r]?.[mapping.dateCol]);
        if (rowIso !== targetDateIso) continue;
      }
      matchedRows++;

      const hub = normalizeHub(rawHub);
      if (!hub) continue;
      if (!agg.has(hub)) agg.set(hub, { hub, active: 0, onLeave: 0, total: 0 });
      const entry = agg.get(hub);

      if (mapping.mode === 'partner_rows' && mapping.statusCol >= 0) {
        const st = norm(row[mapping.statusCol]);
        if (st.includes('leave') || st.includes('absent') || st.includes('off')) {
          entry.onLeave += 1;
          entry.total += 1;
        } else if (st.includes('active') || st.includes('available') || st.includes('booked') || st.includes('online')) {
          entry.active += 1;
          entry.total += 1;
        } else {
          entry.total += 1;
        }
      } else {
        const act = mapping.activeCol >= 0 ? parseNumber(row[mapping.activeCol]).value : 0;
        const lv = mapping.onLeaveCol >= 0 ? parseNumber(row[mapping.onLeaveCol]).value : 0;
        const tot = mapping.totalCol >= 0 ? parseNumber(row[mapping.totalCol]).value : (act + lv);
        entry.active += act;
        entry.onLeave += lv;
        entry.total += tot > 0 ? tot : (act + lv);
      }
    }

    agg.forEach((v) => hubRows.push(v));

    if (shouldFilter && matchedRows === 0) {
      warnings.push({
        level: 'warn',
        title: `File 1: No partner rows found for ${isoToDisplay(targetDateIso)}`,
        detail: `Column "${sheet.headers[mapping.dateCol]}" had no rows matching ${isoToDisplay(targetDateIso)}. Available dates: ${availableDates.map(isoToDisplay).join(', ') || 'none'}.`
      });
    }

    const dateInfo = shouldFilter
      ? { date: isoToDisplay(targetDateIso), iso: targetDateIso, source: `Filtered on "${sheet.headers[mapping.dateCol]}"` }
      : (wb.detectedDate
        ? { date: wb.detectedDate, iso: extractIsoFromText(wb.fileName), source: `Filename "${wb.fileName}"` }
        : findDateInSheet(sheet));

    return {
      hubRows,
      mapping,
      sheetName: sheet.name,
      skippedRows,
      availableDates,
      dateFilterInfo: {
        hasDateCol: mapping.dateCol >= 0,
        dateColName: mapping.dateCol >= 0 ? sheet.headers[mapping.dateCol] : null,
        filtered: shouldFilter,
        matchedRows,
        totalRows
      },
      dateInfo,
      warnings
    };
  }

  /* -------------------------------------------------------------------
     FILE 2: DETAIL SUMMARY OF HUB — MODIFIED / MODIFIED V1
     Supports BOTH:
       - Booking-row layout (Status, Reason/Side, Booking Time/Duration)
       - Wide Partner-Summary layout (numeric columns per status/reason)
     Also supports SEPARATE sheet selection for Online Time/Off Hours vs Bookings!
     ------------------------------------------------------------------- */
  function autoMapDetail(wb, override) {
    // 1. Pick Online Time sheet
    let onlineSheetIdx = override?.onlineSheetIdx;
    if (onlineSheetIdx === undefined) {
      let best = -1;
      wb.sheets.forEach((s, idx) => {
        const ht = s.headers.map(norm).join(' ');
        let score = 0;
        if (ht.includes('online time')) score += 12;
        if (ht.includes('available + booked') || ht.includes('available booked')) score += 8;
        if (ht.includes('total off hours') || ht.includes('off hours mins')) score += 6;
        if (ht.includes('partner')) score += 3;
        if (score > best) { best = score; onlineSheetIdx = idx; }
      });
      if (onlineSheetIdx === undefined) onlineSheetIdx = 0;
    }

    // 2. Pick Booking sheet
    let bookingSheetIdx = override?.bookingSheetIdx;
    if (bookingSheetIdx === undefined) {
      let best = -1;
      wb.sheets.forEach((s, idx) => {
        const ht = s.headers.map(norm).join(' ');
        let score = 0;
        if (ht.includes('booking status') || ht.includes('status')) score += 8;
        if (ht.includes('reschedule')) score += 7;
        if (ht.includes('cancel')) score += 7;
        if (ht.includes('complete')) score += 6;
        if (ht.includes('reason') || ht.includes('responsible') || ht.includes('side')) score += 6;
        if (ht.includes('booking time') || ht.includes('duration') || ht.includes('working time') || ht.includes('service time')) score += 6;
        if (ht.includes('booking id')) score += 5;
        if (score > best) { best = score; bookingSheetIdx = idx; }
      });
      if (bookingSheetIdx === undefined) bookingSheetIdx = onlineSheetIdx;
    }

    const oSheet = wb.sheets[onlineSheetIdx] || wb.sheets[0];
    const bSheet = wb.sheets[bookingSheetIdx] || wb.sheets[0];
    const oh = oSheet.headers;
    const bh = bSheet.headers;

    const onlineTimeCol = override?.onlineTimeCol ?? findColumn(oh, [
      (s) => s.includes('online time') && s.includes('available') && s.includes('booked'),
      (s) => s.includes('online time') && s.includes('min'),
      (s) => s.includes('online time'),
      (s) => s.includes('online mins') || s.includes('online min')
    ]);

    const offHoursCol = override?.offHoursCol ?? findColumn(oh, [
      (s) => s.includes('total off hours') && s.includes('min'),
      (s) => s.includes('total off hours'),
      (s) => s.includes('off hours min'),
      (s) => s.includes('off hour')
    ]);

    const partnerLabelCol = override?.partnerLabelCol ?? findColumn(oh, [
      (s) => s.includes('partner name') || s.includes('sp name') || s === 'partner',
      (s) => s.includes('partner id') || s.includes('sp id'),
      (s) => s.includes('name')
    ]);

    // Check if booking sheet has WIDE pre-aggregated columns (exact match for Metabase Card 2 too!)
    const hasWideReschedule = bh.some((h) => norm(h).includes('reschedul') && (norm(h).includes('customer') || norm(h).includes('hoora') || /\bsp\b/.test(norm(h)) || norm(h).includes('sppm') || norm(h).includes('count')));
    const hasWideCancel = bh.some((h) => norm(h).includes('cancel') && (norm(h).includes('customer') || norm(h).includes('hoora') || /\bsp\b/.test(norm(h)) || norm(h).includes('sppm') || norm(h).includes('count')));
    const hasWideCompleted = bh.some((h) => norm(h).includes('completed') && (norm(h).includes('time') || norm(h).includes('booking') || norm(h).includes('count')));

    const detectedLayout = (hasWideReschedule || hasWideCancel || (hasWideCompleted && !bh.some((h) => norm(h) === 'status' || norm(h).includes('booking status'))))
      ? 'wide'
      : 'rows';

    const layout = override?.layout || detectedLayout;

    // Row-level booking columns
    const statusCol = override?.statusCol ?? findColumn(bh, [
      (s) => s === 'booking status' || s === 'final status' || s === 'order status',
      (s) => s === 'status',
      (s) => s.includes('status') && !s.includes('partner') && !s.includes('payment')
    ]);

    const reasonCol = override?.reasonCol ?? findColumn(bh, [
      (s) => s.includes('responsible') || s.includes('reschedule/cancel side') || s.includes('blame') || s.includes('bucket'),
      (s) => s.includes('reschedule reason') || s.includes('cancel reason') || s.includes('cancellation reason'),
      (s) => s === 'side' || s === 'reason' || s === 'category',
      (s) => s.includes('reason') || s.includes('side') || s.includes('fault')
    ], [(s) => /\bid\b/.test(s)]);

    const durationCol = override?.durationCol ?? findColumn(bh, [
      (s) => s.includes('working time') && !s.includes('available'),
      (s) => s.includes('booking time') && s.includes('min'),
      (s) => s.includes('service time') || s.includes('service duration') || s.includes('booking duration'),
      (s) => s.includes('booking time') || s.includes('duration') || s.includes('slot duration'),
      (s) => s.includes('total time') && !s.includes('online') && !s.includes('off')
    ], [(s) => s.includes('date') || s.includes('online') || s.includes('off hour') || s.includes('start time') || s.includes('end time') || s.includes('slot time')]);

    const bookingIdCol = override?.bookingIdCol ?? findColumn(bh, [
      (s) => s === 'booking id' || s === 'order id' || s === 'job id',
      (s) => s.includes('booking id') || s.includes('order id')
    ]);

    const hubCol = override?.hubCol ?? findColumn(bh, [
      (s) => s === 'hub' || s === 'hub name' || s === 'city',
      (s) => s.includes('hub') || s.includes('city')
    ]);

    const onlineDateCol = override?.onlineDateCol !== undefined ? override.onlineDateCol : findDateColumn(oSheet);
    const bookingDateCol = override?.bookingDateCol !== undefined ? override.bookingDateCol : findDateColumn(bSheet);

    return {
      onlineSheetIdx,
      bookingSheetIdx,
      onlineTimeCol,
      offHoursCol,
      partnerLabelCol,
      onlineDateCol,
      bookingDateCol,
      layout,
      statusCol,
      reasonCol,
      durationCol,
      bookingIdCol,
      hubCol
    };
  }

  function classifyParty(raw) {
    const s = norm(raw);
    if (!s) return null;
    if (s.includes('customer') || /\bcust\b/.test(s) || /\buser\b/.test(s) || /\bclient\b/.test(s)) return 'customer';
    if (s.includes('hoora') || /\bops\b/.test(s) || s.includes('company') || s.includes('admin') || s.includes('system') || /\bhub\b/.test(s) || /\btech\b/.test(s)) return 'hoora';
    if (/\bsp\b/.test(s) || /\bpm\b/.test(s) || s.includes('partner') || s.includes('service partner') || s.includes('mechanic') || s.includes('technician')) return 'spPm';
    return null;
  }

  function classifyBookingStatus(statusRaw, reasonRaw) {
    const st = norm(statusRaw);
    const rs = norm(reasonRaw);
    if (!st && !rs) return { category: 'empty', party: null };

    if (st.includes('complet') || st === 'done' || st === 'closed' || st.includes('finish') || st.includes('deliver')) {
      return { category: 'completed', party: null };
    }
    if (st.includes('resched') || st.includes('re-sched') || st.includes('postpon')) {
      return { category: 'rescheduled', party: classifyParty(rs) || classifyParty(st) };
    }
    if (st.includes('cancel') || st.includes('reject') || st.includes('drop') || st.includes('no show') || st.includes('noshow')) {
      return { category: 'cancelled', party: classifyParty(rs) || classifyParty(st) };
    }
    // Check if status itself contains both category and party
    if (rs.includes('resched')) return { category: 'rescheduled', party: classifyParty(rs) || classifyParty(st) };
    if (rs.includes('cancel')) return { category: 'cancelled', party: classifyParty(rs) || classifyParty(st) };
    return { category: 'unclassified', party: null };
  }

  function extractDetailData(wb, mappingOverride, targetDateIso) {
    const warnings = [];
    const emptyBookings = {
      received: { count: 0, time: 0 },
      receivedExplicit: false,
      rescheduled: { customer: { count: 0, time: 0 }, hoora: { count: 0, time: 0 }, spPm: { count: 0, time: 0 } },
      cancelled: { customer: { count: 0, time: 0 }, hoora: { count: 0, time: 0 }, spPm: { count: 0, time: 0 } },
      completed: { count: 0, time: 0 },
      unclassified: { count: 0, time: 0, samples: [] },
      duplicateIds: []
    };

    if (!wb || !wb.sheets.length) {
      return {
        onlineRows: [], onlineRowLabels: [], detailOffHoursTotal: 0, bookings: emptyBookings, warnings, mapping: null,
        availableDates: [],
        dateFilterInfo: { onlineHasDateCol: false, bookingHasDateCol: false, onlineFiltered: false, bookingFiltered: false, onlineMatchedRows: 0, onlineTotalRows: 0, bookingMatchedRows: 0, bookingTotalRows: 0 }
      };
    }

    const mapping = autoMapDetail(wb, mappingOverride);
    const oSheet = wb.sheets[mapping.onlineSheetIdx] || wb.sheets[0];
    const bSheet = wb.sheets[mapping.bookingSheetIdx] || wb.sheets[0];

    const onlineDates = collectUniqueDatesFromSheet(oSheet, mapping.onlineDateCol);
    const bookingDates = collectUniqueDatesFromSheet(bSheet, mapping.bookingDateCol);
    const availableDates = Array.from(new Set([...onlineDates, ...bookingDates])).sort((a, b) => b.localeCompare(a));

    const filterOnline = Boolean(targetDateIso && targetDateIso !== '__ALL__' && mapping.onlineDateCol >= 0);
    const filterBookings = Boolean(targetDateIso && targetDateIso !== '__ALL__' && mapping.bookingDateCol >= 0);

    // --- PART A: Online Time & Total Off Hours Mins ---
    const onlineRows = [];
    const onlineRowLabels = [];
    let detailOffHoursTotal = 0;
    let skippedOnlineTotalRows = 0;
    let convertedOnlineTimes = 0;
    let onlineTotalRows = 0;
    let onlineMatchedRows = 0;

    if (mapping.onlineTimeCol < 0) {
      warnings.push({
        level: 'error',
        title: 'File 2: "Online Time (Available + Booked) Mins" column not found',
        detail: `Check Data Inspector to select the Online Time column in sheet "${oSheet.name}". Headers: ${oSheet.headers.join(', ')}`
      });
    }
    if (mapping.offHoursCol < 0) {
      warnings.push({
        level: 'warn',
        title: 'File 2: "Total Off Hours Mins" column not found — defaulting to 0',
        detail: `If File 2 contains Total Off Hours Mins under another name, map it in Data Inspector.`
      });
    }

    for (let r = oSheet.headerRowIndex + 1; r < oSheet.matrix.length; r++) {
      const row = oSheet.matrix[r] || [];
      const firstNonEmpty = row.find((c) => String(c ?? '').trim() !== '');
      if (firstNonEmpty === undefined) continue;
      const label = mapping.partnerLabelCol >= 0 ? row[mapping.partnerLabelCol] : firstNonEmpty;
      if (isTotalRowLabel(label) || isTotalRowLabel(firstNonEmpty)) {
        skippedOnlineTotalRows++;
        continue;
      }

      onlineTotalRows++;
      if (filterOnline) {
        const rowIso = extractIsoFromCell(row[mapping.onlineDateCol], oSheet.formattedMatrix?.[r]?.[mapping.onlineDateCol]);
        if (rowIso !== targetDateIso) continue;
      }
      onlineMatchedRows++;

      if (mapping.onlineTimeCol >= 0) {
        const parsed = parseNumber(row[mapping.onlineTimeCol], { isTimeFormat: false });
        onlineRows.push(parsed.valid ? parsed.value : 0);
        onlineRowLabels.push(String(label || `Row ${r + 1}`).trim());
        if (parsed.convertedFromTime) convertedOnlineTimes++;
      }

      if (mapping.offHoursCol >= 0) {
        const offP = parseNumber(row[mapping.offHoursCol]);
        if (offP.valid) detailOffHoursTotal += offP.value;
      }
    }

    if (convertedOnlineTimes > 0) {
      warnings.push({
        level: 'info',
        title: `Converted ${convertedOnlineTimes} HH:MM Online Time cell(s) to raw minutes`,
        detail: 'All time values are standardized to raw minutes.'
      });
    }

    // --- PART B: Bookings (Row-level OR Wide Summary Layout) ---
    const bookings = JSON.parse(JSON.stringify(emptyBookings));
    let skippedBookingTotalRows = 0;
    let bookingTotalRows = 0;
    let bookingMatchedRows = 0;
    const seenIds = new Set();
    const dupIds = new Set();

    if (mapping.layout === 'wide') {
      // Wide pre-aggregated numeric columns (handles exact Metabase Card 2 headers + general variants)
      const bh = bSheet.headers;
      const findWidePair = (terms, excludeTerms) => {
        const exList = excludeTerms || [];
        const notExcluded = (s) => exList.every((ex) => !s.includes(ex));
        const countCol = findColumn(bh, [
          (s) => notExcluded(s) && terms.every((t) => s.includes(t)) && (s.includes('count') || s.includes('bookings')),
          (s) => notExcluded(s) && terms.every((t) => s.includes(t)) && (s.includes('booking') || s.includes('qty') || s.includes('no of')) && !s.includes('time') && !s.includes('min') && !s.includes('avg'),
          (s) => notExcluded(s) && terms.every((t) => s.includes(t)) && !s.includes('time') && !s.includes('min') && !s.includes('avg') && !s.includes('%')
        ]);
        const timeCol = findColumn(bh, [
          (s) => notExcluded(s) && terms.every((t) => s.includes(t)) && (s.includes('mins') || s.includes('min') || s.includes('time') || s.includes('duration')) && !s.includes('avg') && !s.includes('count')
        ]);
        return { countCol, timeCol };
      };

      const mapSpec = [
        { target: bookings.rescheduled.customer, ...findWidePair(['reschedul', 'customer'], ['same day', 'before']) },
        { target: bookings.rescheduled.hoora, ...findWidePair(['reschedul', 'hoora'], ['same day', 'before']) },
        { target: bookings.rescheduled.spPm, ...findWidePair(['reschedul', 'sp'], ['same day', 'before', 'scored']) },
        { target: bookings.cancelled.customer, ...findWidePair(['cancel', 'customer']) },
        { target: bookings.cancelled.hoora, ...findWidePair(['cancel', 'hoora']) },
        { target: bookings.cancelled.spPm, ...findWidePair(['cancel', 'sp']) },
        { target: bookings.completed, ...findWidePair(['completed'], ['scored']) }
      ];

      const resUnknownSpec = findWidePair(['reschedul', 'unknown']);
      const resTotalSpec = findWidePair(['total', 'reschedul'], ['customer', 'hoora', 'sp', 'unknown', 'same day', 'before']);
      const canTotalSpec = findWidePair(['total', 'cancel'], ['customer', 'hoora', 'sp', 'unknown']);
      const recSpec = findWidePair(['received'], ['scored']);

      let explicitResTotal = { count: 0, time: 0 };
      let explicitCanTotal = { count: 0, time: 0 };

      for (let r = bSheet.headerRowIndex + 1; r < bSheet.matrix.length; r++) {
        const row = bSheet.matrix[r] || [];
        const firstNonEmpty = row.find((c) => String(c ?? '').trim() !== '');
        if (firstNonEmpty === undefined) continue;
        if (isTotalRowLabel(firstNonEmpty)) { skippedBookingTotalRows++; continue; }

        bookingTotalRows++;
        if (filterBookings) {
          const rowIso = extractIsoFromCell(row[mapping.bookingDateCol], bSheet.formattedMatrix?.[r]?.[mapping.bookingDateCol]);
          if (rowIso !== targetDateIso) continue;
        }
        bookingMatchedRows++;

        mapSpec.forEach((sp) => {
          if (sp.countCol >= 0) sp.target.count += parseNumber(row[sp.countCol]).value;
          if (sp.timeCol >= 0) sp.target.time += parseNumber(row[sp.timeCol]).value;
        });
        if (resUnknownSpec.countCol >= 0) bookings.unclassified.count += parseNumber(row[resUnknownSpec.countCol]).value;
        if (resUnknownSpec.timeCol >= 0) bookings.unclassified.time += parseNumber(row[resUnknownSpec.timeCol]).value;
        if (resTotalSpec.countCol >= 0) explicitResTotal.count += parseNumber(row[resTotalSpec.countCol]).value;
        if (resTotalSpec.timeCol >= 0) explicitResTotal.time += parseNumber(row[resTotalSpec.timeCol]).value;
        if (canTotalSpec.countCol >= 0) explicitCanTotal.count += parseNumber(row[canTotalSpec.countCol]).value;
        if (canTotalSpec.timeCol >= 0) explicitCanTotal.time += parseNumber(row[canTotalSpec.timeCol]).value;

        if (recSpec.countCol >= 0 || recSpec.timeCol >= 0) {
          bookings.receivedExplicit = true;
          if (recSpec.countCol >= 0) bookings.received.count += parseNumber(row[recSpec.countCol]).value;
          if (recSpec.timeCol >= 0) bookings.received.time += parseNumber(row[recSpec.timeCol]).value;
        }
      }

      // Check for unattributed side counts in Rescheduled / Cancelled (e.g. Unknown Side in Metabase!)
      const resBySide = bookings.rescheduled.customer.count + bookings.rescheduled.hoora.count + bookings.rescheduled.spPm.count;
      const canBySide = bookings.cancelled.customer.count + bookings.cancelled.hoora.count + bookings.cancelled.spPm.count;
      const resUnattrCount = explicitResTotal.count - resBySide;
      const canUnattrCount = explicitCanTotal.count - canBySide;

      if (resUnattrCount > 0 && bookings.unclassified.count === 0) {
        bookings.unclassified.count += resUnattrCount;
        bookings.unclassified.time += Math.max(0, explicitResTotal.time - (bookings.rescheduled.customer.time + bookings.rescheduled.hoora.time + bookings.rescheduled.spPm.time));
      }
      if (canUnattrCount > 0) {
        warnings.push({
          level: 'warn',
          title: `${canUnattrCount} Cancelled booking(s) without side note`,
          detail: `Total Bookings Cancelled (${explicitCanTotal.count}) exceeds Customer+Hoora+SP&PM (${canBySide}) by ${canUnattrCount}. Values were NOT forced into any side.`
        });
        bookings.unclassified.count += canUnattrCount;
        bookings.unclassified.time += Math.max(0, explicitCanTotal.time - (bookings.cancelled.customer.time + bookings.cancelled.hoora.time + bookings.cancelled.spPm.time));
      }
      if (bookings.unclassified.count > 0) {
        bookings.unclassified.samples.push({
          row: 'Source',
          status: 'Unknown / No Side Note',
          reason: `Rescheduled unattributed: ${resUnattrCount > 0 ? resUnattrCount : 0} | Cancelled unattributed: ${canUnattrCount > 0 ? canUnattrCount : 0}`,
          duration: Math.round(bookings.unclassified.time * 100) / 100
        });
      }
    } else {
      // Row-level booking classification
      if (mapping.statusCol < 0) {
        warnings.push({
          level: 'warn',
          title: 'File 2: Booking Status column not found',
          detail: `Could not auto-detect Booking Status in sheet "${bSheet.name}". If File 2 uses pre-aggregated columns, switch Layout to "Wide Summary" in Data Inspector.`
        });
      }
      if (mapping.durationCol < 0) {
        warnings.push({
          level: 'warn',
          title: 'File 2: Booking Time / Duration column not found',
          detail: `Map the booking duration column (in minutes) in Data Inspector for sheet "${bSheet.name}".`
        });
      }

      for (let r = bSheet.headerRowIndex + 1; r < bSheet.matrix.length; r++) {
        const row = bSheet.matrix[r] || [];
        const firstNonEmpty = row.find((c) => String(c ?? '').trim() !== '');
        if (firstNonEmpty === undefined) continue;
        if (isTotalRowLabel(firstNonEmpty)) { skippedBookingTotalRows++; continue; }

        bookingTotalRows++;
        if (filterBookings) {
          const rowIso = extractIsoFromCell(row[mapping.bookingDateCol], bSheet.formattedMatrix?.[r]?.[mapping.bookingDateCol]);
          if (rowIso !== targetDateIso) continue;
        }
        bookingMatchedRows++;

        if (mapping.bookingIdCol >= 0) {
          const id = String(row[mapping.bookingIdCol] ?? '').trim();
          if (id) {
            if (seenIds.has(id)) dupIds.add(id);
            else seenIds.add(id);
          }
        }

        const stRaw = mapping.statusCol >= 0 ? row[mapping.statusCol] : '';
        const rsRaw = mapping.reasonCol >= 0 ? row[mapping.reasonCol] : '';
        const dur = mapping.durationCol >= 0 ? parseNumber(row[mapping.durationCol]).value : 0;

        const cls = classifyBookingStatus(stRaw, rsRaw);
        if (cls.category === 'empty') continue;

        if (cls.category === 'completed') {
          bookings.completed.count += 1;
          bookings.completed.time += dur;
        } else if (cls.category === 'rescheduled' && cls.party) {
          bookings.rescheduled[cls.party].count += 1;
          bookings.rescheduled[cls.party].time += dur;
        } else if (cls.category === 'cancelled' && cls.party) {
          bookings.cancelled[cls.party].count += 1;
          bookings.cancelled[cls.party].time += dur;
        } else {
          bookings.unclassified.count += 1;
          bookings.unclassified.time += dur;
          if (bookings.unclassified.samples.length < 15) {
            bookings.unclassified.samples.push({
              row: r + 1,
              status: String(stRaw || '—'),
              reason: String(rsRaw || '—'),
              duration: dur
            });
          }
        }
      }
    }

    if ((filterOnline && onlineMatchedRows === 0) || (filterBookings && bookingMatchedRows === 0)) {
      warnings.push({
        level: 'warn',
        title: `File 2: No matching rows for ${isoToDisplay(targetDateIso)}`,
        detail: `Online rows matched: ${onlineMatchedRows}/${onlineTotalRows}, Booking rows matched: ${bookingMatchedRows}/${bookingTotalRows}.`
      });
    }

    bookings.duplicateIds = Array.from(dupIds);

    const dateInfo = (filterOnline || filterBookings)
      ? { date: isoToDisplay(targetDateIso), iso: targetDateIso, source: `Filtered on File 2 date column` }
      : (wb.detectedDate
        ? { date: wb.detectedDate, iso: extractIsoFromText(wb.fileName), source: `Filename "${wb.fileName}"` }
        : (findDateInSheet(bSheet) || findDateInSheet(oSheet)));

    return {
      onlineRows,
      onlineRowLabels,
      detailOffHoursTotal,
      bookings,
      mapping,
      onlineSheetName: oSheet.name,
      bookingSheetName: bSheet.name,
      skippedOnlineTotalRows,
      skippedBookingTotalRows,
      availableDates,
      dateFilterInfo: {
        onlineHasDateCol: mapping.onlineDateCol >= 0,
        bookingHasDateCol: mapping.bookingDateCol >= 0,
        onlineDateColName: mapping.onlineDateCol >= 0 ? oSheet.headers[mapping.onlineDateCol] : null,
        bookingDateColName: mapping.bookingDateCol >= 0 ? bSheet.headers[mapping.bookingDateCol] : null,
        onlineFiltered: filterOnline,
        bookingFiltered: filterBookings,
        onlineMatchedRows,
        onlineTotalRows,
        bookingMatchedRows,
        bookingTotalRows
      },
      dateInfo,
      warnings
    };
  }

  /* -------------------------------------------------------------------
     FILE 3: OFF HOUR LOGIC
     ------------------------------------------------------------------- */
  function autoMapOffHour(wb, override) {
    let sheetIdx = override?.sheetIdx ?? 0;
    if (override?.sheetIdx === undefined) {
      let best = -1;
      wb.sheets.forEach((s, idx) => {
        const ht = s.headers.map(norm).join(' ');
        let score = 0;
        if (ht.includes('off hours min')) score += 12;
        if (ht.includes('off hour')) score += 8;
        if (ht.includes('min')) score += 3;
        if (score > best) { best = score; sheetIdx = idx; }
      });
    }

    const sheet = wb.sheets[sheetIdx] || wb.sheets[0];
    const h = sheet.headers;

    const offHourCol = override?.offHourCol ?? findColumn(h, [
      (s) => s === 'off hours min' || s === 'off hours mins' || s === 'off hour min',
      (s) => s.includes('off hours min') || s.includes('off hour min'),
      (s) => s.includes('off hours') || s.includes('off hour'),
      (s) => s.includes('off_hour')
    ]);

    const labelCol = override?.labelCol ?? findColumn(h, [
      (s) => s.includes('partner') || s.includes('sp name') || s.includes('name') || s.includes('hub') || s.includes('city')
    ]);

    const dateCol = override?.dateCol !== undefined ? override.dateCol : findDateColumn(sheet);

    return { sheetIdx, offHourCol, labelCol, dateCol };
  }

  function extractOffHourData(wb, mappingOverride, targetDateIso) {
    const warnings = [];
    if (!wb || !wb.sheets.length) {
      return {
        offHourLogicTotal: 0, rowCount: 0, skippedRows: 0, topEntries: [], mapping: null, warnings,
        availableDates: [], dateFilterInfo: { hasDateCol: false, filtered: false, matchedRows: 0, totalRows: 0 }
      };
    }

    const mapping = autoMapOffHour(wb, mappingOverride);
    const sheet = wb.sheets[mapping.sheetIdx] || wb.sheets[0];
    let total = 0;
    let rowCount = 0;
    let totalRows = 0;
    let skippedRows = 0;
    let convertedTimes = 0;
    const entries = [];

    const availableDates = collectUniqueDatesFromSheet(sheet, mapping.dateCol);
    const shouldFilter = Boolean(targetDateIso && targetDateIso !== '__ALL__' && mapping.dateCol >= 0);

    if (mapping.offHourCol < 0) {
      warnings.push({
        level: 'error',
        title: 'File 3: "Off Hours Min" column not found',
        detail: `Could not locate Off Hours Min in "${wb.fileName}" (sheet "${sheet.name}"). Headers: ${sheet.headers.join(', ')}. Use Data Inspector to map it.`
      });
    } else {
      for (let r = sheet.headerRowIndex + 1; r < sheet.matrix.length; r++) {
        const row = sheet.matrix[r] || [];
        const firstNonEmpty = row.find((c) => String(c ?? '').trim() !== '');
        if (firstNonEmpty === undefined) continue;
        const lbl = mapping.labelCol >= 0 ? row[mapping.labelCol] : firstNonEmpty;
        if (isTotalRowLabel(lbl) || isTotalRowLabel(firstNonEmpty)) {
          skippedRows++;
          continue;
        }
        totalRows++;
        if (shouldFilter) {
          const rowIso = extractIsoFromCell(row[mapping.dateCol], sheet.formattedMatrix?.[r]?.[mapping.dateCol]);
          if (rowIso !== targetDateIso) continue;
        }
        const parsed = parseNumber(row[mapping.offHourCol]);
        if (parsed.valid) {
          total += parsed.value;
          rowCount++;
          if (parsed.convertedFromTime) convertedTimes++;
          if (parsed.value > 0) entries.push({ label: String(lbl || `Row ${r + 1}`).trim(), value: parsed.value });
        }
      }
    }

    if (shouldFilter && rowCount === 0 && mapping.offHourCol >= 0) {
      warnings.push({
        level: 'warn',
        title: `File 3: No Off Hour rows found for ${isoToDisplay(targetDateIso)}`,
        detail: `Column "${sheet.headers[mapping.dateCol]}" had no rows matching ${isoToDisplay(targetDateIso)}. Available dates: ${availableDates.map(isoToDisplay).join(', ') || 'none'}.`
      });
    }

    if (convertedTimes > 0) {
      warnings.push({
        level: 'info',
        title: `Converted ${convertedTimes} HH:MM Off Hour cell(s) to raw minutes`,
        detail: 'All time values are standardized to raw minutes.'
      });
    }

    entries.sort((a, b) => b.value - a.value);

    const dateInfo = shouldFilter
      ? { date: isoToDisplay(targetDateIso), iso: targetDateIso, source: `Filtered on "${sheet.headers[mapping.dateCol]}"` }
      : (wb.detectedDate
        ? { date: wb.detectedDate, iso: extractIsoFromText(wb.fileName), source: `Filename "${wb.fileName}"` }
        : findDateInSheet(sheet));

    return {
      offHourLogicTotal: Math.round(total * 100) / 100,
      rowCount,
      skippedRows,
      topEntries: entries.slice(0, 8),
      mapping,
      sheetName: sheet.name,
      availableDates,
      dateFilterInfo: {
        hasDateCol: mapping.dateCol >= 0,
        dateColName: mapping.dateCol >= 0 ? sheet.headers[mapping.dateCol] : null,
        filtered: shouldFilter,
        matchedRows: rowCount,
        totalRows
      },
      dateInfo,
      warnings
    };
  }

  global.HooraParser = {
    readWorkbook,
    jsonToWorkbook,
    classifyWorkbook,
    extractPartnerData,
    extractDetailData,
    extractOffHourData,
    autoMapPartner,
    autoMapDetail,
    autoMapOffHour,
    extractDateFromText,
    extractIsoFromText,
    extractIsoFromCell,
    isoToDisplay,
    findDateColumn,
    normalizeHub,
    norm
  };
})(window);
