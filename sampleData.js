/* =====================================================================
   HOORA HUB — MULTI-DATE DEMO SAMPLE DATA & 3-FILE .XLSX GENERATOR
   Includes 3 dates: 25 Dec 2026, 26 Dec 2026, and 27 Dec 2026.
   27 Dec 2026 matches the EXACT illustrative figures from your prompt
   (95 partners, 51,840 available mins, 229 bookings, 23.55% occupancy).
   NOTE: Never auto-loaded as live data. User must click explicitly.
   ===================================================================== */

(function (global) {
  'use strict';

  const DEMO_DATE = '27 Dec 2026';
  const DEMO_DATE_ISO = '2026-12-27';

  // Partner counts for 27 Dec 2026 summing to exactly 95 Active Partners
  const DEMO_HUBS = [
    { hub: 'Bengaluru', active: 26, onLeave: 4, total: 30 },
    { hub: 'Delhi NCR', active: 24, onLeave: 3, total: 27 },
    { hub: 'Hyderabad', active: 18, onLeave: 2, total: 20 },
    { hub: 'Mumbai', active: 19, onLeave: 3, total: 22 },
    { hub: 'Nagpur', active: 8, onLeave: 1, total: 9 }
  ];

  const DAY_CONFIGS = [
    {
      date: '25 Dec 2026',
      hubs: [
        { hub: 'Bengaluru', active: 22, onLeave: 8, total: 30 },
        { hub: 'Delhi NCR', active: 20, onLeave: 7, total: 27 },
        { hub: 'Hyderabad', active: 16, onLeave: 4, total: 20 },
        { hub: 'Mumbai', active: 17, onLeave: 5, total: 22 },
        { hub: 'Nagpur', active: 7, onLeave: 2, total: 9 }
      ],
      // Active = 82; 60 non-zero rows (56*540 + 4*600 = 32,640), 3 zero rows
      onlineSpec: { cappedOver: [], exact600: 4, at540: 56, zero: 3, offHourRows60: 28 },
      offLogicRows60: 46, // 2,760 mins
      bookings: {
        resCust: [16, 1344], resHoora: [7, 588], resSp: [10, 840],
        canCust: [14, 1148], canHoora: [5, 410], canSp: [8, 672],
        comp: [118, 9912]
      }
    },
    {
      date: '26 Dec 2026',
      hubs: [
        { hub: 'Bengaluru', active: 25, onLeave: 5, total: 30 },
        { hub: 'Delhi NCR', active: 23, onLeave: 4, total: 27 },
        { hub: 'Hyderabad', active: 17, onLeave: 3, total: 20 },
        { hub: 'Mumbai', active: 18, onLeave: 4, total: 22 },
        { hub: 'Nagpur', active: 8, onLeave: 1, total: 9 }
      ],
      // Active = 91; 67 non-zero rows (1 capped + 5*600 + 61*540), 3 zero rows
      onlineSpec: { cappedOver: [625], exact600: 5, at540: 61, zero: 3, offHourRows60: 36 },
      offLogicRows60: 58, // 3,480 mins
      bookings: {
        resCust: [19, 1596], resHoora: [9, 756], resSp: [12, 1008],
        canCust: [17, 1394], canHoora: [6, 504], canSp: [9, 756],
        comp: [136, 11424]
      }
    },
    {
      date: '27 Dec 2026',
      hubs: DEMO_HUBS,
      // Active = 95; 69 non-zero rows (3 capped + 6*600 + 60*540 = 37,800 capped), 4 zero rows, 2,400 off hrs
      onlineSpec: { cappedOver: [645, 630, 615], exact600: 6, at540: 60, zero: 4, offHourRows60: 40 },
      offLogicRows60: 66, // 3,960 mins
      bookings: {
        resCust: [22, 1848], resHoora: [10, 860], resSp: [14, 1176],
        canCust: [20, 1620], canHoora: [7, 595], canSp: [11, 924],
        comp: [145, 12208]
      }
    }
  ];

  function buildDemoParsedState() {
    const hubs = ['Bengaluru', 'Delhi NCR', 'Hyderabad', 'Mumbai', 'Nagpur'];

    const partnerRows = [];
    const onlineRows = [];
    const bookingRows = [];
    const offLogicRows = [];
    let bkId = 10001;

    DAY_CONFIGS.forEach((cfg) => {
      // File 1: Partner Count rows for this date
      cfg.hubs.forEach((h) => {
        partnerRows.push([cfg.date, h.hub, h.active, h.onLeave, h.total]);
      });

      // File 2A: Online Time & Off Hours rows for this date
      const os = cfg.onlineSpec;
      let offLeft = os.offHourRows60;
      let spSeq = 1;
      os.cappedOver.forEach((rawMin) => {
        const off = offLeft > 0 ? (offLeft--, 60) : 0;
        onlineRows.push([cfg.date, `SP-OVR-${String(spSeq++).padStart(3, '0')}`, hubs[spSeq % hubs.length], rawMin, off]);
      });
      for (let i = 0; i < os.exact600; i++) {
        const off = offLeft > 0 ? (offLeft--, 60) : 0;
        onlineRows.push([cfg.date, `SP-CORE-${String(spSeq++).padStart(3, '0')}`, hubs[i % hubs.length], 600, off]);
      }
      for (let i = 0; i < os.at540; i++) {
        const off = offLeft > 0 ? (offLeft--, 60) : 0;
        onlineRows.push([cfg.date, `SP-HUB-${String(spSeq++).padStart(3, '0')}`, hubs[i % hubs.length], 540, off]);
      }
      for (let i = 0; i < os.zero; i++) {
        onlineRows.push([cfg.date, `SP-IDLE-${String(spSeq++).padStart(3, '0')}`, hubs[i % hubs.length], 0, 0]);
      }

      // File 2B: Booking rows for this date
      const pushGroup = (pair, status, reason) => {
        const [count, totalMins] = pair;
        const base = Math.floor(totalMins / count);
        let rem = totalMins - base * count;
        for (let i = 0; i < count; i++) {
          const dur = base + (rem > 0 ? 1 : 0);
          if (rem > 0) rem--;
          bookingRows.push([`HR-${bkId++}`, cfg.date, hubs[i % hubs.length], status, reason, dur]);
        }
      };

      pushGroup(cfg.bookings.resCust, 'Rescheduled', 'Customer Side');
      pushGroup(cfg.bookings.resHoora, 'Rescheduled', 'Hoora Side');
      pushGroup(cfg.bookings.resSp, 'Rescheduled', 'SP & PM Side');
      pushGroup(cfg.bookings.canCust, 'Cancelled', 'Customer Side');
      pushGroup(cfg.bookings.canHoora, 'Cancelled', 'Hoora Side');
      pushGroup(cfg.bookings.canSp, 'Cancelled', 'SP & PM Side');
      pushGroup(cfg.bookings.comp, 'Completed', 'Completed');

      // File 3: Off Hour Logic rows for this date
      for (let i = 0; i < cfg.offLogicRows60; i++) {
        offLogicRows.push([`SP-OH-${String(i + 1).padStart(3, '0')}`, hubs[i % hubs.length], cfg.date, 60]);
      }
    });

    // Add a Total row in Partner Count to prove Total rows are skipped safely
    partnerRows.push(['', 'Total', 0, 0, 0]);

    const makeWorkbook = (fileName, sheetObjs) => ({
      fileName,
      fileSize: 0,
      detectedDate: DEMO_DATE,
      sheets: sheetObjs.map((so) => {
        const matrix = [so.headers, ...so.rows];
        return {
          name: so.name,
          matrix,
          formattedMatrix: matrix.map((r) => r.map(String)),
          headerRowIndex: 0,
          headers: so.headers,
          rowCount: so.rows.length
        };
      })
    });

    const partnerWb = makeWorkbook('Detail Summary of Hub - Partner Count (25-27 Dec 2026).xlsx', [
      {
        name: 'Partner Count',
        headers: ['Date', 'Hub', 'Active Partners (Available/Booked)', 'On Leave', 'Total Partners'],
        rows: partnerRows
      }
    ]);

    const detailWb = makeWorkbook('Detail Summary of Hub - Modified V1 (25-27 Dec 2026).xlsx', [
      {
        name: 'Partner Online Summary',
        headers: ['Date', 'Partner ID', 'Hub', 'Online Time (Available + Booked) Mins', 'Total Off Hours Mins'],
        rows: onlineRows
      },
      {
        name: 'Booking Details',
        headers: ['Booking ID', 'Date', 'Hub', 'Booking Status', 'Reason / Side', 'Booking Time (Mins)'],
        rows: bookingRows
      }
    ]);

    const offHourWb = makeWorkbook('Off Hour Logic (25-27 Dec 2026).xlsx', [
      {
        name: 'Off Hour Logic',
        headers: ['Partner ID', 'Hub', 'Date', 'Off Hours Min'],
        rows: offLogicRows
      }
    ]);

    return { partnerWb, detailWb, offHourWb };
  }

  /**
   * Generate and trigger download of 3 real multi-date .xlsx sample files.
   */
  function downloadSampleExcelPack() {
    if (!global.XLSX) {
      alert('SheetJS library not loaded.');
      return;
    }
    const { partnerWb, detailWb, offHourWb } = buildDemoParsedState();

    const saveWb = (wbObj) => {
      const wb = global.XLSX.utils.book_new();
      wbObj.sheets.forEach((s) => {
        const ws = global.XLSX.utils.aoa_to_sheet(s.matrix);
        ws['!cols'] = s.headers.map((h) => ({ wch: Math.max(16, h.length + 4) }));
        global.XLSX.utils.book_append_sheet(wb, ws, s.name.slice(0, 31));
      });
      global.XLSX.writeFile(wb, wbObj.fileName);
    };

    saveWb(partnerWb);
    setTimeout(() => saveWb(detailWb), 250);
    setTimeout(() => saveWb(offHourWb), 500);
  }

  global.HooraSample = {
    DEMO_DATE,
    DEMO_DATE_ISO,
    DEMO_HUBS,
    buildDemoParsedState,
    downloadSampleExcelPack
  };
})(window);
