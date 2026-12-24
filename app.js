/* global XLSX */
(() => {
  'use strict';

  const LEGACY_TARGET_KEY = 'pm2_monthly_target_v1';
  const TARGET_KEY_PREFIX = 'pm_stats_target_';
  const IDB_NAME = 'pm2_stats_desktop_db';
  const IDB_STORE = 'datasets';
  const IDB_KEY = 'latest_dataset';
  const THIN_GSM_MAX = 125;

  const FACTORY_CONFIG = {
    PM1: { id: 'PM1', shifts: ['A', 'B', 'C'] },
    PM2: { id: 'PM2', shifts: ['A2', 'B2', 'C2'] },
    ALL: { id: 'PM1+PM2', shifts: ['A', 'B', 'C'] },
  };

  const state = {
    fileName: '',
    loadedAt: '',
    rows: [],
    detectedFactory: 'PM2',
    hasBothFactories: false,
    unparsedHourCount: 0,
    skippedCaNoteCount: 0,
    skippedCaNoteRows: [],
    factoryOverride: 'AUTO',
    factory: 'PM2',
    shifts: FACTORY_CONFIG.PM2.shifts,
    year: 2026,
    month: 11,
    daysInMonth: 30,
    fromDay: 1,
    cutoffDay: 30,
    monthlyTarget: 21000000,
    summary: null,
    activeTab: 'report',
  };

  // DOM Elements
  const el = {
    brandBadge: document.getElementById('brandBadge'),
    appMainTitle: document.getElementById('appMainTitle'),
    fileInput: document.getElementById('fileInput'),
    btnChooseFile: document.getElementById('btnChooseFile'),
    btnEmptyChoose: document.getElementById('btnEmptyChoose'),
    btnCopyTable: document.getElementById('btnCopyTable'),
    btnExportXlsx: document.getElementById('btnExportXlsx'),
    btnPrint: document.getElementById('btnPrint'),
    dropZone: document.getElementById('dropZone'),
    dropZoneText: document.getElementById('dropZoneText'),
    lblSourceMeta: document.getElementById('lblSourceMeta'),
    inpMonthlyTarget: document.getElementById('inpMonthlyTarget'),
    selFromDay: document.getElementById('selFromDay'),
    selCutoffDay: document.getElementById('selCutoffDay'),
    selFactoryOverride: document.getElementById('selFactoryOverride'),
    emptyState: document.getElementById('emptyState'),
    reportView: document.getElementById('reportView'),
    analyticsView: document.getElementById('analyticsView'),
    auditView: document.getElementById('auditView'),
    kpiStrip: document.getElementById('kpiStrip'),
    reportTitle: document.getElementById('reportTitle'),
    sheetMetaBadges: document.getElementById('sheetMetaBadges'),
    hdrCa1: document.getElementById('hdrCa1'),
    hdrCa2: document.getElementById('hdrCa2'),
    hdrCa3: document.getElementById('hdrCa3'),
    hdrDiffLabel: document.getElementById('hdrDiffLabel'),
    hdrPctLabel: document.getElementById('hdrPctLabel'),
    kpiDiffVal: document.getElementById('kpiDiffVal'),
    kpiTargetVal: document.getElementById('kpiTargetVal'),
    lblRemainingTarget: document.getElementById('lblRemainingTarget'),
    valRemainingTarget: document.getElementById('valRemainingTarget'),
    pm2Tbody: document.getElementById('pm2Tbody'),
    pm2Tfoot: document.getElementById('pm2Tfoot'),
    dailyChartWrap: document.getElementById('dailyChartWrap'),
    chartDailyHint: document.getElementById('chartDailyHint'),
    shiftSummaryTitle: document.getElementById('shiftSummaryTitle'),
    shiftSummaryWrap: document.getElementById('shiftSummaryWrap'),
    gradeBreakdownWrap: document.getElementById('gradeBreakdownWrap'),
    selAuditMode: document.getElementById('selAuditMode'),
    selAuditDay: document.getElementById('selAuditDay'),
    auditTableWrap: document.getElementById('auditTableWrap'),
    toast: document.getElementById('toast'),
  };

  let toastTimer = null;
  function showToast(msg) {
    el.toast.textContent = msg;
    el.toast.classList.remove('hidden');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => el.toast.classList.add('hidden'), 3200);
  }

  // Formatting helpers (Vietnamese / European style matching 1.Loc SL.xlsm)
  function fmtInt(n) {
    if (!Number.isFinite(n)) return '';
    return Math.round(n).toLocaleString('de-DE');
  }

  function fmtNonZeroInt(n) {
    if (!Number.isFinite(n) || Math.round(n) <= 0) return '';
    return Math.round(n).toLocaleString('de-DE');
  }

  function fmtDec1(n) {
    if (!Number.isFinite(n)) return '';
    const rounded = Math.round(n * 10) / 10;
    return rounded.toLocaleString('de-DE', {
      minimumFractionDigits: 1,
      maximumFractionDigits: 1,
    });
  }

  function fmtNonZeroDec1(n) {
    if (!Number.isFinite(n) || Math.round(n * 10) <= 0) return '';
    return fmtDec1(n);
  }

  function fmtPct0(ratio) {
    if (!Number.isFinite(ratio)) return '';
    let pct = Math.round(ratio * 100);
    if (Object.is(pct, -0) || pct === 0) pct = 0;
    return `${pct}%`;
  }

  function fmtPct1(ratio) {
    if (!Number.isFinite(ratio)) return '';
    return `${(ratio * 100).toFixed(1).replace('.', ',')}%`;
  }

  function fmtPct2(ratio) {
    if (!Number.isFinite(ratio)) return '';
    return `${(ratio * 100).toFixed(2).replace('.', ',')}%`;
  }

  function escapeHtml(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function normHeader(s) {
    return String(s ?? '')
      .trim()
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/đ/g, 'd')
      .replace(/\s+/g, ' ');
  }

  function parseNumericInput(val) {
    const cleaned = String(val ?? '').replace(/[^\d]/g, '');
    const num = Number(cleaned);
    return Number.isFinite(num) && num > 0 ? num : 0;
  }

  function parseGsm(raw) {
    if (typeof raw === 'number' && Number.isFinite(raw)) return raw;
    const s = String(raw ?? '').trim().replace(',', '.');
    const m = s.match(/(\d+(?:\.\d+)?)/);
    return m ? Number(m[1]) : 0;
  }

  function loadFactoryTarget(factoryId) {
    const specific = Number(localStorage.getItem(TARGET_KEY_PREFIX + factoryId));
    if (Number.isFinite(specific) && specific > 0) return specific;
    if (factoryId === 'PM2') {
      const legacy = Number(localStorage.getItem(LEGACY_TARGET_KEY));
      if (Number.isFinite(legacy) && legacy > 0) return legacy;
    }
    return 21000000;
  }

  function saveFactoryTarget(factoryId, val) {
    localStorage.setItem(TARGET_KEY_PREFIX + factoryId, String(val));
  }

  // Excel serial date (1900 date system) -> { year, month, day }
  function parseExcelDate(raw) {
    if (raw === null || raw === undefined || raw === '' || raw === 0) return null;

    if (typeof raw === 'number' && Number.isFinite(raw)) {
      if (raw < 100) return null;
      const days = Math.floor(raw);
      const utcMs = Date.UTC(1899, 11, 30) + days * 86400000;
      const d = new Date(utcMs);
      return {
        year: d.getUTCFullYear(),
        month: d.getUTCMonth() + 1,
        day: d.getUTCDate(),
      };
    }

    if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
      return {
        year: raw.getFullYear(),
        month: raw.getMonth() + 1,
        day: raw.getDate(),
      };
    }

    const s = String(raw).trim();
    if (!s || s === '0') return null;

    // dd/mm/yyyy or dd-mm-yyyy (with fallback if mm/dd/yyyy US format)
    let m = s.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})/);
    if (m) {
      const p1 = Number(m[1]);
      const p2 = Number(m[2]);
      const yr = Number(m[3]);
      if (p2 > 12 && p1 <= 12) {
        return { day: p2, month: p1, year: yr };
      }
      return { day: p1, month: p2, year: yr };
    }

    // yyyy-mm-dd
    m = s.match(/^(\d{4})[/-](\d{1,2})[/-](\d{1,2})/);
    if (m) {
      return {
        year: Number(m[1]),
        month: Number(m[2]),
        day: Number(m[3]),
      };
    }

    // Numeric string serial
    const asNum = Number(s);
    if (Number.isFinite(asNum) && asNum >= 1000) {
      return parseExcelDate(asNum);
    }

    return null;
  }

  // Parse Giờ sản xuất -> 24h hour (0..23) matching NSXT!I..S
  // Supports both AM/PM and SA/CH (prefix/suffix, periods, seconds, Excel numbers, Date, ISO, 24h)
  function parseProductionHour(raw) {
    if (raw === null || raw === undefined || raw === '') return null;

    if (typeof raw === 'number' && Number.isFinite(raw)) {
      const frac = ((raw % 1) + 1) % 1;
      return Math.floor(frac * 24 + 1e-6) % 24;
    }

    if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
      return raw.getHours();
    }

    let s = String(raw)
      .replace(/[\u00A0\u202F\u200B]/g, ' ')
      .trim()
      .toUpperCase();
    if (!s || s === '0') return null;

    // Pure numeric Excel serial string (e.g. "0.291666" or "46358.0208")
    if (/^\d+(?:\.\d+)?$/.test(s)) {
      const num = Number(s);
      if (Number.isFinite(num)) {
        const frac = ((num % 1) + 1) % 1;
        return Math.floor(frac * 24 + 1e-6) % 24;
      }
    }

    // ISO datetime string e.g. "1899-12-30T00:15:00"
    const isoMatch = s.match(/T(\d{1,2}):(\d{1,2})(?::\d{1,2})?/);
    if (isoMatch) {
      const hIso = Number(isoMatch[1]);
      if (hIso >= 0 && hIso <= 24) return hIso % 24;
    }

    // Strip leading date if present (e.g. "22/12/2026 12:15:00 AM")
    s = s.replace(/^\d{1,4}[/-]\d{1,2}[/-]\d{1,4}\s+/, '').trim();
    // Normalize A.M. / P.M. / S.A. / C.H. -> AM / PM / SA / CH
    s = s
      .replace(/\b([AP])\.?\s*M\.?(?=\s|$|\d)/g, '$1M')
      .replace(/\b(S\.?\s*A|C\.?\s*H)\.?(?=\s|$|\d)/g, (m) => m.replace(/[.\s]/g, ''));

    let hStr = null;
    let suffix = '';

    let m = s.match(
      /^(\d{1,2})\s*[:HG]\s*(\d{1,2})(?:\s*[:.]\s*\d{1,2}(?:\.\d+)?)?\s*(SA|CH|AM|PM|SÁNG|SANG|TRƯA|TRUA|CHIỀU|CHIEU|TỐI|TOI|ĐÊM|DEM)?$/i
    );
    if (m) {
      hStr = m[1];
      suffix = (m[3] || '').toUpperCase();
    } else {
      m = s.match(
        /^(SA|CH|AM|PM|SÁNG|SANG|TRƯA|TRUA|CHIỀU|CHIEU|TỐI|TOI|ĐÊM|DEM)\s*(\d{1,2})\s*[:HG]\s*(\d{1,2})(?:\s*[:.]\s*\d{1,2}(?:\.\d+)?)?$/i
      );
      if (m) {
        suffix = m[1].toUpperCase();
        hStr = m[2];
      }
    }

    if (hStr === null) return null;
    let h = Number(hStr);
    if (!Number.isFinite(h) || h < 0 || h > 24) return null;

    if (
      suffix === 'SA' ||
      suffix === 'AM' ||
      suffix === 'SÁNG' ||
      suffix === 'SANG' ||
      suffix === 'ĐÊM' ||
      suffix === 'DEM'
    ) {
      if (h === 12) h = 0;
    } else if (
      suffix === 'CH' ||
      suffix === 'PM' ||
      suffix === 'CHIỀU' ||
      suffix === 'CHIEU' ||
      suffix === 'TỐI' ||
      suffix === 'TOI' ||
      suffix === 'TRƯA' ||
      suffix === 'TRUA'
    ) {
      if (h !== 12 && h < 12) h += 12;
    }
    return h % 24;
  }

  // Parse CA column: supports 1, 2, 3 (PM2) AND CA1, CA2, CA3 (PM1)
  function parseCaField(raw) {
    const s = String(raw ?? '').trim().toUpperCase();
    const m = s.match(/(\d+)/);
    return {
      caNum: m ? Number(m[1]) : 0,
      hasCaPrefix: /^CA\s*\d+/.test(s),
    };
  }

  // Parse Ghi chú Ca: supports A, B, C, 30A+70B (PM1) AND A2, B2, C2, 30A2+70B2 (PM2)
  function parseSplitShift(caNoteRaw) {
    const s = String(caNoteRaw ?? '').trim().toUpperCase();
    if (!s) return null;

    let m = s.match(/^([ABC])(2)?$/);
    if (m) {
      return {
        isSplit: false,
        baseShift1: m[1],
        baseShift2: '',
        hasSuffix2: Boolean(m[2]),
      };
    }

    m = s.match(/^(\d+(?:[.,]\d+)?)\s*([ABC])(2)?\s*\+\s*(\d+(?:[.,]\d+)?)\s*([ABC])(2)?$/);
    if (m) {
      return {
        isSplit: true,
        pct1: Number(m[1].replace(',', '.')),
        baseShift1: m[2],
        baseShift2: m[5],
        hasSuffix2: Boolean(m[3] || m[6]),
      };
    }

    return null;
  }

  function detectFactory(rows) {
    let shift1Count = 0;
    let shift2Count = 0;
    let caPrefixCount = 0;
    let machine1Count = 0;
    let machine2Count = 0;

    for (const r of rows) {
      if (r.hasSuffix2) shift2Count += 1;
      else shift1Count += 1;

      if (r.hasCaPrefix) caPrefixCount += 1;
      if (r.machine === '1' || r.machine === 'PM1') machine1Count += 1;
      else if (r.machine === '2' || r.machine === 'PM2') machine2Count += 1;
    }

    if (shift1Count > shift2Count) return 'PM1';
    if (shift2Count > shift1Count) return 'PM2';
    if (caPrefixCount > 0 || machine1Count > machine2Count) return 'PM1';
    return 'PM2';
  }

  function getActiveFactory() {
    return state.factoryOverride === 'AUTO' ? state.detectedFactory : state.factoryOverride;
  }

  function formatShiftName(baseShift, factoryId) {
    return factoryId === 'PM2' ? `${baseShift}2` : baseShift;
  }

  // Parse workbook with SheetJS
  function parseWorkbookToRows(arrayBuffer) {
    const wb = XLSX.read(arrayBuffer, { type: 'array', raw: true });
    const targetSheetName = wb.SheetNames.find((n) => normHeader(n) === 'sheet 1') || wb.SheetNames[0];
    const ws = wb.Sheets[targetSheetName];
    const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '' });

    if (!aoa || aoa.length < 2) {
      throw new Error('File Excel không có dữ liệu.');
    }

    // Find header row (usually row 0, scan first 10 rows just in case)
    let headerIdx = -1;
    let colMap = {};
    for (let r = 0; r < Math.min(10, aoa.length); r++) {
      const row = aoa[r];
      const map = {};
      for (let c = 0; c < row.length; c++) {
        const key = normHeader(row[c]);
        if (key) map[key] = c;
      }
      if (
        map['trong luong'] !== undefined &&
        map['ghi chu ca'] !== undefined &&
        map['ngay sx (nhap kho)'] !== undefined
      ) {
        headerIdx = r;
        colMap = map;
        break;
      }
    }

    if (headerIdx === -1) {
      throw new Error(
        'Không tìm thấy các cột chuẩn ("Trọng lượng", "Ghi chú Ca", "Ngày SX (Nhập kho)"). Vui lòng kiểm tra đúng file xuất PM.'
      );
    }

    const idxCode = colMap['ma so cuon'];
    const idxGrade = colMap['loai giay'];
    const idxGsm = colMap['dinh luong'];
    const idxMachine = colMap['may sx'];
    const idxCa = colMap['ca'];
    const idxCaNote = colMap['ghi chu ca'];
    const idxWeight = colMap['trong luong'];
    const idxPaper = colMap['giay'];
    const idxDate = colMap['ngay sx (nhap kho)'];
    const idxHour = colMap['gio san xuat'];

    const parsed = [];
    const skippedCaNoteRows = [];
    let unparsedHourCount = 0;
    let skippedCaNoteCount = 0;
    let hasPM1 = false;
    let hasPM2 = false;

    for (let r = headerIdx + 1; r < aoa.length; r++) {
      const row = aoa[r];
      const weight = Number(row[idxWeight]);
      if (!Number.isFinite(weight) || weight <= 0) continue;

      const dt = parseExcelDate(row[idxDate]);
      if (!dt) continue;

      const rawHour = idxHour !== undefined ? row[idxHour] : '';
      const hour = parseProductionHour(rawHour);

      const paperRaw = String(row[idxPaper] ?? '').trim().toUpperCase();
      const paperType = paperRaw === 'MEDIUM' ? 'medium' : paperRaw === 'TESTLINER' ? 'testliner' : '';
      if (!paperType) continue;

      const caNote = String(row[idxCaNote] ?? '').trim().toUpperCase();
      const parsedShift = parseSplitShift(caNote);
      const caRaw = idxCa !== undefined ? String(row[idxCa] ?? '').trim() : '';
      const machine = idxMachine !== undefined ? String(row[idxMachine] ?? '').trim().toUpperCase() : '';
      if (!parsedShift) {
        if (caNote) {
          skippedCaNoteCount += 1;
          skippedCaNoteRows.push({
            rowNum: r + 1,
            code: idxCode !== undefined ? String(row[idxCode] ?? '').trim() : '',
            grade: idxGrade !== undefined ? String(row[idxGrade] ?? '').trim() : '',
            gsm: idxGsm !== undefined ? parseGsm(row[idxGsm]) : 0,
            machine,
            caRaw,
            caNote,
            weight,
            paperType,
            dayIn: dt.day,
            month: dt.month,
            hourStr: idxHour !== undefined ? String(row[idxHour] ?? '').trim() : '',
          });
        }
        continue;
      }

      if (idxHour !== undefined && rawHour !== '' && rawHour !== 0 && String(rawHour).trim() !== '0' && hour === null) {
        unparsedHourCount += 1;
      }

      const { caNum, hasCaPrefix } = parseCaField(caRaw);
      const rowFactory =
        machine === '1' || machine === 'PM1'
          ? 'PM1'
          : machine === '2' || machine === 'PM2'
          ? 'PM2'
          : parsedShift.hasSuffix2
          ? 'PM2'
          : hasCaPrefix
          ? 'PM1'
          : '';
      if (rowFactory === 'PM1') hasPM1 = true;
      else if (rowFactory === 'PM2') hasPM2 = true;

      // NSXT!U = IF(S > 6, R, R - 1)
      const uDay = hour === null ? dt.day : hour > 6 ? dt.day : dt.day - 1;
      // NSXT!AA = IF(LEN(D) > 2 AND CA = 1, E - 1, 0)
      const aaDay = parsedShift.isSplit && caNum === 1 ? dt.day - 1 : 0;
      // NSXT!T = IF(IF(AA > 0, AA, U) = "", 1, IF(AA > 0, AA, U))
      const tDay = aaDay > 0 ? aaDay : uDay;

      parsed.push({
        rowNum: r + 1,
        code: idxCode !== undefined ? String(row[idxCode] ?? '').trim() : '',
        grade: idxGrade !== undefined ? String(row[idxGrade] ?? '').trim() : '',
        gsm: idxGsm !== undefined ? parseGsm(row[idxGsm]) : 0,
        machine,
        rowFactory,
        caRaw,
        caNum,
        hasCaPrefix,
        caNote,
        weight,
        paperType,
        year: dt.year,
        month: dt.month,
        dayIn: dt.day,
        hourStr: idxHour !== undefined ? String(row[idxHour] ?? '').trim() : '',
        hour24: hour,
        uDay,
        tDay,
        isSplit: parsedShift.isSplit,
        pct1: parsedShift.pct1 || 0,
        baseShift1: parsedShift.baseShift1,
        baseShift2: parsedShift.baseShift2,
        hasSuffix2: parsedShift.hasSuffix2,
      });
    }

    if (parsed.length === 0) {
      throw new Error('Không đọc được dòng dữ liệu hợp lệ nào từ file.');
    }

    const detectedFactory = detectFactory(parsed);
    const hasBothFactories = hasPM1 && hasPM2;

    // Detect main Year & Month by majority
    const ymCounts = new Map();
    for (const item of parsed) {
      const k = `${item.year}-${item.month}`;
      ymCounts.set(k, (ymCounts.get(k) || 0) + 1);
    }
    let bestYM = '';
    let bestCnt = -1;
    for (const [k, cnt] of ymCounts.entries()) {
      if (cnt > bestCnt) {
        bestCnt = cnt;
        bestYM = k;
      }
    }
    const [yearStr, monthStr] = bestYM.split('-');
    const year = Number(yearStr);
    const month = Number(monthStr);
    const daysInMonth = new Date(year, month, 0).getDate();

    let maxDataDay = 1;
    for (const item of parsed) {
      if (item.tDay >= 1 && item.tDay <= daysInMonth && item.tDay > maxDataDay) maxDataDay = item.tDay;
      if (item.uDay >= 1 && item.uDay <= daysInMonth && item.uDay > maxDataDay) maxDataDay = item.uDay;
    }

    return {
      rows: parsed,
      detectedFactory,
      hasBothFactories,
      unparsedHourCount,
      skippedCaNoteCount,
      skippedCaNoteRows,
      year,
      month,
      daysInMonth,
      maxDataDay,
    };
  }

  function createEmptyShiftBucket() {
    return { xeo: 0, mau: 0, thin: 0, thick: 0, total: 0 };
  }

  function addWeightToBucket(bucket, item, w) {
    if (item.paperType === 'medium') bucket.xeo += w;
    else bucket.mau += w;

    if (item.gsm > 0) {
      if (item.gsm <= THIN_GSM_MAX) bucket.thin += w;
      else bucket.thick += w;
    }
  }

  function getRangePhrase() {
    return state.fromDay === 1
      ? `đến ngày ${state.cutoffDay}`
      : `từ ngày ${state.fromDay} đến ngày ${state.cutoffDay}`;
  }

  function getActiveRows() {
    const factory = getActiveFactory();
    if (state.hasBothFactories && factory !== 'ALL') {
      return state.rows.filter((r) => !r.rowFactory || r.rowFactory === factory);
    }
    return state.rows;
  }

  // Exact calculation engine replicating NSXT -> SL thang -> SL PM2 (for both PM1 & PM2)
  function computeSummary() {
    const factory = getActiveFactory();
    const shifts = FACTORY_CONFIG[factory].shifts;
    const displayFactory = FACTORY_CONFIG[factory].id;
    state.factory = factory;
    state.shifts = shifts;

    const { daysInMonth, fromDay, cutoffDay, monthlyTarget } = state;
    const activeRows = getActiveRows();
    const safeFrom = Math.max(1, Math.min(fromDay, daysInMonth));
    const safeTo = Math.max(safeFrom, Math.min(cutoffDay, daysInMonth));
    state.fromDay = safeFrom;
    state.cutoffDay = safeTo;

    const selectedDaysCount = safeTo - safeFrom + 1;

    const days = [];
    for (let d = 1; d <= daysInMonth; d++) {
      const inRange = d >= safeFrom && d <= safeTo;
      const elapsedInRange = d >= safeFrom ? d - safeFrom + 1 : 0;
      const dayObj = {
        day: d,
        inRange,
        shifts: {},
        totalSL: 0,
        totalXeo: 0,
        totalMau: 0,
        cumSL: 0,
        tdSL: 0,
        tdTG: elapsedInRange / daysInMonth,
        cumRate: null,
        dayDelta: null,
        arrow: '',
      };
      for (const sh of shifts) dayObj.shifts[sh] = createEmptyShiftBucket();
      days.push(dayObj);
    }

    const gradeMap = new Map();
    const addGradeWeight = (item, w, countRoll) => {
      const gKey = `${item.grade || '?'}|${item.gsm || 0}`;
      if (!gradeMap.has(gKey)) {
        gradeMap.set(gKey, {
          grade: item.grade || 'Khác',
          gsm: item.gsm || 0,
          rolls: 0,
          xeo: 0,
          mau: 0,
          total: 0,
        });
      }
      const g = gradeMap.get(gKey);
      if (countRoll) g.rolls += 1;
      if (item.paperType === 'medium') g.xeo += w;
      else g.mau += w;
      g.total += w;
    };

    const isValidCaForRoll = (item) => {
      const caNorm = String(item.caRaw ?? '').trim().toUpperCase().replace(/\s+/g, '');
      const f = factory === 'ALL' ? (item.rowFactory || (item.hasCaPrefix ? 'PM1' : 'PM2')) : factory;
      if (f === 'PM1') return caNorm === 'CA1' || caNorm === 'CA2' || caNorm === 'CA3';
      return caNorm === '1' || caNorm === '2' || caNorm === '3';
    };

    let validCaRollCount = 0;

    for (const item of activeRows) {
      const s1 = formatShiftName(item.baseShift1, factory);
      const s2 = item.baseShift2 ? formatShiftName(item.baseShift2, factory) : '';

      // Đếm số cuộn theo ngày sản xuất thực (uDay), Trọng lượng > 0 và cột CA hợp lệ
      if (item.weight > 0 && item.uDay >= safeFrom && item.uDay <= safeTo && isValidCaForRoll(item)) {
        validCaRollCount += 1;
      }

      if (!item.isSplit) {
        if (item.tDay === item.uDay && item.tDay >= safeFrom && item.tDay <= safeTo) {
          addWeightToBucket(days[item.tDay - 1].shifts[s1], item, item.weight);
          addGradeWeight(item, item.weight, true);
        }
      } else {
        const w1 = (item.weight * item.pct1) / 100;
        const w2 = item.weight - w1;
        const in1 = item.tDay >= safeFrom && item.tDay <= safeTo;
        const in2 = item.uDay >= safeFrom && item.uDay <= safeTo;
        if (in1) {
          addWeightToBucket(days[item.tDay - 1].shifts[s1], item, w1);
          addGradeWeight(item, w1, true);
        }
        if (in2) {
          addWeightToBucket(days[item.uDay - 1].shifts[s2], item, w2);
          addGradeWeight(item, w2, !in1);
        }
      }
    }

    const dailyTarget = monthlyTarget / daysInMonth;
    const totals = {
      shifts: {},
      totalSL: 0,
      totalXeo: 0,
      totalMau: 0,
      totalThin: 0,
      totalThick: 0,
    };
    for (const sh of shifts) totals.shifts[sh] = createEmptyShiftBucket();

    let runningCum = 0;
    for (let i = 0; i < days.length; i++) {
      const row = days[i];
      if (row.inRange) {
        for (const sh of shifts) {
          const b = row.shifts[sh];
          b.total = b.xeo + b.mau;
          totals.shifts[sh].xeo += b.xeo;
          totals.shifts[sh].mau += b.mau;
          totals.shifts[sh].thin += b.thin;
          totals.shifts[sh].thick += b.thick;
          totals.shifts[sh].total += b.total;

          row.totalSL += b.total;
          row.totalXeo += b.xeo;
          row.totalMau += b.mau;
          totals.totalThin += b.thin;
          totals.totalThick += b.thick;
        }
        totals.totalSL += row.totalSL;
        totals.totalXeo += row.totalXeo;
        totals.totalMau += row.totalMau;

        runningCum += row.totalSL;
        row.cumSL = runningCum;
        row.tdSL = monthlyTarget > 0 ? runningCum / monthlyTarget : 0;

        if (dailyTarget > 0) {
          row.cumRate = row.tdTG > 0 ? row.tdSL / row.tdTG : null;
          row.dayDelta = (row.totalSL - dailyTarget) / dailyTarget;
          if (row.dayDelta >= 0.005) row.arrow = '↑';
          else if (row.dayDelta <= -0.005) row.arrow = '↓';
        }
      } else if (row.day > safeTo) {
        row.cumSL = runningCum;
        row.tdSL = monthlyTarget > 0 ? runningCum / monthlyTarget : 0;
      }
    }

    const displayDays = safeFrom === 1 ? days : days.filter((d) => d.inRange);
    const plannedInRange = dailyTarget * selectedDaysCount;
    const cumDiff = totals.totalSL - plannedInRange;
    const cumRate = plannedInRange > 0 ? totals.totalSL / plannedInRange : 0;
    const remainingDays = Math.max(0, daysInMonth - safeTo);
    const remainingSL = monthlyTarget - totals.totalSL;
    const remainingDailyTarget = remainingDays > 0 ? Math.max(0, remainingSL / remainingDays) : null;
    const grades = Array.from(gradeMap.values()).sort((a, b) => b.total - a.total);

    state.summary = {
      factory: displayFactory,
      rawFactory: factory,
      shifts,
      fromDay: safeFrom,
      cutoffDay: safeTo,
      selectedDaysCount,
      remainingDays,
      remainingSL,
      remainingDailyTarget,
      days,
      displayDays,
      totals,
      dailyTarget,
      plannedToCutoff: plannedInRange,
      cumDiff,
      cumRate,
      rollCount: activeRows.length,
      validCaRollCount,
      grades,
    };
  }

  function renderAll() {
    if (!state.rows.length) {
      el.emptyState.classList.remove('hidden');
      el.reportView.classList.add('hidden');
      el.analyticsView.classList.add('hidden');
      el.auditView.classList.add('hidden');
      el.btnCopyTable.disabled = true;
      el.btnExportXlsx.disabled = true;
      el.btnPrint.disabled = true;
      return;
    }

    el.emptyState.classList.add('hidden');
    el.btnCopyTable.disabled = false;
    el.btnExportXlsx.disabled = false;
    el.btnPrint.disabled = false;

    computeSummary();

    const { factory, shifts } = state.summary;
    const s = state.summary;
    const mm = String(state.month).padStart(2, '0');
    const rangePhrase = getRangePhrase();

    el.brandBadge.textContent = s.rawFactory === 'ALL' ? 'PM' : factory;
    el.brandBadge.classList.toggle('pm1', factory === 'PM1');
    el.appMainTitle.textContent = `THỐNG KÊ SẢN LƯỢNG & TIẾN ĐỘ ${factory}`;
    el.reportTitle.textContent =
      state.fromDay === 1
        ? `SẢN LƯỢNG ${factory} ${mm}/${state.year}`
        : `SẢN LƯỢNG ${factory} ${mm}/${state.year} (TỪ NGÀY ${state.fromDay} - ${state.cutoffDay})`;
    el.hdrCa1.textContent = `SL Ca ${shifts[0]}`;
    el.hdrCa2.textContent = `SL Ca ${shifts[1]}`;
    el.hdrCa3.textContent = `SL Ca ${shifts[2]}`;
    el.hdrDiffLabel.textContent = `SL lũy kế chênh lệch so với kế hoạch ${rangePhrase}`;
    el.hdrPctLabel.innerHTML = 'Tỷ lệ hoàn thành<br />mục tiêu ngày';

    renderMeta();
    renderKpiStrip();
    renderMainTable();
    renderAnalytics();
    renderAuditTable();
    switchTab(state.activeTab);
  }

  function renderMeta() {
    const s = state.summary;
    const mm = String(state.month).padStart(2, '0');
    const autoNote = state.factoryOverride === 'AUTO' ? 'tự nhận diện' : 'chọn thủ công';
    el.lblSourceMeta.innerHTML = `Nguồn: <strong>${escapeHtml(state.fileName)}</strong> • Nhà máy <strong>${s.factory}</strong> (${autoNote}) • ${fmtInt(s.rollCount)} cuộn • Cập nhật ${escapeHtml(state.loadedAt)}`;
    el.dropZoneText.innerHTML = `Đã nạp: <strong>${escapeHtml(state.fileName)}</strong> (${s.factory}) — kéo thả file mới để cập nhật`;

    const rangeBadge =
      s.fromDay === 1
        ? `Tính đến ngày ${s.cutoffDay}/${mm} (${s.selectedDaysCount} ngày)`
        : `Từ ngày ${s.fromDay} đến ${s.cutoffDay}/${mm} (${s.selectedDaysCount} ngày)`;

    const extraBadges = [];
    if (state.unparsedHourCount > 0) {
      extraBadges.push(`<span class="meta-badge warn">⚠️ ${fmtInt(state.unparsedHourCount)} cuộn chưa rõ Giờ SX</span>`);
    }
    if (state.skippedCaNoteCount > 0) {
      extraBadges.push(
        `<button type="button" id="btnViewSkippedCa" class="meta-badge warn clickable" title="Bấm để xem mã cuộn bị bỏ qua">⚠️ ${fmtInt(state.skippedCaNoteCount)} cuộn bỏ qua (sai Ghi chú Ca) — Xem mã cuộn</button>`
      );
    }

    el.sheetMetaBadges.innerHTML = `
      <span class="meta-badge">${s.factory} (${s.shifts.join(' / ')})</span>
      <span class="meta-badge">Kế hoạch tháng: ${fmtInt(state.monthlyTarget)} kg</span>
      <span class="meta-badge">${rangeBadge}</span>
      <span class="meta-badge">${fmtInt(s.validCaRollCount)} cuộn</span>
      ${extraBadges.join('')}
    `;

    const btnSkipped = document.getElementById('btnViewSkippedCa');
    if (btnSkipped) {
      btnSkipped.addEventListener('click', () => {
        el.selAuditMode.value = 'skipped';
        renderAuditTable();
        switchTab('audit');
      });
    }
  }

  // 4 KPI cards (removed "Ca dẫn đầu" as requested)
  function renderKpiStrip() {
    const s = state.summary;
    const t = s.totals;
    const xeoShare = t.totalSL > 0 ? (t.totalXeo / t.totalSL) * 100 : 0;
    const mauShare = t.totalSL > 0 ? (t.totalMau / t.totalSL) * 100 : 0;
    const avgDay = s.selectedDaysCount > 0 ? t.totalSL / s.selectedDaysCount : 0;
    const rangePhrase = getRangePhrase();

    el.kpiStrip.innerHTML = `
      <div class="kpi-mini-card">
        <div class="kpi-mini-label">Tổng SL ${s.factory} ${rangePhrase}</div>
        <div class="kpi-mini-val">${fmtInt(t.totalSL)} kg</div>
        <div class="kpi-mini-sub">${s.selectedDaysCount} ngày • TB/ngày: ${fmtInt(avgDay)} kg</div>
      </div>
      <div class="kpi-mini-card">
        <div class="kpi-mini-label">Đạt kế hoạch (${s.selectedDaysCount} ngày)</div>
        <div class="kpi-mini-val" style="color:${s.cumRate >= 1 ? '#15803d' : '#c00000'}">${fmtPct2(s.cumRate)}</div>
        <div class="kpi-mini-sub">Chênh lệch: ${s.cumDiff >= 0 ? '+' : ''}${fmtInt(s.cumDiff)} kg</div>
      </div>
      <div class="kpi-mini-card">
        <div class="kpi-mini-label">Tổng Xeo (Medium)</div>
        <div class="kpi-mini-val">${fmtInt(t.totalXeo)} kg</div>
        <div class="kpi-mini-sub">${xeoShare.toFixed(1).replace('.', ',')}% tổng SL</div>
      </div>
      <div class="kpi-mini-card">
        <div class="kpi-mini-label">Tổng Màu (Testliner)</div>
        <div class="kpi-mini-val">${fmtInt(t.totalMau)} kg</div>
        <div class="kpi-mini-sub">${mauShare.toFixed(1).replace('.', ',')}% tổng SL</div>
      </div>
    `;
  }

  function renderMainTable() {
    const s = state.summary;
    const t = s.totals;
    const [sh1, sh2, sh3] = s.shifts;

    el.kpiDiffVal.textContent = fmtInt(s.cumDiff);
    el.kpiDiffVal.classList.toggle('positive', s.cumDiff >= 0);

    el.kpiTargetVal.textContent = fmtInt(s.dailyTarget);

    if (s.remainingDays <= 0) {
      el.lblRemainingTarget.innerHTML = 'SL TB/ngày còn lại<br />cần chạy (Hết tháng)';
      el.valRemainingTarget.textContent = s.remainingSL <= 0 ? 'Đã hoàn thành' : `Thiếu ${fmtInt(s.remainingSL)} kg`;
      el.valRemainingTarget.classList.toggle('done', s.remainingSL <= 0);
    } else if (s.remainingSL <= 0) {
      el.lblRemainingTarget.innerHTML = `SL TB/ngày còn lại<br />cần chạy (${s.remainingDays} ngày)`;
      el.valRemainingTarget.textContent = '0 kg/ngày (Đạt KH)';
      el.valRemainingTarget.classList.add('done');
    } else {
      el.lblRemainingTarget.innerHTML = `SL TB/ngày còn lại<br />cần chạy (${s.remainingDays} ngày)`;
      el.valRemainingTarget.textContent = `${fmtInt(s.remainingDailyTarget)} kg/ngày`;
      el.valRemainingTarget.classList.remove('done');
    }

    const rowsHtml = s.displayDays
      .map((d) => {
        const isFuture = !d.inRange;
        const c1 = d.shifts[sh1];
        const c2 = d.shifts[sh2];
        const c3 = d.shifts[sh3];
        const tot1 = fmtNonZeroDec1(c1.total);
        const tot2 = fmtNonZeroDec1(c2.total);
        const tot3 = fmtNonZeroDec1(c3.total);
        const arrowCls = d.arrow === '↑' ? 'arrow-up' : d.arrow === '↓' ? 'arrow-down' : '';

        return `
          <tr class="${isFuture ? 'row-future' : ''}">
            <td class="cell-day">${d.day}</td>
            <td>${fmtNonZeroDec1(c1.xeo)}</td>
            <td>${fmtNonZeroDec1(c1.mau)}</td>
            <td class="cell-ca-total ${tot1 ? 'cell-yellow' : ''}">${tot1}</td>
            <td>${fmtNonZeroDec1(c2.xeo)}</td>
            <td>${fmtNonZeroDec1(c2.mau)}</td>
            <td class="cell-ca-total ${tot2 ? 'cell-yellow' : ''}">${tot2}</td>
            <td>${fmtNonZeroDec1(c3.xeo)}</td>
            <td>${fmtNonZeroDec1(c3.mau)}</td>
            <td class="cell-ca-total ${tot3 ? 'cell-yellow' : ''}">${tot3}</td>
            <td class="cell-total-sl">${fmtNonZeroDec1(d.totalSL)}</td>
            <td>${fmtNonZeroDec1(d.totalXeo)}</td>
            <td>${fmtNonZeroDec1(d.totalMau)}</td>
            <td class="cell-day">${d.day}</td>
            <td class="cell-td">${fmtPct1(d.tdSL)}</td>
            <td class="cell-td">${fmtPct1(d.tdTG)}</td>
            <td class="cell-rate">${d.cumRate !== null ? fmtPct2(d.cumRate) : ''}</td>
            <td class="cell-delta">${d.dayDelta !== null ? fmtPct0(d.dayDelta) : ''}</td>
            <td class="cell-arrow ${arrowCls}">${d.arrow}</td>
          </tr>
        `;
      })
      .join('');

    el.pm2Tbody.innerHTML = rowsHtml + `<tr class="row-gap"><td colspan="19"></td></tr>`;

    const t1 = t.shifts[sh1];
    const t2 = t.shifts[sh2];
    const t3 = t.shifts[sh3];

    el.pm2Tfoot.innerHTML = `
      <tr>
        <td class="foot-blank"></td>
        <td>${fmtDec1(t1.xeo)}</td>
        <td class="foot-green">${fmtDec1(t1.mau)}</td>
        <td class="foot-red">${fmtDec1(t1.total)}</td>
        <td>${fmtDec1(t2.xeo)}</td>
        <td class="foot-green">${fmtDec1(t2.mau)}</td>
        <td class="foot-red">${fmtDec1(t2.total)}</td>
        <td>${fmtDec1(t3.xeo)}</td>
        <td class="foot-green">${fmtDec1(t3.mau)}</td>
        <td class="foot-red">${fmtDec1(t3.total)}</td>
        <td class="foot-grand">${fmtDec1(t.totalSL)}</td>
        <td>${fmtDec1(t.totalXeo)}</td>
        <td>${fmtDec1(t.totalMau)}</td>
        <td class="foot-blank" colspan="6"></td>
      </tr>
    `;
  }

  function renderAnalytics() {
    const s = state.summary;
    const chartDays = s.displayDays;
    const activeDays = chartDays.filter((d) => d.inRange);
    const maxVal = Math.max(s.dailyTarget * 1.15, ...activeDays.map((d) => d.totalSL), 1000);

    el.chartDailyHint.textContent = `Khoảng ngày ${s.fromDay}–${s.cutoffDay} • Đường nét đứt: Kế hoạch ${fmtInt(s.dailyTarget)} kg/ngày`;

    const svgW = 980;
    const svgH = 290;
    const padL = 68;
    const padR = 20;
    const padT = 22;
    const padB = 34;
    const plotW = svgW - padL - padR;
    const plotH = svgH - padT - padB;
    const step = plotW / Math.max(1, chartDays.length);
    const barW = Math.max(10, Math.min(36, step * 0.68));

    const yFor = (val) => padT + plotH - (val / maxVal) * plotH;
    const targetY = yFor(s.dailyTarget);

    let gridLines = '';
    for (let i = 0; i <= 4; i++) {
      const v = (maxVal * i) / 4;
      const y = yFor(v);
      gridLines += `
        <line x1="${padL}" y1="${y}" x2="${svgW - padR}" y2="${y}" stroke="#e2e8f0" stroke-width="1" />
        <text x="${padL - 8}" y="${y + 4}" text-anchor="end" font-size="11" fill="#64748b">${fmtInt(v / 1000)}T</text>
      `;
    }

    const bars = chartDays
      .map((d, idx) => {
        const cx = padL + idx * step + step / 2;
        const x = cx - barW / 2;
        if (!d.inRange || d.totalSL <= 0) {
          return `<text x="${cx}" y="${svgH - 12}" text-anchor="middle" font-size="10.5" fill="#94a3b8">${d.day}</text>`;
        }
        const y = yFor(d.totalSL);
        const h = Math.max(2, padT + plotH - y);
        const fill = d.totalSL >= s.dailyTarget ? '#0b5ed7' : '#f59e0b';
        return `
          <g>
            <title>Ngày ${d.day}: ${fmtInt(d.totalSL)} kg (Xeo: ${fmtInt(d.totalXeo)}, Màu: ${fmtInt(d.totalMau)})</title>
            <rect x="${x}" y="${y}" width="${barW}" height="${h}" rx="3" fill="${fill}" />
            <text x="${cx}" y="${svgH - 12}" text-anchor="middle" font-size="10.5" fill="#334155">${d.day}</text>
          </g>
        `;
      })
      .join('');

    el.dailyChartWrap.innerHTML = `
      <svg viewBox="0 0 ${svgW} ${svgH}" style="width:100%;min-width:740px;height:auto;display:block">
        ${gridLines}
        ${bars}
        <line x1="${padL}" y1="${targetY}" x2="${svgW - padR}" y2="${targetY}" stroke="#dc2626" stroke-width="2" stroke-dasharray="6 4" />
        <text x="${svgW - padR}" y="${targetY - 6}" text-anchor="end" font-size="11" font-weight="700" fill="#dc2626">
          KH: ${fmtInt(s.dailyTarget)} kg
        </text>
      </svg>
    `;

    // Shift Comparison Table (includes SL giấy mỏng <= 125 & SL giấy dày > 125)
    const t = s.totals;
    el.shiftSummaryTitle.textContent = `Cơ cấu sản lượng theo Ca (${s.shifts.join(' / ')})`;

    const thinRateTotal = t.totalSL > 0 ? t.totalThin / t.totalSL : 0;
    const thickRateTotal = t.totalSL > 0 ? t.totalThick / t.totalSL : 0;

    el.shiftSummaryWrap.innerHTML = `
      <table class="data-table">
        <thead>
          <tr>
            <th>Ca SX</th>
            <th class="num">Xeo (kg)</th>
            <th class="num">Màu (kg)</th>
            <th class="num">SL giấy mỏng (≤125)</th>
            <th class="num">SL giấy dày (&gt;125)</th>
            <th class="num">Tổng (kg)</th>
            <th class="num">Tỷ trọng</th>
          </tr>
        </thead>
        <tbody>
          ${s.shifts
            .map((sh) => {
              const b = t.shifts[sh];
              const pct = t.totalSL > 0 ? b.total / t.totalSL : 0;
              return `
                <tr>
                  <td><strong>Ca ${sh}</strong></td>
                  <td class="num">${fmtInt(b.xeo)}</td>
                  <td class="num">${fmtInt(b.mau)}</td>
                  <td class="num text-thin">${fmtInt(b.thin)}</td>
                  <td class="num text-thick">${fmtInt(b.thick)}</td>
                  <td class="num"><strong>${fmtInt(b.total)}</strong></td>
                  <td class="num">${fmtPct2(pct)}</td>
                </tr>
              `;
            })
            .join('')}
        </tbody>
        <tfoot>
          <tr>
            <td>Tổng cộng</td>
            <td class="num">${fmtInt(t.totalXeo)}</td>
            <td class="num">${fmtInt(t.totalMau)}</td>
            <td class="num text-thin">${fmtInt(t.totalThin)} (${fmtPct1(thinRateTotal)})</td>
            <td class="num text-thick">${fmtInt(t.totalThick)} (${fmtPct1(thickRateTotal)})</td>
            <td class="num">${fmtInt(t.totalSL)}</td>
            <td class="num">100,00%</td>
          </tr>
        </tfoot>
      </table>
    `;

    // Grade & GSM breakdown
    el.gradeBreakdownWrap.innerHTML = `
      <table class="data-table">
        <thead>
          <tr>
            <th>Loại giấy</th>
            <th class="num">Định lượng</th>
            <th class="num">Phân loại</th>
            <th class="num">Số cuộn</th>
            <th class="num">Xeo (kg)</th>
            <th class="num">Màu (kg)</th>
            <th class="num">Tổng (kg)</th>
          </tr>
        </thead>
        <tbody>
          ${s.grades
            .map((g) => {
              const kind =
                g.gsm > 0
                  ? g.gsm <= THIN_GSM_MAX
                    ? '<span class="text-thin">Mỏng</span>'
                    : '<span class="text-thick">Dày</span>'
                  : '-';
              return `
                <tr>
                  <td><strong>${escapeHtml(g.grade)}</strong></td>
                  <td class="num">${g.gsm || '-'}</td>
                  <td class="num">${kind}</td>
                  <td class="num">${fmtInt(g.rolls)}</td>
                  <td class="num">${fmtInt(g.xeo)}</td>
                  <td class="num">${fmtInt(g.mau)}</td>
                  <td class="num"><strong>${fmtInt(g.total)}</strong></td>
                </tr>
              `;
            })
            .join('')}
        </tbody>
      </table>
    `;
  }

  function renderAuditTable() {
    const mode = el.selAuditMode.value;
    const dayFilter = el.selAuditDay.value;
    const factory = state.factory;

    if (mode === 'skipped') {
      const allSkipped = state.skippedCaNoteRows || [];
      if (!allSkipped.length) {
        if (state.skippedCaNoteCount > 0) {
          el.auditTableWrap.innerHTML = `
            <div style="padding:24px;color:#92400e;background:#fffbeb;text-align:center;">
              <p style="margin:0 0 10px;">
                Phát hiện <strong>${fmtInt(state.skippedCaNoteCount)} cuộn</strong> bị bỏ qua (sai Ghi chú Ca), nhưng dữ liệu này đang được mở từ bộ nhớ đệm bản cũ nên chưa lưu danh sách mã cuộn.
              </p>
              <button type="button" id="btnReloadSkippedFile" class="btn btn-primary">
                📂 Chọn lại file Excel để xem mã cuộn
              </button>
            </div>
          `;
          const btnReload = document.getElementById('btnReloadSkippedFile');
          if (btnReload) btnReload.addEventListener('click', () => el.fileInput.click());
        } else {
          el.auditTableWrap.innerHTML = `<div style="padding:20px;color:#64748b;text-align:center;">Không có cuộn nào bị bỏ qua do sai Ghi chú Ca.</div>`;
        }
        return;
      }
      const skippedRows =
        dayFilter === 'ALL'
          ? allSkipped
          : allSkipped.filter((r) => r.dayIn === Number(dayFilter));
      if (!skippedRows.length) {
        el.auditTableWrap.innerHTML = `<div style="padding:20px;color:#64748b;text-align:center;">Không có cuộn sai Ghi chú Ca nào trong ngày ${escapeHtml(dayFilter)}.</div>`;
        return;
      }
      el.auditTableWrap.innerHTML = `
        <table class="data-table">
          <thead>
            <tr>
              <th>Dòng</th>
              <th>Mã cuộn</th>
              <th>Máy</th>
              <th>Loại</th>
              <th>Giấy</th>
              <th class="num">Trọng lượng</th>
              <th>Ngày NK</th>
              <th>Giờ SX</th>
              <th>CA</th>
              <th>Ghi chú Ca (lỗi)</th>
            </tr>
          </thead>
          <tbody>
            ${skippedRows
              .map(
                (r) => `
                <tr>
                  <td>${r.rowNum}</td>
                  <td><code>${escapeHtml(r.code || '-')}</code></td>
                  <td>${escapeHtml(r.machine ? 'PM' + r.machine : '-')}</td>
                  <td>${escapeHtml(r.grade)} ${r.gsm || ''}</td>
                  <td>${r.paperType === 'medium' ? 'Xeo' : 'Màu'}</td>
                  <td class="num"><strong>${fmtDec1(r.weight)}</strong></td>
                  <td>${String(r.dayIn).padStart(2, '0')}/${String(r.month).padStart(2, '0')}</td>
                  <td>${escapeHtml(r.hourStr)}</td>
                  <td>${escapeHtml(r.caRaw || '-')}</td>
                  <td><span class="tag tag-split">${escapeHtml(r.caNote)}</span></td>
                </tr>
              `
              )
              .join('')}
          </tbody>
        </table>
      `;
      return;
    }

    const activeRows = getActiveRows();

    const filtered = [];
    for (const r of activeRows) {
      const isEarly = r.uDay !== r.dayIn;
      if (mode === 'special' && !r.isSplit && !isEarly) continue;
      if (mode === 'split' && !r.isSplit) continue;
      if (mode === 'early' && !isEarly) continue;
      if (dayFilter !== 'ALL') {
        const dNum = Number(dayFilter);
        if (r.tDay !== dNum && r.uDay !== dNum) continue;
      } else {
        const in1 = r.tDay >= state.fromDay && r.tDay <= state.cutoffDay;
        const in2 = r.isSplit && r.uDay >= state.fromDay && r.uDay <= state.cutoffDay;
        if (!in1 && !in2) continue;
      }
      filtered.push(r);
      if (filtered.length >= 500) break;
    }

    if (!filtered.length) {
      el.auditTableWrap.innerHTML = `<div style="padding:20px;color:#64748b;text-align:center;">Không có cuộn nào khớp bộ lọc.</div>`;
      return;
    }

    el.auditTableWrap.innerHTML = `
      <table class="data-table">
        <thead>
          <tr>
            <th>Dòng</th>
            <th>Mã cuộn</th>
            <th>Loại</th>
            <th>Giấy</th>
            <th class="num">Trọng lượng</th>
            <th>Ngày NK</th>
            <th>Giờ SX</th>
            <th>CA</th>
            <th>Ghi chú Ca</th>
            <th class="num">Ngày T (Ca 1)</th>
            <th class="num">Ngày U (Ca 2)</th>
            <th>Phân loại</th>
          </tr>
        </thead>
        <tbody>
          ${filtered
            .map((r) => {
              const isEarly = r.uDay !== r.dayIn;
              const s1 = formatShiftName(r.baseShift1, factory);
              const s2 = r.baseShift2 ? formatShiftName(r.baseShift2, factory) : '';
              const tag = r.isSplit
                ? `<span class="tag tag-split">Chia % (${r.pct1}% ${s1} → Ng.${r.tDay} | ${100 - r.pct1}% ${s2} → Ng.${r.uDay})</span>`
                : isEarly
                ? `<span class="tag tag-early">00–06h (SA/AM) lùi ngày (${r.dayIn} → ${r.uDay})</span>`
                : `<span class="tag tag-normal">Thường</span>`;
              return `
                <tr>
                  <td>${r.rowNum}</td>
                  <td><code>${escapeHtml(r.code)}</code></td>
                  <td>${escapeHtml(r.grade)} ${r.gsm || ''}</td>
                  <td>${r.paperType === 'medium' ? 'Xeo' : 'Màu'}</td>
                  <td class="num"><strong>${fmtInt(r.weight)}</strong></td>
                  <td>${String(r.dayIn).padStart(2, '0')}/${String(r.month).padStart(2, '0')}</td>
                  <td>${escapeHtml(r.hourStr)}</td>
                  <td>${escapeHtml(r.caRaw || String(r.caNum))}</td>
                  <td><strong>${escapeHtml(r.caNote)}</strong></td>
                  <td class="num">${r.tDay}</td>
                  <td class="num">${r.uDay}</td>
                  <td>${tag}</td>
                </tr>
              `;
            })
            .join('')}
        </tbody>
      </table>
    `;
  }

  function switchTab(tabName) {
    state.activeTab = tabName;
    document.querySelectorAll('.tab-btn').forEach((btn) => {
      const active = btn.dataset.tab === tabName;
      btn.classList.toggle('active', active);
      btn.setAttribute('aria-selected', String(active));
    });

    if (!state.rows.length) return;
    el.reportView.classList.toggle('hidden', tabName !== 'report');
    el.analyticsView.classList.toggle('hidden', tabName !== 'analytics');
    el.auditView.classList.toggle('hidden', tabName !== 'audit');
  }

  function populateDropdowns() {
    el.selFromDay.innerHTML = '';
    el.selCutoffDay.innerHTML = '';
    el.selAuditDay.innerHTML = '<option value="ALL">Trong khoảng đã chọn</option>';
    for (let d = 1; d <= state.daysInMonth; d++) {
      const optFrom = document.createElement('option');
      optFrom.value = String(d);
      optFrom.textContent = `Ngày ${d}`;
      el.selFromDay.appendChild(optFrom);

      const optTo = document.createElement('option');
      optTo.value = String(d);
      optTo.textContent = `Ngày ${d}`;
      el.selCutoffDay.appendChild(optTo);

      const optAudit = document.createElement('option');
      optAudit.value = String(d);
      optAudit.textContent = `Ngày ${d}`;
      el.selAuditDay.appendChild(optAudit);
    }
    el.selFromDay.value = String(state.fromDay);
    el.selFromDay.disabled = false;

    el.selCutoffDay.value = String(state.cutoffDay);
    el.selCutoffDay.disabled = false;

    const autoOpt = el.selFactoryOverride.querySelector('option[value="AUTO"]');
    if (autoOpt) autoOpt.textContent = `Tự nhận diện (${state.detectedFactory})`;
    const allOpt = el.selFactoryOverride.querySelector('option[value="ALL"]');
    if (allOpt) allOpt.hidden = !state.hasBothFactories;
    el.selFactoryOverride.value = state.factoryOverride;
    el.selFactoryOverride.disabled = false;
  }

  // Export & Copy
  function exportToExcel() {
    if (!state.summary) return;
    const s = state.summary;
    const t = s.totals;
    const [sh1, sh2, sh3] = s.shifts;
    const mm = String(state.month).padStart(2, '0');
    const title = el.reportTitle.textContent;
    const rangePhrase = getRangePhrase();

    const aoa = [
      [title],
      [
        'Ngày',
        `SL Ca ${sh1}`, '', '',
        `SL Ca ${sh2}`, '', '',
        `SL Ca ${sh3}`, '', '',
        'Tổng SL',
        'Tổng Xeo',
        'Tổng màu',
        'Ngày',
        'TĐ SL',
        'TĐ TG',
        `SL lũy kế chênh lệch so với kế hoạch ${rangePhrase}`,
        'Tỷ lệ hoàn thành mục tiêu ngày',
        'Mục tiêu SL TB/ngày',
        '',
      ],
      [
        '',
        'Xeo', 'Màu', 'Tổng',
        'Xeo', 'Màu', 'Tổng',
        'Xeo', 'Màu', 'Tổng',
        '', '', '', '', '', '',
        Math.round(s.cumDiff),
        '',
        Math.round(s.dailyTarget),
        '',
      ],
    ];

    for (const d of s.displayDays) {
      const active = d.inRange;
      const c1 = d.shifts[sh1];
      const c2 = d.shifts[sh2];
      const c3 = d.shifts[sh3];
      aoa.push([
        d.day,
        c1.xeo > 0 ? Math.round(c1.xeo) : '',
        c1.mau > 0 ? Math.round(c1.mau) : '',
        c1.total > 0 ? Math.round(c1.total) : '',
        c2.xeo > 0 ? Math.round(c2.xeo) : '',
        c2.mau > 0 ? Math.round(c2.mau) : '',
        c2.total > 0 ? Math.round(c2.total) : '',
        c3.xeo > 0 ? Math.round(c3.xeo) : '',
        c3.mau > 0 ? Math.round(c3.mau) : '',
        c3.total > 0 ? Math.round(c3.total) : '',
        d.totalSL > 0 ? Math.round(d.totalSL) : '',
        d.totalXeo > 0 ? Math.round(d.totalXeo) : '',
        d.totalMau > 0 ? Math.round(d.totalMau) : '',
        d.day,
        Number(d.tdSL.toFixed(3)),
        Number(d.tdTG.toFixed(3)),
        active && d.cumRate !== null ? Number(d.cumRate.toFixed(4)) : '',
        active && d.dayDelta !== null ? Number(d.dayDelta.toFixed(4)) : '',
        active ? d.arrow : '',
      ]);
    }

    const t1 = t.shifts[sh1];
    const t2 = t.shifts[sh2];
    const t3 = t.shifts[sh3];
    aoa.push([]);
    aoa.push([
      '',
      Math.round(t1.xeo), Math.round(t1.mau), Math.round(t1.total),
      Math.round(t2.xeo), Math.round(t2.mau), Math.round(t2.total),
      Math.round(t3.xeo), Math.round(t3.mau), Math.round(t3.total),
      Math.round(t.totalSL), Math.round(t.totalXeo), Math.round(t.totalMau),
    ]);

    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws['!merges'] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: 12 } },
      { s: { r: 1, c: 1 }, e: { r: 1, c: 3 } },
      { s: { r: 1, c: 4 }, e: { r: 1, c: 6 } },
      { s: { r: 1, c: 7 }, e: { r: 1, c: 9 } },
      { s: { r: 1, c: 17 }, e: { r: 2, c: 17 } },
      { s: { r: 1, c: 18 }, e: { r: 1, c: 19 } },
      { s: { r: 2, c: 18 }, e: { r: 2, c: 19 } },
    ];

    // Apply percentage number formats (1 decimal for TĐ SL & TĐ TG)
    const setFmt = (r, c, z) => {
      const addr = XLSX.utils.encode_cell({ r, c });
      if (ws[addr] && typeof ws[addr].v === 'number') ws[addr].z = z;
    };
    setFmt(2, 16, '#,##0');
    setFmt(2, 17, '0.00%');
    setFmt(2, 18, '#,##0');
    for (let i = 0; i < s.displayDays.length; i++) {
      const r = 3 + i;
      setFmt(r, 14, '0.0%');
      setFmt(r, 15, '0.0%');
      setFmt(r, 16, '0.00%');
      setFmt(r, 17, '0%');
    }

    const rangeSuffix =
      state.fromDay > 1 || state.cutoffDay < state.daysInMonth
        ? `_ngay_${state.fromDay}-${state.cutoffDay}`
        : '';
    const safeFactoryName = s.factory.replace(/\+/g, '_');
    const fileOut = `SL_${safeFactoryName}_${mm}_${state.year}${rangeSuffix}.xlsx`;

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, `SL ${s.factory}`);
    XLSX.writeFile(wb, fileOut);
    showToast(`Đã xuất file ${fileOut}`);
  }

  async function copyTableToClipboard() {
    if (!state.summary) return;
    const s = state.summary;
    const t = s.totals;
    const [sh1, sh2, sh3] = s.shifts;
    const rangePhrase = getRangePhrase();
    const lines = [];
    lines.push([el.reportTitle.textContent].join('\t'));
    lines.push([
      'Ngày',
      `${sh1} Xeo`, `${sh1} Màu`, `${sh1} Tổng`,
      `${sh2} Xeo`, `${sh2} Màu`, `${sh2} Tổng`,
      `${sh3} Xeo`, `${sh3} Màu`, `${sh3} Tổng`,
      'Tổng SL', 'Tổng Xeo', 'Tổng màu',
      'Ngày', 'TĐ SL', 'TĐ TG',
      `Tỷ lệ HT ${rangePhrase}`, 'Chênh lệch ngày', ''
    ].join('\t'));

    for (const d of s.displayDays) {
      const c1 = d.shifts[sh1];
      const c2 = d.shifts[sh2];
      const c3 = d.shifts[sh3];
      lines.push([
        d.day,
        fmtNonZeroDec1(c1.xeo), fmtNonZeroDec1(c1.mau), fmtNonZeroDec1(c1.total),
        fmtNonZeroDec1(c2.xeo), fmtNonZeroDec1(c2.mau), fmtNonZeroDec1(c2.total),
        fmtNonZeroDec1(c3.xeo), fmtNonZeroDec1(c3.mau), fmtNonZeroDec1(c3.total),
        fmtNonZeroDec1(d.totalSL), fmtNonZeroDec1(d.totalXeo), fmtNonZeroDec1(d.totalMau),
        d.day, fmtPct1(d.tdSL), fmtPct1(d.tdTG),
        d.cumRate !== null ? fmtPct2(d.cumRate) : '',
        d.dayDelta !== null ? fmtPct0(d.dayDelta) : '',
        d.arrow,
      ].join('\t'));
    }

    const t1 = t.shifts[sh1];
    const t2 = t.shifts[sh2];
    const t3 = t.shifts[sh3];
    lines.push([
      'TỔNG',
      fmtDec1(t1.xeo), fmtDec1(t1.mau), fmtDec1(t1.total),
      fmtDec1(t2.xeo), fmtDec1(t2.mau), fmtDec1(t2.total),
      fmtDec1(t3.xeo), fmtDec1(t3.mau), fmtDec1(t3.total),
      fmtDec1(t.totalSL), fmtDec1(t.totalXeo), fmtDec1(t.totalMau),
    ].join('\t'));

    try {
      await navigator.clipboard.writeText(lines.join('\n'));
      showToast('Đã copy toàn bộ bảng thống kê!');
    } catch {
      showToast('Trình duyệt không cho phép copy tự động — hãy bấm Xuất Excel.');
    }
  }

  // IndexedDB persistence for last loaded dataset
  function openIdb() {
    return new Promise((resolve, reject) => {
      if (!window.indexedDB) return reject(new Error('No IndexedDB'));
      const req = indexedDB.open(IDB_NAME, 1);
      req.onupgradeneeded = () => {
        if (!req.result.objectStoreNames.contains(IDB_STORE)) {
          req.result.createObjectStore(IDB_STORE);
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }

  async function saveDatasetToIdb(payload) {
    try {
      const db = await openIdb();
      const tx = db.transaction(IDB_STORE, 'readwrite');
      tx.objectStore(IDB_STORE).put(payload, IDB_KEY);
    } catch {
      // Ignore storage errors
    }
  }

  async function loadDatasetFromIdb() {
    try {
      const db = await openIdb();
      return await new Promise((resolve) => {
        const tx = db.transaction(IDB_STORE, 'readonly');
        const req = tx.objectStore(IDB_STORE).get(IDB_KEY);
        req.onsuccess = () => resolve(req.result || null);
        req.onerror = () => resolve(null);
      });
    } catch {
      return null;
    }
  }

  // Core buffer loader (used by handleFile and tests)
  function loadBuffer(buf, fileName) {
    if (typeof XLSX === 'undefined') {
      throw new Error('Thiếu thư viện đọc Excel (libs/xlsx.full.min.js).');
    }
    const result = parseWorkbookToRows(buf);
    const nowStr = new Date().toLocaleString('vi-VN');

    state.fileName = fileName;
    state.loadedAt = nowStr;
    state.rows = result.rows;
    state.detectedFactory = result.detectedFactory;
    state.hasBothFactories = Boolean(result.hasBothFactories);
    state.unparsedHourCount = result.unparsedHourCount || 0;
    state.skippedCaNoteCount = result.skippedCaNoteCount || 0;
    state.skippedCaNoteRows = result.skippedCaNoteRows || [];
    state.factoryOverride = 'AUTO';
    state.factory = result.detectedFactory;
    state.shifts = FACTORY_CONFIG[result.detectedFactory].shifts;
    state.year = result.year;
    state.month = result.month;
    state.daysInMonth = result.daysInMonth;
    state.fromDay = 1;
    state.cutoffDay = result.maxDataDay;

    state.monthlyTarget = loadFactoryTarget(state.factory);
    el.inpMonthlyTarget.value = fmtInt(state.monthlyTarget);

    populateDropdowns();
    renderAll();

    saveDatasetToIdb({
      fileName: state.fileName,
      loadedAt: state.loadedAt,
      rows: state.rows,
      detectedFactory: state.detectedFactory,
      hasBothFactories: state.hasBothFactories,
      unparsedHourCount: state.unparsedHourCount,
      skippedCaNoteCount: state.skippedCaNoteCount,
      skippedCaNoteRows: state.skippedCaNoteRows,
      factoryOverride: state.factoryOverride,
      year: state.year,
      month: state.month,
      daysInMonth: state.daysInMonth,
      fromDay: state.fromDay,
      cutoffDay: state.cutoffDay,
    });

    const bothHint = state.hasBothFactories ? ' (file có cả PM1 & PM2, đang lọc theo ' + state.factory + ')' : '';
    showToast(`Nhận diện ${state.factory}: Đã tổng hợp ${fmtInt(state.summary.rollCount)} cuộn từ "${fileName}"${bothHint}`);
    return result;
  }

  // File loading handler
  async function handleFile(file) {
    if (!file) return;
    if (typeof XLSX === 'undefined') {
      showToast('Thiếu thư viện đọc Excel (libs/xlsx.full.min.js).');
      return;
    }

    el.dropZoneText.textContent = `Đang đọc file ${file.name}...`;
    await new Promise((r) => setTimeout(r, 20));
    try {
      const buf = await file.arrayBuffer();
      loadBuffer(buf, file.name);
    } catch (err) {
      console.error(err);
      el.dropZoneText.innerHTML = `Kéo &amp; thả file xuất PM (<strong>PM1</strong> hoặc <strong>PM2</strong>) vào đây hoặc bấm <strong>Chọn file</strong>`;
      showToast(err.message || 'Không thể đọc file Excel.');
    }
  }

  // Wire UI Events
  function bindEvents() {
    const triggerPick = () => el.fileInput.click();
    el.btnChooseFile.addEventListener('click', triggerPick);
    el.btnEmptyChoose.addEventListener('click', triggerPick);
    el.dropZone.addEventListener('click', triggerPick);
    el.dropZone.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' || e.key === ' ') {
        e.preventDefault();
        triggerPick();
      }
    });

    el.fileInput.addEventListener('change', async (e) => {
      const file = e.target.files && e.target.files[0];
      if (file) await handleFile(file);
      e.target.value = '';
    });

    ['dragenter', 'dragover'].forEach((evt) => {
      window.addEventListener(evt, (e) => {
        e.preventDefault();
        el.dropZone.classList.add('drag-over');
      });
    });
    ['dragleave', 'drop'].forEach((evt) => {
      window.addEventListener(evt, (e) => {
        e.preventDefault();
        if (evt === 'drop') {
          el.dropZone.classList.remove('drag-over');
          const file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
          if (file) handleFile(file);
        } else if (!e.relatedTarget) {
          el.dropZone.classList.remove('drag-over');
        }
      });
    });

    el.inpMonthlyTarget.addEventListener('input', () => {
      const val = parseNumericInput(el.inpMonthlyTarget.value);
      if (val > 0) {
        state.monthlyTarget = val;
        saveFactoryTarget(getActiveFactory(), val);
        if (state.rows.length) renderAll();
      }
    });
    el.inpMonthlyTarget.addEventListener('blur', () => {
      el.inpMonthlyTarget.value = fmtInt(state.monthlyTarget);
    });

    el.selFromDay.addEventListener('change', () => {
      state.fromDay = Number(el.selFromDay.value) || 1;
      if (state.fromDay > state.cutoffDay) {
        state.cutoffDay = state.fromDay;
        el.selCutoffDay.value = String(state.cutoffDay);
      }
      renderAll();
    });

    el.selCutoffDay.addEventListener('change', () => {
      state.cutoffDay = Number(el.selCutoffDay.value) || state.daysInMonth;
      if (state.cutoffDay < state.fromDay) {
        state.fromDay = state.cutoffDay;
        el.selFromDay.value = String(state.fromDay);
      }
      renderAll();
    });

    el.selFactoryOverride.addEventListener('change', () => {
      state.factoryOverride = el.selFactoryOverride.value;
      const activeFactory = getActiveFactory();
      state.monthlyTarget = loadFactoryTarget(activeFactory);
      el.inpMonthlyTarget.value = fmtInt(state.monthlyTarget);
      if (state.rows.length) renderAll();
    });

    document.querySelectorAll('.tab-btn').forEach((btn) => {
      btn.addEventListener('click', () => switchTab(btn.dataset.tab));
    });

    el.selAuditMode.addEventListener('change', renderAuditTable);
    el.selAuditDay.addEventListener('change', renderAuditTable);

    el.btnCopyTable.addEventListener('click', copyTableToClipboard);
    el.btnExportXlsx.addEventListener('click', exportToExcel);
    el.btnPrint.addEventListener('click', () => window.print());
  }

  async function init() {
    state.monthlyTarget = loadFactoryTarget('PM2');
    el.inpMonthlyTarget.value = fmtInt(state.monthlyTarget);

    bindEvents();

    const cached = await loadDatasetFromIdb();
    if (cached && Array.isArray(cached.rows) && cached.rows.length && cached.rows[0].baseShift1) {
      state.fileName = cached.fileName;
      state.loadedAt = cached.loadedAt;
      state.rows = cached.rows;
      state.detectedFactory = cached.detectedFactory || 'PM2';
      state.hasBothFactories = Boolean(cached.hasBothFactories);
      state.unparsedHourCount = cached.unparsedHourCount || 0;
      state.skippedCaNoteCount = cached.skippedCaNoteCount || 0;
      state.skippedCaNoteRows = cached.skippedCaNoteRows || [];
      state.factoryOverride = cached.factoryOverride || 'AUTO';
      state.factory = getActiveFactory();
      state.shifts = FACTORY_CONFIG[state.factory].shifts;
      state.year = cached.year;
      state.month = cached.month;
      state.daysInMonth = cached.daysInMonth;
      state.fromDay = cached.fromDay || 1;
      state.cutoffDay = cached.cutoffDay;
      state.monthlyTarget = loadFactoryTarget(state.factory);
      el.inpMonthlyTarget.value = fmtInt(state.monthlyTarget);
      populateDropdowns();
      renderAll();
    }
  }

  window.__PM2_APP__ = {
    state,
    parseWorkbookToRows,
    parseProductionHour,
    computeSummary,
    handleFile,
    loadBuffer,
  };

  init();
})();
