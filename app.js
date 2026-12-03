/* global XLSX */
(() => {
  'use strict';

  const STORAGE_TARGET_KEY = 'pm2_monthly_target_v1';
  const IDB_NAME = 'pm2_stats_desktop_db';
  const IDB_STORE = 'datasets';
  const IDB_KEY = 'latest_dataset';
  const SHIFTS = ['A2', 'B2', 'C2'];

  const state = {
    fileName: '',
    loadedAt: '',
    rows: [],
    machines: [],
    machineFilter: 'ALL',
    year: 2026,
    month: 11,
    daysInMonth: 30,
    cutoffDay: 30,
    monthlyTarget: 21000000,
    summary: null,
    activeTab: 'report',
  };

  // DOM Elements
  const el = {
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
    selCutoffDay: document.getElementById('selCutoffDay'),
    selMachineFilter: document.getElementById('selMachineFilter'),
    emptyState: document.getElementById('emptyState'),
    reportView: document.getElementById('reportView'),
    analyticsView: document.getElementById('analyticsView'),
    auditView: document.getElementById('auditView'),
    kpiStrip: document.getElementById('kpiStrip'),
    reportTitle: document.getElementById('reportTitle'),
    sheetMetaBadges: document.getElementById('sheetMetaBadges'),
    hdrDiffLabel: document.getElementById('hdrDiffLabel'),
    hdrPctLabel: document.getElementById('hdrPctLabel'),
    kpiDiffVal: document.getElementById('kpiDiffVal'),
    kpiRateVal: document.getElementById('kpiRateVal'),
    kpiTargetVal: document.getElementById('kpiTargetVal'),
    pm2Tbody: document.getElementById('pm2Tbody'),
    pm2Tfoot: document.getElementById('pm2Tfoot'),
    dailyChartWrap: document.getElementById('dailyChartWrap'),
    chartDailyHint: document.getElementById('chartDailyHint'),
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

  function fmtPct0(ratio) {
    if (!Number.isFinite(ratio)) return '';
    let pct = Math.round(ratio * 100);
    if (Object.is(pct, -0) || pct === 0) pct = 0;
    return `${pct}%`;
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

    // dd/mm/yyyy or dd-mm-yyyy
    let m = s.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})/);
    if (m) {
      return {
        day: Number(m[1]),
        month: Number(m[2]),
        year: Number(m[3]),
      };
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
  function parseProductionHour(raw) {
    if (raw === null || raw === undefined || raw === '') return null;

    if (typeof raw === 'number' && Number.isFinite(raw)) {
      const frac = raw - Math.floor(raw);
      return Math.floor(frac * 24 + 1e-6) % 24;
    }

    const s = String(raw).trim().toUpperCase();
    if (!s || s === '0') return null;

    const m = s.match(/^(\d{1,2}):(\d{1,2})(?::\d{1,2})?\s*(SA|CH|AM|PM)?$/i);
    if (!m) return null;

    let h = Number(m[1]);
    const suffix = (m[3] || '').toUpperCase();
    if (suffix === 'SA' || suffix === 'AM') {
      if (h === 12) h = 0;
    } else if (suffix === 'CH' || suffix === 'PM') {
      if (h !== 12) h += 12;
    }
    return h % 24;
  }

  function parseSplitShift(caNoteRaw) {
    const s = String(caNoteRaw ?? '').trim().toUpperCase();
    if (!s) return null;

    if (SHIFTS.includes(s)) {
      return { isSplit: false, shift: s };
    }

    // Matches patterns like "30A2+70B2", "35B2+65C2", "5A2+95B2"
    const m = s.match(/^(\d+(?:[.,]\d+)?)\s*([ABC]2)\s*\+\s*(\d+(?:[.,]\d+)?)\s*([ABC]2)$/);
    if (m) {
      return {
        isSplit: true,
        pct1: Number(m[1].replace(',', '.')),
        shift1: m[2],
        pct2: Number(m[3].replace(',', '.')),
        shift2: m[4],
      };
    }
    return null;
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
    const machineSet = new Set();

    for (let r = headerIdx + 1; r < aoa.length; r++) {
      const row = aoa[r];
      const weight = Number(row[idxWeight]);
      if (!Number.isFinite(weight) || weight <= 0) continue;

      const dt = parseExcelDate(row[idxDate]);
      if (!dt) continue;

      const hour = parseProductionHour(row[idxHour]);
      const caNote = String(row[idxCaNote] ?? '').trim().toUpperCase();
      const parsedShift = parseSplitShift(caNote);
      if (!parsedShift) continue;

      const caNum = Number(row[idxCa]) || 0;
      const paperRaw = String(row[idxPaper] ?? '').trim().toUpperCase();
      const paperType = paperRaw === 'MEDIUM' ? 'medium' : paperRaw === 'TESTLINER' ? 'testliner' : '';
      if (!paperType) continue;

      const machine = idxMachine !== undefined ? String(row[idxMachine] ?? '').trim() : '2';
      if (machine && machine !== '0') machineSet.add(machine);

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
        gsm: idxGsm !== undefined ? Number(row[idxGsm]) || 0 : 0,
        machine: machine || '2',
        caNum,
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
        shift1: parsedShift.shift1 || parsedShift.shift,
        shift2: parsedShift.shift2 || '',
      });
    }

    if (parsed.length === 0) {
      throw new Error('Không đọc được dòng dữ liệu hợp lệ nào từ file.');
    }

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
      machines: Array.from(machineSet).sort(),
      year,
      month,
      daysInMonth,
      maxDataDay,
    };
  }

  // Exact calculation engine replicating NSXT -> SL thang -> SL PM2
  function computeSummary() {
    const { rows, daysInMonth, cutoffDay, monthlyTarget, machineFilter } = state;

    const filteredRows =
      machineFilter === 'ALL' ? rows : rows.filter((r) => r.machine === machineFilter);

    const days = [];
    for (let d = 1; d <= daysInMonth; d++) {
      days.push({
        day: d,
        A2: { xeo: 0, mau: 0, total: 0 },
        B2: { xeo: 0, mau: 0, total: 0 },
        C2: { xeo: 0, mau: 0, total: 0 },
        totalSL: 0,
        totalXeo: 0,
        totalMau: 0,
        cumSL: 0,
        tdSL: 0,
        tdTG: d / daysInMonth,
        cumRate: null,
        dayDelta: null,
        arrow: '',
      });
    }

    const gradeMap = new Map();

    for (const item of filteredRows) {
      if (!item.isSplit) {
        // SL thang!F/G: IF(D=E, IF(D<=$Z$1, A, ""), "")
        if (item.tDay === item.uDay && item.tDay >= 1 && item.tDay <= cutoffDay && item.tDay <= daysInMonth) {
          const bucket = days[item.tDay - 1][item.shift1];
          if (item.paperType === 'medium') bucket.xeo += item.weight;
          else bucket.mau += item.weight;
        }
      } else {
        const w1 = (item.weight * item.pct1) / 100;
        const w2 = item.weight - w1;
        // SL thang!J/K summed with 'SL thang'!D = day (only when <= cutoffDay per SL PM2!C5<=BL2)
        if (item.tDay >= 1 && item.tDay <= cutoffDay && item.tDay <= daysInMonth) {
          const b1 = days[item.tDay - 1][item.shift1];
          if (item.paperType === 'medium') b1.xeo += w1;
          else b1.mau += w1;
        }
        // SL thang!M/N summed with 'SL thang'!E = day
        if (item.uDay >= 1 && item.uDay <= cutoffDay && item.uDay <= daysInMonth) {
          const b2 = days[item.uDay - 1][item.shift2];
          if (item.paperType === 'medium') b2.xeo += w2;
          else b2.mau += w2;
        }
      }

      // Breakdown by grade + gsm (within cutoff)
      if (item.tDay >= 1 && item.tDay <= cutoffDay) {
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
        g.rolls += 1;
        if (item.paperType === 'medium') g.xeo += item.weight;
        else g.mau += item.weight;
        g.total += item.weight;
      }
    }

    const dailyTarget = monthlyTarget / daysInMonth;
    const totals = {
      A2: { xeo: 0, mau: 0, total: 0 },
      B2: { xeo: 0, mau: 0, total: 0 },
      C2: { xeo: 0, mau: 0, total: 0 },
      totalSL: 0,
      totalXeo: 0,
      totalMau: 0,
    };

    let runningCum = 0;
    for (let i = 0; i < days.length; i++) {
      const row = days[i];
      if (row.day <= cutoffDay) {
        for (const sh of SHIFTS) {
          row[sh].total = row[sh].xeo + row[sh].mau;
          totals[sh].xeo += row[sh].xeo;
          totals[sh].mau += row[sh].mau;
          totals[sh].total += row[sh].total;
        }
        row.totalSL = row.A2.total + row.B2.total + row.C2.total;
        row.totalXeo = row.A2.xeo + row.B2.xeo + row.C2.xeo;
        row.totalMau = row.A2.mau + row.B2.mau + row.C2.mau;

        totals.totalSL += row.totalSL;
        totals.totalXeo += row.totalXeo;
        totals.totalMau += row.totalMau;
      }

      runningCum += row.totalSL;
      row.cumSL = runningCum;
      row.tdSL = monthlyTarget > 0 ? runningCum / monthlyTarget : 0;

      if (row.day <= cutoffDay && dailyTarget > 0) {
        row.cumRate = row.tdSL / row.tdTG;
        row.dayDelta = (row.totalSL - dailyTarget) / dailyTarget;
        if (row.dayDelta >= 0.005) row.arrow = '↑';
        else if (row.dayDelta <= -0.005) row.arrow = '↓';
      }
    }

    const plannedToCutoff = dailyTarget * cutoffDay;
    const cumDiff = totals.totalSL - plannedToCutoff;
    const cumRate = plannedToCutoff > 0 ? totals.totalSL / plannedToCutoff : 0;

    const grades = Array.from(gradeMap.values()).sort((a, b) => b.total - a.total);

    state.summary = {
      days,
      totals,
      dailyTarget,
      plannedToCutoff,
      cumDiff,
      cumRate,
      rollCount: filteredRows.length,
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

    const machineTitle =
      state.machineFilter === 'ALL'
        ? state.machines.length === 1
          ? `PM${state.machines[0]}`
          : 'PM'
        : `PM${state.machineFilter}`;
    const mm = String(state.month).padStart(2, '0');
    el.reportTitle.textContent = `SẢN LƯỢNG ${machineTitle} ${mm}/${state.year}`;
    el.hdrDiffLabel.textContent = `SL lũy kế chênh lệch so với kế hoạch đến ngày ${state.cutoffDay}`;
    el.hdrPctLabel.textContent = `Tỷ lệ hoàn thành kế hoạch đến ngày ${state.cutoffDay}`;

    renderMeta();
    renderKpiStrip();
    renderMainTable();
    renderAnalytics();
    renderAuditTable();
    switchTab(state.activeTab);
  }

  function renderMeta() {
    const s = state.summary;
    el.lblSourceMeta.innerHTML = `Nguồn: <strong>${escapeHtml(state.fileName)}</strong> • ${fmtInt(s.rollCount)} cuộn hợp lệ • Cập nhật ${escapeHtml(state.loadedAt)}`;
    el.dropZoneText.innerHTML = `Đã nạp: <strong>${escapeHtml(state.fileName)}</strong> (kéo thả file mới để cập nhật)`;

    el.sheetMetaBadges.innerHTML = `
      <span class="meta-badge">Kế hoạch tháng: ${fmtInt(state.monthlyTarget)} kg</span>
      <span class="meta-badge">Tính đến ngày ${state.cutoffDay}/${String(state.month).padStart(2, '0')}</span>
      <span class="meta-badge">${fmtInt(s.rollCount)} cuộn</span>
    `;
  }

  function renderKpiStrip() {
    const s = state.summary;
    const t = s.totals;
    const xeoShare = t.totalSL > 0 ? (t.totalXeo / t.totalSL) * 100 : 0;
    const mauShare = t.totalSL > 0 ? (t.totalMau / t.totalSL) * 100 : 0;
    const avgDay = state.cutoffDay > 0 ? t.totalSL / state.cutoffDay : 0;

    el.kpiStrip.innerHTML = `
      <div class="kpi-mini-card">
        <div class="kpi-mini-label">Tổng SL đến ngày ${state.cutoffDay}</div>
        <div class="kpi-mini-val">${fmtInt(t.totalSL)} kg</div>
        <div class="kpi-mini-sub">TB/ngày: ${fmtInt(avgDay)} kg</div>
      </div>
      <div class="kpi-mini-card">
        <div class="kpi-mini-label">Đạt kế hoạch lũy kế</div>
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
      <div class="kpi-mini-card">
        <div class="kpi-mini-label">Ca dẫn đầu</div>
        <div class="kpi-mini-val">${getTopShiftText(t)}</div>
        <div class="kpi-mini-sub">Kế hoạch/ngày: ${fmtInt(s.dailyTarget)} kg</div>
      </div>
    `;
  }

  function getTopShiftText(t) {
    const arr = SHIFTS.map((sh) => ({ sh, v: t[sh].total })).sort((a, b) => b.v - a.v);
    return `Ca ${arr[0].sh} (${fmtInt(arr[0].v)})`;
  }

  function renderMainTable() {
    const s = state.summary;
    const t = s.totals;

    el.kpiDiffVal.textContent = fmtInt(s.cumDiff);
    el.kpiDiffVal.classList.toggle('positive', s.cumDiff >= 0);

    el.kpiRateVal.textContent = fmtPct2(s.cumRate);
    el.kpiRateVal.classList.toggle('achieved', s.cumRate >= 1);

    el.kpiTargetVal.textContent = fmtInt(s.dailyTarget);

    const rowsHtml = s.days
      .map((d) => {
        const isFuture = d.day > state.cutoffDay;
        const a2Tot = fmtNonZeroInt(d.A2.total);
        const b2Tot = fmtNonZeroInt(d.B2.total);
        const c2Tot = fmtNonZeroInt(d.C2.total);
        const arrowCls = d.arrow === '↑' ? 'arrow-up' : d.arrow === '↓' ? 'arrow-down' : '';

        return `
          <tr class="${isFuture ? 'row-future' : ''}">
            <td class="cell-day">${d.day}</td>
            <td>${fmtNonZeroInt(d.A2.xeo)}</td>
            <td>${fmtNonZeroInt(d.A2.mau)}</td>
            <td class="cell-ca-total ${a2Tot ? 'cell-yellow' : ''}">${a2Tot}</td>
            <td>${fmtNonZeroInt(d.B2.xeo)}</td>
            <td>${fmtNonZeroInt(d.B2.mau)}</td>
            <td class="cell-ca-total ${b2Tot ? 'cell-yellow' : ''}">${b2Tot}</td>
            <td>${fmtNonZeroInt(d.C2.xeo)}</td>
            <td>${fmtNonZeroInt(d.C2.mau)}</td>
            <td class="cell-ca-total ${c2Tot ? 'cell-yellow' : ''}">${c2Tot}</td>
            <td class="cell-total-sl">${fmtNonZeroInt(d.totalSL)}</td>
            <td>${fmtNonZeroInt(d.totalXeo)}</td>
            <td>${fmtNonZeroInt(d.totalMau)}</td>
            <td class="cell-day">${d.day}</td>
            <td class="cell-td">${fmtPct0(d.tdSL)}</td>
            <td class="cell-td">${fmtPct0(d.tdTG)}</td>
            <td class="cell-rate">${d.cumRate !== null ? fmtPct2(d.cumRate) : ''}</td>
            <td class="cell-delta">${d.dayDelta !== null ? fmtPct0(d.dayDelta) : ''}</td>
            <td class="cell-arrow ${arrowCls}">${d.arrow}</td>
          </tr>
        `;
      })
      .join('');

    el.pm2Tbody.innerHTML =
      rowsHtml +
      `<tr class="row-gap"><td colspan="19"></td></tr>`;

    el.pm2Tfoot.innerHTML = `
      <tr>
        <td class="foot-blank"></td>
        <td>${fmtInt(t.A2.xeo)}</td>
        <td class="foot-green">${fmtInt(t.A2.mau)}</td>
        <td class="foot-red">${fmtInt(t.A2.total)}</td>
        <td>${fmtInt(t.B2.xeo)}</td>
        <td>${fmtInt(t.B2.mau)}</td>
        <td class="foot-red">${fmtInt(t.B2.total)}</td>
        <td>${fmtInt(t.C2.xeo)}</td>
        <td>${fmtInt(t.C2.mau)}</td>
        <td class="foot-red">${fmtInt(t.C2.total)}</td>
        <td class="foot-grand">${fmtInt(t.totalSL)}</td>
        <td>${fmtInt(t.totalXeo)}</td>
        <td>${fmtInt(t.totalMau)}</td>
        <td class="foot-blank" colspan="6"></td>
      </tr>
    `;
  }

  function renderAnalytics() {
    const s = state.summary;
    const activeDays = s.days.filter((d) => d.day <= state.cutoffDay);
    const maxVal = Math.max(
      s.dailyTarget * 1.15,
      ...activeDays.map((d) => d.totalSL),
      1000
    );

    el.chartDailyHint.textContent = `Đường nét đứt: Kế hoạch ${fmtInt(s.dailyTarget)} kg/ngày`;

    const svgW = 980;
    const svgH = 290;
    const padL = 68;
    const padR = 20;
    const padT = 22;
    const padB = 34;
    const plotW = svgW - padL - padR;
    const plotH = svgH - padT - padB;
    const step = plotW / s.days.length;
    const barW = Math.max(10, Math.min(22, step * 0.68));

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

    const bars = s.days
      .map((d, idx) => {
        const cx = padL + idx * step + step / 2;
        const x = cx - barW / 2;
        if (d.day > state.cutoffDay || d.totalSL <= 0) {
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

    // Shift Comparison Table
    const t = s.totals;
    el.shiftSummaryWrap.innerHTML = `
      <table class="data-table">
        <thead>
          <tr>
            <th>Ca SX</th>
            <th class="num">Xeo (kg)</th>
            <th class="num">Màu (kg)</th>
            <th class="num">Tổng (kg)</th>
            <th class="num">Tỷ trọng</th>
          </tr>
        </thead>
        <tbody>
          ${SHIFTS.map((sh) => {
            const pct = t.totalSL > 0 ? (t[sh].total / t.totalSL) * 100 : 0;
            return `
              <tr>
                <td><strong>Ca ${sh}</strong></td>
                <td class="num">${fmtInt(t[sh].xeo)}</td>
                <td class="num">${fmtInt(t[sh].mau)}</td>
                <td class="num"><strong>${fmtInt(t[sh].total)}</strong></td>
                <td class="num">${pct.toFixed(2).replace('.', ',')}%</td>
              </tr>
            `;
          }).join('')}
        </tbody>
      </table>
    `;

    // Grade & GSM breakdown
    el.gradeBreakdownWrap.innerHTML = `
      <table class="data-table">
        <thead>
          <tr>
            <th>Loại giấy</th>
            <th class="num">Định lượng</th>
            <th class="num">Số cuộn</th>
            <th class="num">Xeo (kg)</th>
            <th class="num">Màu (kg)</th>
            <th class="num">Tổng (kg)</th>
          </tr>
        </thead>
        <tbody>
          ${s.grades
            .map(
              (g) => `
              <tr>
                <td><strong>${escapeHtml(g.grade)}</strong></td>
                <td class="num">${g.gsm || '-'}</td>
                <td class="num">${fmtInt(g.rolls)}</td>
                <td class="num">${fmtInt(g.xeo)}</td>
                <td class="num">${fmtInt(g.mau)}</td>
                <td class="num"><strong>${fmtInt(g.total)}</strong></td>
              </tr>
            `
            )
            .join('')}
        </tbody>
      </table>
    `;
  }

  function renderAuditTable() {
    const mode = el.selAuditMode.value;
    const dayFilter = el.selAuditDay.value;

    const baseRows =
      state.machineFilter === 'ALL'
        ? state.rows
        : state.rows.filter((r) => r.machine === state.machineFilter);

    const filtered = [];
    for (const r of baseRows) {
      const isEarly = r.uDay !== r.dayIn;
      if (mode === 'special' && !r.isSplit && !isEarly) continue;
      if (mode === 'split' && !r.isSplit) continue;
      if (mode === 'early' && !isEarly) continue;
      if (dayFilter !== 'ALL') {
        const dNum = Number(dayFilter);
        if (r.tDay !== dNum && r.uDay !== dNum) continue;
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
              const tag = r.isSplit
                ? `<span class="tag tag-split">Chia % (${r.pct1}% ${r.shift1} → Ng.${r.tDay} | ${100 - r.pct1}% ${r.shift2} → Ng.${r.uDay})</span>`
                : isEarly
                ? `<span class="tag tag-early">00–06h SA lùi ngày (${r.dayIn} → ${r.uDay})</span>`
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
                  <td>${r.caNum}</td>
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
    el.selCutoffDay.innerHTML = '';
    el.selAuditDay.innerHTML = '<option value="ALL">Tất cả các ngày</option>';
    for (let d = 1; d <= state.daysInMonth; d++) {
      const opt1 = document.createElement('option');
      opt1.value = String(d);
      opt1.textContent = `Ngày ${d}`;
      el.selCutoffDay.appendChild(opt1);

      const opt2 = document.createElement('option');
      opt2.value = String(d);
      opt2.textContent = `Ngày ${d}`;
      el.selAuditDay.appendChild(opt2);
    }
    el.selCutoffDay.value = String(state.cutoffDay);
    el.selCutoffDay.disabled = false;

    el.selMachineFilter.innerHTML = '<option value="ALL">Tất cả (' + (state.machines.join(', ') || '2') + ')</option>';
    for (const m of state.machines) {
      const opt = document.createElement('option');
      opt.value = m;
      opt.textContent = `PM${m}`;
      el.selMachineFilter.appendChild(opt);
    }
    el.selMachineFilter.value = state.machineFilter;
    el.selMachineFilter.disabled = state.machines.length <= 1;
  }

  // Export & Copy
  function exportToExcel() {
    if (!state.summary) return;
    const s = state.summary;
    const t = s.totals;
    const mm = String(state.month).padStart(2, '0');
    const title = el.reportTitle.textContent;

    const aoa = [
      [title],
      [
        'Ngày',
        'SL Ca A2', '', '',
        'SL Ca B2', '', '',
        'SL Ca C2', '', '',
        'Tổng SL',
        'Tổng Xeo',
        'Tổng màu',
        'Ngày',
        'TĐ SL',
        'TĐ TG',
        `SL lũy kế chênh lệch so với kế hoạch đến ngày ${state.cutoffDay}`,
        `Tỷ lệ hoàn thành kế hoạch đến ngày ${state.cutoffDay}`,
        'Kế hoạch SL/ngày',
        '',
      ],
      [
        '',
        'Xeo', 'Màu', 'Tổng',
        'Xeo', 'Màu', 'Tổng',
        'Xeo', 'Màu', 'Tổng',
        '', '', '', '', '', '',
        Math.round(s.cumDiff),
        Number((s.cumRate).toFixed(4)),
        Math.round(s.dailyTarget),
        '',
      ],
    ];

    for (const d of s.days) {
      const active = d.day <= state.cutoffDay;
      aoa.push([
        d.day,
        d.A2.xeo > 0 ? Math.round(d.A2.xeo) : '',
        d.A2.mau > 0 ? Math.round(d.A2.mau) : '',
        d.A2.total > 0 ? Math.round(d.A2.total) : '',
        d.B2.xeo > 0 ? Math.round(d.B2.xeo) : '',
        d.B2.mau > 0 ? Math.round(d.B2.mau) : '',
        d.B2.total > 0 ? Math.round(d.B2.total) : '',
        d.C2.xeo > 0 ? Math.round(d.C2.xeo) : '',
        d.C2.mau > 0 ? Math.round(d.C2.mau) : '',
        d.C2.total > 0 ? Math.round(d.C2.total) : '',
        d.totalSL > 0 ? Math.round(d.totalSL) : '',
        d.totalXeo > 0 ? Math.round(d.totalXeo) : '',
        d.totalMau > 0 ? Math.round(d.totalMau) : '',
        d.day,
        Number(d.tdSL.toFixed(4)),
        Number(d.tdTG.toFixed(4)),
        active && d.cumRate !== null ? Number(d.cumRate.toFixed(4)) : '',
        active && d.dayDelta !== null ? Number(d.dayDelta.toFixed(4)) : '',
        active ? d.arrow : '',
      ]);
    }

    aoa.push([]);
    aoa.push([
      '',
      Math.round(t.A2.xeo), Math.round(t.A2.mau), Math.round(t.A2.total),
      Math.round(t.B2.xeo), Math.round(t.B2.mau), Math.round(t.B2.total),
      Math.round(t.C2.xeo), Math.round(t.C2.mau), Math.round(t.C2.total),
      Math.round(t.totalSL), Math.round(t.totalXeo), Math.round(t.totalMau),
    ]);

    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws['!merges'] = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: 12 } },
      { s: { r: 1, c: 1 }, e: { r: 1, c: 3 } },
      { s: { r: 1, c: 4 }, e: { r: 1, c: 6 } },
      { s: { r: 1, c: 7 }, e: { r: 1, c: 9 } },
      { s: { r: 1, c: 18 }, e: { r: 1, c: 19 } },
      { s: { r: 2, c: 18 }, e: { r: 2, c: 19 } },
    ];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'SL PM2');
    XLSX.writeFile(wb, `SL_PM2_${mm}_${state.year}.xlsx`);
    showToast(`Đã xuất file SL_PM2_${mm}_${state.year}.xlsx`);
  }

  async function copyTableToClipboard() {
    if (!state.summary) return;
    const s = state.summary;
    const t = s.totals;
    const lines = [];
    lines.push([el.reportTitle.textContent].join('\t'));
    lines.push([
      'Ngày', 'A2 Xeo', 'A2 Màu', 'A2 Tổng',
      'B2 Xeo', 'B2 Màu', 'B2 Tổng',
      'C2 Xeo', 'C2 Màu', 'C2 Tổng',
      'Tổng SL', 'Tổng Xeo', 'Tổng màu',
      'Ngày', 'TĐ SL', 'TĐ TG',
      `Tỷ lệ HT đến ngày ${state.cutoffDay}`, 'Chênh lệch ngày', ''
    ].join('\t'));

    for (const d of s.days) {
      lines.push([
        d.day,
        fmtNonZeroInt(d.A2.xeo), fmtNonZeroInt(d.A2.mau), fmtNonZeroInt(d.A2.total),
        fmtNonZeroInt(d.B2.xeo), fmtNonZeroInt(d.B2.mau), fmtNonZeroInt(d.B2.total),
        fmtNonZeroInt(d.C2.xeo), fmtNonZeroInt(d.C2.mau), fmtNonZeroInt(d.C2.total),
        fmtNonZeroInt(d.totalSL), fmtNonZeroInt(d.totalXeo), fmtNonZeroInt(d.totalMau),
        d.day, fmtPct0(d.tdSL), fmtPct0(d.tdTG),
        d.cumRate !== null ? fmtPct2(d.cumRate) : '',
        d.dayDelta !== null ? fmtPct0(d.dayDelta) : '',
        d.arrow,
      ].join('\t'));
    }

    lines.push([
      'TỔNG',
      fmtInt(t.A2.xeo), fmtInt(t.A2.mau), fmtInt(t.A2.total),
      fmtInt(t.B2.xeo), fmtInt(t.B2.mau), fmtInt(t.B2.total),
      fmtInt(t.C2.xeo), fmtInt(t.C2.mau), fmtInt(t.C2.total),
      fmtInt(t.totalSL), fmtInt(t.totalXeo), fmtInt(t.totalMau),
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
      // Ignore storage errors (e.g. private browsing)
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

  // File loading handler
  async function handleFile(file) {
    if (!file) return;
    if (typeof XLSX === 'undefined') {
      showToast('Thiếu thư viện đọc Excel (libs/xlsx.full.min.js).');
      return;
    }

    el.dropZoneText.textContent = `Đang đọc file ${file.name}...`;
    try {
      const buf = await file.arrayBuffer();
      const result = parseWorkbookToRows(buf);
      const nowStr = new Date().toLocaleString('vi-VN');

      state.fileName = file.name;
      state.loadedAt = nowStr;
      state.rows = result.rows;
      state.machines = result.machines;
      state.machineFilter = 'ALL';
      state.year = result.year;
      state.month = result.month;
      state.daysInMonth = result.daysInMonth;
      state.cutoffDay = result.maxDataDay;

      populateDropdowns();
      renderAll();

      saveDatasetToIdb({
        fileName: state.fileName,
        loadedAt: state.loadedAt,
        rows: state.rows,
        machines: state.machines,
        year: state.year,
        month: state.month,
        daysInMonth: state.daysInMonth,
        cutoffDay: state.cutoffDay,
      });

      showToast(`Đã tổng hợp ${fmtInt(result.rows.length)} cuộn từ "${file.name}"`);
    } catch (err) {
      console.error(err);
      el.dropZoneText.innerHTML = `Kéo &amp; thả file <strong>save file xuat PM vao day.xls</strong> vào đây hoặc bấm <strong>Chọn file</strong>`;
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

    el.fileInput.addEventListener('change', (e) => {
      const file = e.target.files && e.target.files[0];
      if (file) handleFile(file);
      e.target.value = '';
    });

    // Global drag-and-drop across the desktop window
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

    // Target input
    el.inpMonthlyTarget.addEventListener('input', () => {
      const val = parseNumericInput(el.inpMonthlyTarget.value);
      if (val > 0) {
        state.monthlyTarget = val;
        localStorage.setItem(STORAGE_TARGET_KEY, String(val));
        if (state.rows.length) renderAll();
      }
    });
    el.inpMonthlyTarget.addEventListener('blur', () => {
      el.inpMonthlyTarget.value = fmtInt(state.monthlyTarget);
    });

    el.selCutoffDay.addEventListener('change', () => {
      state.cutoffDay = Number(el.selCutoffDay.value) || state.daysInMonth;
      renderAll();
    });

    el.selMachineFilter.addEventListener('change', () => {
      state.machineFilter = el.selMachineFilter.value;
      renderAll();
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
    const savedTarget = Number(localStorage.getItem(STORAGE_TARGET_KEY));
    if (Number.isFinite(savedTarget) && savedTarget > 0) {
      state.monthlyTarget = savedTarget;
    }
    el.inpMonthlyTarget.value = fmtInt(state.monthlyTarget);

    bindEvents();

    const cached = await loadDatasetFromIdb();
    if (cached && Array.isArray(cached.rows) && cached.rows.length) {
      state.fileName = cached.fileName;
      state.loadedAt = cached.loadedAt;
      state.rows = cached.rows;
      state.machines = cached.machines || ['2'];
      state.year = cached.year;
      state.month = cached.month;
      state.daysInMonth = cached.daysInMonth;
      state.cutoffDay = cached.cutoffDay;
      populateDropdowns();
      renderAll();
    }
  }

  // Expose helper for automated testing if needed
  window.__PM2_APP__ = {
    state,
    parseWorkbookToRows,
    computeSummary,
  };

  init();
})();
