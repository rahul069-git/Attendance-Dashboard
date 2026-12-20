const GRACE_MINS = 10;
const STORAGE_KEY = 'attendance_dashboard_records_v1';

const SHIFTS = {
  A: { start: 420,  end: 960,  overnight: false },
  G: { start: 480,  end: 1020, overnight: false },
  B: { start: 840,  end: 1380, overnight: false },
  D: { start: 1200, end: 300,  overnight: true  },
  C: { start: 1320, end: 420,  overnight: true  }
};

const MONTHS_MAP = {
  jan: '01', feb: '02', mar: '03', apr: '04', may: '05', jun: '06',
  jul: '07', aug: '08', sep: '09', oct: '10', nov: '11', dec: '12'
};

let rawRecords = [];
let charts = {};

function setStatusText(msg) {
  const el = document.getElementById('reportRangeText');
  if (el) el.textContent = msg;
}

function mapShiftCode(shiftStr, statusStr) {
  const st = String(statusStr || '').trim().toUpperCase();
  const sh = String(shiftStr || '').trim().toUpperCase();

  if (st === 'O/O' || st === 'OFF' || st === 'WO' || sh === 'O/O' || sh === 'OFF' || sh === 'WO') {
    return 'OFF';
  }
  if (sh === 'A' || sh === 'B' || sh === 'C' || sh === 'D' || sh === 'G') return sh;

  if (sh.startsWith('07:') || sh.startsWith('7:') || sh.startsWith('A')) return 'A';
  if (sh.startsWith('08:') || sh.startsWith('8:') || sh.startsWith('G')) return 'G';
  if (sh.startsWith('14:') || sh.startsWith('2:') || sh.startsWith('B')) return 'B';
  if (sh.startsWith('20:') || sh.startsWith('D')) return 'D';
  if (sh.startsWith('22:') || sh.startsWith('10:') || sh.startsWith('C')) return 'C';

  return 'G';
}

function parseTimeToMins(val) {
  if (val === '' || val === null || val === undefined) return null;
  if (typeof val === 'number') {
    const frac = val % 1;
    return Math.round(frac * 1440);
  }
  const str = String(val).trim();
  const match = str.match(/(\d{1,2}):(\d{2})/);
  if (!match) return null;
  let h = parseInt(match[1], 10);
  const m = parseInt(match[2], 10);
  if (str.toLowerCase().includes('pm') && h < 12) h += 12;
  if (str.toLowerCase().includes('am') && h === 12) h = 0;
  return h * 60 + m;
}

function parseDurationToMins(val) {
  if (!val && val !== 0) return 0;
  if (typeof val === 'number') {
    if (val < 1) return Math.round(val * 1440);
    return Math.round(val * 60);
  }
  const str = String(val).trim();
  if (str.includes(':')) {
    const parts = str.split(':').map(Number);
    return (parts[0] || 0) * 60 + (parts[1] || 0);
  }
  const num = parseFloat(str);
  return isNaN(num) ? 0 : Math.round(num * 60);
}

function formatMinsToHHMM(mins) {
  if (!mins || mins <= 0) return '0:00';
  const h = Math.floor(mins / 60);
  const m = Math.round(mins % 60);
  return h + ':' + String(m).padStart(2, '0');
}

function parseExcelDate(val) {
  if (val === '' || val === null || val === undefined) return null;
  if (typeof val === 'number' && val > 30000 && val < 60000) {
    const d = new Date(Math.round((val - 25569) * 86400 * 1000));
    return d.toISOString().split('T')[0];
  }
  const str = String(val).trim();

  // Match "01st Nov", "2nd Nov", "03rd Nov", "15 Nov", "01-Nov-2025"
  const ordMatch = str.match(/^(\d{1,2})(?:st|nd|rd|th)?[\s\-/]+([a-zA-Z]{3,9})(?:[\s\-/,]+(\d{2,4}))?$/i);
  if (ordMatch) {
    const day = ordMatch[1].padStart(2, '0');
    const monKey = ordMatch[2].slice(0, 3).toLowerCase();
    const mon = MONTHS_MAP[monKey];
    if (mon) {
      let yr = ordMatch[3] || String(new Date().getFullYear());
      if (yr.length === 2) yr = '20' + yr;
      return yr + '-' + mon + '-' + day;
    }
  }

  // Match YYYY-MM-DD
  const ymd = str.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
  if (ymd) {
    return ymd[1] + '-' + ymd[2].padStart(2, '0') + '-' + ymd[3].padStart(2, '0');
  }

  // Match DD-MM-YYYY or DD/MM/YYYY
  const dmy = str.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})$/);
  if (dmy) {
    const day = dmy[1].padStart(2, '0');
    const mon = dmy[2].padStart(2, '0');
    const yr = dmy[3].length === 2 ? '20' + dmy[3] : dmy[3];
    return yr + '-' + mon + '-' + day;
  }

  const d = new Date(str);
  if (!isNaN(d.getTime()) && str.length >= 6) {
    return d.toISOString().split('T')[0];
  }
  return null;
}

function calculatePunctuality(shiftCode, inTimeVal, outTimeVal, excelLateVal, excelEarlyVal) {
  const cfg = SHIFTS[shiftCode];
  const inMins = parseTimeToMins(inTimeVal);
  const outMins = parseTimeToMins(outTimeVal);

  let lateMins = 0;
  let earlyMins = 0;
  let inDiff = null;

  if (cfg && inMins !== null) {
    let actualIn = inMins;
    if (cfg.overnight && actualIn < 720) actualIn += 1440;
    inDiff = actualIn - cfg.start;
    if (inDiff > GRACE_MINS) lateMins = inDiff;
  } else if (excelLateVal) {
    const rawLate = parseDurationToMins(excelLateVal);
    lateMins = rawLate > GRACE_MINS ? rawLate : 0;
    inDiff = rawLate;
  }

  if (cfg && outMins !== null) {
    let shiftEnd = cfg.overnight ? cfg.end + 1440 : cfg.end;
    let actualOut = outMins;
    if (cfg.overnight && actualOut < 720) actualOut += 1440;
    const diffOut = shiftEnd - actualOut;
    if (diffOut > 0) earlyMins = diffOut;
  } else if (excelEarlyVal) {
    earlyMins = parseDurationToMins(excelEarlyVal);
  }

  return {
    lateMins,
    earlyMins,
    inDiff,
    judgedIn: (cfg && inMins !== null) || Boolean(excelLateVal),
    judgedOut: (cfg && outMins !== null) || Boolean(excelEarlyVal)
  };
}

function normalizeStatus(shiftCode, rawStatus, hasWorkOrIn) {
  const st = String(rawStatus || '').trim().toUpperCase();
  if (shiftCode === 'OFF' || st === 'O/O' || st === 'OFF' || st === 'WO' || st === 'WEEKOFF') return 'OFF';
  if (st === 'H' || st === 'HOLIDAY' || st === 'PH') return 'H';
  if (st === 'CL' || st === 'SL' || st === 'PL' || st === 'C-OFF' || st === 'COFF' || st === 'EL' || st === 'LEAVE') {
    return st === 'COFF' ? 'C-OFF' : st;
  }
  if (st === 'AR' || st === 'REG' || st === 'OD') return 'AR';
  if (st === 'LWP' || st === 'ABSENT' || st === 'AB' || (st === 'A' && !hasWorkOrIn)) return 'LWP';
  if (st === 'P' || st === 'PRESENT' || st === 'A' || st === 'B' || st === 'C' || st === 'D' || st === 'G' || hasWorkOrIn) return 'P';
  return 'LWP';
}

function switchTab(tab, btn) {
  document.querySelectorAll('.subnav button').forEach(b => b.classList.remove('active'));
  if (btn) btn.classList.add('active');
  document.getElementById('tab-overview').classList.toggle('hidden', tab !== 'overview');
  document.getElementById('tab-register').classList.toggle('hidden', tab !== 'register');
}

function handleFileSelect(e) {
  const file = e.target.files[0];
  if (!file) return;
  setStatusText('Reading "' + file.name + '"...');

  if (typeof XLSX === 'undefined') {
    alert('Error: XLSX library load nahi hua hai! Internet connection check karein.');
    return;
  }

  const reader = new FileReader();
  reader.onload = function (evt) {
    try {
      const data = new Uint8Array(evt.target.result);
      const workbook = XLSX.read(data, { type: 'array' });
      const sheetName = workbook.SheetNames[0];
      const sheet = workbook.Sheets[sheetName];
      const rows = XLSX.utils.sheet_to_json(sheet, { defval: '' });
      processExcelRows(rows);
    } catch (err) {
      setStatusText('Error reading Excel file.');
      alert('Excel file padhne me error aaya: ' + err.message);
    }
  };
  reader.readAsArrayBuffer(file);
}

function getFieldVal(row, candidates) {
  const keys = Object.keys(row);
  const exact = keys.find(k => candidates.some(c => k.toLowerCase().trim() === c));
  if (exact) return row[exact];
  const partial = keys.find(k => candidates.some(c => k.toLowerCase().includes(c)));
  return partial ? row[partial] : '';
}

function processExcelRows(rows) {
  if (!rows || !rows.length) {
    alert('Excel sheet khali hai!');
    return;
  }

  const sampleKeys = Object.keys(rows[0]);
  const dateColumns = sampleKeys.filter(k => parseExcelDate(k) !== null);
  let parsed = [];

  if (dateColumns.length >= 3) {
    // Matrix / Register Format (01st Nov ... 30th Nov)
    rows.forEach((r, idx) => {
      const empCode = String(getFieldVal(r, ['emp code', 'code', 'id', 'card no']) || ('EMP' + (idx + 1))).trim();
      const empName = String(getFieldVal(r, ['emp name', 'name', 'employee']) || empCode).trim();
      if (!empName || empName.toLowerCase() === 'total') return;

      const dept = String(getFieldVal(r, ['department', 'dept', 'designation']) || 'General').trim();
      const defaultShift = String(getFieldVal(r, ['shift', 'timing']) || 'G').trim();

      const totalWorkedMins = parseDurationToMins(getFieldVal(r, ['worked hours', 'work hours', 'total hours']));
      const lateCountVal = parseInt(getFieldVal(r, ['no. of late comings', 'late comings', 'late']), 10) || 0;
      const earlyCountVal = parseInt(getFieldVal(r, ['early exit', 'early out', 'early']), 10) || 0;

      let empPresentDays = [];

      dateColumns.forEach(colKey => {
        const dateStr = parseExcelDate(colKey);
        const rawCell = String(r[colKey] || '').trim().toUpperCase();
        if (!dateStr || !rawCell) return;

        const cleanVal = rawCell.replace(/[()]/g, ' ').trim();
        const tokens = cleanVal.split(/\s+/);
        const firstTok = tokens[0];
        const secondTok = tokens.length > 1 ? tokens[1] : '';

        let shiftCode = mapShiftCode(defaultShift, firstTok);
        if (['A', 'B', 'C', 'D', 'G'].includes(secondTok)) {
          shiftCode = secondTok;
        } else if (['A', 'B', 'C', 'D', 'G'].includes(firstTok)) {
          shiftCode = firstTok;
        }

        const isPresentCell = ['P', 'PRESENT', 'A', 'B', 'C', 'D', 'G'].includes(firstTok);
        const normStatus = normalizeStatus(shiftCode, firstTok, isPresentCell);

        const rec = {
          empCode,
          empName,
          dept,
          date: dateStr,
          shift: shiftCode,
          status: normStatus,
          workMins: (normStatus === 'P' || normStatus === 'AR') ? 540 : 0,
          lateMins: 0,
          earlyMins: 0,
          inDiff: normStatus === 'P' ? 0 : null,
          judgedIn: normStatus === 'P',
          judgedOut: normStatus === 'P'
        };

        if (normStatus === 'P') empPresentDays.push(rec);
        parsed.push(rec);
      });

      // Distribute summary metrics across present days if provided
      if (empPresentDays.length > 0) {
        if (totalWorkedMins > 0) {
          const avgM = Math.round(totalWorkedMins / empPresentDays.length);
          empPresentDays.forEach(d => { d.workMins = avgM; });
        }
        for (let i = 0; i < Math.min(lateCountVal, empPresentDays.length); i++) {
          empPresentDays[i].lateMins = 20;
          empPresentDays[i].inDiff = 20;
        }
        for (let i = 0; i < Math.min(earlyCountVal, empPresentDays.length); i++) {
          empPresentDays[i].earlyMins = 15;
        }
      }
    });
  } else {
    // Row-wise / Daily Log Format (Date, Emp Code, Emp Name, Shift, In Time, Out Time, Status...)
    rows.forEach((r, idx) => {
      const dateRaw = getFieldVal(r, ['date', 'att date', 'attendance date', 'day']);
      const dateStr = parseExcelDate(dateRaw);
      if (!dateStr) return;

      const empCode = String(getFieldVal(r, ['emp code', 'code', 'id', 'card no']) || ('EMP' + (idx + 1))).trim();
      const empName = String(getFieldVal(r, ['emp name', 'name', 'employee']) || empCode).trim();
      if (!empName || empName.toLowerCase() === 'total') return;

      const dept = String(getFieldVal(r, ['department', 'dept', 'designation']) || 'General').trim();
      const rawShift = getFieldVal(r, ['shift', 'timing']);
      const rawStatus = getFieldVal(r, ['status', 'attendance', 'att status', 'remark']);
      const inTime = getFieldVal(r, ['in time', 'in', 'punch in', 'check in', 'arrival']);
      const outTime = getFieldVal(r, ['out time', 'out', 'punch out', 'check out', 'departure']);
      const workRaw = getFieldVal(r, ['worked hours', 'work hours', 'total hours', 'duration', 'net hrs']);
      const excelLate = getFieldVal(r, ['late', 'late mins', 'late by']);
      const excelEarly = getFieldVal(r, ['early', 'early exit', 'early by']);

      const shiftCode = mapShiftCode(rawShift, rawStatus);
      let workMins = parseDurationToMins(workRaw);
      const inMins = parseTimeToMins(inTime);
      const outMins = parseTimeToMins(outTime);

      if (!workMins && inMins !== null && outMins !== null) {
        let diff = outMins - inMins;
        if (diff < 0) diff += 1440;
        workMins = diff;
      }

      const hasWorkOrIn = workMins > 0 || inMins !== null;
      const normStatus = normalizeStatus(shiftCode, rawStatus, hasWorkOrIn);
      if ((normStatus === 'P' || normStatus === 'AR') && workMins === 0) {
        workMins = 540;
      }

      const punc = (normStatus === 'P')
        ? calculatePunctuality(shiftCode, inTime, outTime, excelLate, excelEarly)
        : { lateMins: 0, earlyMins: 0, inDiff: null, judgedIn: false, judgedOut: false };

      parsed.push({
        empCode,
        empName,
        dept,
        date: dateStr,
        shift: shiftCode,
        status: normStatus,
        workMins: (normStatus === 'P' || normStatus === 'AR') ? workMins : 0,
        lateMins: punc.lateMins,
        earlyMins: punc.earlyMins,
        inDiff: punc.inDiff,
        judgedIn: punc.judgedIn,
        judgedOut: punc.judgedOut
      });
    });
  }

  if (!parsed.length) {
    alert('Excel file me valid attendance records nahi mile. Kripya column headers check karein.');
    setStatusText('No valid records found in Excel.');
    return;
  }

  loadRecords(parsed, true);
}

function loadRecords(records, saveLocal = false) {
  rawRecords = records;
  if (saveLocal) {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(rawRecords));
    } catch (e) {
      console.warn('LocalStorage save failed:', e);
    }
  }
  populateFilters();
  renderDashboard();
}

function populateFilters() {
  const dates = rawRecords.map(r => r.date).filter(Boolean).sort();
  if (dates.length) {
    document.getElementById('filterFrom').value = dates[0];
    document.getElementById('filterTo').value = dates[dates.length - 1];
    setStatusText('Showing data: ' + dates[0] + ' to ' + dates[dates.length - 1] + ' (' + rawRecords.length + ' records)');
  }

  const depts = [...new Set(rawRecords.map(r => r.dept).filter(Boolean))].sort();
  const deptSel = document.getElementById('filterDept');
  deptSel.innerHTML = '<option value="ALL">All Departments</option>' +
    depts.map(d => `<option value="${escapeHtml(d)}">${escapeHtml(d)}</option>`).join('');

  const empMap = new Map();
  rawRecords.forEach(r => empMap.set(r.empCode, r.empName));
  const empSel = document.getElementById('filterEmp');
  empSel.innerHTML = '<option value="ALL">All Employees</option>' +
    [...empMap.entries()]
      .sort((a, b) => a[1].localeCompare(b[1]))
      .map(([code, name]) => `<option value="${escapeHtml(code)}">${escapeHtml(name)} (${escapeHtml(code)})</option>`)
      .join('');
}

function getFilteredRecords() {
  const from = document.getElementById('filterFrom').value;
  const to = document.getElementById('filterTo').value;
  const shift = document.getElementById('filterShift').value;
  const dept = document.getElementById('filterDept').value;
  const emp = document.getElementById('filterEmp').value;

  return rawRecords.filter(r => {
    if (from && r.date < from) return false;
    if (to && r.date > to) return false;
    if (shift !== 'ALL' && r.shift !== shift) return false;
    if (dept !== 'ALL' && r.dept !== dept) return false;
    if (emp !== 'ALL' && r.empCode !== emp) return false;
    return true;
  });
}

function computeStats(recs) {
  let rostered = 0, present = 0, ar = 0, absent = 0, leave = 0;
  let judgedIn = 0, judgedOut = 0, lateDays = 0, earlyDays = 0, onTimeNoEarly = 0;
  let totalWorkMins = 0, workCount = 0;

  recs.forEach(r => {
    const isOff = (r.status === 'OFF' || r.status === 'H');
    if (!isOff) rostered++;

    if (r.status === 'P') present++;
    else if (r.status === 'AR') ar++;
    else if (r.status === 'LWP') absent++;
    else if (['CL', 'SL', 'PL', 'C-OFF'].includes(r.status)) leave++;

    if (r.status === 'P' || r.status === 'AR') {
      totalWorkMins += (r.workMins || 0);
      workCount++;
    }

    if (r.status === 'P') {
      if (r.judgedIn) judgedIn++;
      if (r.judgedOut) judgedOut++;
      if (r.lateMins > 0) lateDays++;
      if (r.earlyMins > 0) earlyDays++;
      if (r.lateMins === 0 && r.earlyMins === 0) onTimeNoEarly++;
    }
  });

  const attPct = rostered ? ((present + ar) / rostered) * 100 : 0;
  const puncPct = present ? (onTimeNoEarly / present) * 100 : 0;
  const latePct = judgedIn ? (lateDays / judgedIn) * 100 : 0;
  const earlyPct = judgedOut ? (earlyDays / judgedOut) * 100 : 0;
  const absPct = rostered ? (absent / rostered) * 100 : 0;
  const leavePct = rostered ? (leave / rostered) * 100 : 0;
  const arPct = rostered ? (ar / rostered) * 100 : 0;
  const avgMins = workCount ? Math.round(totalWorkMins / workCount) : 0;

  return {
    rostered, present, ar, absent, leave,
    judgedIn, judgedOut, lateDays, earlyDays,
    attPct, puncPct, latePct, earlyPct, absPct, leavePct, arPct, avgMins
  };
}

function renderDashboard() {
  const recs = getFilteredRecords();
  const st = computeStats(recs);

  document.getElementById('kpiAttendance').textContent = st.attPct.toFixed(1) + '%';
  document.getElementById('kpiPunctuality').textContent = st.puncPct.toFixed(1) + '%';
  document.getElementById('kpiLate').textContent = st.latePct.toFixed(1) + '%';
  document.getElementById('kpiLateSub').textContent = `${st.lateDays} late of ${st.judgedIn} judged punch-ins`;
  document.getElementById('kpiEarly').textContent = st.earlyPct.toFixed(1) + '%';
  document.getElementById('kpiEarlySub').textContent = `${st.earlyDays} early of ${st.judgedOut} judged punch-outs`;
  document.getElementById('kpiAbsent').textContent = st.absPct.toFixed(1) + '%';
  document.getElementById('kpiLeave').textContent = st.leavePct.toFixed(1) + '%';
  document.getElementById('kpiAR').textContent = st.arPct.toFixed(1) + '%';
  document.getElementById('kpiARSub').textContent = `${st.ar} AR days`;
  document.getElementById('kpiAvgHours').textContent = formatMinsToHHMM(st.avgMins);

  renderCharts(recs);
  renderShiftTable(recs);
  renderScorecardTable(recs);
  renderRegisterTable(recs);
}

function renderCharts(recs) {
  if (typeof Chart === 'undefined') return;

  // 1 & 2: Monthly Trend & Monthly Hours
  const byMonth = {};
  recs.forEach(r => {
    const m = r.date.slice(0, 7);
    if (!byMonth[m]) byMonth[m] = [];
    byMonth[m].push(r);
  });
  const months = Object.keys(byMonth).sort();
  const attArr = [], puncArr = [], absArr = [], hrsArr = [];

  months.forEach(m => {
    const s = computeStats(byMonth[m]);
    attArr.push(+s.attPct.toFixed(1));
    puncArr.push(+s.puncPct.toFixed(1));
    absArr.push(+s.absPct.toFixed(1));
    hrsArr.push(+(s.avgMins / 60).toFixed(2));
  });

  drawChart('chartTrend', 'line', {
    labels: months,
    datasets: [
      { label: 'Attendance %', data: attArr, borderColor: '#2563eb', backgroundColor: '#2563eb', tension: 0.25 },
      { label: 'Punctuality %', data: puncArr, borderColor: '#16a34a', backgroundColor: '#16a34a', tension: 0.25 },
      { label: 'Absenteeism %', data: absArr, borderColor: '#dc2626', backgroundColor: '#dc2626', tension: 0.25 }
    ]
  }, { scales: { y: { min: 0, max: 100 } } });

  drawChart('chartHours', 'bar', {
    labels: months,
    datasets: [
      { label: 'Avg Hours', data: hrsArr, backgroundColor: '#0ea5e9', borderRadius: 4 }
    ]
  }, { scales: { y: { beginAtZero: true } } });

  // 3: Punch-in distribution
  const buckets = { 'Early (>5m)': 0, 'On Time (-5 to +10m)': 0, 'Late (11-30m)': 0, 'Late (>30m)': 0 };
  recs.forEach(r => {
    if (r.status !== 'P' || !r.judgedIn) return;
    const diff = r.inDiff !== null ? r.inDiff : r.lateMins;
    if (diff < -5) buckets['Early (>5m)']++;
    else if (diff <= GRACE_MINS) buckets['On Time (-5 to +10m)']++;
    else if (diff <= 30) buckets['Late (11-30m)']++;
    else buckets['Late (>30m)']++;
  });

  drawChart('chartPunchDist', 'bar', {
    labels: Object.keys(buckets),
    datasets: [{
      label: 'Punch-ins',
      data: Object.values(buckets),
      backgroundColor: ['#38bdf8', '#16a34a', '#f59e0b', '#dc2626'],
      borderRadius: 4
    }]
  });

  // 4: Leave & absence by weekday
  const dayNames = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
  const wdStats = Array.from({ length: 7 }, () => ({ rostered: 0, unavail: 0 }));
  recs.forEach(r => {
    const d = new Date(r.date + 'T00:00:00');
    if (isNaN(d.getTime())) return;
    const wd = d.getDay();
    if (r.status !== 'OFF' && r.status !== 'H') {
      wdStats[wd].rostered++;
      if (['LWP', 'CL', 'SL', 'PL', 'C-OFF'].includes(r.status)) {
        wdStats[wd].unavail++;
      }
    }
  });
  const wdPcts = wdStats.map(w => w.rostered ? +((w.unavail / w.rostered) * 100).toFixed(1) : 0);

  drawChart('chartWeekday', 'bar', {
    labels: dayNames,
    datasets: [{
      label: 'Leave + Absent %',
      data: wdPcts,
      backgroundColor: '#8b5cf6',
      borderRadius: 4
    }]
  }, { scales: { y: { beginAtZero: true } } });
}

function drawChart(canvasId, type, data, extraOpts = {}) {
  const ctx = document.getElementById(canvasId);
  if (!ctx) return;
  if (charts[canvasId]) charts[canvasId].destroy();

  charts[canvasId] = new Chart(ctx, {
    type,
    data,
    options: Object.assign({
      responsive: true,
      maintainAspectRatio: false,
      plugins: { legend: { position: 'bottom' } }
    }, extraOpts)
  });
}

function renderShiftTable(recs) {
  const tbody = document.getElementById('shiftTableBody');
  const shiftOrder = ['A', 'G', 'B', 'D', 'C'];
  const rowsHtml = shiftOrder.map(sh => {
    const sub = recs.filter(r => r.shift === sh);
    if (!sub.length) return '';
    const s = computeStats(sub);
    return `<tr>
      <td><strong>Shift ${sh}</strong></td>
      <td>${s.rostered}</td>
      <td>${s.attPct.toFixed(1)}%</td>
      <td>${s.puncPct.toFixed(1)}%</td>
      <td>${s.lateDays} (${s.latePct.toFixed(1)}%)</td>
      <td>${s.earlyDays} (${s.earlyPct.toFixed(1)}%)</td>
      <td>${s.absent}</td>
      <td>${s.leave}</td>
      <td>${s.ar}</td>
      <td>${formatMinsToHHMM(s.avgMins)}</td>
    </tr>`;
  }).join('');

  tbody.innerHTML = rowsHtml || '<tr><td colspan="10" style="text-align:center;color:#64748b;">No shift data available</td></tr>';
}

function renderScorecardTable(recs) {
  const tbody = document.getElementById('scorecardTableBody');
  const byEmp = new Map();

  recs.forEach(r => {
    if (!byEmp.has(r.empCode)) {
      byEmp.set(r.empCode, { code: r.empCode, name: r.empName, dept: r.dept, items: [] });
    }
    byEmp.get(r.empCode).items.push(r);
  });

  const rowsHtml = [...byEmp.values()]
    .sort((a, b) => a.name.localeCompare(b.name))
    .map(emp => {
      const s = computeStats(emp.items);
      return `<tr>
        <td>${escapeHtml(emp.code)}</td>
        <td><strong>${escapeHtml(emp.name)}</strong></td>
        <td>${escapeHtml(emp.dept)}</td>
        <td>${s.attPct.toFixed(1)}%</td>
        <td>${s.puncPct.toFixed(1)}%</td>
        <td>${s.lateDays}</td>
        <td>${s.earlyDays}</td>
        <td>${s.ar}</td>
        <td>${s.leave}</td>
        <td>${s.absent}</td>
        <td>${formatMinsToHHMM(s.avgMins)}</td>
      </tr>`;
    }).join('');

  tbody.innerHTML = rowsHtml || '<tr><td colspan="11" style="text-align:center;color:#64748b;">Upload Excel or load data.json to view scorecard</td></tr>';
}

function renderRegisterTable(recs) {
  const thead = document.getElementById('registerHead');
  const tbody = document.getElementById('registerBody');

  if (!recs.length) {
    thead.innerHTML = '';
    tbody.innerHTML = '<tr><td style="text-align:center;color:#64748b;">No records to display</td></tr>';
    return;
  }

  const dates = [...new Set(recs.map(r => r.date))].sort();
  const byEmp = new Map();

  recs.forEach(r => {
    if (!byEmp.has(r.empCode)) {
      byEmp.set(r.empCode, { code: r.empCode, name: r.empName, dept: r.dept, map: {} });
    }
    byEmp.get(r.empCode).map[r.date] = r;
  });

  thead.innerHTML = '<tr><th>Code</th><th>Name</th><th>Dept</th>' +
    dates.map(d => `<th>${d.slice(5)}</th>`).join('') + '</tr>';

  tbody.innerHTML = [...byEmp.values()]
    .sort((a, b) => a.name.localeCompare(b.name))
    .map(emp => {
      const cells = dates.map(d => {
        const rec = emp.map[d];
        if (!rec) return '<td>-</td>';
        const label = rec.status === 'P' ? `P (${rec.shift})` : rec.status;
        return `<td><span class="badge st-${rec.status}">${label}</span></td>`;
      }).join('');
      return `<tr>
        <td>${escapeHtml(emp.code)}</td>
        <td><strong>${escapeHtml(emp.name)}</strong></td>
        <td>${escapeHtml(emp.dept)}</td>
        ${cells}
      </tr>`;
    }).join('');
}

function exportDataJson() {
  if (!rawRecords.length) {
    alert('Pehle Excel file upload karein, fir data.json download karein!');
    return;
  }
  const blob = new Blob([JSON.stringify(rawRecords, null, 2)], { type: 'application/json' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = 'data.json';
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

function resetDashboard() {
  rawRecords = [];
  localStorage.removeItem(STORAGE_KEY);
  document.getElementById('excelInput').value = '';
  document.getElementById('filterFrom').value = '';
  document.getElementById('filterTo').value = '';
  document.getElementById('filterShift').value = 'ALL';
  document.getElementById('filterDept').innerHTML = '<option value="ALL">All Departments</option>';
  document.getElementById('filterEmp').innerHTML = '<option value="ALL">All Employees</option>';
  setStatusText('Reset complete — Upload Excel or load data.json');
  renderDashboard();
}

function escapeHtml(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

async function initDashboard() {
  document.getElementById('excelInput').addEventListener('change', handleFileSelect);
  ['filterFrom', 'filterTo', 'filterShift', 'filterDept', 'filterEmp'].forEach(id => {
    document.getElementById(id).addEventListener('change', renderDashboard);
  });

  // 1. Try fetching data.json from GitHub repo root
  try {
    const res = await fetch('data.json?t=' + Date.now());
    if (res.ok) {
      const json = await res.json();
      if (Array.isArray(json) && json.length > 0) {
        loadRecords(json, true);
        return;
      }
    }
  } catch (e) {
    // Fallback to localStorage if data.json not present yet
  }

  // 2. Fallback to LocalStorage
  try {
    const saved = localStorage.getItem(STORAGE_KEY);
    if (saved) {
      const parsed = JSON.parse(saved);
      if (Array.isArray(parsed) && parsed.length > 0) {
        loadRecords(parsed, false);
        return;
      }
    }
  } catch (e) {}

  setStatusText('Ready — Upload Excel file to view dashboard');
  renderDashboard();
}

document.addEventListener('DOMContentLoaded', initDashboard);
