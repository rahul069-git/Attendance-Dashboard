const GRACE_MINS = 10;

const SHIFTS = {
  A: { start: 420,  end: 960,  overnight: false },
  G: { start: 480,  end: 1020, overnight: false },
  B: { start: 840,  end: 1380, overnight: false },
  D: { start: 1200, end: 300,  overnight: true  },
  C: { start: 1320, end: 420,  overnight: true  }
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

  if (cfg && inMins !== null) {
    let actualIn = inMins;
    if (cfg.overnight && actualIn < 720) actualIn += 1440;
    const diffIn = actualIn - cfg.start;
    if (diffIn > GRACE_MINS) lateMins = diffIn;
  } else if (excelLateVal) {
    const rawLate = parseDurationToMins(excelLateVal);
    lateMins = rawLate > GRACE_MINS ? rawLate : 0;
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

  return { lateMins: lateMins, earlyMins: earlyMins };
}

function normalizeStatus(shiftCode, rawStatus, hasWorkOrIn) {
  const st = String(rawStatus || '').trim().toUpperCase();
  if (shiftCode === 'OFF' || st === 'O/O' || st === 'OFF' || st === 'WO') return 'OFF';
  if (st === 'H' || st === 'HOLIDAY') return 'H';
  if (st === 'CL' || st === 'SL' || st === 'PL' || st === 'C-OFF' || st === 'COFF' || st === 'EL') {
    return st === 'COFF' ? 'C-OFF' : st;
  }
  if (st === 'AR' || st === 'REG') return 'AR';
  if (st === 'LWP' || st === 'ABSENT' || (st === 'A' && !hasWorkOrIn)) return 'LWP';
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
    alert('Error: xlsx.full.min.js load nahi hua hai!');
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

function processExcelRows(rows) {
  if (!rows || !rows.length) {
    alert('Excel sheet khali hai!');
    return;
  }

  const sampleKeys = Object.keys(rows[0]);
  const dateColumns = sampleKeys.filter(k => parseExcelDate(k) !== null);
  let parsed = [];

  if (dateColumns.length >= 3) {
    rows.forEach((r, idx) => {
      const keys = Object.keys(r);
      const getVal = (candidates) => {
        const k = keys.find(key => candidates.some(c => key.toLowerCase().includes(c)));
        return k ? r[k] : '';
      };

      const empCode = String(getVal(['code', 'id', 'emp']) || ('EMP' + (idx + 1))).trim();
      const empName = String(getVal(['name', 'employee']) || empCode).trim();
      const dept = String(getVal(['dept', 'department']) || 'General').trim();
      const defaultShift = String(getVal(['shift', 'timing']) || 'G').trim();

      dateColumns.forEach(colKey => {
        const dateStr = parseExcelDate(colKey);
        const cellVal = String(r[colKey] || '').trim().toUpperCase();
        if (!dateStr || !cellVal) return;

        const isShiftLetter = (cellVal === 'A' || cellVal === 'B' || cellVal === 'C' || cellVal === 'D' || cellVal === 'G');
        const shiftCode = isShiftLetter ? cellVal : mapShiftCode(defaultShift, cellVal);
        const normStatus = normalizeStatus(shiftCode, cellVal, isShiftLetter || cellVal === 'P');

        parsed.push({
          empCode: empCode,
          empName: empName,
          dept: dept,
          date: dateStr,
          shift: shiftCode,
          status: normStatus,
          workMins: (normStatus === 'P' || normStatus === 'AR') ? 540 : 0,
          lateMins: 0,
          earlyMins: 0
        });
      });
    });
  } else {
    rows.forEach((r, idx) => {
      const keys = Object.keys(r);
      const getVal = (candidates) => {
        const k = keys.find(key => candidates.some(c => key.toLowerCase().includes(c)));
        return k ? r[k] : '';
      };

      const empCode = String(getVal(['code', 'id', 'emp id', 'emp_code']) || ('EMP' + (idx + 1))).trim();
      const empName = String(getVal(['name', 'employee']) || empCode).trim();
      const dept = String(getVal(['dept', 'department']) || 'General').trim();
      const dateStr = parseExcelDate(getVal(['date', 'day', 'att_date']));
      if (!dateStr) return;

      const rawShift = getVal(['shift', 'timing']);
      const rawStatus = String(getVal(['status', 'attendance', 'remark', 'leave']) || '').trim().toUpperCase();
      const inTime = getVal(['in time', 'in_time', 'punch in', 'in']);
      const outTime = getVal(['out time', 'out_time', 'punch out', 'out']);
      let workMins = parseDurationToMins(getVal(['work', 'duration', 'hours', 'total']));
      const excelLate = getVal(['late']);
      const excelEarly = getVal(['early']);

      const shiftCode = mapShiftCode(rawShift, rawStatus);

      if (!workMins && inTime !== '' && outTime !== '') {
        const iM = parseTimeToMins(inTime);
        const oM = parseTimeToMins(outTime);
        if (iM !== null && oM !== null) {
          workMins = oM >= iM ? (oM - iM) : (oM + 1440 - iM);
        }
      }

      const hasWorkOrIn = Boolean(inTime || workMins > 0);
      const normStatus = normalizeStatus(shiftCode, rawStatus, hasWorkOrIn);
      const punct = calculatePunctuality(shiftCode, inTime, outTime, excelLate, excelEarly);

      parsed.push({
        empCode: empCode,
        empName: empName,
        dept: dept,
        date: dateStr,
        shift: shiftCode,
        status: normStatus,
        workMins: workMins,
        lateMins: punct.lateMins,
        earlyMins: punct.earlyMins
      });
    });
  }

  if (!parsed.length) {
    setStatusText('No valid date rows found in Excel.');
    alert('Excel me Date column nahi mila! Detected Columns: ' + sampleKeys.join(', '));
    return;
  }

  rawRecords = parsed;
  try {
    localStorage.setItem('att_dashboard_data', JSON.stringify(rawRecords));
  } catch (e) {}

  populateFilters();
  applyFilters();
}

function downloadDataJson() {
  if (!rawRecords.length) {
    alert('Pehle Excel file upload karein!');
    return;
  }
  const blob = new Blob([JSON.stringify(rawRecords)], { type: 'application/json' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = 'data.json';
  a.click();
}

function populateFilters() {
  const allShifts = ['A', 'B', 'C', 'D', 'G'];
  const shifts = allShifts.filter(s => rawRecords.some(r => r.shift === s));
  const depts = Array.from(new Set(rawRecords.map(r => r.dept))).sort();
  const emps = Array.from(new Map(rawRecords.map(r => [r.empCode, r.empName])).entries());
  const dates = rawRecords.map(r => r.date).sort();

  const shiftSel = document.getElementById('filterShift');
  if (shiftSel) {
    shiftSel.innerHTML = '<option value="ALL">All Shifts</option>' +
      shifts.map(s => '<option value="' + s + '">' + s + ' Shift</option>').join('');
  }

  const deptSel = document.getElementById('filterDept');
  if (deptSel) {
    deptSel.innerHTML = '<option value="ALL">All Departments</option>' +
      depts.map(d => '<option value="' + d + '">' + d + '</option>').join('');
  }

  const empSel = document.getElementById('filterEmp');
  if (empSel) {
    empSel.innerHTML = '<option value="ALL">All Employees (' + emps.length + ')</option>' +
      emps.map(pair => '<option value="' + pair[0] + '">' + pair[1] + ' (' + pair[0] + ')</option>').join('');
  }

  if (dates.length) {
    const firstDate = dates[0];
    const lastDate = dates[dates.length - 1];
    const fFrom = document.getElementById('filterFrom');
    const fTo = document.getElementById('filterTo');
    if (fFrom) fFrom.value = firstDate;
    if (fTo) fTo.value = lastDate;
    setStatusText('Period: ' + firstDate + ' to ' + lastDate + ' | ' + emps.length + ' Employees | ' + rawRecords.length + ' Records');
  }
}

function applyFilters() {
  const from = document.getElementById('filterFrom') ? document.getElementById('filterFrom').value : '';
  const to = document.getElementById('filterTo') ? document.getElementById('filterTo').value : '';
  const shift = document.getElementById('filterShift') ? document.getElementById('filterShift').value : 'ALL';
  const dept = document.getElementById('filterDept') ? document.getElementById('filterDept').value : 'ALL';
  const emp = document.getElementById('filterEmp') ? document.getElementById('filterEmp').value : 'ALL';

  const filtered = rawRecords.filter(r => {
    if (from && r.date < from) return false;
    if (to && r.date > to) return false;
    if (shift !== 'ALL' && r.shift !== shift) return false;
    if (dept !== 'ALL' && r.dept !== dept) return false;
    if (emp !== 'ALL' && r.empCode !== emp) return false;
    return true;
  });

  renderDashboard(filtered);
}

function renderDashboard(data) {
  let rostered = 0, presentOrAR = 0, arDays = 0, leaveDays = 0, absentDays = 0;
  let judged = 0, onTimeCount = 0, lateCount = 0, earlyCount = 0, totalWorkMins = 0, presentCountForHours = 0;

  data.forEach(r => {
    if (r.status === 'OFF' || r.status === 'H') return;
    rostered++;

    if (r.status === 'P' || r.status === 'AR') {
      presentOrAR++;
      if (r.status === 'AR') arDays++;
      if (r.workMins > 0) {
        totalWorkMins += r.workMins;
        presentCountForHours++;
      }
      if (r.status === 'P') {
        judged++;
        const isLate = r.lateMins > 0;
        const isEarly = r.earlyMins > 0;
        if (isLate) lateCount++;
        if (isEarly) earlyCount++;
        if (!isLate && !isEarly) onTimeCount++;
      }
    } else if (r.status === 'CL' || r.status === 'SL' || r.status === 'PL' || r.status === 'C-OFF') {
      leaveDays++;
    } else if (r.status === 'LWP') {
      absentDays++;
    }
  });

  const pct = (num, den) => den > 0 ? ((num / den) * 100).toFixed(1) + '%' : '0.0%';

  document.getElementById('kpiAttendance').textContent = pct(presentOrAR, rostered);
  document.getElementById('kpiAttendanceSub').textContent = presentOrAR + ' present / ' + rostered + ' rostered days';

  document.getElementById('kpiPunctuality').textContent = pct(onTimeCount, judged);
  document.getElementById('kpiPunctualitySub').textContent = onTimeCount + ' on-time (10m grace) of ' + judged;

  document.getElementById('kpiLate').textContent = pct(lateCount, judged);
  document.getElementById('kpiLateSub').textContent = lateCount + ' late (>10m grace)';

  document.getElementById('kpiEarly').textContent = pct(earlyCount, judged);
  document.getElementById('kpiEarlySub').textContent = earlyCount + ' early punch-outs';

  document.getElementById('kpiAbsent').textContent = pct(absentDays, rostered);
  document.getElementById('kpiAbsentSub').textContent = absentDays + ' absent / ' + rostered + ' rostered days';

  document.getElementById('kpiLeave').textContent = pct(leaveDays, rostered);
  document.getElementById('kpiLeaveSub').textContent = leaveDays + ' leave days';

  document.getElementById('kpiAR').textContent = pct(arDays, rostered);
  document.getElementById('kpiARSub').textContent = arDays + ' AR days';

  const avgMins = presentCountForHours > 0 ? totalWorkMins / presentCountForHours : 0;
  document.getElementById('kpiHours').textContent = formatMinsToHHMM(avgMins);

  renderCharts(data);
  renderShiftTable(data);
  renderScorecardAndRegister(data);
}

function renderCharts(data) {
  if (typeof Chart === 'undefined') return;

  const monthMap = {};
  const weekdayMap = {
    Sun: { r: 0, l: 0, a: 0 }, Mon: { r: 0, l: 0, a: 0 }, Tue: { r: 0, l: 0, a: 0 },
    Wed: { r: 0, l: 0, a: 0 }, Thu: { r: 0, l: 0, a: 0 }, Fri: { r: 0, l: 0, a: 0 }, Sat: { r: 0, l: 0, a: 0 }
  };
  const daysArr = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
  const punchBuckets = [0, 0, 0, 0, 0];

  data.forEach(r => {
    const mKey = r.date.slice(0, 7);
    if (!monthMap[mKey]) monthMap[mKey] = { r: 0, p: 0, a: 0, judged: 0, onTime: 0, mins: 0, pCnt: 0 };

    const dObj = new Date(r.date);
    const wName = daysArr[dObj.getDay()];

    if (r.status !== 'OFF' && r.status !== 'H') {
      monthMap[mKey].r++;
      if (wName) weekdayMap[wName].r++;

      if (r.status === 'P' || r.status === 'AR') {
        monthMap[mKey].p++;
        if (r.workMins > 0) { monthMap[mKey].mins += r.workMins; monthMap[mKey].pCnt++; }
        if (r.status === 'P') {
          monthMap[mKey].judged++;
          if (r.lateMins === 0 && r.earlyMins === 0) monthMap[mKey].onTime++;
          if (r.lateMins === 0) punchBuckets[0]++;
          else if (r.lateMins <= 15) punchBuckets[1]++;
          else if (r.lateMins <= 30) punchBuckets[2]++;
          else if (r.lateMins <= 60) punchBuckets[3]++;
          else punchBuckets[4]++;
        }
      } else if (r.status === 'LWP') {
        monthMap[mKey].a++;
        if (wName) weekdayMap[wName].a++;
      } else {
        if (wName) weekdayMap[wName].l++;
      }
    }
  });

  const months = Object.keys(monthMap).sort();
  const attSeries = months.map(m => monthMap[m].r ? +(monthMap[m].p / monthMap[m].r * 100).toFixed(1) : 0);
  const puncSeries = months.map(m => monthMap[m].judged ? +(monthMap[m].onTime / monthMap[m].judged * 100).toFixed(1) : 0);
  const absSeries = months.map(m => monthMap[m].r ? +(monthMap[m].a / monthMap[m].r * 100).toFixed(1) : 0);
  const hrsSeries = months.map(m => monthMap[m].pCnt ? +(monthMap[m].mins / monthMap[m].pCnt / 60).toFixed(2) : 0);

  Object.values(charts).forEach(c => { if (c) c.destroy(); });

  const c1 = document.getElementById('trendChart');
  if (c1) {
    charts.trend = new Chart(c1, {
      type: 'line',
      data: {
        labels: months,
        datasets: [
          { label: 'Attendance %', data: attSeries, borderColor: '#1d4ed8', tension: 0.2 },
          { label: 'Punctuality %', data: puncSeries, borderColor: '#c2410c', tension: 0.2 },
          { label: 'Absenteeism %', data: absSeries, borderColor: '#475569', tension: 0.2 }
        ]
      },
      options: { responsive: true, maintainAspectRatio: false }
    });
  }

  const c2 = document.getElementById('hoursChart');
  if (c2) {
    charts.hours = new Chart(c2, {
      type: 'line',
      data: {
        labels: months,
        datasets: [{ label: 'Avg Hours', data: hrsSeries, borderColor: '#1d4ed8', tension: 0.2 }]
      },
      options: { responsive: true, maintainAspectRatio: false }
    });
  }

  const c3 = document.getElementById('punchChart');
  if (c3) {
    charts.punch = new Chart(c3, {
      type: 'bar',
      data: {
        labels: ['On Time (<=10m)', '11-15m Late', '16-30m Late', '31-60m Late', '>60m Late'],
        datasets: [{ label: 'Days', data: punchBuckets, backgroundColor: ['#15803d', '#22c55e', '#ca8a04', '#c2410c', '#b91c1c'] }]
      },
      options: { responsive: true, maintainAspectRatio: false }
    });
  }

  const c4 = document.getElementById('weekdayChart');
  if (c4) {
    const wLabels = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'];
    charts.weekday = new Chart(c4, {
      type: 'bar',
      data: {
        labels: wLabels,
        datasets: [
          { label: 'Leave %', data: wLabels.map(w => weekdayMap[w].r ? +(weekdayMap[w].l / weekdayMap[w].r * 100).toFixed(1) : 0), backgroundColor: '#1d4ed8' },
          { label: 'Absent %', data: wLabels.map(w => weekdayMap[w].r ? +(weekdayMap[w].a / weekdayMap[w].r * 100).toFixed(1) : 0), backgroundColor: '#b91c1c' }
        ]
      },
      options: { responsive: true, maintainAspectRatio: false, scales: { x: { stacked: true }, y: { stacked: true } } }
    });
  }
}

function makeBarHtml(pctVal, color) {
  return '<div class="bar-cell"><div class="bar-bg"><div class="bar-fill" style="width:' + pctVal + '%;background:' + color + '"></div></div><span>' + pctVal + '%</span></div>';
}

function renderShiftTable(data) {
  const tbody = document.getElementById('shiftTableBody');
  if (!tbody) return;

  const map = {};
  data.forEach(r => {
    if (r.status === 'OFF' || r.status === 'H') return;
    if (!map[r.shift]) map[r.shift] = { r: 0, p: 0, j: 0, on: 0, late: 0, early: 0, abs: 0, lv: 0, ar: 0, mins: 0, pCnt: 0 };
    const s = map[r.shift];
    s.r++;
    if (r.status === 'P' || r.status === 'AR') {
      s.p++;
      if (r.status === 'AR') s.ar++;
      if (r.workMins > 0) { s.mins += r.workMins; s.pCnt++; }
      if (r.status === 'P') {
        s.j++;
        if (r.lateMins > 0) s.late++;
        if (r.earlyMins > 0) s.early++;
        if (r.lateMins === 0 && r.earlyMins === 0) s.on++;
      }
    } else if (r.status === 'LWP') s.abs++;
    else s.lv++;
  });

  const order = ['A', 'B', 'C', 'D', 'G'];
  const sortedShifts = Object.keys(map).sort((a, b) => order.indexOf(a) - order.indexOf(b));

  tbody.innerHTML = sortedShifts.map(sh => {
    const s = map[sh];
    const att = s.r ? Math.round((s.p / s.r) * 100) : 0;
    const punc = s.j ? Math.round((s.on / s.j) * 100) : 0;
    const late = s.j ? Math.round((s.late / s.j) * 100) : 0;
    const early = s.j ? Math.round((s.early / s.j) * 100) : 0;
    return '<tr>' +
      '<td><strong>' + sh + ' shift</strong></td>' +
      '<td>' + s.r + '</td>' +
      '<td>' + makeBarHtml(att, '#1d4ed8') + '</td>' +
      '<td>' + makeBarHtml(punc, '#c2410c') + '</td>' +
      '<td>' + makeBarHtml(late, '#ca8a04') + '</td>' +
      '<td>' + makeBarHtml(early, '#ea580c') + '</td>' +
      '<td>' + s.abs + '</td>' +
      '<td>' + s.lv + '</td>' +
      '<td>' + s.ar + '</td>' +
      '<td>' + formatMinsToHHMM(s.pCnt ? s.mins / s.pCnt : 0) + '</td>' +
    '</tr>';
  }).join('');
}

function renderScorecardAndRegister(data) {
  const empMap = {};
  const allDates = Array.from(new Set(data.map(r => r.date))).sort();

  data.forEach(r => {
    if (!empMap[r.empCode]) {
      empMap[r.empCode] = {
        code: r.empCode, name: r.empName, dept: r.dept,
        r: 0, p: 0, j: 0, on: 0, late: 0, early: 0, ar: 0, lv: 0, abs: 0, mins: 0, pCnt: 0,
        days: {}
      };
    }
    const e = empMap[r.empCode];
    e.days[r.date] = r;

    if (r.status === 'OFF' || r.status === 'H') return;
    e.r++;
    if (r.status === 'P' || r.status === 'AR') {
      e.p++;
      if (r.status === 'AR') e.ar++;
      if (r.workMins > 0) { e.mins += r.workMins; e.pCnt++; }
      if (r.status === 'P') {
        e.j++;
        if (r.lateMins > 0) e.late++;
        if (r.earlyMins > 0) e.early++;
        if (r.lateMins === 0 && r.earlyMins === 0) e.on++;
      }
    } else if (r.status === 'LWP') e.abs++;
    else e.lv++;
  });

  const emps = Object.values(empMap);

  const scBody = document.getElementById('scorecardTableBody');
  if (scBody) {
    scBody.innerHTML = emps.map(e => {
      const att = e.r ? Math.round((e.p / e.r) * 100) : 0;
      const punc = e.j ? Math.round((e.on / e.j) * 100) : 0;
      return '<tr>' +
        '<td>' + e.code + '</td>' +
        '<td><strong>' + e.name + '</strong></td>' +
        '<td>' + e.dept + '</td>' +
        '<td>' + makeBarHtml(att, '#1d4ed8') + '</td>' +
        '<td>' + makeBarHtml(punc, '#c2410c') + '</td>' +
        '<td>' + e.late + '</td>' +
        '<td>' + e.early + '</td>' +
        '<td>' + e.ar + '</td>' +
        '<td>' + e.lv + '</td>' +
        '<td>' + e.abs + '</td>' +
        '<td>' + formatMinsToHHMM(e.pCnt ? e.mins / e.pCnt : 0) + '</td>' +
      '</tr>';
    }).join('');
  }

  const regHead = document.getElementById('registerHead');
  const regBody = document.getElementById('registerBody');
  if (regHead && regBody) {
    regHead.innerHTML = '<tr>' +
      '<th>Code</th>' +
      '<th>Employee Name</th>' +
      '<th>Department</th>' +
      allDates.map(d => '<th>' + d.slice(5) + '</th>').join('') +
      '<th>Remarks (Attendance | Punctuality | Avg Hrs)</th>' +
    '</tr>';

    regBody.innerHTML = emps.map(e => {
      const attPct = e.r ? ((e.p / e.r) * 100).toFixed(1) : '0.0';
      const puncPct = e.j ? ((e.on / e.j) * 100).toFixed(1) : '0.0';
      const avgHrs = formatMinsToHHMM(e.pCnt ? e.mins / e.pCnt : 0);

      const dayCells = allDates.map(d => {
        const rec = e.days[d];
        if (!rec) return '<td>-</td>';

        if (rec.status === 'CL' || rec.status === 'SL' || rec.status === 'PL' || rec.status === 'C-OFF') {
          return '<td><span class="badge b-leave">' + rec.status + '</span></td>';
        }
        if (rec.status === 'OFF' || rec.shift === 'OFF') {
          return '<td><span class="badge b-off">OFF</span></td>';
        }
        if (rec.status === 'LWP') {
          return '<td><span class="badge b-lwp">LWP</span></td>';
        }
        if (rec.status === 'AR') {
          return '<td><span class="badge b-ar">' + rec.shift + ' (AR)</span></td>';
        }
        return '<td><span class="badge b-shift">' + rec.shift + '</span></td>';
      }).join('');

      const remarksText = 'Att: <strong>' + attPct + '%</strong> | Punc: <strong>' + puncPct + '%</strong> | Avg Hrs: <strong>' + avgHrs + '</strong>';

      return '<tr>' +
        '<td>' + e.code + '</td>' +
        '<td><strong>' + e.name + '</strong></td>' +
        '<td>' + e.dept + '</td>' +
        dayCells +
        '<td>' + remarksText + '</td>' +
      '</tr>';
    }).join('');
  }
}

function clearSavedData() {
  localStorage.removeItem('att_dashboard_data');
  location.reload();
}

window.addEventListener('DOMContentLoaded', async function () {
  const fileInput = document.getElementById('excelInput');
  if (fileInput) {
    fileInput.addEventListener('change', handleFileSelect);
  }

  setStatusText('Checking saved report...');

  const localData = localStorage.getItem('att_dashboard_data');
  if (localData) {
    try {
      rawRecords = JSON.parse(localData);
    } catch (e) {
      rawRecords = [];
    }
  }

  if (!rawRecords.length) {
    try {
      const res = await fetch('data.json?t=' + Date.now());
      if (res.ok) {
        const json = await res.json();
        if (Array.isArray(json) && json.length) rawRecords = json;
      }
    } catch (e) {}
  }

  if (rawRecords.length) {
    populateFilters();
    applyFilters();
  } else {
    setStatusText('Ready — Click "Upload Excel" to load report');
  }
});
