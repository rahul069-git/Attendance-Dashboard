const GRACE_MINS = 10;
const STORAGE_KEY = 'attendance_dashboard_records_v5';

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

  if (['O/O', 'OFF', 'WO', 'W/O', 'WEEKOFF'].includes(st) || ['O/O', 'OFF', 'WO', 'W/O', 'WEEKOFF'].includes(sh)) {
    return 'OFF';
  }
  if (['A', 'B', 'C', 'D', 'G'].includes(sh)) return sh;
  if (['A', 'B', 'C', 'D', 'G'].includes(st)) return st;

  if (sh.startsWith('07:') || sh.startsWith('7:') || /^A/.test(sh) || sh.includes('SHIFT A')) return 'A';
  if (sh.startsWith('08:') || sh.startsWith('8:') || /^G/.test(sh) || sh.includes('SHIFT G') || sh.includes('GEN')) return 'G';
  if (sh.startsWith('14:') || sh.startsWith('2:') || /^B/.test(sh) || sh.includes('SHIFT B')) return 'B';
  if (sh.startsWith('20:') || /^D/.test(sh) || sh.includes('SHIFT D')) return 'D';
  if (sh.startsWith('22:') || sh.startsWith('10:') || /^C/.test(sh) || sh.includes('SHIFT C')) return 'C';

  return 'G';
}

function parseTimeToMins(val) {
  if (val === '' || val === null || val === undefined) return null;
  if (typeof val === 'number') {
    const frac = val % 1;
    if (frac === 0 && val > 0 && val <= 24) return Math.round(val * 60);
    return Math.round(frac * 1440);
  }
  const str = String(val).trim();
  if (!str || str === '-' || str === '--:--' || str === '00:00') return null;
  const match = str.match(/(\d{1,2}):(\d{2})/);
  if (!match) return null;
  let h = parseInt(match[1], 10);
  const m = parseInt(match[2], 10);
  if (str.toLowerCase().includes('pm') && h < 12) h += 12;
  if (str.toLowerCase().includes('am') && h === 12) h = 0;
  return h * 60 + m;
}

function parseDurationToMins(val) {
  if (val === '' || val === null || val === undefined) return 0;
  if (typeof val === 'number') {
    if (val > 0 && val < 1) return Math.round(val * 1440);
    return Math.round(val * 60);
  }
  const str = String(val).trim();
  if (!str || str === '-') return 0;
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

function parseExcelDate(val, fallbackYear, fallbackMonth) {
  if (val === '' || val === null || val === undefined) return null;

  if (typeof val === 'number' && val > 30000 && val < 60000) {
    const d = new Date(Math.round((val - 25569) * 86400 * 1000));
    return d.toISOString().split('T')[0];
  }

  const str = String(val).replace(/\s+/g, ' ').trim();

  // Plain day number 1..31
  if (/^\d{1,2}$/.test(str) && fallbackYear && fallbackMonth) {
    const dayNum = parseInt(str, 10);
    if (dayNum >= 1 && dayNum <= 31) {
      return `${fallbackYear}-${fallbackMonth}-${String(dayNum).padStart(2, '0')}`;
    }
  }

  // Day + Weekday like "01 Sun", "1-Mon", "01 (Sun)"
  const dayWd = str.match(/^(\d{1,2})[\s\-/()]+(?:sun|mon|tue|wed|thu|fri|sat)[a-z)]*$/i);
  if (dayWd && fallbackYear && fallbackMonth) {
    const dayNum = parseInt(dayWd[1], 10);
    if (dayNum >= 1 && dayNum <= 31) {
      return `${fallbackYear}-${fallbackMonth}-${String(dayNum).padStart(2, '0')}`;
    }
  }

  // Ordinal / Month name: "01st Nov", "01-Nov-2026", "Nov 01"
  const ordMatch = str.match(/^(\d{1,2})(?:st|nd|rd|th)?[\s\-/]+([a-zA-Z]{3,9})(?:[\s\-/,]+(\d{2,4}))?$/i);
  if (ordMatch) {
    const day = ordMatch[1].padStart(2, '0');
    const monKey = ordMatch[2].slice(0, 3).toLowerCase();
    const mon = MONTHS_MAP[monKey];
    if (mon) {
      let yr = ordMatch[3] || fallbackYear || String(new Date().getFullYear());
      if (yr.length === 2) yr = '20' + yr;
      return `${yr}-${mon}-${day}`;
    }
  }

  const monFirst = str.match(/^([a-zA-Z]{3,9})[\s\-/]+(\d{1,2})(?:st|nd|rd|th)?(?:[\s\-/,]+(\d{2,4}))?$/i);
  if (monFirst) {
    const monKey = monFirst[1].slice(0, 3).toLowerCase();
    const mon = MONTHS_MAP[monKey];
    if (mon) {
      const day = monFirst[2].padStart(2, '0');
      let yr = monFirst[3] || fallbackYear || String(new Date().getFullYear());
      if (yr.length === 2) yr = '20' + yr;
      return `${yr}-${mon}-${day}`;
    }
  }

  // YYYY-MM-DD
  const ymd = str.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (ymd) {
    return `${ymd[1]}-${ymd[2].padStart(2, '0')}-${ymd[3].padStart(2, '0')}`;
  }

  // DD-MM-YYYY or DD/MM/YYYY
  const dmy = str.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})/);
  if (dmy) {
    const day = dmy[1].padStart(2, '0');
    const mon = dmy[2].padStart(2, '0');
    const yr = dmy[3].length === 2 ? '20' + dmy[3] : dmy[3];
    return `${yr}-${mon}-${day}`;
  }

  return null;
}

function detectSheetPeriod(matrix, sheetName) {
  let year = String(new Date().getFullYear());
  let month = String(new Date().getMonth() + 1).padStart(2, '0');

  const scanTexts = [sheetName || ''];
  for (let i = 0; i < Math.min(matrix.length, 12); i++) {
    (matrix[i] || []).forEach(c => {
      if (c !== '' && c !== null && c !== undefined) scanTexts.push(String(c));
    });
  }

  for (const txt of scanTexts) {
    const m = txt.match(/(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[\s\-/,]*(20\d{2})?/i);
    if (m) {
      month = MONTHS_MAP[m[1].toLowerCase()];
      if (m[2]) year = m[2];
      break;
    }
    const y = txt.match(/(20\d{2})/);
    if (y) year = y[1];
  }
  return { year, month };
}

function extractTimesFromCell(str) {
  if (!str) return [];
  const matches = String(str).match(/\d{1,2}:\d{2}(?::\d{2})?/g);
  return matches || [];
}

function classifyCellToken(rawText, defaultShift, hasWorkOrPunch) {
  const upper = String(rawText || '').trim().toUpperCase();
  const clean = upper.replace(/[()\[\],;/\]+/g, ' ').replace(/\s+/g, ' ').trim();
  const tokens = clean.split(' ').filter(Boolean);

  if (
    upper.includes('O/O') || upper.includes('W/O') ||
    tokens.some(t => ['OFF', 'WO', 'WEEKOFF', 'WOFF'].includes(t))
  ) {
    return { status: 'OFF', shift: 'OFF' };
  }
  if (tokens.some(t => ['H', 'HOL', 'HOLIDAY', 'PH', 'NH'].includes(t))) {
    return { status: 'H', shift: 'OFF' };
  }
  if (
    upper.includes('C-OFF') || upper.includes('COFF') || upper.includes('C/OFF') ||
    tokens.some(t => ['COFF', 'C-OFF', 'COMP'].includes(t))
  ) {
    return { status: 'C-OFF', shift: defaultShift };
  }
  if (tokens.some(t => ['CL', 'CASUAL'].includes(t))) return { status: 'CL', shift: defaultShift };
  if (tokens.some(t => ['SL', 'SICK'].includes(t))) return { status: 'SL', shift: defaultShift };
  if (tokens.some(t => ['PL', 'EL', 'PRIVILEGE', 'EARNED'].includes(t))) return { status: 'PL', shift: defaultShift };
  if (tokens.some(t => ['LWP', 'ABS', 'ABSENT', 'AB', 'LOP'].includes(t))) return { status: 'LWP', shift: defaultShift };
  if (tokens.some(t => ['AR', 'OD', 'REG', 'REGULARIZED'].includes(t))) return { status: 'AR', shift: defaultShift };

  const shiftToken = tokens.find(t => ['A', 'B', 'C', 'D', 'G'].includes(t));
  const resolvedShift = shiftToken || mapShiftCode(defaultShift, '');

  if (
    shiftToken ||
    hasWorkOrPunch ||
    tokens.some(t => ['P', 'PRESENT', 'PR', 'HD', 'HALFDAY', '1', '1.0'].includes(t))
  ) {
    return { status: 'P', shift: resolvedShift };
  }

  return { status: 'LWP', shift: defaultShift };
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

function switchTab(tab, btn) {
  document.querySelectorAll('.subnav button').forEach(b => b.classList.remove('active'));
  if (btn) btn.classList.add('active');
  document.getElementById('tab-overview').classList.toggle('hidden', tab !== 'overview');
  document.getElementById('tab-register').classList.toggle('hidden', tab !== 'register');
}

function handleFileSelect(e) {
  const input = e.target;
  const file = input.files && input.files[0];
  if (!file) return;

  setStatusText('Reading "' + file.name + '"...');

  if (typeof XLSX === 'undefined') {
    alert('Error: XLSX library load nahi hua hai! Internet connection check karke page refresh karein.');
    input.value = '';
    return;
  }

  const reader = new FileReader();
  reader.onerror = function () {
    setStatusText('File read error.');
    alert('File read karne me problem aayi. Kripya file band karke dobara chunein.');
    input.value = '';
  };

  reader.onload = function (evt) {
    try {
      const data = new Uint8Array(evt.target.result);
      const workbook = XLSX.read(data, { type: 'array' });

      let allParsed = [];
      let debugPreview = [];

      for (const sheetName of workbook.SheetNames) {
        const sheet = workbook.Sheets[sheetName];
        const matrix = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: false });
        if (!matrix || matrix.length < 2) continue;

        if (debugPreview.length < 3) {
          for (let i = 0; i < Math.min(matrix.length, 6); i++) {
            const nonEmpty = (matrix[i] || []).filter(c => String(c || '').trim() !== '');
            if (nonEmpty.length) debugPreview.push(`Row ${i + 1}: ` + nonEmpty.slice(0, 8).join(' | '));
          }
        }

        const sheetRecords = parseSheetMatrix(matrix, sheetName);
        if (sheetRecords.length > 0) {
          allParsed = allParsed.concat(sheetRecords);
        }
      }

      input.value = '';

      if (!allParsed.length) {
        setStatusText('Could not detect columns in "' + file.name + '"');
        alert(
          'Excel file padhi gayi, par columns match nahi hue.

' +
          'Sheet ki shuruati rows:
' + debugPreview.join('
') +
          '

Kripya is message ka screenshot chat me bhej dein!'
        );
        return;
      }

      loadRecords(allParsed, true);
    } catch (err) {
      input.value = '';
      setStatusText('Error reading Excel file.');
      alert('Excel file padhne me error aaya: ' + err.message);
    }
  };
  reader.readAsArrayBuffer(file);
}

function findHeaderRowIndex(matrix, period) {
  let bestIdx = 0;
  let bestScore = -1;

  for (let i = 0; i < Math.min(matrix.length, 25); i++) {
    const row = matrix[i] || [];
    let score = 0;
    let dateCols = 0;
    row.forEach(cell => {
      const s = String(cell || '').replace(/\s+/g, ' ').trim().toLowerCase();
      if (!s) return;
      if (['emp code', 'code', 'emp id', 'employee code', 'card no', 'id', 'e.code', 'ecode', 'emp. code'].includes(s)) score += 6;
      if (['emp name', 'name', 'employee name', 'employee', 'e.name', 'ename', 'emp. name'].includes(s)) score += 6;
      if (['department', 'dept', 'shift', 'date', 'in time', 'out time', 'status'].includes(s)) score += 3;
      if (parseExcelDate(cell, period.year, period.month) !== null) dateCols++;
    });
    if (dateCols >= 5) score += dateCols * 3;
    if (score > bestScore) {
      bestScore = score;
      bestIdx = i;
    }
  }
  return bestIdx;
}

function findColIndex(headers, candidates) {
  for (const c of candidates) {
    const idx = headers.findIndex(h => h === c);
    if (idx !== -1) return idx;
  }
  for (const c of candidates) {
    const idx = headers.findIndex(h => h.includes(c));
    if (idx !== -1) return idx;
  }
  return -1;
}

function parseSheetMatrix(matrix, sheetName) {
  const period = detectSheetPeriod(matrix, sheetName);
  const headerIdx = findHeaderRowIndex(matrix, period);
  const rawHeaders = matrix[headerIdx].map(h => String(h || '').replace(/\s+/g, ' ').trim());
  const headers = rawHeaders.map(h => h.toLowerCase());

  const dateCols = [];
  rawHeaders.forEach((h, idx) => {
    const d = parseExcelDate(h, period.year, period.month);
    if (d) dateCols.push({ idx, date: d });
  });

  const codeIdx = findColIndex(headers, ['emp code', 'emp. code', 'employee code', 'e.code', 'ecode', 'code', 'emp id', 'card no', 'id']);
  const nameIdx = findColIndex(headers, ['emp name', 'emp. name', 'employee name', 'e.name', 'ename', 'name', 'employee']);
  const deptIdx = findColIndex(headers, ['department', 'dept', 'division', 'section', 'designation']);
  const shiftIdx = findColIndex(headers, ['shift', 'shift code', 'timing']);
  const workedIdx = findColIndex(headers, ['worked hours', 'work hours', 'total hours', 'net hrs', 'working hours', 'duration']);
  const lateIdx = findColIndex(headers, ['no. of late comings', 'late comings', 'late days', 'late count', 'late', 'late mins']);
  const earlyIdx = findColIndex(headers, ['early exit', 'early exits', 'early out', 'early count', 'early', 'early mins']);

  let parsed = [];

  // FORMAT 1: Matrix / Register Format
  if (dateCols.length >= 5) {
    let currentEmp = null;

    for (let r = headerIdx + 1; r < matrix.length; r++) {
      const row = matrix[r] || [];
      if (row.every(c => String(c || '').trim() === '')) continue;

      const rawCode = codeIdx !== -1 ? String(row[codeIdx] || '').trim() : '';
      const rawName = nameIdx !== -1 ? String(row[nameIdx] || '').trim() : '';
      const leftColsText = row.slice(0, dateCols[0].idx).map(v => String(v || '').trim()).join(' ').toLowerCase();

      if (leftColsText.includes('total') || leftColsText.includes('grand') || leftColsText.includes('summary') || leftColsText.includes('prepared by')) {
        continue;
      }

      const isSubRowLabel = ['in time', 'out time', 'punch in', 'punch out', 'in', 'out', 'shift', 'status', 'work hrs', 'worked', 'late', 'early'].some(k => leftColsText.includes(k));
      const isContinuation = currentEmp && (!rawCode || rawCode === currentEmp.empCode) && (!rawName || rawName === currentEmp.empName || isSubRowLabel);

      if (isContinuation) {
        const isInRow = leftColsText.includes('in time') || leftColsText.includes('punch in') || leftColsText.includes('arrival') || /in/.test(leftColsText);
        const isOutRow = leftColsText.includes('out time') || leftColsText.includes('punch out') || leftColsText.includes('departure') || /out/.test(leftColsText);
        const isWorkRow = leftColsText.includes('work') || leftColsText.includes('hrs') || leftColsText.includes('hour');

        dateCols.forEach(dc => {
          const cellStr = String(row[dc.idx] || '').trim();
          if (!cellStr) return;

          const times = extractTimesFromCell(cellStr);
          let rec = currentEmp.recordsByDate[dc.date];
          if (!rec) {
            rec = {
              empCode: currentEmp.empCode,
              empName: currentEmp.empName,
              dept: currentEmp.dept,
              date: dc.date,
              shift: currentEmp.defaultShift,
              status: 'LWP',
              workMins: 540,
              lateMins: 0,
              earlyMins: 0,
              inDiff: null,
              judgedIn: false,
              judgedOut: false,
              _inTime: null,
              _outTime: null
            };
            currentEmp.recordsByDate[dc.date] = rec;
            parsed.push(rec);
          }

          if (isWorkRow && times.length > 0) {
            rec.workMins = parseDurationToMins(times[0]);
            if (rec.workMins > 0 && rec.status === 'LWP') rec.status = 'P';
          } else if (times.length > 0) {
            if (isInRow) {
              rec._inTime = times[0];
            } else if (isOutRow) {
              rec._outTime = times[times.length - 1];
            } else {
              if (!rec._inTime) rec._inTime = times[0];
              if (times.length > 1) rec._outTime = times[times.length - 1];
            }
          } else {
            const cls = classifyCellToken(cellStr, currentEmp.defaultShift, false);
            rec.status = cls.status;
            rec.shift = cls.shift;
            if (cls.status === 'P') {
              rec.judgedIn = true;
              rec.judgedOut = true;
              rec.inDiff = 0;
            }
          }
        });
        continue;
      }

      if (currentEmp) finalizeEmployeeMatrixRecords(currentEmp);

      const empCode = rawCode || ('EMP' + r);
      const empName = rawName || empCode;
      const dept = deptIdx !== -1 && String(row[deptIdx] || '').trim() ? String(row[deptIdx]).trim() : 'General';
      const defaultShift = shiftIdx !== -1 ? mapShiftCode(row[shiftIdx], '') : 'G';
      const totalWorkedMins = workedIdx !== -1 ? parseDurationToMins(row[workedIdx]) : 0;
      const lateCountVal = lateIdx !== -1 ? (parseInt(row[lateIdx], 10) || 0) : 0;
      const earlyCountVal = earlyIdx !== -1 ? (parseInt(row[earlyIdx], 10) || 0) : 0;

      currentEmp = {
        empCode,
        empName,
        dept,
        defaultShift,
        totalWorkedMins,
        lateCountVal,
        earlyCountVal,
        recordsByDate: {}
      };

      dateCols.forEach(dc => {
        const cellStr = String(row[dc.idx] || '').trim();
        if (!cellStr) return;

        const times = extractTimesFromCell(cellStr);
        const hasPunch = times.length > 0;
        const { status, shift } = classifyCellToken(cellStr, defaultShift, hasPunch);

        const rec = {
          empCode,
          empName,
          dept,
          date: dc.date,
          shift,
          status,
          workMins: (status === 'P' || status === 'AR') ? 540 : 0,
          lateMins: 0,
          earlyMins: 0,
          inDiff: status === 'P' ? 0 : null,
          judgedIn: status === 'P',
          judgedOut: status === 'P',
          _inTime: times[0] || null,
          _outTime: times.length > 1 ? times[times.length - 1] : null
        };

        currentEmp.recordsByDate[dc.date] = rec;
        parsed.push(rec);
      });
    }

    if (currentEmp) finalizeEmployeeMatrixRecords(currentEmp);
    return parsed;
  }

  // FORMAT 2: Row-wise / Daily Punch Log Format
  const dateIdx = findColIndex(headers, ['date', 'att date', 'attendance date', 'punch date', 'day']);
  const statusIdx = findColIndex(headers, ['status', 'attendance', 'att status', 'att', 'remark', 'leave']);
  const inIdx = findColIndex(headers, ['in time', 'in', 'punch in', 'check in', 'first in', 'arrival', 'time in']);
  const outIdx = findColIndex(headers, ['out time', 'out', 'punch out', 'check out', 'last out', 'departure', 'time out']);
  const punchAllIdx = findColIndex(headers, ['punches', 'punch', 'logs', 'swipe']);

  if (dateIdx !== -1) {
    let lastEmpCode = '', lastEmpName = '', lastDept = 'General', lastShift = 'G';

    for (let r = headerIdx + 1; r < matrix.length; r++) {
      const row = matrix[r] || [];
      if (row.every(c => String(c || '').trim() === '')) continue;

      const rawC = codeIdx !== -1 ? String(row[codeIdx] || '').trim() : '';
      const rawN = nameIdx !== -1 ? String(row[nameIdx] || '').trim() : '';
      if (rawC) lastEmpCode = rawC;
      if (rawN) lastEmpName = rawN;
      if (deptIdx !== -1 && String(row[deptIdx] || '').trim()) lastDept = String(row[deptIdx]).trim();
      if (shiftIdx !== -1 && String(row[shiftIdx] || '').trim()) lastShift = String(row[shiftIdx]).trim();

      const dateStr = parseExcelDate(row[dateIdx], period.year, period.month);
      if (!dateStr) continue;

      const empCode = rawC || lastEmpCode || ('EMP' + r);
      const empName = rawN || lastEmpName || empCode;
      if (empName.toLowerCase().includes('total')) continue;

      const rawShift = shiftIdx !== -1 && String(row[shiftIdx] || '').trim() ? row[shiftIdx] : lastShift;
      const rawStatus = statusIdx !== -1 ? row[statusIdx] : '';

      let inTime = inIdx !== -1 ? row[inIdx] : '';
      let outTime = outIdx !== -1 ? row[outIdx] : '';

      if ((!inTime || !outTime) && punchAllIdx !== -1) {
        const times = extractTimesFromCell(row[punchAllIdx]);
        if (!inTime && times.length > 0) inTime = times[0];
        if (!outTime && times.length > 1) outTime = times[times.length - 1];
      }

      const inMins = parseTimeToMins(inTime);
      const outMins = parseTimeToMins(outTime);
      let workMins = workedIdx !== -1 ? parseDurationToMins(row[workedIdx]) : 0;

      if (!workMins && inMins !== null && outMins !== null) {
        let diff = outMins - inMins;
        if (diff < 0) diff += 1440;
        workMins = diff;
      }

      const hasWorkOrPunch = workMins > 0 || inMins !== null || outMins !== null;
      const combinedHint = `${rawStatus} ${rawShift}`;
      const defaultShift = mapShiftCode(rawShift, rawStatus);
      const { status, shift } = classifyCellToken(combinedHint, defaultShift, hasWorkOrPunch);

      if ((status === 'P' || status === 'AR') && workMins === 0) {
        workMins = 540;
      }

      const excelLate = lateIdx !== -1 ? row[lateIdx] : '';
      const excelEarly = earlyIdx !== -1 ? row[earlyIdx] : '';
      const punc = (status === 'P')
        ? calculatePunctuality(shift, inTime, outTime, excelLate, excelEarly)
        : { lateMins: 0, earlyMins: 0, inDiff: null, judgedIn: false, judgedOut: false };

      parsed.push({
        empCode,
        empName,
        dept: lastDept,
        date: dateStr,
        shift,
        status,
        workMins: (status === 'P' || status === 'AR') ? workMins : 0,
        lateMins: punc.lateMins,
        earlyMins: punc.earlyMins,
        inDiff: punc.inDiff,
        judgedIn: punc.judgedIn,
        judgedOut: punc.judgedOut
      });
    }
    return parsed;
  }

  // FORMAT 3: Biometric Multi-Block Report
  let blockEmp = null;
  let blockColMap = null;

  for (let r = 0; r < matrix.length; r++) {
    const row = matrix[r] || [];
    const cells = row.map(c => String(c || '').trim());
    const joined = cells.join(' ');

    if (!joined.trim()) continue;

    const codeBanner = joined.match(/(?:emp(?:loyee)?\s*code|card\s*no|id)\s*[:\-]\s*([A-Za-z0-9\-_]+)/i);
    const nameBanner = joined.match(/(?:emp(?:loyee)?\s*name|name)\s*[:\-]\s*([A-Za-z0-9.\s]+?)(?=\s{2,}|dept|department|shift|designation|$)/i);
    if (codeBanner || nameBanner) {
      blockEmp = {
        empCode: codeBanner ? codeBanner[1].trim() : (blockEmp ? blockEmp.empCode : 'EMP' + r),
        empName: nameBanner ? nameBanner[1].trim() : (codeBanner ? codeBanner[1].trim() : 'Employee'),
        dept: 'General',
        shift: 'G'
      };
      const deptBanner = joined.match(/(?:department|dept)\s*[:\-]\s*([A-Za-z0-9\s&\-]+?)(?=\s{2,}|shift|emp|$)/i);
      if (deptBanner) blockEmp.dept = deptBanner[1].trim();
      const shiftBanner = joined.match(/(?:shift)\s*[:\-]\s*([A-Za-z0-9:.\-\s]+?)(?=\s{2,}|dept|emp|$)/i);
      if (shiftBanner) blockEmp.shift = mapShiftCode(shiftBanner[1].trim(), '');
      continue;
    }

    const lowerCells = cells.map(c => c.toLowerCase());
    const dCol = findColIndex(lowerCells, ['date', 'att date', 'day']);
    const iCol = findColIndex(lowerCells, ['in time', 'in', 'punch in', 'first in']);
    const oCol = findColIndex(lowerCells, ['out time', 'out', 'punch out', 'last out']);
    const sCol = findColIndex(lowerCells, ['status', 'attendance', 'remark']);
    const shCol = findColIndex(lowerCells, ['shift']);
    const wCol = findColIndex(lowerCells, ['work', 'hrs', 'hours', 'duration']);

    if (dCol !== -1 && (iCol !== -1 || sCol !== -1)) {
      blockColMap = { dCol, iCol, oCol, sCol, shCol, wCol };
      continue;
    }

    if (blockEmp && blockColMap) {
      const dateStr = parseExcelDate(cells[blockColMap.dCol], period.year, period.month);
      if (!dateStr) continue;

      const inTime = blockColMap.iCol !== -1 ? cells[blockColMap.iCol] : '';
      const outTime = blockColMap.oCol !== -1 ? cells[blockColMap.oCol] : '';
      const rawSt = blockColMap.sCol !== -1 ? cells[blockColMap.sCol] : '';
      const rawSh = blockColMap.shCol !== -1 && cells[blockColMap.shCol] ? cells[blockColMap.shCol] : blockEmp.shift;
      let workMins = blockColMap.wCol !== -1 ? parseDurationToMins(cells[blockColMap.wCol]) : 0;

      const inMins = parseTimeToMins(inTime);
      const outMins = parseTimeToMins(outTime);
      if (!workMins && inMins !== null && outMins !== null) {
        let diff = outMins - inMins;
        if (diff < 0) diff += 1440;
        workMins = diff;
      }

      const hasWorkOrPunch = workMins > 0 || inMins !== null || outMins !== null;
      const defaultShift = mapShiftCode(rawSh, rawSt);
      const { status, shift } = classifyCellToken(`${rawSt} ${rawSh}`, defaultShift, hasWorkOrPunch);
      if ((status === 'P' || status === 'AR') && workMins === 0) workMins = 540;

      const punc = (status === 'P')
        ? calculatePunctuality(shift, inTime, outTime, null, null)
        : { lateMins: 0, earlyMins: 0, inDiff: null, judgedIn: false, judgedOut: false };

      parsed.push({
        empCode: blockEmp.empCode,
        empName: blockEmp.empName,
        dept: blockEmp.dept,
        date: dateStr,
        shift,
        status,
        workMins: (status === 'P' || status === 'AR') ? workMins : 0,
        lateMins: punc.lateMins,
        earlyMins: punc.earlyMins,
        inDiff: punc.inDiff,
        judgedIn: punc.judgedIn,
        judgedOut: punc.judgedOut
      });
    }
  }

  return parsed;
}

function finalizeEmployeeMatrixRecords(emp) {
  const recs = Object.values(emp.recordsByDate);
  let hasExplicitPunches = false;

  recs.forEach(r => {
    if (r._inTime || r._outTime) {
      hasExplicitPunches = true;
      if (r.status === 'LWP') r.status = 'P';
      if (r.shift === 'OFF') r.shift = emp.defaultShift;

      const inM = parseTimeToMins(r._inTime);
      const outM = parseTimeToMins(r._outTime);
      if (inM !== null && outM !== null) {
        let diff = outM - inM;
        if (diff < 0) diff += 1440;
        r.workMins = diff;
      }

      const punc = calculatePunctuality(r.shift, r._inTime, r._outTime, null, null);
      r.lateMins = punc.lateMins;
      r.earlyMins = punc.earlyMins;
      r.inDiff = punc.inDiff;
      r.judgedIn = punc.judgedIn;
      r.judgedOut = punc.judgedOut;
    }
    delete r._inTime;
    delete r._outTime;
  });

  const finalPresent = recs.filter(r => r.status === 'P');
  if (finalPresent.length > 0 && !hasExplicitPunches) {
    if (emp.totalWorkedMins > 0) {
      const avgM = Math.round(emp.totalWorkedMins / finalPresent.length);
      finalPresent.forEach(d => { d.workMins = avgM; });
    }
    for (let i = 0; i < Math.min(emp.lateCountVal, finalPresent.length); i++) {
      finalPresent[i].lateMins = 20;
      finalPresent[i].inDiff = 20;
    }
    for (let i = 0; i < Math.min(emp.earlyCountVal, finalPresent.length); i++) {
      finalPresent[i].earlyMins = 15;
    }
  }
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
        const label = rec.status === 'P' ? rec.shift : rec.status;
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
  ['attendance_dashboard_records_v1', 'attendance_dashboard_records_v2', 'attendance_dashboard_records_v3', 'attendance_dashboard_records_v4', STORAGE_KEY].forEach(k => localStorage.removeItem(k));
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

  try {
    const res = await fetch('data.json?t=' + Date.now());
    if (res.ok) {
      const json = await res.json();
      if (Array.isArray(json) && json.length > 0) {
        loadRecords(json, true);
        return;
      }
    }
  } catch (e) {}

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
