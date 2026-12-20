```javascript
const GRACE_MINS = 10;

const SHIFTS = {
  A: { start: 420,  end: 960,  overnight: false },
  G: { start: 480,  end: 1020, overnight: false },
  B: { start: 840,  end: 1380, overnight: false },
  D: { start: 1200, end: 300,  overnight: true  },
  C: { start: 1320, end: 420,  overnight: true  }
};

let rawRecords = new Array();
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
  let h = parseInt(match.at(1), 10);
  const m = parseInt(match.at(2), 10);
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
    return (parts.at(0) || 0) * 60 + (parts.at(1) || 0);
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
    return d.toISOString().split('T').at(0);
  }
  const str = String(val).trim();
  const dmy = str.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})$/);
  if (dmy) {
    const day = dmy.at(1).padStart(2, '0');
    const mon = dmy.at(2).padStart(2, '0');
    const yr = dmy.at(3).length === 2 ? '20' + dmy.at(3) : dmy.at(3);
    return yr + '-' + mon + '-' + day;
  }
  const d = new Date(str);
  if (!isNaN(d.getTime()) && str.length >= 6) {
    return d.toISOString().split('T').at(0);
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
  const file = e.target.files.item(0);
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
      const sheetName = workbook.SheetNames.at(0);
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

  const sampleKeys = Object.keys(rows.at(0));
  const dateColumns = sampleKeys.filter(k => parseExcelDate(k) !== null);
  let parsed = new Array();

  if (dateColumns.length >= 3) {
    rows.forEach((r, idx) => {
      const keys = Object.keys(r);
      const getVal = (candidates) => {
        const k = keys.find(key => candidates.some(c => key.toLowerCase().includes(c)));
        return k ? r[k] : '';
      };

      const empCode = String(getVal(new Array('code', 'id', 'emp')) || ('EMP' + (idx + 1))).trim();
      const empName = String(getVal(new Array('name', 'employee')) || empCode).trim();
      const dept = String(getVal(new Array('dept', 'department')) || 'General').trim();
      const defaultShift = String(getVal(new Array('shift', 'timing')) || 'G').trim();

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

      const empCode = String(getVal(new Array('code', 'id', 'emp id', 'emp_code')) || ('EMP' + (idx + 1))).trim();
      const empName = String(getVal(new Array('name', 'employee')) || empCode).trim();
      const dept = String(getVal(new Array('dept', 'department')) || 'General').trim();
      const dateStr = parseExcelDate(getVal(new Array('date', 'day', 'att_date')));
      if (!dateStr) return;

      const rawShift = getVal(new Array('shift', 'timing'));
      const rawStatus = String(getVal(new Array('status', 'attendance', 'remark', 'leave')) || '').trim().toUpperCase();
      const inTime = getVal(new Array('in time', 'in_time', 'punch in', 'in'));
      const outTime = getVal(new Array('out time', 'out_time', 'punch out', 'out'));
      let workMins = parseDurationToMins(getVal(new Array('work', 'duration', 'hours', 'total')));
      const excelLate = getVal(new Array('late'));
      const excelEarly = getVal(new Array('early'));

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
