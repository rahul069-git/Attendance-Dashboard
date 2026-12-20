// ==========================================
// 1. CLOUD STORAGE CONFIG (Optional)
// ==========================================
const JSONBIN_BIN_ID = 'YOUR_BIN_ID_HERE';
const JSONBIN_API_KEY = 'YOUR_MASTER_KEY_HERE';

const GRACE_MINS = 10; // 10 minutes grace period

// Shift Definitions (Start & End in minutes from midnight)
const SHIFTS = {
  A: { start: 7 * 60,  end: 16 * 60, overnight: false }, // 07:00 to 16:00
  G: { start: 8 * 60,  end: 17 * 60, overnight: false }, // 08:00 to 17:00
  B: { start: 14 * 60, end: 23 * 60, overnight: false }, // 14:00 to 23:00
  D: { start: 20 * 60, end: 5 * 60,  overnight: true  }, // 20:00 to 05:00
  C: { start: 22 * 60, end: 7 * 60,  overnight: true  }  // 22:00 to 07:00
};

let rawRecords = [];
let charts = {};

function setStatusText(msg) {
  const el = document.getElementById('reportRangeText');
  if (el) el.textContent = msg;
}

// Map Excel Shift string/timing to A, B, C, D, G, OFF
function mapShiftCode(shiftStr, statusStr) {
  const st = String(statusStr || '').trim().toUpperCase();
  const sh = String(shiftStr || '').trim().toUpperCase();

  if (st === 'O/O' || st === 'OFF' || st === 'WO' || sh === 'O/O' || sh === 'OFF' || sh === 'WO') {
    return 'OFF';
  }
  if (['A', 'B', 'C', 'D', 'G'].includes(sh)) return sh;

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
    return Math.round(frac * 24 * 60);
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
    if (val < 1) return Math.round(val * 24 * 60);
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
  return `${h}:${String(m).padStart(2, '0')}`;
}

function parseExcelDate(val) {
  if (val === '' || val === null || val === undefined) return null;
  if (typeof val === 'number' && val > 30000 && val < 60000) {
    const d = new Date(Math.round((val - 25569) * 86400 * 1000));
    return d.toISOString().split('T')[0];
  }
  const str = String(val).trim();
  // Handle DD-MM-YYYY or DD/MM/YYYY
  const dmy = str.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})$/);
  if (dmy) {
    const day = dmy[1].padStart(2, '0');
    const mon = dmy[2].padStart(2, '0');
    const yr = dmy[3].length === 2 ? '20' + dmy[3] : dmy[3];
    return `${yr}-${mon}-${day}`;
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
    if (cfg.overnight && actualIn < 12 * 60) actualIn += 24 * 60;
    const diffIn = actualIn - cfg.start;
    if (diffIn > GRACE_MINS) lateMins = diffIn;
  } else if (excelLateVal) {
    const rawLate = parseDurationToMins(excelLateVal);
    lateMins = rawLate > GRACE_MINS ? rawLate : 0;
  }

  if (cfg && outMins !== null) {
    let shiftEnd = cfg.overnight ? cfg.end + 24 * 60 : cfg.end;
    let actualOut = outMins;
    if (cfg.overnight && actualOut < 12 * 60) actualOut += 24 * 60;
    const diffOut = shiftEnd - actualOut;
    if (diffOut > 0) earlyMins = diffOut;
  } else if (excelEarlyVal) {
    earlyMins = parseDurationToMins(excelEarlyVal);
  }

  return { lateMins, earlyMins };
}

function normalizeStatus(shiftCode, rawStatus, hasWorkOrIn) {
  const st = String(rawStatus || '').trim().toUpperCase();
  if (shiftCode === 'OFF' || st === 'O/O' || st === 'OFF' || st === 'WO') return 'OFF';
  if (st === 'H' || st === 'HOLIDAY') return 'H';
  if (['CL', 'SL', 'PL', 'C-OFF', 'COFF', 'EL'].includes(st)) {
    return st === 'COFF' ? 'C-OFF' : st;
  }
  if (st === 'AR' || st === 'REG') return 'AR';
  if (st === 'LWP' || st === 'ABSENT' || (st === 'A' && !hasWorkOrIn)) return 'LWP';
  if (['P', 'PRESENT', 'A', 'B', 'C', 'D', 'G'].includes(st) || hasWorkOrIn) return 'P';
  return 'LWP';
}

// Tab Switcher
function switchTab(tab, btn) {
  document.querySelectorAll('.subnav button').forEach(b => b.classList.remove('active'));
  if (btn) btn.classList.add('active');
  document.getElementById('tab-overview').classList.toggle('hidden', tab !== 'overview');
  document.getElementById('tab-register').classList.toggle('hidden', tab !== 'register');
}

// File Upload Listener
document.addEventListener('DOMContentLoaded', () => {
  const fileInput = document.getElementById('excelInput');
  if (fileInput) {
    fileInput.addEventListener('change', function (e) {
      const file = e.target.files[0];
      if (!file) return;
      setStatusText(`Reading "${file.name}"...`);

      if (typeof XLSX === 'undefined') {
        alert('Error: xlsx.full.min.js library load nahi hui hai!');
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
          console.error(err);
          setStatusText('Error reading Excel file.');
          alert('Excel file padhne me error aaya: ' + err.message);
        }
      };
      reader.readAsArrayBuffer(file);
    });
  }
});

async function processExcelRows(rows) {
  if (!rows || !rows.length) {
    alert('Excel sheet khali hai!');
    return;
  }

  const sampleKeys = Object.keys(rows[0]);
  // Check if Excel is Matrix/Register format (where columns are Dates)
  const dateColumns = sampleKeys.filter(k => parseExcelDate(k) !== null);

  let parsed = [];

  if (dateColumns.length >= 3) {
    // MATRIX / REGISTER FORMAT (Dates across columns)
    rows.forEach((r, idx) => {
      const keys = Object.keys(r);
      const getVal = (candidates) => {
        const k = keys.find(key => candidates.some(c => key.toLowerCase().includes(c)));
        return k ? r[k] : '';
      };

      const empCode = String(getVal(['code', 'id', 'emp']) || `EMP${idx + 1}`).trim();
      const empName = String(getVal(['name', 'employee']) || empCode).trim();
      const dept = String(getVal(['dept', 'department']) || 'General').trim();
      const defaultShift = String(getVal(['shift', 'timing']) || 'G').trim();

      dateColumns.forEach(colKey => {
        const dateStr = parseExcelDate(colKey);
        const cellVal = String(r[colKey] || '').trim().toUpperCase();
        if (!dateStr || !cellVal) return;

        const shiftCode = ['A', 'B', 'C', 'D', 'G'].includes(cellVal)
          ? cellVal
          : mapShiftCode(defaultShift, cellVal);

        const normStatus = normalizeStatus(shiftCode, cellVal, ['A', 'B', 'C', 'D', 'G', 'P'].includes(cellVal));

        parsed.push({
          empCode, empName, dept, date: dateStr,
          shift: shiftCode,
          status: normStatus,
          workMins: normStatus === 'P' || normStatus === 'AR' ? 540 : 0,
          lateMins: 0,
          earlyMins: 0
        });
      });
    });
  } else {
    // STANDARD ROW-WISE FORMAT (Each row is 1 day of 1 employee)
    parsed = rows.map((r, idx) => {
      const keys = Object.keys(r);
      const getVal = (candidates) => {
        const k = keys.find(key => candidates.some(c => key.toLowerCase().includes(c)));
        return k ? r[k] : '';
      };

      const empCode = String(getVal(['code', 'id', 'emp id', 'emp_code']) || `EMP${idx + 1}`).trim();
      const empName = String(getVal(['name', 'employee']) || empCode).trim();
      const dept = String(getVal(['dept', 'department']) || 'General').trim();
      const dateStr = parseExcelDate(getVal(['date', 'day', 'att_date']));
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
          workMins = oM >= iM ? (oM - iM) : (oM + 24 * 60 - iM);
        }
      }

      const hasWorkOrIn = Boolean(inTime || workMins > 0);
