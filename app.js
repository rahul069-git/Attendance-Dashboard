// ==========================================
// 1. CLOUD STORAGE CONFIG (For Cross-Browser Sync)
// ==========================================
// JSONBin.io par free account banakar apni Bin ID aur Master Key yahan dalein:
const JSONBIN_BIN_ID = 'YOUR_BIN_ID_HERE';      // Udaharan: '67654a12e41b4d34e468abcd'
const JSONBIN_API_KEY = 'YOUR_MASTER_KEY_HERE'; // Udaharan: '$2a$10$abcdef123456...'

const GRACE_MINS = 10; // 10 minutes grace period

// Shift Definitions (Start & End in minutes from midnight)
const SHIFTS = {
  A: { start: 7 * 60,  end: 16 * 60, overnight: false }, // 07:00 to 16:00
  G: { start: 8 * 60,  end: 17 * 60, overnight: false }, // 08:00 to 17:00
  B: { start: 14 * 60, end: 23 * 60, overnight: false }, // 14:00 to 23:00
  D: { start: 20 * 60, end: 5 * 60,  overnight: true  }, // 20:00 to 05:00
  C: { start: 22 * 60, end: 7 * 60,  overnight: true  }  // 22:00 to 07:00
};

let rawRecords =;
let charts = {};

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

// Parse time string ("07:08", "14:15:00", or Excel decimal) to minutes from midnight
function parseTimeToMins(val) {
  if (val === '' || val === null || val === undefined) return null;
  if (typeof val === 'number') {
    const frac = val % 1;
    return Math.round(frac * 24 * 60);
  }
  const str = String(val).trim();
  const match = str.match(/(\d{1,2}):(\d{2})/);
  if (!match) return null;
  let h = parseInt(match, 10);
  const m = parseInt(match, 10);
  if (str.toLowerCase().includes('pm') && h < 12) h += 12;
  if (str.toLowerCase().includes('am') && h === 12) h = 0;
  return h * 60 + m;
}

// Parse duration ("08:45" or decimal hours) to total minutes
function parseDurationToMins(val) {
  if (!val) return 0;
  if (typeof val === 'number') {
    if (val < 1) return Math.round(val * 24 * 60);
    return Math.round(val * 60);
  }
  const str = String(val).trim();
  if (str.includes(':')) {
    const parts = str.split(':').map(Number);
    return (parts || 0) * 60 + (parts || 0);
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
  if (!val) return null;
  if (typeof val === 'number') {
    const d = new Date(Math.round((val - 25569) * 86400 * 1000));
    return d.toISOString().split('T');
  }
  const d = new Date(val);
  if (!isNaN(d.getTime())) return d.toISOString().split('T');
  return String(val).trim();
}

// Calculate Late IN and Early OUT with 10-min grace period
function calculatePunctuality(shiftCode, inTimeVal, outTimeVal, excelLateVal, excelEarlyVal) {
  const cfg = SHIFTS[shiftCode];
  const inMins = parseTimeToMins(inTimeVal);
  const outMins = parseTimeToMins(outTimeVal);

  let lateMins = 0;
  let earlyMins = 0;

  if (cfg && inMins !== null) {
    let actualIn = inMins;
    // Handle midnight crossover for C/D shifts (e.g., punch-in at 00:05 for 22:00 shift)
    if (cfg.overnight && actualIn < 12 * 60) actualIn += 24 * 60;
    const diffIn = actualIn - cfg.start;
    if (diffIn > GRACE_MINS) {
      lateMins = diffIn; // Beyond 10-min grace
    }
  } else if (excelLateVal) {
    const rawLate = parseDurationToMins(excelLateVal);
    lateMins = rawLate > GRACE_MINS ? rawLate : 0;
  }

  if (cfg && outMins !== null) {
    let shiftEnd = cfg.overnight ? cfg.end + 24 * 60 : cfg.end;
    let actualOut = outMins;
    if (cfg.overnight && actualOut < 12 * 60) actualOut += 24 * 60;
    const diffOut = shiftEnd - actualOut;
    if (diffOut > 0) {
      earlyMins = diffOut;
    }
  } else if (excelEarlyVal) {
    earlyMins = parseDurationToMins(excelEarlyVal);
  }

  return { lateMins, earlyMins };
}

// Tab Switcher
function switchTab(tab, btn) {
  document.querySelectorAll('.subnav button').forEach(b => b.classList.remove('active'));
  btn.classList.add('active');
  document.getElementById('tab-overview').classList.toggle('hidden', tab !== 'overview');
  document.getElementById('tab-register').classList.toggle('hidden', tab !== 'register');
}

// File Upload Listener
document.getElementById('excelInput').addEventListener('change', function (e) {
  const file = e.target.files;
  if (!file) return;
  const reader = new FileReader();
  reader.onload = function (evt) {
    const data = new Uint8Array(evt.target.result);
    const workbook = XLSX.read(data, { type: 'array' });
    const sheet = workbook.Sheets[workbook.SheetNames];
    const rows = XLSX.utils.sheet_to_json(sheet, { defval: '' });
    processExcelRows(rows);
  };
  reader.readAsArrayBuffer(file);
});

async function processExcelRows(rows) {
  if (!rows.length) return;

  rawRecords = rows.map(r => {
    const keys = Object.keys(r);
    const getVal = (candidates) => {
      const k = keys.find(key => candidates.some(c => key.toLowerCase().includes(c)));
      return k ? r[k] : '';
    };

    const empCode = String(getVal(['code', 'id', 'emp id', 'emp_code']) || 'EMP').trim();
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

    // Compute workMins from In/Out if not explicitly in Excel
    if (!workMins && inTime !== '' && outTime !== '') {
      const iM = parseTimeToMins(inTime);
      const oM = parseTimeToMins(outTime);
      if (iM !== null && oM !== null) {
        workMins = oM >= iM ? (oM - iM) : (oM + 24 * 60 - iM);
      }
    }

    let normStatus = 'P';
    if (shiftCode === 'OFF' || rawStatus === 'O/O' || rawStatus === 'OFF' || rawStatus === 'WO') {
      normStatus = 'OFF';
    } else if (rawStatus === 'H' || rawStatus === 'HOLIDAY') {
      normStatus = 'H';
    } else if (['CL', 'SL', 'PL', 'C-OFF', 'COFF', 'EL'].includes(rawStatus)) {
      normStatus = rawStatus === 'COFF' ? 'C-OFF' : rawStatus;
    } else if (rawStatus === 'AR' || rawStatus === 'REG') {
      normStatus = 'AR';
    } else if (rawStatus === 'LWP' || rawStatus === 'A' || rawStatus === 'ABSENT' || (!inTime && !workMins && rawStatus !== 'P')) {
      normStatus = 'LWP';
    }

    const { lateMins, earlyMins } = calculatePunctuality(shiftCode, inTime, outTime, excelLate, excelEarly);

    return {
      empCode, empName, dept, date: dateStr,
      shift: shiftCode,
      status: normStatus,
      workMins, lateMins, earlyMins
    };
  }).filter(r => r.date);

  // Save locally + sync to Cloud for all browsers
  localStorage.setItem('att_dashboard_data', JSON.stringify(rawRecords));
  await saveToCloud(rawRecords);

  populateFilters();
  applyFilters();
}

// Save data to JSONBin.io so any browser sees the latest report
async function saveToCloud(records) {
  if (!JSONBIN_BIN_ID || JSONBIN_BIN_ID === 'YOUR_BIN_ID_HERE') return;
  try {
    document.getElementById('reportRangeText').textContent = 'Saving report to cloud...';
    await fetch(`https://jsonbin.io{JSONBIN_BIN_ID}`, {
      method: 'PUT',
      headers: {
        'Content-Type': 'application/json',
        'X-Master-Key': JSONBIN_API_KEY
      },
      body: JSON.stringify(records)
    });
  } catch (err) {
    console.error('Cloud sync failed:', err);
  }
}

// Load data from Cloud on page open
async function loadFromCloud() {
  if (!JSONBIN_BIN_ID || JSONBIN_BIN_ID === 'YOUR_BIN_ID_HERE') return null;
  try {
    const res = await fetch(`https://jsonbin.io{JSONBIN_BIN_ID}/latest`, {
      headers: { 'X-Master-Key': JSONBIN_API_KEY }
    });
    if (!res.ok) return null;
    const json = await res.json();
    return Array.isArray(json.record) ? json.record : null;
  } catch (err) {
    console.error('Cloud load failed:', err);
    return null;
  }
}

function populateFilters() {
  const shifts = ['A', 'B', 'C', 'D', 'G'].filter(s => rawRecords.some(r => r.shift === s));
  const depts = [...new Set(rawRecords.map(r => r.dept))].sort();
  const emps = [...new Map(rawRecords.map(r => [r.empCode, r.empName])).entries()];
  const dates = rawRecords.map(r => r.date).sort();

  const shiftSel = document.getElementById('filterShift');
  shiftSel.innerHTML = '<option value="ALL">All Shifts</option>' + shifts.map(s => `<option value="${s}">${s} Shift</option>`).join('');

  const deptSel = document.getElementById('filterDept');
  deptSel.innerHTML = '<option value="ALL">All Departments</option>' + depts.map(d => `<option value="${d}">${d}</option>`).join('');

  const empSel = document.getElementById('filterEmp');
