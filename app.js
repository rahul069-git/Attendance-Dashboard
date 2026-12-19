```javascript
var rawRecords = [];
var chartInstances = {};

document.getElementById('excelInput').addEventListener('change', function(e) {
  var file = e.target.files[0];
  if (!file) return;
  if (typeof XLSX === 'undefined') {
    alert('xlsx.full.min.js not loaded');
    return;
  }
  document.getElementById('statusBadge').innerText = 'Processing: ' + file.name;
  var reader = new FileReader();
  reader.onload = function(ev) {
    var wb = XLSX.read(new Uint8Array(ev.target.result), { type: 'array' });
    var rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: '' });
    extractMatrix(rows, file.name);
  };
  reader.readAsArrayBuffer(file);
});

['filterShift', 'filterDept', 'filterWatch'].forEach(function(id) {
  document.getElementById(id).addEventListener('change', applyFilters);
});
document.getElementById('filterPerson').addEventListener('input', applyFilters);

function toMin(v) {
  if (v === '' || v == null) return null;
  if (typeof v === 'number') return Math.round(v * 1440);
  var m = String(v).match(/(\d{1,2}):(\d{2})/);
  return m ? (+m[1] * 60 + +m[2]) : null;
}

function fmtHours(mins) {
  if (!mins || mins <= 0) return '0:00';
  var h = Math.floor(mins / 60);
  var m = Math.round(mins % 60);
  return h + ':' + (m < 10 ? '0' + m : m);
}

function extractMatrix(mx, fileName) {
  var hi = mx.findIndex(function(r) {
    var s = r.join(' ').toLowerCase();
    return s.includes('punch') && s.includes('code');
  });
  if (hi === -1) {
    document.getElementById('statusBadge').innerText = 'Error: Invalid Excel Format';
    return;
  }

  var hd = mx[hi].map(function(x) { return String(x).trim(); });
  var pc = hd.findIndex(function(x) { return x.toLowerCase().includes('punch'); });
  var cc = hd.findIndex(function(x) { return x.toLowerCase().includes('code'); });
  var nc = hd.findIndex(function(x) { return x.toLowerCase().includes('name'); });
  var dc = hd.findIndex(function(x) { return x.toLowerCase().includes('dept'); });
  var sc = Math.max(pc, cc, nc, dc) + 1;

  var dateCols = [];
  for (var c = sc; c < hd.length; c++) {
    var l = hd[c].toLowerCase();
    if (l && !l.includes('doj') && !l.includes('dol') && !l.includes('card') && !l.includes('grade') && !l.includes('designation') && !l.includes('total')) {
      dateCols.push({ idx: c, label: hd[c] });
    }
  }

  var mp = {}, lc = '', ln = '', ld = 'General';
  for (var r = hi + 1; r < mx.length; r++) {
    var rw = mx[r], cv = String(rw[cc] || '').trim(), pt = String(rw[pc] || '').trim().toLowerCase();
    if (cv) {
      lc = cv;
      if (nc >= 0 && rw[nc]) ln = String(rw[nc]).trim();
      if (dc >= 0 && rw[dc]) ld = String(rw[dc]).trim();
    }
    if (!lc || !pt) continue;
    if (!mp[lc]) mp[lc] = { code: lc, name: ln, dept: ld || 'General', rows: {} };
    mp[lc].rows[pt] = rw;
  }

  rawRecords = [];
  var shiftsSet = new Set(), deptsSet = new Set();

  Object.values(mp).forEach(function(emp) {
    var sRow = emp.rows['shifttime'] || emp.rows['shift time'] || [];
    var iRow = emp.rows['in'] || [];
    var oRow = emp.rows['out'] || [];
    var totRow = emp.rows['total hours'] || emp.rows['work hrs'] || [];
    var stRow = emp.rows['attendance status'] || emp.rows['status'] || [];

    deptsSet.add(emp.dept);

    dateCols.forEach(function(dObj, dIndex) {
      var c = dObj.idx;
      var st = String(stRow[c] || '').trim().toUpperCase();
      if (!st) return;

      var shiftStr = String(sRow[c] || 'General').trim() || 'General';
      shiftsSet.add(shiftStr);

      var p = shiftStr.split('-');
      var sa = p.length > 1 ? toMin(p[0]) : null;
      var sb = p.length > 1 ? toMin(p[1]) : null;
      var night = (sa !== null && sb !== null && sb < sa);

      var im = toMin(iRow[c]);
      var om = toMin(oRow[c]);
      var workMins = toMin(totRow[c]);

      if (!workMins && im !== null && om !== null) {
        var adjO = (night && om < im) ? om + 1440 : om;
        if (adjO > im) workMins = adjO - im;
      }

      var type = 'OTHER', presVal = 0, absVal = 0, lvType = '', isJudged = false, isLate = false, isEarly = false, diffStart = null;

      if (st === 'O/O' || st === 'WO' || st === 'WEEKOFF') {
        type = 'WO';
      } else if (st === 'P/P' || st === 'P') {
        type = 'WORK'; presVal = 1; isJudged = true;
      } else if (st === 'P/A' || st === 'A/P') {
        type = 'WORK'; presVal = 0.5; absVal = 0.5; isJudged = true;
      } else if (st === 'A/A' || st === 'A') {
        type = 'WORK'; absVal = 1;
      } else if (st.includes('SL')) {
        type = 'WORK'; lvType = 'SL';
      } else if (st.includes('CL')) {
        type = 'WORK'; lvType = 'CL';
      } else if (st.includes('PL') || st.includes('L')) {
        type = 'WORK'; lvType = 'PL';
      }

      if (isJudged && sa !== null && im !== null) {
        var ai = (night && im < 720) ? im + 1440 : im;
        diffStart = ai - sa;
        if (diffStart > 10) isLate = true;
      }
      if (isJudged && sb !== null && om !== null) {
        var ae = night ? sb + 1440 : sb;
        var ao = (night && om < 720) ? om + 1440 : om;
        if (ao < ae) isEarly = true;
      }

      rawRecords.push({
        code: emp.code, name: emp.name, dept: emp.dept,
        dateLabel: dObj.label, dateIdx: dIndex,
        shift: shiftStr, type: type, presVal: presVal, absVal: absVal,
        lvType: lvType, isJudged: isJudged, isLate: isLate, isEarly: isEarly,
        diffStart: diffStart, workMins: workMins || 0
      });
    });
  });

  populateSelect('filterShift', Array.from(shiftsSet), 'All Shifts');
  populateSelect('filterDept', Array.from(deptsSet), 'All Departments');

  document.getElementById('statusBadge').innerText = 'Loaded: ' + fileName + ' (' + Object.keys(mp).length + ' employees)';
  applyFilters();
}

function populateSelect(id, items, defaultText) {
  var sel = document.getElementById(id);
  sel.innerHTML = '<option value="ALL">' + defaultText + '</option>';
  items.sort().forEach(function(val) {
    if (val && val !== '-') sel.innerHTML += '<option value="' + val + '">' + val + '</option>';
  });
}

function applyFilters() {
  var fShift = document.getElementById('filterShift').value;
  var fDept = document.getElementById('filterDept').value;
  var fPerson = document.getElementById('filterPerson').value.toLowerCase();
  var fWatch = document.getElementById('filterWatch').value;

  var filtered = rawRecords.filter(function(r) {
    if (fShift !== 'ALL' && r.shift !== fShift) return false;
    if (fDept !== 'ALL' && r.dept !== fDept) return false;
    if (fPerson && !r.name.toLowerCase().includes(fPerson) && !r.code.toLowerCase().includes(fPerson)) return false;
    return true;
  });

  renderDashboard(filtered, fWatch);
}

function makeBar(pct, color) {
  return '<div class="bar-cell"><div class="bar-bg"><div class="bar-fill" style="width:' + Math.min(100, pct) + '%;background:' + color + '"></div></div><b>' + pct.toFixed(0) + '%</b></div>';
}

function renderDashboard(records, fWatch) {
  var rostered = 0, pres = 0, abs = 0, sl = 0, cl = 0, pl = 0, wo = 0;
  var judged = 0, onTime = 0, late = 0, early = 0, totalMins = 0, validHrsDays = 0;

  var dateMap = {}, shiftMap = {}, empMap = {};
  var buckets =; // <=-15, -15..0, 0..15, 15..30, 30..60, >60
  var wkDays = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'];
  var wkStats = wkDays.map(function() { return { rost: 0, lv: 0, ab: 0 }; });

  records.forEach(function(r) {
    if (!empMap[r.code]) {
      empMap[r.code] = { code: r.code, name: r.name, dept: r.dept, shifts: {}, rost: 0, pres: 0, abs: 0, sl: 0, cl: 0, pl: 0, wo: 0, judged: 0, onTime: 0, late: 0, early: 0, mins: 0, hrsDays: 0 };
    }
    var e = empMap[r.code];
    e.shifts[r.shift] = (e.shifts[r.shift] || 0) + 1;

    if (!shiftMap[r.shift]) {
      shiftMap[r.shift] = { shift: r.shift, rost: 0, pres: 0, judged: 0, onTime: 0, late: 0, early: 0, abs: 0, lv: 0, mins: 0, hrsDays: 0 };
    }
    var s = shiftMap[r.shift];

    if (!dateMap[r.dateIdx]) {
      dateMap[r.dateIdx] = { label: r.dateLabel, rost: 0, pres: 0, abs: 0, judged: 0, onTime: 0, mins: 0, hrsDays: 0 };
    }
    var d = dateMap[r.dateIdx];
    var wk = wkStats[r.dateIdx % 7];

    if (r.type === 'WO') {
      wo++; e.wo++;
      return;
    }

    rostered++; e.rost++; s.rost++; d.rost++; wk.rost++;
    pres += r.presVal; e.pres += r.presVal; s.pres += r.presVal; d.pres += r.presVal;
    abs += r.absVal; e.abs += r.absVal; s.abs += r.absVal; d.abs += r.absVal; wk.ab += r.absVal;

    if (r.lvType === 'SL') { sl++; e.sl++; s.lv++; wk.lv++; }
    if (r.lvType === 'CL') { cl++; e.cl++; s.lv++; wk.lv++; }
    if (r.lvType === 'PL') { pl++; e.pl++; s.lv++; wk.lv++; }

    if (r.isJudged) {
      judged++; e.judged++; s.judged++; d.judged++;
      if (r.isLate) { late++; e.late++; s.late++; }
      if (r.isEarly) { early++; e.early++; s.early++; }
      if (!r.isLate && !r.isEarly) { onTime++; e.onTime++; s.onTime++; d.onTime++; }

      if (r.diffStart !== null) {
        if (r.diffStart < -15) buckets[0]++;
        else if (r.diffStart <= 0) buckets[1]++;
        else if (r.diffStart <= 15) buckets[2]++;
        else if (r.diffStart <= 30) buckets[3]++;
        else if (r.diffStart <= 60) buckets[4]++;
        else buckets[5]++;
      }

      if (r.workMins > 0) {
        totalMins += r.workMins; validHrsDays++;
        e.mins += r.workMins; e.hrsDays++;
        s.mins += r.workMins; s.hrsDays++;
        d.mins += r.workMins; d.hrsDays++;
      }
    }
  });

  var totLeaves = sl + cl + pl;
  var empArr = Object.values(empMap);
  var avgPaid = empArr.length ? ((pres + totLeaves + wo) / empArr.length).toFixed(1) : '0.0';
