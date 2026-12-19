var rawRecords = [];
var chartInstances = {};

document.getElementById('statusBadge').innerText = 'System Ready - Click Upload Reports';

document.getElementById('excelInput').onchange = function(e) {
  var file = e.target.files[0];
  if (!file) return;
  if (typeof XLSX === 'undefined') {
    document.getElementById('statusBadge').innerText = 'Error: xlsx.full.min.js missing on GitHub';
    return;
  }
  document.getElementById('statusBadge').innerText = 'Reading: ' + file.name + ' ...';
  var reader = new FileReader();
  reader.onload = function(ev) {
    try {
      var wb = XLSX.read(new Uint8Array(ev.target.result), { type: 'array' });
      var rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: '' });
      extractMatrix(rows, file.name);
    } catch (err) {
      document.getElementById('statusBadge').innerText = 'Error: ' + err.message;
    }
  };
  reader.readAsArrayBuffer(file);
};

document.getElementById('filterShift').onchange = applyFilters;
document.getElementById('filterDept').onchange = applyFilters;
document.getElementById('filterWatch').onchange = applyFilters;
document.getElementById('filterPerson').oninput = applyFilters;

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
    document.getElementById('statusBadge').innerText = 'Error: Emp Code ya Punch Type column nahi mila';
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
    var rw = mx[r];
    var cv = String(rw[cc] || '').trim();
    var pt = String(rw[pc] || '').trim().toLowerCase();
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

      if (st === 'O/O' || st === 'WO' || st === 'WEEKOFF') { type = 'WO'; }
      else if (st === 'P/P' || st === 'P') { type = 'WORK'; presVal = 1; isJudged = true; }
      else if (st === 'P/A' || st === 'A/P') { type = 'WORK'; presVal = 0.5; absVal = 0.5; isJudged = true; }
      else if (st === 'A/A' || st === 'A') { type = 'WORK'; absVal = 1; }
      else if (st.includes('SL')) { type = 'WORK'; lvType = 'SL'; }
      else if (st.includes('CL')) { type = 'WORK'; lvType = 'CL'; }
      else if (st.includes('PL') || st.includes('L')) { type = 'WORK'; lvType = 'PL'; }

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

  fillSelect('filterShift', Array.from(shiftsSet), 'All Shifts');
  fillSelect('filterDept', Array.from(deptsSet), 'All Departments');

  document.getElementById('statusBadge').innerText = 'Loaded: ' + fileName + ' (' + Object.keys(mp).length + ' employees)';
  applyFilters();
}

function fillSelect(id, items, def) {
  var sel = document.getElementById(id);
  sel.innerHTML = '<option value="ALL">' + def + '</option>';
  items.sort().forEach(function(v) {
    if (v && v !== '-') {
      var o = document.createElement('option');
      o.value = v; o.textContent = v;
      sel.appendChild(o);
    }
  });
}

function applyFilters() {
  var fs = document.getElementById('filterShift').value;
  var fd = document.getElementById('filterDept').value;
  var fp = document.getElementById('filterPerson').value.toLowerCase();
  var fw = document.getElementById('filterWatch').value;

  var list = rawRecords.filter(function(r) {
    if (fs !== 'ALL' && r.shift !== fs) return false;
    if (fd !== 'ALL' && r.dept !== fd) return false;
    if (fp && !r.name.toLowerCase().includes(fp) && !r.code.toLowerCase().includes(fp)) return false;
    return true;
  });
  renderDash(list, fw);
}

function barCell(pct, col) {
  var td = document.createElement('td');
  td.innerHTML = '<div class="bar-cell"><div class="bar-bg"><div class="bar-fill" style="width:' + Math.min(100, pct) + '%;background:' + col + '"></div></div><b>' + pct.toFixed(0) + '%</b></div>';
  return td;
}

function txtCell(txt, bold, col) {
  var td = document.createElement('td');
  if (col) td.style.color = col;
  td.innerHTML = bold ? '<b>' + txt + '</b>' : txt;
  return td;
}

function renderDash(records, fWatch) {
  var rost = 0, pres = 0, abs = 0, sl = 0, cl = 0, pl = 0, wo = 0;
  var judg = 0, onT = 0, late = 0, early = 0, tMins = 0, vDays = 0;
  var dMap = {}, sMap = {}, eMap = {};
  var b0 = 0, b1 = 0, b2 = 0, b3 = 0, b4 = 0, b5 = 0;
  var wkDays = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'];
  var wkStats = [{rost:0,lv:0,ab:0},{rost:0,lv:0,ab:0},{rost:0,lv:0,ab:0},{rost:0,lv:0,ab:0},{rost:0,lv:0,ab:0},{rost:0,lv:0,ab:0},{rost:0,lv:0,ab:0}];

  records.forEach(function(r) {
    if (!eMap[r.code]) eMap[r.code] = { code:r.code, name:r.name, dept:r.dept, shifts:{}, rost:0, pres:0, abs:0, sl:0, cl:0, pl:0, wo:0, judg:0, onT:0, late:0, early:0, mins:0, hDays:0 };
    var e = eMap[r.code];
    e.shifts[r.shift] = (e.shifts[r.shift] || 0) + 1;

    if (!sMap[r.shift]) sMap[r.shift] = { shift:r.shift, rost:0, pres:0, judg:0, onT:0, late:0, early:0, abs:0, lv:0, mins:0, hDays:0 };
    var s = sMap[r.shift];

    if (!dMap[r.dateIdx]) dMap[r.dateIdx] = { label:r.dateLabel, rost:0, pres:0, abs:0, judg:0, onT:0, mins:0, hDays:0 };
    var d = dMap[r.dateIdx];
    var wk = wkStats[r.dateIdx % 7];

    if (r.type === 'WO') { wo++; e.wo++; return; }

    rost++; e.rost++; s.rost++; d.rost++; wk.rost++;
    pres += r.presVal; e.pres += r.presVal; s.pres += r.presVal; d.pres += r.presVal;
    abs += r.absVal; e.abs += r.absVal; s.abs += r.absVal; d.abs += r.absVal; wk.ab += r.absVal;

    if (r.lvType === 'SL') { sl++; e.sl++; s.lv++; wk.lv++; }
    if (r.lvType === 'CL') { cl++; e.cl++; s.lv++; wk.lv++; }
    if (r.lvType === 'PL') { pl++; e.pl++; s.lv++; wk.lv++; }

    if (r.isJudged) {
      judg++; e.judg++; s.judg++; d.judg++;
      if (r.isLate) { late++; e.late++; s.late++; }
      if (r.isEarly) { early++; e.early++; s.early++; }
      if (!r.isLate && !r.isEarly) { onT++; e.onT++; s.onT++; d.onT++; }

      if (r.diffStart !== null) {
        if (r.diffStart < -15) b0++;
        else if (r.diffStart <= 0) b1++;
        else if (r.diffStart <= 15) b2++;
        else if (r.diffStart <= 30) b3++;
        else if (r.diffStart <= 60) b4++;
        else b5++;
      }
      if (r.workMins > 0) {
        tMins += r.workMins; vDays++;
        e.mins += r.workMins; e.hDays++;
        s.mins += r.workMins; s.hDays++;
        d.mins += r.workMins; d.hDays++;
      }
    }
  });

  var totLv = sl + cl + pl;
  var empArr = Object.values(eMap);
  document.getElementById('subSummary').innerText = empArr.length + ' people • ' + Object.keys(dMap).length + ' days • ' + rost + ' rostered shifts loaded';
