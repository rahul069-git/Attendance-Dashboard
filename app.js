document.getElementById('status').innerText = (typeof XLSX !== 'undefined') ? 'Ready: कृपया अपनी Excel फाइल चुनें' : 'Error: xlsx.full.min.js नहीं मिली';

document.getElementById('f').onchange = function(e) {
  var file = e.target.files[0];
  if (!file) return;
  document.getElementById('status').innerText = 'Reading: ' + file.name + '...';
  var r = new FileReader();
  r.onload = function(ev) {
    var wb = XLSX.read(new Uint8Array(ev.target.result), { type: 'array' });
    var rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: '' });
    runDash(rows);
  };
  r.readAsArrayBuffer(file);
};

function toMin(v) {
  if (v === '' || v == null) return null;
  if (typeof v === 'number') return Math.round(v * 1440);
  var m = String(v).match(/(\d{1,2}):(\d{2})/);
  return m ? (+m[1] * 60 + +m[2]) : null;
}

function runDash(mx) {
  var hi = mx.findIndex(function(r) { return r.join(' ').toLowerCase().includes('punch') && r.join(' ').toLowerCase().includes('code'); });
  if (hi === -1) { document.getElementById('status').innerText = 'Error: Emp Code या Punch Type कॉलम नहीं मिला'; return; }

  var hd = mx[hi].map(function(x) { return String(x).trim(); });
  var pc = hd.findIndex(function(x) { return x.toLowerCase().includes('punch'); });
  var cc = hd.findIndex(function(x) { return x.toLowerCase().includes('code'); });
  var nc = hd.findIndex(function(x) { return x.toLowerCase().includes('name'); });
  var dc = hd.findIndex(function(x) { return x.toLowerCase().includes('dept'); });
  var sc = Math.max(pc, cc, nc, dc) + 1;

  var dCols = [];
  for (var c = sc; c < hd.length; c++) {
    var l = hd[c].toLowerCase();
    if (l && !l.includes('doj') && !l.includes('dol') && !l.includes('card') && !l.includes('grade') && !l.includes('designation') && !l.includes('total')) dCols.push(c);
  }

  var mp = {}, lc = '', ln = '', ld = '-';
  for (var r = hi + 1; r < mx.length; r++) {
    var rw = mx[r], cv = String(rw[cc] || '').trim(), pt = String(rw[pc] || '').trim().toLowerCase();
    if (cv) { lc = cv; if (nc >= 0 && rw[nc]) ln = String(rw[nc]).trim(); if (dc >= 0 && rw[dc]) ld = String(rw[dc]).trim(); }
    if (!lc || !pt) continue;
    if (!mp[lc]) mp[lc] = { c: lc, n: ln, d: ld, rows: {} };
    mp[lc].rows[pt] = rw;
  }

  var tp = 0, to = 0, tl = 0, te = 0, tlv = 0, tab = 0, tw = 0, tc = 0;
  var html = '<tr style="background:#e2e8f0"><th>Code</th><th>Name</th><th>Dept</th><th>Working</th><th>Present</th><th>Att %</th><th>Punc %</th><th>Late %</th><th>Early %</th><th>SL/CL/PL</th><th>Leave %</th><th>Absent</th><th>Absent %</th><th>Paid Days</th><th>Remarks</th></tr>';

  Object.values(mp).forEach(function(b) {
    var sr = b.rows['shifttime'] || b.rows['shift time'] || [];
    var ir = b.rows['in'] || [];
    var or = b.rows['out'] || [];
    var str = b.rows['attendance status'] || b.rows['status'] || [];
    var wd = 0, pr = 0, on = 0, lt = 0, er = 0, sl = 0, cl = 0, pl = 0, ab = 0, wo = 0, chk = 0;

    dCols.forEach(function(c) {
      var st = String(str[c] || '').trim().toUpperCase();
      if (!st) return;
      if (st === 'O/O' || st === 'WO' || st === 'WEEKOFF') { wo++; return; }
      wd++; tw++;
      var ip = false;
      if (st === 'P/P' || st === 'P') { pr += 1; tp += 1; ip = true; }
      else if (st === 'P/A' || st === 'A/P') { pr += 0.5; ab += 0.5; tp += 0.5; tab += 0.5; ip = true; }
      else if (st === 'A/A' || st === 'A') { ab += 1; tab += 1; }
      else if (st.includes('SL')) { sl++; tlv++; }
      else if (st.includes('CL')) { cl++; tlv++; }
      else if (st.includes('PL') || st.includes('L')) { pl++; tlv++; }

      if (ip) {
        chk++; tc++;
        var p = String(sr[c] || '').split('-');
        var sa = p.length > 1 ? toMin(p[0]) : null, sb = p.length > 1 ? toMin(p[1]) : null;
        var night = (sa !== null && sb !== null && sb < sa);
        var im = toMin(ir[c]), om = toMin(or[c]), late = false, early = false;
        if (sa !== null && im !== null) {
          var ai = (night && im < 720) ? im + 1440 : im;
          if (ai > sa + 10) { late = true; lt++; tl++; }
        }
        if (sb !== null && om !== null) {
          var ae = night ? sb + 1440 : sb, ao = (night && om < 720) ? om + 1440 : om;
          if (ao < ae) { early = true; er++; te++; }
        }
        if (!late && !early) { on++; to++; }
      }
    });

    var lv = sl + cl + pl, paid = pr + lv + wo;
    var rem = [];
    if (lt > 0) rem.push(lt + ' Late Coming');
    if (er > 0) rem.push(er + ' Early Going');

    html += '<tr><td>' + b.c + '</td><td><b>' + b.n + '</b></td><td>' + b.d + '</td><td>' + wd + '</td><td>' + pr + '</td>' +
            '<td>' + (wd ? (pr/wd*100).toFixed(1) : 0) + '%</td>' +
            '<td>' + (chk ? (on/chk*100).toFixed(1) : 0) + '%</td>' +
            '<td>' + (chk ? (lt/chk*100).toFixed(1) : 0) + '%</td>' +
            '<td>' + (chk ? (er/chk*100).toFixed(1) : 0) + '%</td>' +
            '<td>' + sl + '/' + cl + '/' + pl + '</td>' +
            '<td>' + (wd ? (lv/wd*100).toFixed(1) : 0) + '%</td>' +
            '<td>' + ab + '</td>' +
            '<td>' + (wd ? (ab/wd*100).toFixed(1) : 0) + '%</td>' +
            '<td style="background:#dcfce7"><b>' + paid + '</b></td>' +
            '<td>' + (rem.length ? rem.join(', ') : 'All On Time') + '</td></tr>';
  });

  document.getElementById('status').innerText = 'Loaded: ' + Object.keys(mp).length + ' Employees';
  document.getElementById('kpis').innerHTML =
    '<div style="padding:12px;background:#dcfce7;border-radius:8px"><b>Attendance:</b> ' + (tw ? (tp/tw*100).toFixed(1) : 0) + '%</div>' +
    '<div style="padding:12px;background:#dbeafe;border-radius:8px"><b>Punctuality:</b> ' + (tc ? (to/tc*100).toFixed(1) : 0) + '%</div>' +
    '<div style="padding:12px;background:#ffedd5;border-radius:8px"><b>Late Coming:</b> ' + (tc ? (tl/tc*100).toFixed(1) : 0) + '%</div>' +
    '<div style="padding:12px;background:#f3e8ff;border-radius:8px"><b>Early Going:</b> ' + (tc ? (te/tc*100).toFixed(1) : 0) + '%</div>' +
    '<div style="padding:12px;background:#fef3c7;border-radius:8px"><b>Leaves:</b> ' + (tw ? (tlv/tw*100).toFixed(1) : 0) + '%</div>' +
    '<div style="padding:12px;background:#ffe4e6;border-radius:8px"><b>Absent:</b> ' + (tw ? (tab/tw*100).toFixed(1) : 0) + '%</div>';
  document.getElementById('tbl').innerHTML = html;
}
