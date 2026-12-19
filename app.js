/* HR & Payroll Quality Dashboard
   Excel attendance parser + attendance register
   Shift D = 20:00-05:00; 5 minute grace on IN and OUT.
*/
(function () {
  "use strict";

  var STORAGE_KEY = "hr_payroll_attendance_v4";
  var rawRecords = [];
  var employeeRows = [];
  var dateLabels = [];
  var chartInstances = {};
  var uploadedFileName = "";
  var $ = function (id) { return document.getElementById(id); };

  function clean(v) { return v === null || v === undefined ? "" : String(v).trim(); }
  function norm(v) { return clean(v).toLowerCase().replace(/[\s_-]+/g, ""); }
  function safe(v) {
    return clean(v).replace(/[&<>"']/g, function (c) {
      return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c];
    });
  }
  function setText(id, value) { var el = $(id); if (el) el.textContent = value; }
  function pct(n, d) { return d ? n * 100 / d : 0; }

  function toMin(v) {
    if (v === null || v === undefined || v === "") return null;
    if (typeof v === "number" && isFinite(v)) return Math.round(v * 1440);
    if (v instanceof Date) return v.getHours() * 60 + v.getMinutes();
    var s = clean(v);
    var m = s.match(/^(\d{1,3}):([0-5]\d)(?::([0-5]\d))?$/);
    if (m) return Number(m[1]) * 60 + Number(m[2]) + (m[3] ? Number(m[3]) / 60 : 0);
    return null;
  }

  function fmtHours(mins) {
    if (!isFinite(mins) || mins <= 0) return "0:00";
    var h = Math.floor(mins / 60), m = Math.round(mins % 60);
    if (m === 60) { h++; m = 0; }
    return h + ":" + String(m).padStart(2, "0");
  }

  function shiftInfo(value) {
    var s = clean(value).toUpperCase().replace(/\s/g, "");
    var map = {
      "07:00-16:00": { code: "A", start: 420, end: 960 },
      "14:00-23:00": { code: "B", start: 840, end: 1380 },
      "22:00-07:00": { code: "C", start: 1320, end: 420 },
      "20:00-05:00": { code: "D", start: 1200, end: 300 }
    };
    if (map[s]) return map[s];
    if (/^[ABCD]$/.test(s)) {
      var codes = {
        A: map["07:00-16:00"], B: map["14:00-23:00"],
        C: map["22:00-07:00"], D: map["20:00-05:00"]
      };
      return codes[s];
    }
    var m = s.match(/^(\d{1,2}):(\d{2})[-–](\d{1,2}):(\d{2})$/);
    if (m) {
      var st = Number(m[1]) * 60 + Number(m[2]);
      var en = Number(m[3]) * 60 + Number(m[4]);
      return { code: s, start: st, end: en };
    }
    return null;
  }

  function dateHeader(v) {
    var s = clean(v);
    return /^\d{1,2}(?:st|nd|rd|th)?\s+[A-Za-z]{3,}$/i.test(s) ||
      /^\d{1,2}[-/]\d{1,2}(?:[-/]\d{2,4})?$/.test(s);
  }
  function statusParts(v) {
    return clean(v).toUpperCase().replace(/\s/g, "").split(/[\/,]/).filter(Boolean);
  }
  function dateLabel(v) { return clean(v); }

  function assessDay(shiftRaw, inRaw, outRaw, statusRaw, manualRaw, hoursRaw) {
    var shift = shiftInfo(shiftRaw);
    var parts = statusParts(statusRaw);
    var manual = clean(manualRaw).toUpperCase().replace(/\s/g, "");
    var inMin = toMin(inRaw), outMin = toMin(outRaw);
    var hasPunch = inMin !== null || outMin !== null;
    var leaveCodes = ["SL", "CL", "PL", "PLCF", "CO", "C-OFF", "COFF"];
    var leave = parts.find(function (p) { return leaveCodes.indexOf(p) >= 0; }) || "";
    var isOff = parts.indexOf("O") >= 0 || parts.indexOf("WO") >= 0 || parts.join("/") === "O/O";
    var isHoliday = parts.indexOf("H") >= 0 || parts.indexOf("HOLIDAY") >= 0;
    var isAR = parts.indexOf("AR") >= 0 || manual.indexOf("AR") >= 0;
    var isPresent = parts.indexOf("P") >= 0 || hasPunch;
    var isAbsent = parts.indexOf("A") >= 0;
    var type = "NA", display = "—", lwp = 0, leaveType = "";

    if (isOff) { type = "WO"; display = "OFF"; }
    else if (isHoliday) { type = "HOLIDAY"; display = "H"; }
    else if (leave) {
      type = "LEAVE";
      leaveType = leave === "CO" || leave === "COFF" ? "C-OFF" : leave;
      display = leaveType;
    } else if (isAR) { type = "AR"; display = "AR"; }
    else if (isPresent) { type = "PRESENT"; display = shift ? shift.code : "P"; }
    else if (shift && (isAbsent || !parts.length)) { type = "LWP"; display = "LWP"; lwp = 1; }
    else if (isAbsent) { type = "LWP"; display = "LWP"; lwp = 1; }

    var judged = 0, good = 0, late = false, early = false, inDiff = null;
    if ((type === "PRESENT" || type === "AR") && shift) {
      var overnight = shift.end < shift.start;
      if (inMin !== null) {
        var adjIn = inMin;
        if (overnight && inMin < 720) adjIn += 1440;
        inDiff = adjIn - shift.start;
        judged++;
        if (inDiff <= 5) good++; else late = true;
      }
      if (outMin !== null) {
        var adjOut = outMin;
        if (overnight && outMin < shift.start) adjOut += 1440;
        var end = overnight ? shift.end + 1440 : shift.end;
        judged++;
        if (adjOut >= end - 5) good++; else early = true;
      }
    }

    var workMinutes = toMin(hoursRaw);
    if ((workMinutes === null || workMinutes <= 0) && inMin !== null && outMin !== null) {
      var calcOut = outMin;
      if (shift && shift.end < shift.start && calcOut < inMin) calcOut += 1440;
      if (calcOut < inMin) calcOut += 1440;
      workMinutes = calcOut - inMin;
    }
    if (workMinutes === null || workMinutes < 0) workMinutes = 0;

    return {
      shift: shift ? shift.code : "", shiftRaw: clean(shiftRaw),
      inRaw: clean(inRaw), outRaw: clean(outRaw),
      statusRaw: clean(statusRaw), display: display, type: type, lwp: lwp,
      ar: type === "AR" ? 1 : 0, leave: type === "LEAVE" ? 1 : 0,
      leaveType: leaveType, judged: judged, good: good, late: late,
      early: early, inDiff: inDiff, workMinutes: workMinutes
    };
  }

  function parseMatrix(matrix) {
    if (!matrix || !matrix.length) throw new Error("Excel sheet khaali hai.");
    var headerIndex = matrix.findIndex(function (row) {
      var vals = (row || []).map(norm);
      return vals.indexOf("punchtype") >= 0 && vals.indexOf("empcode") >= 0;
    });
    if (headerIndex < 0) throw new Error("Punch Type aur Emp Code wala header nahi mila.");

    var headers = matrix[headerIndex] || [];
    var col = {};
    headers.forEach(function (v, i) { col[norm(v)] = i; });
    var punchCol = col.punchtype, codeCol = col.empcode;
    var nameCol = col.empname, deptCol = col.department;
    if (punchCol === undefined || codeCol === undefined || nameCol === undefined)
      throw new Error("Punch Type, Emp Code, Emp Name columns required hain.");

    var dates = [];
    headers.forEach(function (h, i) {
      if (dateHeader(h)) dates.push({ index: i, label: dateLabel(h) });
    });
    if (!dates.length) throw new Error("Date columns nahi mile (jaise 01st Nov).");

    var emps = {}, currentCode = "", currentName = "", currentDept = "General";
    for (var r = headerIndex + 1; r < matrix.length; r++) {
      var row = matrix[r] || [];
      var code = clean(row[codeCol]);
      var pt = norm(row[punchCol]);
      if (code) {
        currentCode = code;
        if (nameCol !== undefined && clean(row[nameCol])) currentName = clean(row[nameCol]);
        if (deptCol !== undefined && clean(row[deptCol])) currentDept = clean(row[deptCol]);
      }
      if (!currentCode || !pt) continue;

      var keyMap = {
        shifttime: "shift", in: "in", out: "out", totalhours: "hours",
        attendancestatus: "status", attandancestatus: "status",
        manualattandancestatus: "manual", manualattendancestatus: "manual"
      };
      var key = keyMap[pt];
      if (!key) continue;
      if (!emps[currentCode]) {
        emps[currentCode] = {
          code: currentCode, name: currentName || currentCode,
          dept: currentDept || "General", rows: {}
        };
      }
      var emp = emps[currentCode];
      if (currentName) emp.name = currentName;
      if (currentDept) emp.dept = currentDept;
      emp.rows[key] = row;
    }

    var employees = Object.keys(emps).map(function (code) {
      var e = emps[code], days = [];
      dates.forEach(function (d) {
        var get = function (key) { return e.rows[key] ? e.rows[key][d.index] : ""; };
        days.push(assessDay(get("shift"), get("in"), get("out"),
          get("status"), get("manual"), get("hours")));
      });
      var totals = {
        present: 0, lwp: 0, leave: 0, ar: 0, late: 0, early: 0,
        judged: 0, good: 0, minutes: 0, hourDays: 0, weekoff: 0
      };
      days.forEach(function (d) {
        if (d.type === "PRESENT" || d.type === "AR") totals.present++;
        if (d.type === "LWP") totals.lwp += d.lwp;
        if (d.type === "LEAVE") totals.leave++;
        totals.ar += d.ar;
        totals.late += d.late ? 1 : 0;
        totals.early += d.early ? 1 : 0;
        totals.judged += d.judged;
        totals.good += d.good;
        if (d.workMinutes > 0 && (d.type === "PRESENT" || d.type === "AR")) {
          totals.minutes += d.workMinutes;
          totals.hourDays++;
        }
        if (d.type === "WO") totals.weekoff++;
      });
      delete e.rows;
      return Object.assign(e, totals, {
        days: days, avgHours: totals.hourDays ? totals.minutes / totals.hourDays : 0
      });
    });
    return { employees: employees, dates: dates.map(function (d) { return d.label; }) };
  }

  function fillSelect(id, values, label) {
    var el = $(id); if (!el) return;
    var previous = el.value;
    el.innerHTML = '<option value="ALL">' + safe(label) + '</option>';
    values.sort().forEach(function (v) {
      if (!v) return;
      var o = document.createElement("option");
      o.value = v; o.textContent = v; el.appendChild(o);
    });
    if (Array.prototype.some.call(el.options, function (o) { return o.value === previous; }))
      el.value = previous;
  }

  function updateFilters() {
    fillSelect("filterShift", Array.from(new Set(rawRecords.map(function (r) {
      return r.shift;
    }).filter(Boolean))), "All Shifts");
    fillSelect("filterDept", Array.from(new Set(employeeRows.map(function (e) {
      return e.dept;
    }).filter(Boolean))), "All Departments");
  }

  function filteredEmployees() {
    var shift = $("filterShift").value, dept = $("filterDept").value;
    var person = $("filterPerson").value.trim().toLowerCase();
    var watch = $("filterWatch").value;
    return employeeRows.filter(function (e) {
      if (dept !== "ALL" && e.dept !== dept) return false;
      if (person && e.name.toLowerCase().indexOf(person) < 0 &&
          e.code.toLowerCase().indexOf(person) < 0) return false;
      if (shift !== "ALL" && !e.days.some(function (d) { return d.shift === shift; }))
        return false;
      if (watch === "WATCH") {
        var roster = e.days.filter(function (d) {
          return ["PRESENT", "AR", "LWP"].indexOf(d.type) >= 0;
        }).length;
        var att = pct(e.present, roster);
        var punc = pct(e.good, e.judged);
        if (!(att < 80 || punc < 50)) return false;
      }
      return true;
    });
  }

  function renderKpis(list) {
    var t = {
      roster: 0, present: 0, lwp: 0, leave: 0, ar: 0,
      judged: 0, good: 0, late: 0, early: 0,
      minutes: 0, hourDays: 0, weekoff: 0
    };
    list.forEach(function (e) {
      t.present += e.present; t.lwp += e.lwp; t.leave += e.leave;
      t.ar += e.ar; t.judged += e.judged; t.good += e.good;
      t.late += e.late; t.early += e.early;
      t.minutes += e.minutes; t.hourDays += e.hourDays; t.weekoff += e.weekoff;
      e.days.forEach(function (d) {
        if (["PRESENT", "AR", "LWP"].indexOf(d.type) >= 0) t.roster++;
      });
    });
    setText("kpiAtt", pct(t.present, t.roster).toFixed(1) + "%");
    setText("kpiPunc", pct(t.good, t.judged).toFixed(1) + "%");
    setText("kpiLate", pct(t.late, t.judged).toFixed(1) + "%");
    setText("kpiEarly", pct(t.early, t.judged).toFixed(1) + "%");
    setText("kpiAbs", pct(t.lwp, t.roster).toFixed(1) + "%");
    setText("kpiLeave", pct(t.leave, t.roster).toFixed(1) + "%");
    setText("kpiPaid", list.length ? ((t.present + t.leave + t.weekoff) / list.length).toFixed(1) : "0.0");
    setText("kpiHours", fmtHours(t.hourDays ? t.minutes / t.hourDays : 0));
    setText("kpiLwp", t.lwp); setText("kpiAr", t.ar);
    setText("subAtt", t.present + " present / " + t.roster + " rostered employee-days");
    setText("subPunc", t.good + " punctual punches / " + t.judged + " IN/OUT punches");
    setText("subLate", t.late + " late IN punches (more than 5 min)");
    setText("subEarly", t.early + " early OUT punches (more than 5 min)");
    setText("subAbs", t.lwp + " LWP days");
    setText("subLeave", t.leave + " approved leave days");
    setText("subLwp", "Assigned shift, no punch and no leave");
    setText("subAr", "Regularized attendance days");
    setText("subPaid", "Present + leave + weekly off");
    setText("subSummary", list.length + " employees • " + dateLabels.length +
      " dates • " + t.roster + " rostered employee-days loaded");
  }

  function renderShiftTable(list) {
    var map = {};
    list.forEach(function (e) {
      e.days.forEach(function (d) {
        if (!d.shift) return;
        if (!map[d.shift]) map[d.shift] = {
          roster: 0, present: 0, lwp: 0, leave: 0, judged: 0,
          good: 0, late: 0, early: 0, minutes: 0, hourDays: 0
        };
        var s = map[d.shift];
        if (["PRESENT", "AR", "LWP"].indexOf(d.type) >= 0) s.roster++;
        if (d.type === "PRESENT" || d.type === "AR") s.present++;
        s.lwp += d.lwp; s.leave += d.leave;
        s.judged += d.judged; s.good += d.good;
        s.late += d.late ? 1 : 0; s.early += d.early ? 1 : 0;
        if (d.workMinutes > 0 && (d.type === "PRESENT" || d.type === "AR")) {
          s.minutes += d.workMinutes; s.hourDays++;
        }
      });
    });
    var body = $("shiftBody"); body.innerHTML = "";
    Object.keys(map).sort().forEach(function (key) {
      var s = map[key], tr = document.createElement("tr");
      [key, s.roster, pct(s.present, s.roster).toFixed(1) + "%",
        pct(s.good, s.judged).toFixed(1) + "%", s.late, s.early,
        s.lwp, s.leave, fmtHours(s.hourDays ? s.minutes / s.hourDays : 0)
      ].forEach(function (v) {
        var td = document.createElement("td"); td.textContent = v; tr.appendChild(td);
      });
      body.appendChild(tr);
    });
    if (!Object.keys(map).length)
      body.innerHTML = '<tr><td colspan="9" class="empty-cell">No shift data</td></tr>';
  }

  function renderScorecard(list) {
    var body = $("teamBody"); body.innerHTML = "";
    list.slice().sort(function (a, b) { return a.name.localeCompare(b.name); }).forEach(function (e) {
      var roster = e.days.filter(function (d) {
        return ["PRESENT", "AR", "LWP"].indexOf(d.type) >= 0;
      }).length;
      var tr = document.createElement("tr");
      var values = [
        e.code, e.name, e.dept,
        Array.from(new Set(e.days.map(function (d) { return d.shift; }).filter(Boolean))).join(", "),
        roster, pct(e.present, roster).toFixed(1) + "%",
        pct(e.good, e.judged).toFixed(1) + "%", e.late, e.early,
        e.days.filter(function (d) { return d.leaveType === "SL"; }).length + " / " +
          e.days.filter(function (d) { return d.leaveType === "CL"; }).length + " / " +
          e.days.filter(function (d) { return d.leaveType === "PL"; }).length,
        e.leave, e.lwp, e.present + e.leave + e.weekoff, fmtHours(e.avgHours),
        "Late IN " + e.late + " | Early OUT " + e.early + " | AR " + e.ar + " | LWP " + e.lwp
      ];
      values.forEach(function (v, i) {
        var td = document.createElement("td"); td.textContent = v;
        if (i === 0) td.innerHTML = "<b>" + safe(v) + "</b>";
        tr.appendChild(td);
      });
      body.appendChild(tr);
    });
    if (!list.length)
      body.innerHTML = '<tr><td colspan="15" class="empty-cell">No employees match this filter.</td></tr>';
    setText("watchCountText", list.length + " employees shown");
  }

  function renderAttendanceRegister(list) {
    var head = $("registerHead"), body = $("registerBody");
    head.innerHTML = "<tr><th>Employee Code</th><th>Employee Name</th><th>Department</th>" +
      dateLabels.map(function (d) { return "<th>" + safe(d) + "</th>"; }).join("") +
      "<th>Remarks</th></tr>";
    body.innerHTML = "";
    list.slice().sort(function (a, b) { return a.name.localeCompare(b.name); }).forEach(function (e) {
      var tr = document.createElement("tr");
      [e.code, e.name, e.dept].forEach(function (v) {
        var td = document.createElement("td"); td.textContent = v; tr.appendChild(td);
      });
      e.days.forEach(function (d) {
        var td = document.createElement("td");
        td.className = "day-cell " + d.type.toLowerCase();
        td.textContent = d.display;
        td.title = "Shift: " + d.shiftRaw + " | IN: " + d.inRaw +
          " | OUT: " + d.outRaw + " | Status: " + d.statusRaw;
        tr.appendChild(td);
      });
      var remarks = "Late IN: " + e.late + " | Early OUT: " + e.early +
        " | Avg hours: " + fmtHours(e.avgHours) + " | LWP: " + e.lwp + " | AR: " + e.ar;
      var tdR = document.createElement("td");
      tdR.className = "remarks"; tdR.textContent = remarks; tr.appendChild(tdR);
      body.appendChild(tr);
    });
    if (!list.length)
      body.innerHTML = '<tr><td colspan="' + (dateLabels.length + 4) +
        '" class="empty-cell">No employees match this filter.</td></tr>';
    setText("registerCount", list.length + " employees • " + dateLabels.length + " dates");
  }

  function renderLwpMatrix(list) {
    var body = $("lwpBody"); body.innerHTML = "";
    list.slice().sort(function (a, b) { return a.name.localeCompare(b.name); }).forEach(function (e) {
      var tr = document.createElement("tr");
      [e.code, e.name, e.dept, e.lwp, e.ar].forEach(function (v) {
        var td = document.createElement("td"); td.textContent = v; tr.appendChild(td);
      });
      body.appendChild(tr);
    });
    if (!list.length)
      body.innerHTML = '<tr><td colspan="5" class="empty-cell">No employees match this filter.</td></tr>';
  }

  function renderCharts(list) {
    if (typeof Chart === "undefined") return;
    var daily = dateLabels.map(function (label, i) {
      var d = { label: label, roster: 0, present: 0, lwp: 0, leave: 0, judged: 0, good: 0, minutes: 0, hourDays: 0 };
      list.forEach(function (e) {
        var x = e.days[i]; if (!x) return;
        if (["PRESENT", "AR", "LWP"].indexOf(x.type) >= 0) d.roster++;
        if (x.type === "PRESENT" || x.type === "AR") d.present++;
        d.lwp += x.lwp; d.leave += x.leave;
        d.judged += x.judged; d.good += x.good;
        if (x.workMinutes > 0 && (x.type === "PRESENT" || x.type === "AR")) {
          d.minutes += x.workMinutes; d.hourDays++;
        }
      });
      return d;
    });

    function make(id, type, labels, datasets, options) {
      var canvas = $(id); if (!canvas) return;
      if (chartInstances[id]) chartInstances[id].destroy();
      chartInstances[id] = new Chart(canvas.getContext("2d"), {
        type: type, data: { labels: labels, datasets: datasets },
        options: Object.assign({
          responsive: true, maintainAspectRatio: false,
          interaction: { mode: "index", intersect: false },
          plugins: { legend: { display: true, position: "bottom" } },
          scales: { y: { beginAtZero: true } }
        }, options || {})
      });
    }

    var totals = list.reduce(function (a, e) {
      a.present += e.present; a.leave += e.leave; a.lwp += e.lwp; return a;
    }, { present: 0, leave: 0, lwp: 0 });
    var depts = {};
    list.forEach(function (e) {
      depts[e.dept || "Other"] = (depts[e.dept || "Other"] || 0) + e.present;
    });

    make("attendanceChart", "doughnut", ["Present / AR", "Leave", "LWP"],
      [{ data: [totals.present, totals.leave, totals.lwp] }], {});
    make("deptChart", "bar", Object.keys(depts),
      [{ label: "Present days", data: Object.keys(depts).map(function (k) { return depts[k]; }) }],
      { plugins: { legend: { display: false } } });

    var labels = daily.map(function (d) { return d.label; });
    make("trendChart", "line", labels, [
      { label: "Attendance %", data: daily.map(function (d) { return pct(d.present, d.roster); }), borderColor: "#16a34a", tension: .25 },
      { label: "LWP %", data: daily.map(function (d) { return pct(d.lwp, d.roster); }), borderColor: "#dc2626", tension: .25 }
    ], { scales: { y: { beginAtZero: true, max: 100 } } });

    make("hoursChart", "bar", labels, [
      { label: "Average hours", data: daily.map(function (d) {
        return d.hourDays ? d.minutes / d.hourDays / 60 : 0;
      }) }
    ], {});

    make("punchDistChart", "bar",
      ["15+ min early", "0-15 min early", "0-5 min late", "6-15 min late", "16-30 min late", "30+ min late"],
      [{ label: "IN punches", data: (function () {
        var b = [0, 0, 0, 0, 0, 0];
        list.forEach(function (e) {
          e.days.forEach(function (d) {
            if (d.inRaw && d.inDiff !== null) {
              if (d.inDiff < -15) b[0]++;
              else if (d.inDiff <= 0) b[1]++;
              else if (d.inDiff <= 5) b[2]++;
              else if (d.inDiff <= 15) b[3]++;
              else if (d.inDiff <= 30) b[4]++;
              else b[5]++;
            }
          });
        });
        return b;
      })() }], { indexAxis: "y" });

    make("weekdayChart", "bar", labels, [
      { label: "Leave", data: daily.map(function (d) { return d.leave; }) },
      { label: "LWP", data: daily.map(function (d) { return d.lwp; }) }
    ], {});
  }

  function renderAll() {
    var list = filteredEmployees();
    renderKpis(list);
    renderShiftTable(list);
    renderScorecard(list);
    renderAttendanceRegister(list);
    renderLwpMatrix(list);
    renderCharts(list);
    setText("statusBadge", "Loaded: " + uploadedFileName + " (" + employeeRows.length + " employees)");
    var dash = $("dashboardContent");
    if (dash) dash.hidden = false;
  }

  function saveReport() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify({
        fileName: uploadedFileName, employees: employeeRows, dates: dateLabels
      }));
      setText("saveStatus", "Report saved in this browser");
    } catch (e) {
      setText("saveStatus", "Report open, but browser storage is full");
    }
  }

  function restoreReport() {
    try {
      var raw = localStorage.getItem(STORAGE_KEY);
      if (!raw) {
        var legacy = localStorage.getItem("attendance_dashboard_report_v3");
        if (legacy) {
          var old = JSON.parse(legacy);
          if (Array.isArray(old.employees) && Array.isArray(old.dates)) {
            dateLabels = old.dates;
            employeeRows = old.employees.map(function (e) {
              var days = (e.days || []).map(function (d) {
                var p = d.punc || {};
                var inMin = toMin(d.inRaw), sh = shiftInfo(d.shiftRaw || d.shift);
                var diff = null;
                if (inMin !== null && sh) {
                  diff = inMin;
                  if (sh.end < sh.start && inMin < 720) diff += 1440;
                  diff -= sh.start;
                }
                return Object.assign({}, d, {
                  workMinutes: d.hours ? d.hours * 60 : 0,
                  judged: p.judged || 0, good: p.good || 0,
                  late: !!p.late, early: !!p.early, inDiff: diff,
                  leaveType: d.leave || ""
                });
              });
              var x = {
                code: e.code, name: e.name, dept: e.dept, days: days,
                present: 0, lwp: 0, leave: 0, ar: 0, late: 0, early: 0,
                judged: 0, good: 0, minutes: 0, hourDays: 0, weekoff: 0
              };
              days.forEach(function (d) {
                if (d.type === "PRESENT" || d.type === "AR") x.present++;
                if (d.type === "LWP") x.lwp += d.lwp || 1;
                if (d.type === "LEAVE") x.leave++;
                x.ar += d.ar || 0;
                x.late += d.late ? 1 : 0;
                x.early += d.early ? 1 : 0;
                x.judged += d.judged || 0;
                x.good += d.good || 0;
                if (d.type === "WO") x.weekoff++;
                if (d.workMinutes > 0 && (d.type === "PRESENT" || d.type === "AR")) {
                  x.minutes += d.workMinutes; x.hourDays++;
                }
              });
              x.avgHours = x.hourDays ? x.minutes / x.hourDays : 0;
              return x;
            });
            uploadedFileName = old.fileName || "Previously uploaded report";
            saveReport();
          }
        }
        if (!employeeRows.length) return;
      } else {
        var saved = JSON.parse(raw);
        if (!Array.isArray(saved.employees) || !Array.isArray(saved.dates)) return;
        employeeRows = saved.employees;
        dateLabels = saved.dates;
        uploadedFileName = saved.fileName || "Previously uploaded report";
      }
      rawRecords = [];
      employeeRows.forEach(function (e) {
        (e.days || []).forEach(function (d) {
          rawRecords.push(Object.assign({ code: e.code, name: e.name, dept: e.dept }, d));
        });
      });
      updateFilters();
      renderAll();
      setText("saveStatus", "Previous report restored");
    } catch (e) {
      console.warn("Could not restore saved report", e);
    }
  }

  function handleFile(file) {
    if (!file) return;
    if (typeof XLSX === "undefined") {
      alert("xlsx.full.min.js load nahi hui. File ko GitHub mein check karein.");
      return;
    }
    setText("statusBadge", "Reading Excel: " + file.name);
    var reader = new FileReader();
    reader.onload = function (ev) {
      try {
        var wb = XLSX.read(new Uint8Array(ev.target.result), {
          type: "array", cellDates: false
        });
        if (!wb.SheetNames.length) throw new Error("Workbook mein sheet nahi hai.");
        var matrix = XLSX.utils.sheet_to_json(
          wb.Sheets[wb.SheetNames[0]], { header: 1, raw: true, defval: "" }
        );
        var parsed = parseMatrix(matrix);
        employeeRows = parsed.employees;
        dateLabels = parsed.dates;
        uploadedFileName = file.name;
        rawRecords = [];
        employeeRows.forEach(function (e) {
          e.days.forEach(function (d) {
            rawRecords.push(Object.assign({ code: e.code, name: e.name, dept: e.dept }, d));
          });
        });
        if (!employeeRows.length) throw new Error("Excel mein employee records nahi mile.");
        updateFilters();
        renderAll();
        saveReport();
      } catch (err) {
        console.error(err);
        setText("statusBadge", "Upload error: " + (err.message || err));
        alert("Excel upload nahi ho payi: " + (err.message || err));
      }
    };
    reader.onerror = function () {
      setText("statusBadge", "File read error");
      alert("File read nahi ho payi. Original .xlsx file select karein.");
    };
    reader.readAsArrayBuffer(file);
  }

  document.addEventListener("DOMContentLoaded", function () {
    var input = $("excelInput");
    if (input) input.addEventListener("change", function (e) {
      handleFile(e.target.files && e.target.files[0]);
      input.value = "";
    });
    ["filterShift", "filterDept", "filterWatch"].forEach(function (id) {
      if ($(id)) $(id).addEventListener("change", renderAll);
    });
    if ($("filterPerson")) $("filterPerson").addEventListener("input", renderAll);
    var clear = $("clearSaved");
    if (clear) clear.addEventListener("click", function () {
      if (!confirm("Is browser mein saved report clear karni hai?")) return;
      localStorage.removeItem(STORAGE_KEY);
      employeeRows = []; rawRecords = []; dateLabels = []; uploadedFileName = "";
      var dash = $("dashboardContent");
      if (dash) dash.hidden = true;
      setText("statusBadge", "Ready: Upload Excel Report");
      setText("saveStatus", "Saved report cleared");
    });
    restoreReport();
  });
})();
