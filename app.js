/* Attendance Dashboard - complete replacement */

var rawRecords = [];
var chartInstances = {};
var uploadedEmployeeCount = 0;
var uploadedDateLabels = [];
var uploadedFileName = "";
var STORAGE_KEY = "attendanceDashboard.savedReport.v2";

(function () {
  "use strict";

  var $ = function (id) {
    return document.getElementById(id);
  };

  $("excelInput").addEventListener("change", function (e) {
    var file = e.target.files && e.target.files[0];
    if (!file) return;

    if (typeof XLSX === "undefined") {
      $("statusBadge").textContent = "Error: XLSX library not found";
      return;
    }

    $("statusBadge").textContent = "Reading: " + file.name;

    var reader = new FileReader();

    reader.onload = function (ev) {
      try {
        var wb = XLSX.read(new Uint8Array(ev.target.result), {
          type: "array",
          cellDates: false
        });

        var matrix = XLSX.utils.sheet_to_json(
          wb.Sheets[wb.SheetNames[0]],
          { header: 1, defval: "", raw: true }
        );

        var parsed = parseMatrix(matrix, file.name);

        if (!parsed.records.length) {
          throw new Error("Attendance records nahi mile.");
        }

        rawRecords = parsed.records;
        uploadedEmployeeCount = parsed.employeeCount;
        uploadedDateLabels = parsed.dateLabels;
        uploadedFileName = file.name;

        saveReport();
        populateFilters();
        applyFilters();

        $("statusBadge").textContent =
          "Loaded: " + file.name + " (" +
          uploadedEmployeeCount + " employees)";

      } catch (err) {
        console.error(err);
        $("statusBadge").textContent =
          "Upload error: " + err.message;
      }
    };

    reader.onerror = function () {
      $("statusBadge").textContent = "File read nahi ho payi.";
    };

    reader.readAsArrayBuffer(file);
  });

  ["filterShift", "filterDept", "filterWatch"].forEach(function (id) {
    $(id).addEventListener("change", applyFilters);
  });

  $("filterPerson").addEventListener("input", applyFilters);

  restoreReport();
})();

function norm(v) {
  return String(v == null ? "" : v)
    .trim()
    .toLowerCase()
    .replace(/[\s_-]+/g, "");
}

function toMin(v) {
  if (v === "" || v == null) return null;

  if (typeof v === "number" && isFinite(v)) {
    return Math.round(v * 1440);
  }

  var m = String(v).trim().match(
    /^(-?\d{1,3}):([0-5]\d)(?::([0-5]\d))?$/
  );

  return m
    ? Number(m[1]) * 60 + Number(m[2]) +
      (m[3] ? Number(m[3]) / 60 : 0)
    : null;
}

function fmtHours(mins) {
  if (!isFinite(mins) || mins <= 0) return "0:00";

  var h = Math.floor(mins / 60);
  var m = Math.round(mins % 60);

  if (m === 60) {
    h++;
    m = 0;
  }

  return h + ":" + String(m).padStart(2, "0");
}

function dateHeader(v) {
  return /^\d{1,2}(?:st|nd|rd|th)?\s+[A-Za-z]{3,}$/i
    .test(String(v || "").trim());
}

function classifyStatus(value) {
  var st = String(value == null ? "" : value)
    .trim()
    .toUpperCase()
    .replace(/\s+/g, "");

  if (!st) return null;

  if (["O/O", "O-O", "WO", "WEEKOFF", "OFF/OFF"].indexOf(st) >= 0) {
    return {
      type: "WO",
      code: "OFF",
      present: 0,
      absent: 0,
      leave: 0,
      leaveType: ""
    };
  }

  if (["H/H", "H", "HOLIDAY"].indexOf(st) >= 0) {
    return {
      type: "HOLIDAY",
      code: "H",
      present: 0,
      absent: 0,
      leave: 0,
      leaveType: ""
    };
  }

  var parts = st.split("/");
  var present = 0;
  var absent = 0;
  var leave = 0;
  var leaveType = "";

  parts.forEach(function (p) {
    var weight = parts.length > 1 ? 1 / parts.length : 1;

    if (p === "P") {
      present += weight;
    } else if (p === "A" || p === "AR") {
      absent += weight;
    } else if (
      ["SL", "CL", "PL", "PLCF", "CO", "C-OFF"].indexOf(p) >= 0
    ) {
      leave += weight;

      if (p === "SL") leaveType = "SL";
      else if (p === "CL") leaveType = "CL";
      else if (p === "CO" || p === "C-OFF") leaveType = "C-OFF";
      else if (!leaveType) leaveType = "PL";
    }
  });

  if (!present && !absent && !leave) {
    return {
      type: "OTHER",
      code: st,
      present: 0,
      absent: 0,
      leave: 0,
      leaveType: ""
    };
  }

  var code = parts.filter(function (p) {
    return ["SL", "CL", "PL", "PLCF", "CO", "C-OFF"].indexOf(p) >= 0;
  })[0];

  if (!code && absent) code = "A";
  if (!code && present) code = "P";
  if (code === "CO") code = "C-OFF";

  return {
    type: "WORK",
    code: code || st,
    present: present,
    absent: absent,
    leave: leave,
    leaveType: leaveType
  };
}

function shiftCode(shift) {
  var s = String(shift || "")
    .trim()
    .toUpperCase()
    .replace(/\s/g, "");

  if (!s || s === "-" || s === "GENERAL") {
    return s || "—";
  }

  if (/^[ABCG]$/.test(s)) return s;

  var compact = s.replace(/[–—]/g, "-");

  var map = {
    "07:00-16:00": "A",
    "7:00-16:00": "A",
    "14:00-23:00": "B",
    "22:00-07:00": "C",
    "22:00-7:00": "C",
    "20:00-05:00": "G",
    "20:00-5:00": "G"
  };

  return map[compact] || String(shift).trim();
}

function parseMatrix(matrix, fileName) {
  if (!matrix || !matrix.length) {
    throw new Error("Selected sheet empty hai.");
  }

  var hi = matrix.findIndex(function (row) {
    var s = (row || [])
      .map(function (v) {
        return String(v).toLowerCase();
      })
      .join("|");

    return s.indexOf("punch") >= 0 && s.indexOf("code") >= 0;
  });

  if (hi < 0) {
    throw new Error("Punch Type aur Emp Code wala header nahi mila.");
  }

  var headers = matrix[hi].map(function (v) {
    return String(v == null ? "" : v).trim();
  });

  var col = {
    punch: headers.findIndex(function (v) {
      return norm(v).indexOf("punch") >= 0;
    }),
    code: headers.findIndex(function (v) {
      return norm(v).indexOf("empcode") >= 0 || norm(v) === "code";
    }),
    name: headers.findIndex(function (v) {
      return norm(v).indexOf("empname") >= 0 || norm(v) === "name";
    }),
    dept: headers.findIndex(function (v) {
      return norm(v).indexOf("department") >= 0 || norm(v) === "dept";
    })
  };

  if (col.punch < 0 || col.code < 0) {
    throw new Error("Punch Type / Emp Code columns missing.");
  }

  var dateCols = [];

  headers.forEach(function (h, i) {
    if (dateHeader(h)) {
      dateCols.push({ index: i, label: h });
    }
  });

  if (!dateCols.length) {
    throw new Error("Date columns nahi mile.");
  }

  var emps = {};
  var currentCode = "";
  var currentName = "";
  var currentDept = "General";

  for (var r = hi + 1; r < matrix.length; r++) {
    var row = matrix[r] || [];
    var code = String(
      row[col.code] == null ? "" : row[col.code]
    ).trim();

    var pt = norm(row[col.punch]);

    if (code) {
      currentCode = code;

      if (col.name >= 0 && row[col.name]) {
        currentName = String(row[col.name]).trim();
      }

      if (col.dept >= 0 && row[col.dept]) {
        currentDept = String(row[col.dept]).trim();
      }
    }

    if (!currentCode || !pt) continue;

    if (!emps[currentCode]) {
      emps[currentCode] = {
        code: currentCode,
        name: currentName || currentCode,
        dept: currentDept || "General",
        rows: {}
      };
    }

    emps[currentCode].rows[pt] = row;
  }

  var records = [];

  Object.keys(emps).forEach(function (code) {
    var e = emps[code];
    var rows = e.rows;

    var sr = rows.shifttime || rows.shift || [];
    var ir = rows.in || [];
    var or = rows.out || [];
    var hr = rows.totalhours || rows.workhrs || [];
    var ar = rows.attendancestatus ||
      rows.attandancestatus || rows.status || [];

    dateCols.forEach(function (d, ix) {
      var rawStatus = String(
        ar[d.index] == null ? "" : ar[d.index]
      ).trim();

      var c = classifyStatus(rawStatus);

      if (!c || c.type === "OTHER" || c.type === "HOLIDAY") {
        return;
      }

      var shiftRaw = String(
        sr[d.index] == null ? "" : sr[d.index]
      ).trim();

      var shift = shiftCode(shiftRaw);
      var startEnd = shiftRaw.split("-");

      var start = startEnd.length === 2
        ? toMin(startEnd[0]) : null;

      var end = startEnd.length === 2
        ? toMin(startEnd[1]) : null;

      var night = start !== null && end !== null && end < start;

      var pin = toMin(ir[d.index]);
      var pout = toMin(or[d.index]);
      var mins = toMin(hr[d.index]);

      if ((mins === null || mins <= 0) &&
          pin !== null && pout !== null) {
        var adjOut = night && pout < pin ? pout + 1440 : pout;

        if (adjOut > pin) mins = adjOut - pin;
      }

      if (mins === null || mins < 0) mins = 0;

      var judged = c.present > 0 && start !== null && pin !== null;
      var diff = null;
      var late = false;
      var early = false;

      if (judged) {
        var adjIn = night && pin < 720 ? pin + 1440 : pin;
        diff = adjIn - start;
        late = diff > 10;
      }

      if (c.present > 0 && end !== null && pout !== null) {
        var adjEnd = night ? end + 1440 : end;
        var adjPout = night && pout < 720 ? pout + 1440 : pout;
        early = adjPout < adjEnd;
      }

      records.push({
        code: e.code,
        name: e.name,
        dept: e.dept,
        dateLabel: d.label,
        dateIndex: ix,
        shift: shift || "—",
        shiftRaw: shiftRaw,
        type: c.type,
        statusCode: c.code,
        present: c.present,
        absent: c.absent,
        leave: c.leave,
        leaveType: c.leaveType,
        judged: judged,
        late: late,
        early: early,
        startDifference: diff,
        workMinutes: mins
      });
    });
  });

  return {
    records: records,
    employeeCount: Object.keys(emps).length,
    dateLabels: dateCols.map(function (d) {
      return d.label;
    }),
    fileName: fileName
  };
}

function saveReport() {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify({
      version: 2,
      fileName: uploadedFileName,
      employeeCount: uploadedEmployeeCount,
      dateLabels: uploadedDateLabels,
      records: rawRecords,
      savedAt: new Date().toISOString()
    }));
  } catch (e) {
    document.getElementById("statusBadge").textContent =
      "Loaded, but browser storage full. Data may not persist.";
  }
}

function restoreReport() {
  try {
    var saved = localStorage.getItem(STORAGE_KEY);
    if (!saved) return;

    var data = JSON.parse(saved);

    if (!data || !Array.isArray(data.records) || !data.records.length) {
      return;
    }

    rawRecords = data.records;
    uploadedEmployeeCount = Number(data.employeeCount) || 0;
    uploadedDateLabels = data.dateLabels || [];
    uploadedFileName = data.fileName || "Saved report";

    populateFilters();
    applyFilters();

    document.getElementById("statusBadge").textContent =
      "Restored: " + uploadedFileName +
      " (" + uploadedEmployeeCount + " employees)";

  } catch (e) {
    console.warn("Saved attendance data could not be restored.", e);
  }
}

function populateFilters() {
  fillSelect(
    "filterShift",
    unique(rawRecords.map(function (r) { return r.shift; })),
    "All Shifts"
  );

  fillSelect(
    "filterDept",
    unique(rawRecords.map(function (r) { return r.dept; })),
    "All Departments"
  );
}

function unique(a) {
  return Array.from(new Set(a.filter(Boolean))).sort();
}

function fillSelect(id, values, label) {
  var el = document.getElementById(id);
  var old = el.value;

  el.innerHTML = "";

  var first = document.createElement("option");
  first.value = "ALL";
  first.textContent = label;
  el.appendChild(first);

  values.forEach(function (v) {
    var o = document.createElement("option");
    o.value = v;
    o.textContent = v;
    el.appendChild(o);
  });

  if (Array.prototype.some.call(el.options, function (o) {
    return o.value === old;
  })) {
    el.value = old;
  }
}

function applyFilters() {
  var sh = document.getElementById("filterShift").value;
  var dp = document.getElementById("filterDept").value;
  var person = document.getElementById("filterPerson")
    .value.trim().toLowerCase();
  var watch = document.getElementById("filterWatch").value;

  var filtered = rawRecords.filter(function (r) {
    return (sh === "ALL" || r.shift === sh) &&
      (dp === "ALL" || r.dept === dp) &&
      (!person ||
        r.name.toLowerCase().indexOf(person) >= 0 ||
        r.code.toLowerCase().indexOf(person) >= 0);
  });

  renderDash(filtered, watch);
}

function pct(n, d) {
  return d ? n / d * 100 : 0;
}

function setText(id, v) {
  var e = document.getElementById(id);
  if (e) e.textContent = v;
}

function safeText(v) {
  return String(v == null ? "" : v).replace(/[&<>"']/g, function (c) {
    return {
      "&": "&amp;",
      "<": "&lt;",
      ">": "&gt;",
      '"': "&quot;",
      "'": "&#39;"
    }[c];
  });
}

function td(v, bold) {
  var x = document.createElement("td");
  x.innerHTML = bold
    ? "<b>" + safeText(v) + "</b>"
    : safeText(v);
  return x;
}

function barCell(v, color) {
  var x = document.createElement("td");
  var p = Math.max(0, Math.min(100, v));

  x.innerHTML =
    '<div class="bar-cell">' +
    '<div class="bar-bg">' +
    '<div class="bar-fill" style="width:' + p.toFixed(1) +
    '%;background:' + color + '"></div></div>' +
    '<b>' + p.toFixed(1) + '%</b></div>';

  return x;
}

function addRow(body, cells) {
  var tr = document.createElement("tr");
  cells.forEach(function (c) {
    tr.appendChild(c);
  });
  body.appendChild(tr);
}

function renderDash(records, watchMode) {
  var totals = {
    roster: 0,
    present: 0,
    absent: 0,
    leave: 0,
    judged: 0,
    late: 0,
    early: 0,
    onTime: 0,
    minutes: 0,
    hourDays: 0,
    weekoff: 0
  };

  var emps = {};
  var shifts = {};
  var days = {};
  var punch = [0, 0, 0, 0, 0, 0];

  records.forEach(function (r) {
    if (!emps[r.code]) {
      emps[r.code] = {
        code: r.code,
        name: r.name,
        dept: r.dept,
        shifts: {},
        roster: 0,
        present: 0,
        absent: 0,
        leave: 0,
        sl: 0,
        cl: 0,
        pl: 0,
        co: 0,
        judged: 0,
        late: 0,
        early: 0,
        onTime: 0,
        minutes: 0,
        hourDays: 0,
        weekoff: 0
      };
    }

    var e = emps[r.code];

    if (r.type === "WO") {
      totals.weekoff++;
      e.weekoff++;
      return;
    }

    e.shifts[r.shift] = true;

    if (!shifts[r.shift]) {
      shifts[r.shift] = {
        shift: r.shift,
        roster: 0,
        present: 0,
        absent: 0,
        leave: 0,
        judged: 0,
        late: 0,
        early: 0,
        onTime: 0,
        minutes: 0,
        hourDays: 0
      };
    }

    if (!days[r.dateIndex]) {
      days[r.dateIndex] = {
        label: r.dateLabel,
        roster: 0,
        present: 0,
        absent: 0,
        leave: 0,
        judged: 0,
        late: 0,
        early: 0,
        minutes: 0,
        hourDays: 0
      };
    }

    var s = shifts[r.shift];
    var d = days[r.dateIndex];

    [totals, e, s, d].forEach(function (o) {
      o.roster++;
      o.present += r.present;
      o.absent += r.absent;
      o.leave += r.leave;
    });

    if (r.leaveType === "SL") {
      totals.sl = (totals.sl || 0) + r.leave;
      e.sl += r.leave;
    } else if (r.leaveType === "CL") {
      totals.cl = (totals.cl || 0) + r.leave;
      e.cl += r.leave;
    } else if (r.leaveType === "C-OFF") {
      totals.co = (totals.co || 0) + r.leave;
      e.co += r.leave;
    } else if (r.leave) {
      totals.pl = (totals.pl || 0) + r.leave;
      e.pl += r.leave;
    }

    if (r.judged) {
      [totals, e, s, d].forEach(function (o) {
        o.judged++;
        if (r.late) o.late++;
        if (r.early) o.early++;
      });

      if (!r.late && !r.early) {
        totals.onTime++;
        e.onTime++;
        s.onTime++;
      }

      if (r.startDifference !== null) {
        var x = r.startDifference;

        if (x < -15) punch[0]++;
        else if (x <= 0) punch[1]++;
        else if (x <= 15) punch[2]++;
        else if (x <= 30) punch[3]++;
        else if (x <= 60) punch[4]++;
        else punch[5]++;
      }
    }

    if (r.workMinutes > 0 && r.present > 0) {
      [totals, e, s, d].forEach(function (o) {
        o.minutes += r.workMinutes;
        o.hourDays++;
      });
    }
  });

  var list = Object.keys(emps).map(function (k) {
    return emps[k];
  });

  setText("kpiAtt", pct(totals.present, totals.roster).toFixed(1) + "%");
  setText("kpiPunc", pct(totals.onTime, totals.judged).toFixed(1) + "%");
  setText("kpiLate", pct(totals.late, totals.judged).toFixed(1) + "%");
  setText("kpiEarly", pct(totals.early, totals.judged).toFixed(1) + "%");
  setText("kpiAbs", pct(totals.absent, totals.roster).toFixed(1) + "%");
  setText("kpiLeave", pct(totals.leave, totals.roster).toFixed(1) + "%");

  setText(
    "kpiPaid",
    (list.length
      ? list.reduce(function (a, e) {
          return a + e.present + e.leave + e.weekoff;
        }, 0) / list.length
      : 0).toFixed(1)
  );

  setText(
    "kpiHours",
    fmtHours(totals.hourDays ? totals.minutes / totals.hourDays : 0)
  );

  setText(
    "subAtt",
    totals.present.toFixed(1) +
    " present days / " + totals.roster + " rostered days"
  );

  setText(
    "subPunc",
    totals.onTime + " on-time days / " + totals.judged + " judged days"
  );

  setText(
    "subLate",
    totals.late + " late days / " + totals.judged + " judged days"
  );

  setText(
    "subEarly",
    totals.early + " early exits / " + totals.judged + " judged days"
  );

  setText(
    "subAbs",
    totals.absent.toFixed(1) +
    " absent days / " + totals.roster + " rostered days"
  );

  setText(
    "subLeave",
    totals.leave.toFixed(1) + " leave days (SL / CL / PL / C-OFF)"
  );

  setText(
    "subSummary",
    list.length + " employees • " +
    Object.keys(days).length + " dates • " +
    totals.roster + " rostered employee-days loaded"
  );

  renderShiftTable(shifts);
  renderTeamTable(list, watchMode, records);
  renderCharts(days, punch);
}

function renderShiftTable(shifts) {
  var body = document.getElementById("shiftBody");
  body.innerHTML = "";

  var keys = Object.keys(shifts).sort();

  if (!keys.length) {
    body.innerHTML =
      '<tr><td colspan="9" class="empty-cell">' +
      'No records match selected filters.</td></tr>';
    return;
  }

  keys.forEach(function (k) {
    var s = shifts[k];

    addRow(body, [
      td(s.shift, true),
      td(s.roster),
      barCell(pct(s.present, s.roster), "#16a34a"),
      barCell(pct(s.onTime, s.judged), "#2563eb"),
      td(s.late),
      td(s.early),
      td(s.absent.toFixed(1)),
      td(s.leave.toFixed(1)),
      td(fmtHours(s.hourDays ? s.minutes / s.hourDays : 0))
    ]);
  });
}

function renderTeamTable(employees, watchMode, records) {
  var head = document.getElementById("teamHead");
  var body = document.getElementById("teamBody");

  body.innerHTML = "";
  head.innerHTML = "";

  var headerRow = document.createElement("tr");

  ["Employee Code", "Employee Name", "Department"]
    .concat(uploadedDateLabels)
    .concat(["Remarks (Late / Early / Avg Hrs)"])
    .forEach(function (label) {
      var th = document.createElement("th");
      th.textContent = label;
      headerRow.appendChild(th);
    });

  head.appendChild(headerRow);

  employees.forEach(function (e) {
    e.attPct = pct(e.present, e.roster);
    e.puncPct = pct(e.onTime, e.judged);
    e.paid = e.present + e.leave + e.weekoff;
  });

  var list = employees.filter(function (e) {
    return watchMode !== "WATCH" ||
      e.puncPct < 50 || e.attPct < 80;
  }).sort(function (a, b) {
    return a.name.localeCompare(b.name);
  });

  setText(
    "watchCountText",
    list.length + " employees shown • attendance-wise daily register"
  );

  if (!list.length) {
    body.innerHTML =
      '<tr><td colspan="' + (uploadedDateLabels.length + 4) +
      '" class="empty-cell">No employees match this view.</td></tr>';
    return;
  }

  var frag = document.createDocumentFragment();

  list.forEach(function (e) {
    var own = records.filter(function (r) {
      return r.code === e.code;
    });

    var lateDays = own.filter(function (r) {
      return r.late;
    }).length;

    var earlyDays = own.filter(function (r) {
      return r.early;
    }).length;

    var avg = e.hourDays
      ? fmtHours(e.minutes / e.hourDays)
      : "0:00";

    var tr = document.createElement("tr");

    [
      td(e.code, true),
      td(e.name),
      td(e.dept)
    ].forEach(function (x) {
      tr.appendChild(x);
    });

    uploadedDateLabels.forEach(function (label, i) {
      var rec = own.find(function (r) {
        return r.dateIndex === i;
      });

      var val = rec
        ? (rec.statusCode === "P" ? rec.shift : rec.statusCode)
        : "—";

      var cell = td(val);

      cell.className = "day-cell " +
        (val === "OFF"
          ? "off"
          : (["SL", "CL", "PL", "PLCF", "C-OFF"].indexOf(val) >= 0
              ? "leave"
              : (val === "A" ? "absent" : "")));

      cell.title = rec
        ? rec.shiftRaw + " | " + rec.dateLabel + " | " + rec.statusCode
        : "No attendance entry";

      tr.appendChild(cell);
    });

    tr.appendChild(
      td(
        "Late: " + lateDays +
        " | Early: " + earlyDays +
        " | Avg: " + avg
      )
    );

    frag.appendChild(tr);
  });

  body.appendChild(frag);
}

function renderCharts(days, punch) {
  if (typeof Chart === "undefined") return;

  var ordered = Object.keys(days)
    .map(Number)
    .sort(function (a, b) { return a - b; })
    .map(function (k) { return days[k]; });

  var labels = ordered.map(function (d) {
    return d.label;
  });

  function chart(id, type, labs, datasets, extra) {
    var canvas = document.getElementById(id);
    if (!canvas) return;

    if (chartInstances[id]) {
      chartInstances[id].destroy();
    }

    chartInstances[id] = new Chart(canvas.getContext("2d"), {
      type: type,
      data: {
        labels: labs,
        datasets: datasets
      },
      options: Object.assign({
        responsive: true,
        maintainAspectRatio: false,
        interaction: {
          mode: "index",
          intersect: false
        },
        plugins: {
          legend: {
            display: true,
            position: "bottom"
          }
        },
        scales: {
          x: { grid: { display: false } },
          y: { beginAtZero: true }
        }
      }, extra || {})
    });
  }

  chart("trendChart", "line", labels, [
    {
      label: "Attendance %",
      data: ordered.map(function (d) {
        return pct(d.present, d.roster);
      }),
      borderColor: "#16a34a",
      tension: 0.25
    },
    {
      label: "Absence %",
      data: ordered.map(function (d) {
        return pct(d.absent, d.roster);
      }),
      borderColor: "#dc2626",
      tension: 0.25
    },
    {
      label: "Late %",
      data: ordered.map(function (d) {
        return pct(d.late, d.judged);
      }),
      borderColor: "#d97706",
      tension: 0.25
    }
  ], {
    scales: {
      y: {
        beginAtZero: true,
        max: 100,
        ticks: {
          callback: function (v) {
            return v + "%";
          }
        }
      }
    }
  });

  chart("hoursChart", "bar", labels, [
    {
      label: "Average hours per present day",
      data: ordered.map(function (d) {
        return d.hourDays ? d.minutes / d.hourDays / 60 : 0;
      }),
      backgroundColor: "#2563eb"
    }
  ]);

  chart(
    "punchDistChart",
    "bar",
    [
      "15+ min early",
      "0-15 min early",
      "0-15 min late",
      "16-30 min late",
      "31-60 min late",
      "60+ min late"
    ],
    [{
      label: "Punch-in count",
      data: punch,
      backgroundColor: "#0d9488"
    }],
    { indexAxis: "y" }
  );

  chart("weekdayChart", "line", labels, [
    {
      label: "Leave days",
      data: ordered.map(function (d) {
        return d.leave;
      }),
      borderColor: "#7c3aed",
      tension: 0.25
    },
    {
      label: "Absent days",
      data: ordered.map(function (d) {
        return d.absent;
      }),
      borderColor: "#dc2626",
      tension: 0.25
    }
  ]);
}
