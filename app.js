
/* ==========================================================
   ATTENDANCE DASHBOARD
   IN + OUT PUNCTUALITY WITH 5 MINUTE GRACE
   LWP / AR / SL / CL / PL / C-OFF / OFF
   ========================================================== */

var rawRecords = [];
var chartInstances = {};
var uploadedEmployeeCount = 0;
var uploadedDateLabels = [];
var uploadedFileName = "";
var STORAGE_KEY = "attendanceDashboard.savedReport.v5";

(function initDashboard() {
  var excelInput = document.getElementById("excelInput");
  if (!excelInput) return;

  excelInput.addEventListener("change", function (event) {
    var file = event.target.files && event.target.files[0];
    if (!file) return;

    setText("statusBadge", "Reading " + file.name + "...");

    var reader = new FileReader();

    reader.onload = function (e) {
      try {
        var workbook = XLSX.read(new Uint8Array(e.target.result), {
          type: "array"
        });

        var sheet = workbook.Sheets[workbook.SheetNames[0]];
        var matrix = XLSX.utils.sheet_to_json(sheet, {
          header: 1,
          defval: "",
          raw: true
        });

        var parsed = parseMatrix(matrix);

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

        setText(
          "statusBadge",
          "Loaded: " + file.name + " | " + uploadedEmployeeCount + " employees"
        );
      } catch (error) {
        console.error(error);
        setText("statusBadge", "Upload error");
        alert("Excel upload error: " + error.message);
      }
    };

    reader.onerror = function () {
      setText("statusBadge", "File read error");
    };

    reader.readAsArrayBuffer(file);
  });

  ["filterShift", "filterDept", "filterWatch"].forEach(function (id) {
    var el = document.getElementById(id);
    if (el) el.addEventListener("change", applyFilters);
  });

  var search = document.getElementById("filterPerson");
  if (search) search.addEventListener("input", applyFilters);

  restoreReport();
})();

/* ---------------- HELPERS ---------------- */

function setText(id, value) {
  var el = document.getElementById(id);
  if (el) el.textContent = value;
}

function clean(value) {
  return String(value == null ? "" : value).trim();
}

function normal(value) {
  return clean(value).toLowerCase().replace(/[\s_-]+/g, "");
}

function unique(values) {
  return Array.from(new Set(values.filter(Boolean))).sort();
}

function percentage(a, b) {
  return b ? a * 100 / b : 0;
}

function formatHours(minutes) {
  if (!isFinite(minutes) || minutes <= 0) return "0:00";

  var h = Math.floor(minutes / 60);
  var m = Math.round(minutes % 60);

  if (m === 60) {
    h++;
    m = 0;
  }

  return h + ":" + String(m).padStart(2, "0");
}

function timeToMinutes(value) {
  if (value === "" || value == null) return null;

  if (typeof value === "number" && isFinite(value)) {
    return Math.round(value * 1440);
  }

  var s = clean(value);
  var match = s.match(/^(\d{1,2}):([0-5]\d)(?::([0-5]\d))?$/);

  if (!match) return null;

  return Number(match[1]) * 60 +
    Number(match[2]) +
    (match[3] ? Number(match[3]) / 60 : 0);
}

function isDateHeader(value) {
  return /^\d{1,2}(?:st|nd|rd|th)?\s+[A-Za-z]{3,}$/i.test(clean(value));
}

function escapeHTML(value) {
  return String(value == null ? "" : value).replace(/[&<>"']/g, function (ch) {
    return {
      "&": "&amp;",
      "<": "&lt;",
      ">": "&gt;",
      '"': "&quot;",
      "'": "&#39;"
    }[ch];
  });
}

function makeCell(value, bold) {
  var td = document.createElement("td");
  td.innerHTML = bold
    ? "<b>" + escapeHTML(value) + "</b>"
    : escapeHTML(value);
  return td;
}

/* ---------------- STATUS ---------------- */

function classifyStatus(value) {
  var status = clean(value).toUpperCase().replace(/\s+/g, "");

  if (!status) return null;

  if (["O/O", "O-O", "WO", "WEEKOFF", "OFF/OFF"].indexOf(status) >= 0) {
    return {
      type: "WO", code: "OFF",
      present: 0, absent: 0, leave: 0, regularised: 0
    };
  }

  if (["H", "H/H", "HOLIDAY"].indexOf(status) >= 0) {
    return {
      type: "HOLIDAY", code: "H",
      present: 0, absent: 0, leave: 0, regularised: 0
    };
  }

  if (status === "AR" || status === "AR/AR") {
    return {
      type: "WORK", code: "AR",
      present: 1, absent: 0, leave: 0, regularised: 1
    };
  }

  if (status === "LWP") {
    return {
      type: "WORK", code: "LWP",
      present: 0, absent: 1, leave: 0, regularised: 0
    };
  }

  var parts = status.split("/");
  var present = 0;
  var absent = 0;
  var leave = 0;
  var regularised = 0;
  var leaveCode = "";

  parts.forEach(function (part) {
    var weight = parts.length > 1 ? 1 / parts.length : 1;

    if (part === "P") {
      present += weight;
    } else if (part === "AR") {
      present += weight;
      regularised = 1;
    } else if (part === "A") {
      absent += weight;
    } else if (
      ["SL", "CL", "PL", "PLCF", "CO", "C-OFF"].indexOf(part) >= 0
    ) {
      leave += weight;

      if (part === "SL") leaveCode = "SL";
      else if (part === "CL") leaveCode = "CL";
      else if (part === "CO" || part === "C-OFF") leaveCode = "C-OFF";
      else if (!leaveCode) leaveCode = "PL";
    }
  });

  if (!present && !absent && !leave) {
    return {
      type: "OTHER", code: status,
      present: 0, absent: 0, leave: 0, regularised: 0
    };
  }

  return {
    type: "WORK",
    code: leaveCode || (regularised ? "AR" : (absent ? "A" : "P")),
    present: present,
    absent: absent,
    leave: leave,
    regularised: regularised
  };
}

/* ---------------- SHIFT ---------------- */

function getShiftCode(value) {
  var shift = clean(value).toUpperCase().replace(/\s/g, "");

  if (!shift) return "—";
  if (/^[ABCG]$/.test(shift)) return shift;

  var known = {
    "07:00-16:00": "A",
    "14:00-23:00": "B",
    "22:00-07:00": "C",
    "20:00-05:00": "G"
  };

  return known[shift] || clean(value);
}

function getShiftTimes(value) {
  var match = clean(value).match(
    /^(\d{1,2}:\d{2})\s*-\s*(\d{1,2}:\d{2})$/
  );

  if (!match) return null;

  return {
    start: timeToMinutes(match[1]),
    end: timeToMinutes(match[2])
  };
}

/* ---------------- PUNCH COMPARISON ---------------- */

function comparePunches(inValue, outValue, shiftRaw) {
  var result = {
    inValid: false,
    outValid: false,
    inPunctual: false,
    outPunctual: false,
    late: false,
    early: false
  };

  var shift = getShiftTimes(shiftRaw);
  var punchIn = timeToMinutes(inValue);
  var punchOut = timeToMinutes(outValue);

  if (!shift) return result;

  var overnight = shift.end < shift.start;

  if (punchIn !== null) {
    var actualIn = punchIn;

    // For overnight shifts, early-morning IN belongs to the next day.
    if (overnight && actualIn < 720) {
      actualIn += 1440;
    }

    result.inValid = true;

    // IN is punctual when it is at or before shift start + 5 minutes.
    // Arriving early is also punctual.
    result.inPunctual = actualIn <= shift.start + 5;
    result.late = !result.inPunctual;
  }

  if (punchOut !== null) {
    var actualOut = punchOut;
    var expectedEnd = shift.end;

    if (overnight) {
      expectedEnd += 1440;

      // For overnight shift, early-morning OUT is next day.
      if (actualOut < 720) {
        actualOut += 1440;
      }
    }

    result.outValid = true;

    // OUT is punctual when it is at or after shift end - 5 minutes.
    // Staying beyond shift end is also punctual.
    result.outPunctual = actualOut >= expectedEnd - 5;
    result.early = !result.outPunctual;
  }

  return result;
}

/* ---------------- EXCEL PARSER ---------------- */

function parseMatrix(matrix) {
  var headerIndex = matrix.findIndex(function (row) {
    var text = (row || []).map(clean).join("|").toLowerCase();

    return text.indexOf("punch") >= 0 &&
      text.indexOf("code") >= 0;
  });

  if (headerIndex < 0) {
    throw new Error("Punch Type / Emp Code header nahi mila.");
  }

  var headers = matrix[headerIndex].map(clean);

  var punchCol = headers.findIndex(function (v) {
    return normal(v) === "punchtype";
  });

  var codeCol = headers.findIndex(function (v) {
    return normal(v) === "empcode";
  });

  var nameCol = headers.findIndex(function (v) {
    return normal(v) === "empname";
  });

  var deptCol = headers.findIndex(function (v) {
    return normal(v) === "department" || normal(v) === "dept";
  });

  if (punchCol < 0 || codeCol < 0) {
    throw new Error("Required employee columns nahi mile.");
  }

  var dateColumns = [];

  headers.forEach(function (header, index) {
    if (isDateHeader(header)) {
      dateColumns.push({ index: index, label: header });
    }
  });

  if (!dateColumns.length) {
    throw new Error("Date columns nahi mile.");
  }

  var employees = {};
  var currentCode = "";

  for (var i = headerIndex + 1; i < matrix.length; i++) {
    var row = matrix[i] || [];
    var rowCode = clean(row[codeCol]);
    var punchType = normal(row[punchCol]);

    if (rowCode) currentCode = rowCode;
    if (!currentCode || !punchType) continue;

    if (!employees[currentCode]) {
      employees[currentCode] = {
        code: currentCode,
        name: nameCol >= 0 ? clean(row[nameCol]) : currentCode,
        dept: deptCol >= 0 ? clean(row[deptCol]) : "General",
        rows: {}
      };
    }

    var emp = employees[currentCode];

    if (nameCol >= 0 && clean(row[nameCol])) {
      emp.name = clean(row[nameCol]);
    }

    if (deptCol >= 0 && clean(row[deptCol])) {
      emp.dept = clean(row[deptCol]);
    }

    emp.rows[punchType] = row;
  }

  var records = [];

  Object.keys(employees).forEach(function (employeeCode) {
    var emp = employees[employeeCode];
    var rows = emp.rows;

    var shiftRow = rows.shifttime || [];
    var inRow = rows.in || [];
    var outRow = rows.out || [];
    var hoursRow = rows.totalhours || [];
    var statusRow = rows.attendancestatus || rows.attandancestatus || [];
    var manualRow = rows.manualattendancestatus ||
      rows.manualattandancestatus || [];

    dateColumns.forEach(function (date, dateIndex) {
      var shiftRaw = clean(shiftRow[date.index]);
      var inRaw = clean(inRow[date.index]);
      var outRaw = clean(outRow[date.index]);
      var rawStatus = clean(statusRow[date.index]);
      var manualStatus = clean(manualRow[date.index]);

      var status = classifyStatus(rawStatus);

      if (!status && manualStatus) {
        status = classifyStatus(manualStatus);
      }

      var hasIn = inRaw !== "";
      var hasOut = outRaw !== "";

      // Assigned shift + A/A or A + no punches = LWP.
      if (
        shiftRaw &&
        status &&
        status.absent > 0 &&
        status.leave === 0 &&
        !status.regularised &&
        !hasIn &&
        !hasOut
      ) {
        status = {
          type: "WORK",
          code: "LWP",
          present: status.present,
          absent: status.absent,
          leave: 0,
          regularised: 0
        };
      }

      // Empty status + assigned shift + no punches = full LWP.
      if (!rawStatus && !manualStatus && shiftRaw && !hasIn && !hasOut) {
        status = {
          type: "WORK",
          code: "LWP",
          present: 0,
          absent: 1,
          leave: 0,
          regularised: 0
        };
      }

      if (!status || status.type === "OTHER" || status.type === "HOLIDAY") {
        return;
      }

      var shiftCode = getShiftCode(shiftRaw);
      var punchResult = comparePunches(inRaw, outRaw, shiftRaw);

      var workMinutes = timeToMinutes(hoursRow[date.index]);
      var punchIn = timeToMinutes(inRaw);
      var punchOut = timeToMinutes(outRaw);

      if (
        (workMinutes === null || workMinutes <= 0) &&
        punchIn !== null && punchOut !== null
      ) {
        var adjustedOut = punchOut;
        var shiftTimes = getShiftTimes(shiftRaw);

        if (
          shiftTimes &&
          shiftTimes.end < shiftTimes.start &&
          adjustedOut < punchIn
        ) {
          adjustedOut += 1440;
        }

        if (adjustedOut > punchIn) {
          workMinutes = adjustedOut - punchIn;
        }
      }

      if (workMinutes === null || workMinutes < 0) {
        workMinutes = 0;
      }

      // AR is regularised attendance, not a normal punctuality punch.
      var countPunches = status.present > 0 &&
        status.regularised === 0 &&
        status.leave === 0;

      var inJudged = countPunches && punchResult.inValid;
      var outJudged = countPunches && punchResult.outValid;

      records.push({
        code: emp.code,
        name: emp.name,
        dept: emp.dept,
        dateLabel: date.label,
        dateIndex: dateIndex,
        shift: shiftCode,
        shiftRaw: shiftRaw,
        type: status.type,
        statusCode: status.code,
        present: status.present,
        absent: status.absent,
        leave: status.leave,
        regularised: status.regularised || 0,

        inJudged: inJudged,
        outJudged: outJudged,
        inPunctual: inJudged && punchResult.inPunctual,
        outPunctual: outJudged && punchResult.outPunctual,

        late: inJudged && punchResult.late,
        early: outJudged && punchResult.early,

        workMinutes: workMinutes
      });
    });
  });

  return {
    records: records,
    employeeCount: Object.keys(employees).length,
    dateLabels: dateColumns.map(function (d) { return d.label; })
  };
}

/* ---------------- SAVE / RESTORE ---------------- */

function saveReport() {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify({
      fileName: uploadedFileName,
      employeeCount: uploadedEmployeeCount,
      dateLabels: uploadedDateLabels,
      records: rawRecords
    }));
  } catch (error) {
    console.warn("Could not save report:", error);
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
    uploadedEmployeeCount = data.employeeCount || 0;
    uploadedDateLabels = data.dateLabels || [];
    uploadedFileName = data.fileName || "Saved report";

    populateFilters();
    applyFilters();

    setText("statusBadge", "Restored saved report: " + uploadedFileName);
  } catch (error) {
    console.warn("Saved report restore failed:", error);
  }
}

/* ---------------- FILTERS ---------------- */

function fillSelect(id, values, firstLabel) {
  var select = document.getElementById(id);
  if (!select) return;

  var previous = select.value;
  select.innerHTML = "";

  var first = document.createElement("option");
  first.value = "ALL";
  first.textContent = firstLabel;
  select.appendChild(first);

  values.forEach(function (value) {
    var option = document.createElement("option");
    option.value = value;
    option.textContent = value;
    select.appendChild(option);
  });

  if (Array.from(select.options).some(function (o) {
    return o.value === previous;
  })) {
    select.value = previous;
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

function applyFilters() {
  var shiftEl = document.getElementById("filterShift");
  var deptEl = document.getElementById("filterDept");
  var personEl = document.getElementById("filterPerson");
  var watchEl = document.getElementById("filterWatch");

  var shift = shiftEl ? shiftEl.value : "ALL";
  var dept = deptEl ? deptEl.value : "ALL";
  var query = personEl ? personEl.value.toLowerCase().trim() : "";
  var watch = watchEl ? watchEl.value : "ALL";

  var filtered = rawRecords.filter(function (r) {
    return (shift === "ALL" || r.shift === shift) &&
      (dept === "ALL" || r.dept === dept) &&
      (!query ||
        r.name.toLowerCase().indexOf(query) >= 0 ||
        r.code.toLowerCase().indexOf(query) >= 0);
  });

  renderDash(filtered, watch);
}

/* ---------------- MAIN DASHBOARD ---------------- */

function renderDash(records, watchMode) {
  var totals = {
    roster: 0,
    present: 0,
    absent: 0,
    leave: 0,
    judgedIn: 0,
    judgedOut: 0,
    punctualIn: 0,
    punctualOut: 0,
    late: 0,
    early: 0,
    minutes: 0,
    hourDays: 0,
    weekoff: 0,
    lwp: 0,
    ar: 0
  };

  var employeeMap = {};
  var shiftMap = {};
  var dayMap = {};
  var punchBuckets = [0, 0, 0, 0, 0, 0];

  records.forEach(function (r) {
    if (!employeeMap[r.code]) {
      employeeMap[r.code] = {
        code: r.code,
        name: r.name,
        dept: r.dept,
        roster: 0,
        present: 0,
        absent: 0,
        leave: 0,
        judgedIn: 0,
        judgedOut: 0,
        punctualIn: 0,
        punctualOut: 0,
        late: 0,
        early: 0,
        minutes: 0,
        hourDays: 0,
        weekoff: 0,
        lwp: 0,
        ar: 0
      };
    }

    var emp = employeeMap[r.code];

    if (r.type === "WO") {
      totals.weekoff++;
      emp.weekoff++;
      return;
    }

    if (!shiftMap[r.shift]) {
      shiftMap[r.shift] = {
        shift: r.shift,
        roster: 0,
        present: 0,
        absent: 0,
        leave: 0,
        judgedIn: 0,
        judgedOut: 0,
        punctualIn: 0,
        punctualOut: 0,
        late: 0,
        early: 0,
        minutes: 0,
        hourDays: 0
      };
    }

    if (!dayMap[r.dateIndex]) {
      dayMap[r.dateIndex] = {
        label: r.dateLabel,
        roster: 0,
        present: 0,
        absent: 0,
        leave: 0,
        judgedIn: 0,
        judgedOut: 0,
        punctualIn: 0,
        punctualOut: 0,
        late: 0,
        early: 0,
        minutes: 0,
        hourDays: 0
      };
    }

    var shift = shiftMap[r.shift];
    var day = dayMap[r.dateIndex];

    [totals, emp, shift, day].forEach(function (obj) {
      obj.roster++;
      obj.present += r.present;
      obj.absent += r.absent;
      obj.leave += r.leave;
    });

    if (r.statusCode === "LWP") {
      totals.lwp += r.absent;
      emp.lwp += r.absent;
    }

    if (r.regularised) {
      totals.ar++;
      emp.ar++;
    }

    // IN punctuality.
    if (r.inJudged) {
      [totals, emp, shift, day].forEach(function (obj) {
        obj.judgedIn++;
        if (r.inPunctual) obj.punctualIn++;
      });

      if (r.late) {
        [totals, emp, shift, day].forEach(function (obj) {
          obj.late++;
        });
      }
    }

    // OUT punctuality.
    if (r.outJudged) {
      [totals, emp, shift, day].forEach(function (obj) {
        obj.judgedOut++;
        if (r.outPunctual) obj.punctualOut++;
      });

      if (r.early) {
        [totals, emp, shift, day].forEach(function (obj) {
          obj.early++;
        });
      }
    }

    if (r.workMinutes > 0 && r.present > 0) {
      [totals, emp, shift, day].forEach(function (obj) {
        obj.minutes += r.workMinutes;
        obj.hourDays++;
      });
    }

    if (r.inJudged) {
      var shiftTimes = getShiftTimes(r.shiftRaw);
      var inValue = timeToMinutes(
        records.find(function (x) {
          return x.code === r.code &&
            x.dateIndex === r.dateIndex;
        }) ? r._inRaw : null
      );
      // Punch distribution is not required for punctuality calculation.
      // The chart uses late arrival counts below.
    }
  });

  var employees = Object.keys(employeeMap).map(function (key) {
    return employeeMap[key];
  });

  var judgedPunches = totals.judgedIn + totals.judgedOut;
  var punctualPunches = totals.punctualIn + totals.punctualOut;

  var punctualityPct = percentage(punctualPunches, judgedPunches);

  setText("kpiAtt",
    percentage(totals.present, totals.roster).toFixed(1) + "%");

  setText("kpiPunc", punctualityPct.toFixed(1) + "%");

  setText("kpiLate",
    percentage(totals.late, totals.judgedIn).toFixed(1) + "%");

  setText("kpiEarly",
    percentage(totals.early, totals.judgedOut).toFixed(1) + "%");

  setText("kpiAbs",
    percentage(totals.absent, totals.roster).toFixed(1) + "%");

  setText("kpiLeave",
    percentage(totals.leave, totals.roster).toFixed(1) + "%");

  setText("kpiLwp", totals.lwp.toFixed(1));
  setText("kpiAR", totals.ar.toFixed(0));

  var paidDays = employees.length
    ? employees.reduce(function (sum, e) {
        return sum + e.present + e.leave + e.weekoff;
      }, 0) / employees.length
    : 0;

  setText("kpiPaid", paidDays.toFixed(1));

  setText("kpiHours", formatHours(
    totals.hourDays ? totals.minutes / totals.hourDays : 0
  ));

  setText("subAtt",
    totals.present.toFixed(1) + " present days / " +
    totals.roster + " rostered days");

  setText("subPunc",
    punctualPunches + " punctual IN/OUT punches / " +
    judgedPunches + " judged punches");

  setText("subLate",
    totals.late + " late punch-ins / " +
    totals.judgedIn + " judged IN punches");

  setText("subEarly",
    totals.early + " early exits / " +
    totals.judgedOut + " judged OUT punches");

  setText("subAbs",
    totals.absent.toFixed(1) + " absent days / " +
    totals.roster + " rostered days");

  setText("subLeave",
    totals.leave.toFixed(1) + " leave days (SL / CL / PL / C-OFF)");

  setText("subLwp", totals.lwp.toFixed(1) + " Loss of Pay days");
  setText("subAR", totals.ar + " attendance regularisation days");

  setText("subSummary",
    employees.length + " employees • " +
    uploadedDateLabels.length + " dates • " +
    totals.roster + " rostered employee-days loaded");

  renderShiftTable(shiftMap);
  renderTeamTable(employees, watchMode, records);
  renderLwpMatrix(employees, records);
  renderCharts(dayMap, punchBuckets);
}

/* ---------------- SHIFT TABLE ---------------- */

function renderShiftTable(shifts) {
  var body = document.getElementById("shiftBody");
  if (!body) return;

  body.innerHTML = "";

  var keys = Object.keys(shifts).sort();

  if (!keys.length) {
    body.innerHTML =
      '<tr><td colspan="9" class="empty-cell">No records found</td></tr>';
    return;
  }

  keys.forEach(function (key) {
    var s = shifts[key];
    var totalPunches = s.judgedIn + s.judgedOut;
    var onTimePunches = s.punctualIn + s.punctualOut;

    var tr = document.createElement("tr");

    [
      makeCell(s.shift, true),
      makeCell(s.roster),
      makeCell(percentage(s.present, s.roster).toFixed(1) + "%"),
      makeCell(percentage(onTimePunches, totalPunches).toFixed(1) + "%"),
      makeCell(s.late),
      makeCell(s.early),
      makeCell(s.absent.toFixed(1)),
      makeCell(s.leave.toFixed(1)),
      makeCell(formatHours(s.hourDays ? s.minutes / s.hourDays : 0))
    ].forEach(function (cell) {
      tr.appendChild(cell);
    });

    body.appendChild(tr);
  });
}

/* ---------------- EMPLOYEE REGISTER ---------------- */

function renderTeamTable(employees, watchMode, records) {
  var head = document.getElementById("teamHead");
  var body = document.getElementById("teamBody");

  if (!head || !body) return;

  head.innerHTML = "";
  body.innerHTML = "";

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
    var totalPunches = e.judgedIn + e.judgedOut;
    var punctualPunches = e.punctualIn + e.punctualOut;

    e.attPct = percentage(e.present, e.roster);
    e.puncPct = percentage(punctualPunches, totalPunches);
  });

  var list = employees.filter(function (e) {
    return watchMode !== "WATCH" ||
      e.puncPct < 50 ||
      e.attPct < 80;
  }).sort(function (a, b) {
    return a.name.localeCompare(b.name);
  });

  setText("watchCountText", list.length + " employees shown");

  if (!list.length) {
    body.innerHTML =
      '<tr><td colspan="' + (uploadedDateLabels.length + 4) +
      '" class="empty-cell">No employees match this view.</td></tr>';
    return;
  }

  list.forEach(function (emp) {
    var own = records.filter(function (r) {
      return r.code === emp.code;
    });

    var lateDays = own.filter(function (r) { return r.late; }).length;
    var earlyDays = own.filter(function (r) { return r.early; }).length;
    var avgHours = emp.hourDays
      ? formatHours(emp.minutes / emp.hourDays)
      : "0:00";

    var tr = document.createElement("tr");

    tr.appendChild(makeCell(emp.code, true));
    tr.appendChild(makeCell(emp.name));
    tr.appendChild(makeCell(emp.dept));

    uploadedDateLabels.forEach(function (label, index) {
      var rec = own.find(function (r) {
        return r.dateIndex === index;
      });

      var value = rec
        ? (rec.statusCode === "P" ? rec.shift : rec.statusCode)
        : "—";

      var cell = makeCell(value);
      cell.className = "day-cell";

      if (value === "OFF") {
        cell.classList.add("off");
      } else if (
        ["SL", "CL", "PL", "PLCF", "C-OFF"].indexOf(value) >= 0
      ) {
        cell.classList.add("leave");
      } else if (value === "LWP" || value === "A") {
        cell.classList.add("absent");
      } else if (value === "AR") {
        cell.classList.add("regularised");
      }

      tr.appendChild(cell);
    });

    tr.appendChild(makeCell(
      "Late: " + lateDays +
      " | Early: " + earlyDays +
      " | Avg: " + avgHours
    ));

    body.appendChild(tr);
  });
}

/* ---------------- LWP + AR MATRIX ---------------- */

function renderLwpMatrix(employees, records) {
  var body = document.getElementById("lwpBody");
  if (!body) return;

  body.innerHTML = "";

  var map = {};

  employees.forEach(function (e) {
    map[e.code] = {
      code: e.code,
      name: e.name,
      dept: e.dept,
      lwp: 0,
      ar: 0
    };
  });

  records.forEach(function (r) {
    if (!map[r.code]) return;

    if (r.statusCode === "LWP") {
      map[r.code].lwp += Number(r.absent || 0);
    }

    if (r.regularised) {
      map[r.code].ar++;
    }
  });

  var list = Object.keys(map).map(function (key) {
    return map[key];
  });

  list.sort(function (a, b) {
    return b.lwp - a.lwp ||
      b.ar - a.ar ||
      a.name.localeCompare(b.name);
  });

  if (!list.length) {
    body.innerHTML =
      '<tr><td colspan="5" class="empty-cell">No records found</td></tr>';
    return;
  }

  list.forEach(function (e) {
    var tr = document.createElement("tr");

    tr.appendChild(makeCell(e.code, true));
    tr.appendChild(makeCell(e.name));
    tr.appendChild(makeCell(e.dept));
    tr.appendChild(makeCell(e.lwp.toFixed(1), true));
    tr.appendChild(makeCell(e.ar.toFixed(0), true));

    body.appendChild(tr);
  });
}

/* ---------------- CHARTS ---------------- */

function renderCharts(dayMap) {
  if (typeof Chart === "undefined") return;

  var days = Object.keys(dayMap).map(Number).sort(function (a, b) {
    return a - b;
  }).map(function (key) {
    return dayMap[key];
  });

  var labels = days.map(function (d) {
    return d.label;
  });

  function draw(id, type, chartLabels, datasets, options) {
    var canvas = document.getElementById(id);
    if (!canvas) return;

    if (chartInstances[id]) {
      chartInstances[id].destroy();
    }

    chartInstances[id] = new Chart(canvas.getContext("2d"), {
      type: type,
      data: {
        labels: chartLabels,
        datasets: datasets
      },
      options: Object.assign({
        responsive: true,
        maintainAspectRatio: false,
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
      }, options || {})
    });
  }

  draw("trendChart", "line", labels, [
    {
      label: "Attendance %",
      data: days.map(function (d) {
        return percentage(d.present, d.roster);
      }),
      borderColor: "#16a34a",
      tension: 0.25
    },
    {
      label: "Absence %",
      data: days.map(function (d) {
        return percentage(d.absent, d.roster);
      }),
      borderColor: "#dc2626",
      tension: 0.25
    },
    {
      label: "Punctuality %",
      data: days.map(function (d) {
        var total = d.judgedIn + d.judgedOut;
        var onTime = d.punctualIn + d.punctualOut;
        return percentage(onTime, total);
      }),
      borderColor: "#2563eb",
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

  draw("hoursChart", "bar", labels, [{
    label: "Average working hours",
    data: days.map(function (d) {
      return d.hourDays ? d.minutes / d.hourDays / 60 : 0;
    }),
    backgroundColor: "#2563eb"
  }]);

  draw("punchDistChart", "bar", labels, [
    {
      label: "Late IN punches",
      data: days.map(function (d) { return d.late; }),
      backgroundColor: "#d97706"
    },
    {
      label: "Early OUT punches",
      data: days.map(function (d) { return d.early; }),
      backgroundColor: "#dc2626"
    }
  ]);

  draw("weekdayChart", "line", labels, [
    {
      label: "Leave days",
      data: days.map(function (d) { return d.leave; }),
      borderColor: "#7c3aed",
      tension: 0.25
    },
    {
      label: "Absent days",
      data: days.map(function (d) { return d.absent; }),
      borderColor: "#dc2626",
      tension: 0.25
    }
  ]);
}
