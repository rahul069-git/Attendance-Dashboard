
"use strict";

/* =========================================================
   ATTENDANCE DASHBOARD
   IN + OUT PUNCTUALITY | 5 MIN GRACE
   A / B / C / D SHIFTS
   LWP | AR | SL | CL | PL | C-OFF | WEEK OFF
   LOCAL STORAGE
   ========================================================= */

var rawRecords = [];
var chartInstances = {};

var uploadedDateLabels = [];
var uploadedFileName = "";
var uploadedEmployeeCount = 0;

var STORAGE_KEY = "attendanceDashboard.savedReport.v6";
var GRACE_MINUTES = 5;

const $ = id => document.getElementById(id);

/* ---------------- INITIALIZE ---------------- */

document.addEventListener("DOMContentLoaded", initDashboard);

function initDashboard() {
  if (!$("excelInput")) return;

  $("statusBadge").textContent = "System Ready - Upload Excel Report";

  $("excelInput").addEventListener("change", function (e) {
    const file = e.target.files && e.target.files[0];
    if (!file) return;

    $("statusBadge").textContent = "Reading: " + file.name;

    const reader = new FileReader();

    reader.onload = function (event) {
      try {
        if (typeof XLSX === "undefined") {
          throw new Error("Excel library missing.");
        }

        const wb = XLSX.read(
          new Uint8Array(event.target.result),
          { type: "array" }
        );

        const matrix = XLSX.utils.sheet_to_json(
          wb.Sheets[wb.SheetNames[0]],
          { header: 1, defval: "" }
        );

        extractMatrix(matrix, file.name);

      } catch (err) {
        console.error(err);
        $("statusBadge").textContent = "Upload Error: " + err.message;
        alert("Excel upload error: " + err.message);
      }
    };

    reader.onerror = function () {
      $("statusBadge").textContent = "File reading failed";
    };

    reader.readAsArrayBuffer(file);
  });

  ["filterShift", "filterDept", "filterWatch"].forEach(id => {
    if ($(id)) $(id).addEventListener("change", applyFilters);
  });

  if ($("filterPerson")) {
    $("filterPerson").addEventListener("input", applyFilters);
  }

  restoreReport();
}

/* ---------------- BASIC HELPERS ---------------- */

function normalize(value) {
  return String(value == null ? "" : value)
    .trim()
    .toLowerCase()
    .replace(/[\s_-]+/g, "");
}

function clean(value) {
  return String(value == null ? "" : value).trim();
}

function percent(a, b) {
  return b ? (a / b) * 100 : 0;
}

function setText(id, value) {
  if ($(id)) $(id).textContent = value;
}

function fmtHours(minutes) {
  if (!isFinite(minutes) || minutes <= 0) return "0:00";

  let h = Math.floor(minutes / 60);
  let m = Math.round(minutes % 60);

  if (m === 60) {
    h++;
    m = 0;
  }

  return h + ":" + String(m).padStart(2, "0");
}

function toMin(value) {
  if (value === "" || value == null) return null;

  if (typeof value === "number" && isFinite(value)) {
    return Math.round(value * 1440);
  }

  const match = String(value).trim().match(
    /^(\d{1,2}):([0-5]\d)(?::([0-5]\d))?$/
  );

  if (!match) return null;

  return Number(match[1]) * 60 + Number(match[2]);
}

function unique(values) {
  return [...new Set(values.filter(Boolean))].sort();
}

function safeText(value) {
  return String(value == null ? "" : value);
}

/* ---------------- SHIFT CODE ---------------- */

function getShiftCode(value) {
  const shift = clean(value).toUpperCase().replace(/\s/g, "");

  if (!shift) return "—";

  if (/^[ABCDG]$/.test(shift)) return shift;

  const known = {
    "07:00-16:00": "A",
    "14:00-23:00": "B",
    "22:00-07:00": "C",
    "20:00-05:00": "D"
  };

  return known[shift] || clean(value);
}

/* ---------------- SHIFT TIMINGS ---------------- */

function getShiftTimes(value) {
  const shift = clean(value).toUpperCase().replace(/\s/g, "");

  // A SHIFT
  if (
    shift === "A" ||
    shift === "07:00-16:00" ||
    shift === "07:00TO16:00"
  ) {
    return { start: 420, end: 960 };
  }

  // B SHIFT
  if (
    shift === "B" ||
    shift === "14:00-23:00" ||
    shift === "14:00TO23:00"
  ) {
    return { start: 840, end: 1380 };
  }

  // C SHIFT
  if (
    shift === "C" ||
    shift === "22:00-07:00" ||
    shift === "22:00TO07:00"
  ) {
    return { start: 1320, end: 420 };
  }

  // D SHIFT: 20:00 TO 05:00
  if (
    shift === "D" ||
    shift === "DSHIFT" ||
    shift === "20:00-05:00" ||
    shift === "20:00TO05:00"
  ) {
    return { start: 1200, end: 300 };
  }

  // Other shift timings written directly in Excel
  const match = clean(value).match(
    /^(\d{1,2}:\d{2})\s*-\s*(\d{1,2}:\d{2})$/
  );

  if (!match) return null;

  return {
    start: toMin(match[1]),
    end: toMin(match[2])
  };
}

/* ---------------- STATUS CLASSIFICATION ---------------- */

function classifyStatus(value) {
  const s = clean(value).toUpperCase().replace(/\s+/g, "");

  if (!s) return null;

  // Full day week off
  if (["O/O", "O-O", "WO", "WEEKOFF", "OFF/OFF"].includes(s)) {
    return {
      type: "WO",
      code: "OFF",
      present: 0,
      absent: 0,
      leave: 0,
      regularised: 0
    };
  }

  // Holiday
  if (["H", "H/H", "HOLIDAY"].includes(s)) {
    return {
      type: "HOLIDAY",
      code: "H",
      present: 0,
      absent: 0,
      leave: 0,
      regularised: 0
    };
  }

  // Attendance regularisation
  if (["AR", "AR/AR"].includes(s)) {
    return {
      type: "WORK",
      code: "AR",
      present: 1,
      absent: 0,
      leave: 0,
      regularised: 1
    };
  }

  // Explicit LWP
  if (s === "LWP") {
    return {
      type: "WORK",
      code: "LWP",
      present: 0,
      absent: 1,
      leave: 0,
      regularised: 0
    };
  }

  const parts = s.split("/");
  const weight = 1 / parts.length;

  let present = 0;
  let absent = 0;
  let leave = 0;
  let regularised = 0;
  let leaveCode = "";

  parts.forEach(part => {
    if (part === "P") {
      present += weight;
    } else if (part === "AR") {
      present += weight;
      regularised = 1;
    } else if (part === "A") {
      absent += weight;
    } else if (
      ["SL", "CL", "PL", "PLCF", "CO", "C-OFF"].includes(part)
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
      type: "OTHER",
      code: s,
      present: 0,
      absent: 0,
      leave: 0,
      regularised: 0
    };
  }

  return {
    type: "WORK",
    code: leaveCode || (regularised ? "AR" : (absent ? "A" : "P")),
    present,
    absent,
    leave,
    regularised
  };
}

/* ---------------- IN / OUT PUNCTUALITY ---------------- */

function comparePunches(inValue, outValue, shiftValue) {
  const result = {
    inValid: false,
    outValid: false,
    inPunctual: false,
    outPunctual: false,
    late: false,
    early: false
  };

  const shift = getShiftTimes(shiftValue);
  if (!shift) return result;

  const punchIn = toMin(inValue);
  const punchOut = toMin(outValue);

  const nightShift = shift.end < shift.start;

  // IN calculation
  if (punchIn !== null) {
    let actualIn = punchIn;

    if (nightShift && actualIn < 720) {
      actualIn += 1440;
    }

    result.inValid = true;

    // 5-minute grace:
    // Before shift start = punctual
    // Up to 5 minutes after start = punctual
    result.inPunctual = actualIn <= shift.start + GRACE_MINUTES;

    result.late = !result.inPunctual;
  }

  // OUT calculation
  if (punchOut !== null) {
    let actualOut = punchOut;
    let expectedEnd = shift.end;

    if (nightShift) {
      expectedEnd += 1440;

      if (actualOut < 720) {
        actualOut += 1440;
      }
    }

    result.outValid = true;

    // 5-minute grace:
    // After shift end = punctual
    // Up to 5 minutes before shift end = punctual
    result.outPunctual = actualOut >= expectedEnd - GRACE_MINUTES;

    result.early = !result.outPunctual;
  }

  return result;
}

/* ---------------- LWP / AR / LEAVE DISPLAY ---------------- */

function getAttendanceDisplay(status, shiftCode) {
  if (!status) return shiftCode || "—";

  if (status.type === "WO") return "OFF";
  if (status.type === "HOLIDAY") return "H";

  if (status.code === "LWP") return "LWP";
  if (status.regularised) return "AR";

  if (status.leave > 0) {
    return status.code;
  }

  if (status.absent > 0 && status.present === 0) {
    return "LWP";
  }

  return shiftCode || "P";
}

/* ---------------- EXCEL PARSER ---------------- */

function extractMatrix(matrix, fileName) {
  const headerIndex = matrix.findIndex(row => {
    const text = (row || []).join("|").toLowerCase();

    return text.includes("punch") && text.includes("code");
  });

  if (headerIndex < 0) {
    throw new Error("Punch Type / Emp Code header not found.");
  }

  const headers = matrix[headerIndex].map(v => clean(v));

  const punchCol = headers.findIndex(v => normalize(v) === "punchtype");
  const codeCol = headers.findIndex(v => normalize(v) === "empcode");
  const nameCol = headers.findIndex(v => normalize(v) === "empname");
  const deptCol = headers.findIndex(v =>
    ["department", "dept"].includes(normalize(v))
  );

  if (punchCol < 0 || codeCol < 0 || nameCol < 0) {
    throw new Error("Required employee columns not found.");
  }

  const dateCols = [];

  headers.forEach((header, index) => {
    if (/^\d{1,2}(st|nd|rd|th)?\s+[A-Za-z]{3,}$/i.test(header)) {
      dateCols.push({ index, label: header });
    }
  });

  if (!dateCols.length) {
    throw new Error("Attendance date columns not found.");
  }

  const employees = {};
  let currentCode = "";
  let currentName = "";
  let currentDept = "General";

  for (let r = headerIndex + 1; r < matrix.length; r++) {
    const row = matrix[r] || [];

    const code = clean(row[codeCol]);
    const punch = normalize(row[punchCol]);

    if (code) {
      currentCode = code;

      if (row[nameCol]) currentName = clean(row[nameCol]);
      if (deptCol >= 0 && row[deptCol]) currentDept = clean(row[deptCol]);
    }

    if (!currentCode || !punch) continue;

    if (!employees[currentCode]) {
      employees[currentCode] = {
        code: currentCode,
        name: currentName || currentCode,
        dept: currentDept,
        rows: {}
      };
    }

    if (row[nameCol]) employees[currentCode].name = clean(row[nameCol]);
    if (deptCol >= 0 && row[deptCol]) {
      employees[currentCode].dept = clean(row[deptCol]);
    }

    employees[currentCode].rows[punch] = row;
  }

  const records = [];
  const shifts = new Set();
  const departments = new Set();

  Object.values(employees).forEach(emp => {
    const rows = emp.rows;

    const shiftRow = rows.shifttime || [];
    const inRow = rows.in || [];
    const outRow = rows.out || [];
    const hoursRow = rows.totalhours || [];
    const statusRow = rows.attendancestatus || rows.attandancestatus || [];
    const manualRow =
      rows.manualattendancestatus ||
      rows.manualattandancestatus ||
      [];

    departments.add(emp.dept);

    dateCols.forEach((date, index) => {
      const c = date.index;

      const shiftRaw = clean(shiftRow[c]);
      const inRaw = clean(inRow[c]);
      const outRaw = clean(outRow[c]);

      const rawStatus = clean(statusRow[c]);
      const manualStatus = clean(manualRow[c]);

      let status = classifyStatus(rawStatus);

      if (!status && manualStatus) {
        status = classifyStatus(manualStatus);
      }

      const hasIn = inRaw !== "";
      const hasOut = outRaw !== "";

      // Assigned shift but no punches and no leave:
      // Count as LWP, including blank status or A/A.
      if (
        shiftRaw &&
        !hasIn &&
        !hasOut &&
        (!status ||
          (
            status.absent > 0 &&
            status.leave === 0 &&
            status.regularised === 0
          ))
      ) {
        status = {
          type: "WORK",
          code: "LWP",
          present: 0,
          absent: 1,
          leave: 0,
          regularised: 0
        };
      }

      // If no shift and no status, skip.
      if (!status) return;

      if (status.type === "OTHER" || status.type === "HOLIDAY") return;

      const shiftCode = getShiftCode(shiftRaw || "General");
      shifts.add(shiftCode);

      const punchResult = comparePunches(inRaw, outRaw, shiftRaw);

      let workMinutes = toMin(hoursRow[c]);

      const punchIn = toMin(inRaw);
      const punchOut = toMin(outRaw);
      const shiftTimes = getShiftTimes(shiftRaw);

      if (
        (workMinutes === null || workMinutes <= 0) &&
        punchIn !== null &&
        punchOut !== null
      ) {
        let adjustedOut = punchOut;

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

      // Only present days with actual punch are judged.
      // AR is present but regularised; it is not a normal punch.
      const eligibleForPunchScore =
        status.present > 0 &&
        status.leave === 0 &&
        status.regularised === 0;

      const inJudged = eligibleForPunchScore && punchResult.inValid;
      const outJudged = eligibleForPunchScore && punchResult.outValid;

      records.push({
        code: emp.code,
        name: emp.name,
        dept: emp.dept,

        dateLabel: date.label,
        dateIndex: index,

        shift: shiftCode,
        shiftRaw: shiftRaw,

        type: status.type,
        statusCode: status.code,

        present: status.present,
        absent: status.absent,
        leave: status.leave,
        regularised: status.regularised || 0,

        inRaw: inRaw,
        outRaw: outRaw,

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

  rawRecords = records;
  uploadedDateLabels = dateCols.map(d => d.label);
  uploadedEmployeeCount = Object.keys(employees).length;
  uploadedFileName = fileName;

  if (!rawRecords.length) {
    throw new Error("No valid attendance records found.");
  }

  fillSelect("filterShift", [...shifts], "All Shifts");
  fillSelect("filterDept", [...departments], "All Departments");

  saveReport();

  setText(
    "statusBadge",
    "Loaded: " + fileName + " | " + uploadedEmployeeCount + " Employees"
  );

  applyFilters();
}

/* ---------------- FILTERS ---------------- */

function fillSelect(id, values, label) {
  const select = $(id);
  if (!select) return;

  const previous = select.value;

  select.innerHTML = "";

  const option = document.createElement("option");
  option.value = "ALL";
  option.textContent = label;
  select.appendChild(option);

  values.sort().forEach(value => {
    const op = document.createElement("option");
    op.value = value;
    op.textContent = value;
    select.appendChild(op);
  });

  if ([...select.options].some(o => o.value === previous)) {
    select.value = previous;
  }
}

function applyFilters() {
  const shift = $("filterShift") ? $("filterShift").value : "ALL";
  const dept = $("filterDept") ? $("filterDept").value : "ALL";
  const person = $("filterPerson")
    ? $("filterPerson").value.toLowerCase().trim()
    : "";
  const watch = $("filterWatch") ? $("filterWatch").value : "ALL";

  const filtered = rawRecords.filter(r =>
    (shift === "ALL" || r.shift === shift) &&
    (dept === "ALL" || r.dept === dept) &&
    (
      !person ||
      r.name.toLowerCase().includes(person) ||
      r.code.toLowerCase().includes(person)
    )
  );

  renderDash(filtered, watch);
}

/* ---------------- STORAGE ---------------- */

function saveReport() {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify({
      records: rawRecords,
      dateLabels: uploadedDateLabels,
      employeeCount: uploadedEmployeeCount,
      fileName: uploadedFileName
    }));
  } catch (error) {
    console.warn("Could not save report:", error);
  }
}

function restoreReport() {
  try {
    const saved = localStorage.getItem(STORAGE_KEY);
    if (!saved) return;

    const data = JSON.parse(saved);

    if (!data || !Array.isArray(data.records) || !data.records.length) {
      return;
    }

    rawRecords = data.records;
    uploadedDateLabels = data.dateLabels || [];
    uploadedEmployeeCount = data.employeeCount || 0;
    uploadedFileName = data.fileName || "Saved report";

    fillSelect(
      "filterShift",
      unique(rawRecords.map(r => r.shift)),
      "All Shifts"
    );

    fillSelect(
      "filterDept",
      unique(rawRecords.map(r => r.dept)),
      "All Departments"
    );

    setText("statusBadge", "Restored saved report: " + uploadedFileName);

    applyFilters();

  } catch (error) {
    console.warn("Saved report restore failed:", error);
  }
}

/* ---------------- TABLE HELPERS ---------------- */

function cell(value, bold) {
  const td = document.createElement("td");
  td.textContent = safeText(value);

  if (bold) {
    const strong = document.createElement("b");
    strong.textContent = safeText(value);
    td.textContent = "";
    td.appendChild(strong);
  }

  return td;
}

function addRow(body, cells) {
  const tr = document.createElement("tr");
  cells.forEach(c => tr.appendChild(c));
  body.appendChild(tr);
}

function barCell(value, color) {
  const td = document.createElement("td");
  const p = Math.max(0, Math.min(100, value));

  td.innerHTML =
    '<div class="bar-cell">' +
      '<div class="bar-bg"><div class="bar-fill" style="width:' +
      p + '%;background:' + color + '"></div></div>' +
      '<b>' + p.toFixed(1) + '%</b>' +
    '</div>';

  return td;
}

/* ---------------- MAIN DASHBOARD ---------------- */

function renderDash(records, watchMode) {
  const totals = {
    roster: 0,
    present: 0,
    absent: 0,
    leave: 0,
    weekoff: 0,

    judgedIn: 0,
    judgedOut: 0,
    punctualIn: 0,
    punctualOut: 0,

    late: 0,
    early: 0,

    lwp: 0,
    ar: 0,

    minutes: 0,
    hourDays: 0
  };

  const employees = {};
  const shifts = {};
  const days = {};

  records.forEach(r => {
    if (!employees[r.code]) {
      employees[r.code] = {
        code: r.code,
        name: r.name,
        dept: r.dept,

        shifts: {},
        roster: 0,
        present: 0,
        absent: 0,
        leave: 0,
        weekoff: 0,

        judgedIn: 0,
        judgedOut: 0,
        punctualIn: 0,
        punctualOut: 0,

        late: 0,
        early: 0,

        lwp: 0,
        ar: 0,

        minutes: 0,
        hourDays: 0,

        sl: 0,
        cl: 0,
        pl: 0
      };
    }

    const e = employees[r.code];

    if (r.type === "WO") {
      totals.weekoff++;
      e.weekoff++;
      return;
    }

    e.shifts[r.shift] = true;

    if (!shifts[r.shift]) {
      shifts[r.shift] = {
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

    if (!days[r.dateIndex]) {
      days[r.dateIndex] = {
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

    const s = shifts[r.shift];
    const d = days[r.dateIndex];

    [totals, e, s, d].forEach(obj => {
      obj.roster++;
      obj.present += r.present;
      obj.absent += r.absent;
      obj.leave += r.leave;
    });

    if (r.statusCode === "LWP") {
      totals.lwp += r.absent;
      e.lwp += r.absent;
    }

    if (r.regularised) {
      totals.ar++;
      e.ar++;
    }

    if (r.leave > 0) {
      if (r.statusCode === "SL") e.sl += r.leave;
      if (r.statusCode === "CL") e.cl += r.leave;
      if (["PL", "PLCF"].includes(r.statusCode)) e.pl += r.leave;
    }

    // IN punctuality count
    if (r.inJudged) {
      [totals, e, s, d].forEach(obj => {
        obj.judgedIn++;

        if (r.inPunctual) {
          obj.punctualIn++;
        }

        if (r.late) {
          obj.late++;
        }
      });
    }

    // OUT punctuality count
    if (r.outJudged) {
      [totals, e, s, d].forEach(obj => {
        obj.judgedOut++;

        if (r.outPunctual) {
          obj.punctualOut++;
        }

        if (r.early) {
          obj.early++;
        }
      });
    }

    if (r.workMinutes > 0 && r.present > 0) {
      [totals, e, s, d].forEach(obj => {
        obj.minutes += r.workMinutes;
        obj.hourDays++;
      });
    }
  });

  const emp = Object.values(employees);

  const judgedPunches = totals.judgedIn + totals.judgedOut;
  const punctualPunches = totals.punctualIn + totals.punctualOut;

  // KPIs
  setText(
    "kpiAtt",
    percent(totals.present, totals.roster).toFixed(1) + "%"
  );

  setText(
    "kpiPunc",
    percent(punctualPunches, judgedPunches).toFixed(1) + "%"
  );

  setText(
    "kpiLate",
    percent(totals.late, totals.judgedIn).toFixed(1) + "%"
  );

  setText(
    "kpiEarly",
    percent(totals.early, totals.judgedOut).toFixed(1) + "%"
  );

  setText(
    "kpiAbs",
    percent(totals.absent, totals.roster).toFixed(1) + "%"
  );

  setText(
    "kpiLeave",
    percent(totals.leave, totals.roster).toFixed(1) + "%"
  );

  setText("kpiLwp", totals.lwp.toFixed(1));
  setText("kpiAR", totals.ar.toFixed(0));

  const avgPaid = emp.length
    ? emp.reduce((sum, e) =>
        sum + e.present + e.leave + e.weekoff, 0) / emp.length
    : 0;

  setText("kpiPaid", avgPaid.toFixed(1));

  setText(
    "kpiHours",
    fmtHours(totals.hourDays ? totals.minutes / totals.hourDays : 0)
  );

  setText(
    "subAtt",
    totals.present.toFixed(1) + " present days / " +
    totals.roster + " rostered days"
  );

  setText(
    "subPunc",
    punctualPunches + " punctual IN/OUT punches / " +
    judgedPunches + " judged punches"
  );

  setText(
    "subLate",
    totals.late + " late IN punches / " +
    totals.judgedIn + " judged IN punches"
  );

  setText(
    "subEarly",
    totals.early + " early OUT punches / " +
    totals.judgedOut + " judged OUT punches"
  );

  setText(
    "subAbs",
    totals.absent.toFixed(1) + " absent days / " +
    totals.roster + " rostered days"
  );

  setText(
    "subLeave",
    totals.leave.toFixed(1) + " leave days (SL / CL / PL / C-OFF)"
  );

  setText("subLwp", totals.lwp.toFixed(1) + " Loss of Pay days");
  setText("subAR", totals.ar + " attendance regularisation days");

  setText(
    "subSummary",
    emp.length + " employees • " +
    uploadedDateLabels.length + " dates • " +
    totals.roster + " rostered employee-days loaded"
  );

  renderShiftTable(shifts);
  renderTeamTable(emp, watchMode, records);
  renderLwpMatrix(emp, records);
  renderCharts(days);
}

/* ---------------- SHIFT SUMMARY ---------------- */

function renderShiftTable(shifts) {
  const body = $("shiftBody");
  if (!body) return;

  body.innerHTML = "";

  Object.keys(shifts).sort().forEach(key => {
    const s = shifts[key];

    const judged = s.judgedIn + s.judgedOut;
    const punctual = s.punctualIn + s.punctualOut;

    addRow(body, [
      cell(key, true),
      cell(s.roster),
      barCell(percent(s.present, s.roster), "#16a34a"),
      barCell(percent(punctual, judged), "#2563eb"),
      cell(s.late),
      cell(s.early),
      cell(s.absent.toFixed(1)),
      cell(s.leave.toFixed(1)),
      cell(fmtHours(s.hourDays ? s.minutes / s.hourDays : 0))
    ]);
  });

  if (!Object.keys(shifts).length) {
    body.innerHTML = '<tr><td colspan="9">No matching records</td></tr>';
  }
}

/* ---------------- EMPLOYEE ATTENDANCE REGISTER ---------------- */

function renderTeamTable(employees, watchMode, records) {
  const body = $("teamBody");
  const head = $("teamHead");

  if (!body || !head) return;

  body.innerHTML = "";
  head.innerHTML = "";

  const header = document.createElement("tr");

  ["Employee Code", "Employee Name", "Department"]
    .concat(uploadedDateLabels)
    .concat(["Remarks (Late / Early / Avg Hrs)"])
    .forEach(label => {
      const th = document.createElement("th");
      th.textContent = label;
      header.appendChild(th);
    });

  head.appendChild(header);

  let list = employees.map(e => {
    const judged = e.judgedIn + e.judgedOut;
    const punctual = e.punctualIn + e.punctualOut;

    e.attPct = percent(e.present, e.roster);
    e.puncPct = percent(punctual, judged);

    return e;
  });

  if (watchMode === "WATCH") {
    list = list.filter(e => e.puncPct < 50 || e.attPct < 80);
  }

  list.sort((a, b) => a.name.localeCompare(b.name));

  setText("watchCountText", list.length + " employees shown");

  list.forEach(e => {
    const own = records.filter(r => r.code === e.code);

    const lateDays = own.filter(r => r.late).length;
    const earlyDays = own.filter(r => r.early).length;

    const avgHours = e.hourDays
      ? fmtHours(e.minutes / e.hourDays)
      : "0:00";

    const tr = document.createElement("tr");

    tr.appendChild(cell(e.code, true));
    tr.appendChild(cell(e.name));
    tr.appendChild(cell(e.dept));

    uploadedDateLabels.forEach((label, index) => {
      const record = own.find(r => r.dateIndex === index);

      let value = "—";

      if (record) {
        value = getAttendanceDisplay(record, record.shift);
      }

      const td = cell(value);
      td.className = "day-cell";

      if (value === "OFF" || value === "H") {
        td.classList.add("off");
      }

      if (["SL", "CL", "PL", "PLCF", "C-OFF"].includes(value)) {
        td.classList.add("leave");
      }

      if (value === "LWP" || value === "A") {
        td.classList.add("absent");
      }

      if (value === "AR") {
        td.classList.add("regularised");
      }

      tr.appendChild(td);
    });

    tr.appendChild(cell(
      "Late: " + lateDays +
      " | Early: " + earlyDays +
      " | Avg: " + avgHours
    ));

    body.appendChild(tr);
  });

  if (!list.length) {
    body.innerHTML =
      '<tr><td colspan="' + (uploadedDateLabels.length + 4) +
      '">No employees match this view.</td></tr>';
  }
}

/* ---------------- LWP + AR MATRIX ---------------- */

function renderLwpMatrix(employees, records) {
  const body = $("lwpBody");
  if (!body) return;

  body.innerHTML = "";

  const map = {};

  employees.forEach(e => {
    map[e.code] = {
      code: e.code,
      name: e.name,
      dept: e.dept,
      lwp: 0,
      ar: 0
    };
  });

  records.forEach(r => {
    if (!map[r.code]) return;

    if (r.statusCode === "LWP") {
      map[r.code].lwp += Number(r.absent || 0);
    }

    if (r.regularised) {
      map[r.code].ar++;
    }
  });

  const list = Object.values(map).sort((a, b) =>
    b.lwp - a.lwp ||
    b.ar - a.ar ||
    a.name.localeCompare(b.name)
  );

  list.forEach(e => {
    addRow(body, [
      cell(e.code, true),
      cell(e.name),
      cell(e.dept),
      cell(e.lwp.toFixed(1), true),
      cell(e.ar.toFixed(0), true)
    ]);
  });

  if (!list.length) {
    body.innerHTML = '<tr><td colspan="5">No records found</td></tr>';
  }
}

/* ---------------- CHARTS ---------------- */

function renderCharts(days) {
  if (typeof Chart === "undefined") return;

  const ordered = Object.keys(days)
    .map(Number)
    .sort((a, b) => a - b)
    .map(key => days[key]);

  const labels = ordered.map(d => d.label);

  const punctualPercent = d => {
    const judged = d.judgedIn + d.judgedOut;
    const punctual = d.punctualIn + d.punctualOut;
    return percent(punctual, judged);
  };

  makeChart("trendChart", "line", labels, [
    {
      label: "Attendance %",
      data: ordered.map(d => percent(d.present, d.roster)),
      borderColor: "#16a34a",
      tension: 0.25
    },
    {
      label: "Absence %",
      data: ordered.map(d => percent(d.absent, d.roster)),
      borderColor: "#dc2626",
      tension: 0.25
    },
    {
      label: "Punctuality %",
      data: ordered.map(punctualPercent),
      borderColor: "#2563eb",
      tension: 0.25
    }
  ], {
    scales: {
      y: {
        beginAtZero: true,
        max: 100
      }
    }
  });

  makeChart("hoursChart", "bar", labels, [
    {
      label: "Average hours per present day",
      data: ordered.map(d =>
        d.hourDays ? d.minutes / d.hourDays / 60 : 0
      ),
      backgroundColor: "#2563eb"
    }
  ]);

  makeChart("punchDistChart", "bar", labels, [
    {
      label: "Late IN punches",
      data: ordered.map(d => d.late),
      backgroundColor: "#d97706"
    },
    {
      label: "Early OUT punches",
      data: ordered.map(d => d.early),
      backgroundColor: "#dc2626"
    }
  ]);

  makeChart("weekdayChart", "line", labels, [
    {
      label: "Leave days",
      data: ordered.map(d => d.leave),
      borderColor: "#7c3aed",
      tension: 0.25
    },
    {
      label: "Absent days",
      data: ordered.map(d => d.absent),
      borderColor: "#dc2626",
      tension: 0.25
    }
  ]);
}

function makeChart(id, type, labels, datasets, extra) {
  const canvas = $(id);
  if (!canvas) return;

  if (chartInstances[id]) {
    chartInstances[id].destroy();
  }

  chartInstances[id] = new Chart(canvas.getContext("2d"), {
    type: type,
    data: {
      labels: labels,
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
        y: { beginAtZero: true }
      }
    }, extra || {})
  });
}
