
"use strict";

let rawRecords = [];
let employeeList = [];
let dateColumns = [];
let chartInstances = {};

const $ = id => document.getElementById(id);

$("statusBadge").textContent = "Ready: Upload Excel Report";

// ------------------------------------
// BASIC HELPERS
// ------------------------------------

function norm(v) {
  return String(v ?? "").trim().toLowerCase()
    .replace(/[\s_-]+/g, "");
}

function toMin(v) {
  if (v === "" || v == null) return null;

  if (typeof v === "number") {
    return Math.round(v * 1440);
  }

  const m = String(v).trim().match(/^(\d{1,2}):(\d{2})/);

  return m ? Number(m[1]) * 60 + Number(m[2]) : null;
}

function fmtHours(m) {
  if (!m || m <= 0) return "0:00";

  return Math.floor(m / 60) + ":" +
    String(Math.round(m % 60)).padStart(2, "0");
}

function percent(a, b) {
  return b ? a / b * 100 : 0;
}

function setText(id, value) {
  if ($(id)) $(id).textContent = value;
}

// ------------------------------------
// SHIFT MAPPING
// ------------------------------------

function getShiftCode(value) {
  const s = String(value || "").trim();

  const start = toMin(s.split("-")[0]);

  if (start === 420) return "A";
  if (start === 840) return "B";
  if (start === 1320) return "C";
  if (start === 480) return "G";

  return s && s !== "General" ? s : "-";
}

// ------------------------------------
// ATTENDANCE STATUS
// ------------------------------------

function classifyStatus(value) {
  const s = String(value ?? "")
    .trim().toUpperCase().replace(/\s+/g, "");

  if (!s) {
    return {
      type: "EMPTY", code: "", present: 0,
      absent: 0, leave: 0
    };
  }

  if (["O/O", "WO", "WEEKOFF", "OFF/OFF"].includes(s)) {
    return {
      type: "WO", code: "OFF",
      present: 0, absent: 0, leave: 0
    };
  }

  if (["C-OFF", "C/OFF", "CO", "COMPOFF"].includes(s)) {
    return {
      type: "CO", code: "C-OFF",
      present: 0, absent: 0, leave: 1
    };
  }

  if (s.includes("SL")) {
    return {
      type: "LEAVE", code: "SL",
      present: 0, absent: 0, leave: 1
    };
  }

  if (s.includes("CL")) {
    return {
      type: "LEAVE", code: "CL",
      present: 0, absent: 0, leave: 1
    };
  }

  if (s.includes("PL")) {
    return {
      type: "LEAVE", code: "PL",
      present: 0, absent: 0, leave: 1
    };
  }

  if (s === "P/P" || s === "P") {
    return {
      type: "PRESENT", code: "",
      present: 1, absent: 0, leave: 0
    };
  }

  if (s === "P/A" || s === "A/P") {
    return {
      type: "HALF", code: "HALF",
      present: 0.5, absent: 0.5, leave: 0
    };
  }

  if (s === "A/A" || s === "A" || s === "AR") {
    return {
      type: "ABSENT", code: "ABS",
      present: 0, absent: 1, leave: 0
    };
  }

  return {
    type: "OTHER", code: s,
    present: 0, absent: 0, leave: 0
  };
}

// ------------------------------------
// DYNAMIC WEEK OFF KPI
// ------------------------------------

function addWeekOffKPI() {
  if ($("kpiWeekoff")) return;

  const abs = $("kpiAbs");
  if (!abs) return;

  const card = document.createElement("div");
  card.className = "kpi-card";

  card.innerHTML = `
    <div class="kpi-title">Week Off Days</div>
    <div class="kpi-val" id="kpiWeekoff">0</div>
    <div class="kpi-sub" id="subWeekoff">
      Total employee weekly off days
    </div>
  `;

  abs.closest(".kpi-card").after(card);
}

addWeekOffKPI();

// ------------------------------------
// DYNAMIC ATTENDANCE TABLES
// ------------------------------------

function createAttendanceTables() {
  const body = $("teamBody");
  if (!body) return;

  const panel = body.closest(".panel");
  if (!panel) return;

  const heading = panel.querySelector("h3");
  if (heading) heading.textContent = "Monthly Attendance Register";

  const sub = panel.querySelector("#watchCountText");
  if (sub) sub.textContent =
    "Daily shift, leave and employee working hours";

  const table = body.closest("table");

  table.innerHTML = `
    <thead id="attendanceHead"></thead>
    <tbody id="teamBody">
      <tr><td>Upload Excel report to view attendance.</td></tr>
    </tbody>
  `;

  let weekPanel = $("weekOffPanel");

  if (!weekPanel) {
    weekPanel = document.createElement("div");
    weekPanel.className = "panel";
    weekPanel.id = "weekOffPanel";

    weekPanel.innerHTML = `
      <div class="panel-hdr">
        <div>
          <h3>Week Off Matrix</h3>
          <span id="weekOffCount">
            Employee-wise weekly off dates
          </span>
        </div>
      </div>

      <div style="overflow-x:auto">
        <table>
          <thead id="weekHead"></thead>
          <tbody id="weekBody">
            <tr><td>Upload Excel report.</td></tr>
          </tbody>
        </table>
      </div>
    `;

    panel.after(weekPanel);
  }
}

createAttendanceTables();

// ------------------------------------
// UPLOAD EXCEL
// ------------------------------------

$("excelInput").addEventListener("change", function(e) {
  const file = e.target.files[0];
  if (!file) return;

  if (typeof XLSX === "undefined") {
    setText("statusBadge", "Excel library missing");
    return;
  }

  setText("statusBadge", "Reading: " + file.name);

  const reader = new FileReader();

  reader.onload = function(ev) {
    try {
      const wb = XLSX.read(
        new Uint8Array(ev.target.result),
        { type: "array" }
      );

      const matrix = XLSX.utils.sheet_to_json(
        wb.Sheets[wb.SheetNames[0]],
        { header: 1, defval: "" }
      );

      extractMatrix(matrix, file.name);

    } catch (err) {
      console.error(err);
      setText("statusBadge", "Upload Error: " + err.message);
    }
  };

  reader.readAsArrayBuffer(file);
});

// ------------------------------------
// READ EXCEL DATA
// ------------------------------------

function extractMatrix(matrix, fileName) {

  const hi = matrix.findIndex(row => {
    const s = row.join("|").toLowerCase();
    return s.includes("punch") && s.includes("code");
  });

  if (hi < 0) {
    throw Error("Punch Type / Emp Code header not found.");
  }

  const headers = matrix[hi].map(v => String(v ?? "").trim());

  const pc = headers.findIndex(v => norm(v).includes("punch"));
  const cc = headers.findIndex(v => norm(v).includes("empcode"));
  const nc = headers.findIndex(v => norm(v).includes("empname"));
  const dc = headers.findIndex(v => norm(v).includes("department"));

  if (pc < 0 || cc < 0 || nc < 0) {
    throw Error("Required employee columns missing.");
  }

  dateColumns = [];

  headers.forEach((h, i) => {
    if (/^\d{1,2}(st|nd|rd|th)?\s+[A-Za-z]{3,}$/i.test(h)) {
      dateColumns.push({
        index: i,
        label: h
      });
    }
  });

  if (!dateColumns.length) {
    throw Error("Date columns not found.");
  }

  const employees = {};

  let currentCode = "";
  let currentName = "";
  let currentDept = "General";

  for (let r = hi + 1; r < matrix.length; r++) {

    const row = matrix[r] || [];
    const code = String(row[cc] ?? "").trim();
    const punch = norm(row[pc]);

    if (code) {
      currentCode = code;

      if (row[nc]) currentName = String(row[nc]).trim();

      if (dc >= 0 && row[dc]) {
        currentDept = String(row[dc]).trim();
      }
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

    employees[currentCode].rows[punch] = row;
  }

  employeeList = Object.values(employees);
  rawRecords = [];

  const shifts = new Set();
  const departments = new Set();

  employeeList.forEach(emp => {

    const rows = emp.rows;

    const shiftRow = rows.shifttime || [];
    const inRow = rows.in || [];
    const outRow = rows.out || [];
    const hoursRow = rows.totalhours || [];
    const statusRow = rows.attendancestatus || [];
    const manualRow = rows.manualattendancestatus || [];

    departments.add(emp.dept);

    dateColumns.forEach((date, index) => {

      const c = date.index;

      const statusValue =
        manualRow[c] || statusRow[c] || "";

      const status = classifyStatus(statusValue);

      const shiftTime = String(shiftRow[c] || "").trim();

      const shiftCode = getShiftCode(shiftTime);

      if (shiftCode !== "-") shifts.add(shiftCode);

      const startEnd = shiftTime.split("-");

      const start = startEnd.length === 2
        ? toMin(startEnd[0]) : null;

      const end = startEnd.length === 2
        ? toMin(startEnd[1]) : null;

      const night = start !== null && end !== null && end < start;

      const punchIn = toMin(inRow[c]);
      const punchOut = toMin(outRow[c]);

      let workMinutes = toMin(hoursRow[c]);

      if (
        (workMinutes === null || workMinutes <= 0) &&
        punchIn !== null && punchOut !== null
      ) {
        const adjustedOut =
          night && punchOut < punchIn
            ? punchOut + 1440 : punchOut;

        if (adjustedOut > punchIn) {
          workMinutes = adjustedOut - punchIn;
        }
      }

      if (workMinutes === null || workMinutes < 0) {
        workMinutes = 0;
      }

      let late = false;
      let early = false;
      let judged = false;
      let difference = null;

      if (
        status.present > 0 &&
        start !== null &&
        punchIn !== null
      ) {
        const adjustedIn =
          night && punchIn < 720
            ? punchIn + 1440 : punchIn;

        difference = adjustedIn - start;
        judged = true;
        late = difference > 10;
      }

      if (
        status.present > 0 &&
        end !== null &&
        punchOut !== null
      ) {
        const shiftEnd = night ? end + 1440 : end;

        const actualOut =
          night && punchOut < 720
            ? punchOut + 1440 : punchOut;

        early = actualOut < shiftEnd;
      }

      rawRecords.push({
        code: emp.code,
        name: emp.name,
        dept: emp.dept,
        dateIndex: index,
        dateLabel: date.label,
        shift: shiftCode,
        shiftTime,
        status,
        late,
        early,
        judged,
        difference,
        workMinutes
      });
    });
  });

  fillSelect("filterShift", [...shifts], "All Shifts");
  fillSelect("filterDept", [...departments], "All Departments");

  setText(
    "statusBadge",
    "Loaded: " + fileName + " | " + employeeList.length + " Employees"
  );

  setText(
    "subSummary",
    employeeList.length + " employees • " +
    dateColumns.length + " dates • " +
    rawRecords.length + " attendance records loaded"
  );

  applyFilters();
}

// ------------------------------------
// FILTERS
// ------------------------------------

function fillSelect(id, values, label) {
  const select = $(id);
  if (!select) return;

  select.innerHTML = "";

  const op = document.createElement("option");
  op.value = "ALL";
  op.textContent = label;
  select.appendChild(op);

  values.sort().forEach(v => {
    const option = document.createElement("option");
    option.value = v;
    option.textContent = v;
    select.appendChild(option);
  });
}

["filterShift", "filterDept", "filterWatch"].forEach(id => {
  $(id).addEventListener("change", applyFilters);
});

$("filterPerson").addEventListener("input", applyFilters);

function applyFilters() {

  const shift = $("filterShift").value;
  const dept = $("filterDept").value;
  const person = $("filterPerson").value.toLowerCase().trim();
  const watch = $("filterWatch").value;

  const filtered = rawRecords.filter(r => {

    if (shift !== "ALL" && r.shift !== shift) return false;
    if (dept !== "ALL" && r.dept !== dept) return false;

    if (
      person &&
      !r.name.toLowerCase().includes(person) &&
      !r.code.toLowerCase().includes(person)
    ) return false;

    return true;
  });

  renderDash(filtered, watch);
}

// ------------------------------------
// TABLE HELPERS
// ------------------------------------

function makeCell(value, color, bold) {
  const td = document.createElement("td");
  td.textContent = value;

  if (color) td.style.color = color;
  if (bold) td.style.fontWeight = "700";

  return td;
}

function makeStatusCell(code) {

  const td = document.createElement("td");

  td.style.textAlign = "center";
  td.style.fontWeight = "700";

  const colors = {
    A: ["#dcfce7", "#166534"],
    B: ["#dbeafe", "#1d4ed8"],
    C: ["#ede9fe", "#6d28d9"],
    G: ["#e0f2fe", "#0369a1"],
    OFF: ["#fef3c7", "#92400e"],
    SL: ["#fee2e2", "#991b1b"],
    CL: ["#ffedd5", "#9a3412"],
    PL: ["#dbeafe", "#1e40af"],
    "C-OFF": ["#f3e8ff", "#7e22ce"],
    ABS: ["#fee2e2", "#991b1b"],
    HALF: ["#fef3c7", "#92400e"]
  };

  if (code && colors[code]) {
    td.textContent = code;
    td.style.background = colors[code][0];
    td.style.color = colors[code][1];
    td.style.borderRadius = "4px";
  } else {
    td.textContent = code || "-";
  }

  return td;
}

function addRow(body, cells) {
  const tr = document.createElement("tr");
  cells.forEach(c => tr.appendChild(c));
  body.appendChild(tr);
}

// ------------------------------------
// BUILD EMPLOYEE SUMMARY
// ------------------------------------

function getSummary(records) {

  const map = {};

  records.forEach(r => {

    if (!map[r.code]) {
      map[r.code] = {
        code: r.code,
        name: r.name,
        dept: r.dept,
        records: {},
        roster: 0,
        present: 0,
        absent: 0,
        leave: 0,
        weekoff: 0,
        late: 0,
        early: 0,
        judged: 0,
        minutes: 0,
        hourDays: 0
      };
    }

    const e = map[r.code];
    e.records[r.dateIndex] = r;

    const s = r.status;

    if (s.type === "EMPTY" || s.type === "OTHER") return;

    if (s.type === "WO") {
      e.weekoff++;
      return;
    }

    e.roster++;
    e.present += s.present;
    e.absent += s.absent;
    e.leave += s.leave;

    if (r.judged) {
      e.judged++;

      if (r.late) e.late++;
      if (r.early) e.early++;
    }

    if (s.present > 0 && r.workMinutes > 0) {
      e.minutes += r.workMinutes;
      e.hourDays++;
    }
  });

  return Object.values(map);
}

// ------------------------------------
// DISPLAY STATUS FOR ATTENDANCE SHEET
// ------------------------------------

function getDisplayStatus(r) {

  if (!r) return "";

  if (r.status.type === "WO") return "OFF";

  if (r.status.type === "LEAVE" ||
      r.status.type === "CO") {
    return r.status.code;
  }

  if (r.status.type === "ABSENT") return "ABS";

  if (r.status.type === "HALF") return "HALF";

  if (r.status.type === "PRESENT") return r.shift;

  return r.status.code || "";
}

// ------------------------------------
// MONTHLY ATTENDANCE REGISTER
// ------------------------------------

function renderAttendanceRegister(employees) {

  const head = $("attendanceHead");
  const body = $("teamBody");

  head.innerHTML = "";
  body.innerHTML = "";

  const hr = document.createElement("tr");

  [
    "Emp Code",
    "Employee Name",
    "Department"
  ].forEach(v => hr.appendChild(makeCell(v, null, true)));

  dateColumns.forEach(d => {
    hr.appendChild(makeCell(d.label, null, true));
  });

  hr.appendChild(makeCell("Late Days", null, true));
  hr.appendChild(makeCell("Early Exit Days", null, true));
  hr.appendChild(makeCell("Avg Working Hours", null, true));

  head.appendChild(hr);

  employees.sort((a, b) => a.name.localeCompare(b.name));

  employees.forEach(e => {

    const cells = [
      makeCell(e.code),
      makeCell(e.name),
      makeCell(e.dept)
    ];

    dateColumns.forEach((d, i) => {
      const r = e.records[i];
      const code = getDisplayStatus(r);
      cells.push(makeStatusCell(code));
    });

    cells.push(makeCell(e.late, "#b45309", true));
    cells.push(makeCell(e.early, "#dc2626", true));

    const average = e.hourDays
      ? e.minutes / e.hourDays : 0;

    cells.push(makeCell(fmtHours(average), "#166534", true));

    addRow(body, cells);
  });

  setText("watchCountText", employees.length + " employees shown");
}

// ------------------------------------
// SEPARATE WEEK OFF MATRIX
// ------------------------------------

function renderWeekOffMatrix(employees) {

  const head = $("weekHead");
  const body = $("weekBody");

  head.innerHTML = "";
  body.innerHTML = "";

  const hr = document.createElement("tr");

  [
    "Emp Code",
    "Employee Name",
    "Department"
  ].forEach(v => hr.appendChild(makeCell(v, null, true)));

  dateColumns.forEach(d => {
    hr.appendChild(makeCell(d.label, null, true));
  });

  hr.appendChild(makeCell("Total OFF", null, true));

  head.appendChild(hr);

  let totalOff = 0;

  employees.forEach(e => {

    const cells = [
      makeCell(e.code),
      makeCell(e.name),
      makeCell(e.dept)
    ];

    let count = 0;

    dateColumns.forEach((d, i) => {

      const r = e.records[i];

      if (r && r.status.type === "WO") {
        cells.push(makeStatusCell("OFF"));
        count++;
      } else {
        cells.push(makeCell("-"));
      }
    });

    totalOff += count;

    cells.push(makeCell(count, "#92400e", true));

    addRow(body, cells);
  });

  setText(
    "weekOffCount",
    employees.length + " employees • " +
    totalOff + " total weekly off employee-days"
  );
}

// ------------------------------------
// MAIN DASHBOARD
// ------------------------------------

function renderDash(records, watchMode) {

  const employees = getSummary(records);

  const totals = {
    roster: 0,
    present: 0,
    absent: 0,
    leave: 0,
    weekoff: 0,
    judged: 0,
    late: 0,
    early: 0,
    minutes: 0,
    hourDays: 0,
    onTime: 0
  };

  const shifts = {};
  const days = {};
  const buckets = [0, 0, 0, 0, 0, 0];

  records.forEach(r => {

    const s = r.status;

    if (s.type === "WO") {
      totals.weekoff++;
      return;
    }

    if (s.type === "EMPTY" || s.type === "OTHER") return;

    totals.roster++;
    totals.present += s.present;
    totals.absent += s.absent;
    totals.leave += s.leave;

    if (!shifts[r.shift]) {
      shifts[r.shift] = {
        roster: 0,
        present: 0,
        absent: 0,
        leave: 0,
        late: 0,
        early: 0,
        minutes: 0,
        hourDays: 0,
        judged: 0
      };
    }

    const sh = shifts[r.shift];

    sh.roster++;
    sh.present += s.present;
    sh.absent += s.absent;
    sh.leave += s.leave;

    if (!days[r.dateIndex]) {
      days[r.dateIndex] = {
        label: r.dateLabel,
        roster: 0,
        present: 0,
        absent: 0,
        leave: 0,
        late: 0,
        judged: 0,
        minutes: 0,
        hourDays: 0
      };
    }

    const d = days[r.dateIndex];

    d.roster++;
    d.present += s.present;
    d.absent += s.absent;
    d.leave += s.leave;

    if (r.judged) {
      totals.judged++;
      sh.judged++;
      d.judged++;

      if (r.late) {
        totals.late++;
        sh.late++;
        d.late++;
      }

      if (r.early) {
        totals.early++;
        sh.early++;
      }

      if (r.difference !== null) {
        const x = r.difference;

        if (x < -15) buckets[0]++;
        else if (x <= 0) buckets[1]++;
        else if (x <= 15) buckets[2]++;
        else if (x <= 30) buckets[3]++;
        else if (x <= 60) buckets[4]++;
        else buckets[5]++;
      }

      if (!r.late && !r.early) totals.onTime++;

      if (s.present > 0 && r.workMinutes > 0) {
        totals.minutes += r.workMinutes;
        totals.hourDays++;

        sh.minutes += r.workMinutes;
        sh.hourDays++;

        d.minutes += r.workMinutes;
        d.hourDays++;
      }
    }
  });

  // KPI
  setText("kpiAtt",
    percent(totals.present, totals.roster).toFixed(1) + "%");

  setText("kpiPunc",
    percent(totals.onTime, totals.judged).toFixed(1) + "%");

  setText("kpiLate",
    percent(totals.late, totals.judged).toFixed(1) + "%");

  setText("kpiEarly",
    percent(totals.early, totals.judged).toFixed(1) + "%");

  setText("kpiAbs",
    percent(totals.absent, totals.roster).toFixed(1) + "%");

  setText("kpiLeave",
    percent(totals.leave, totals.roster).toFixed(1) + "%");

  setText("kpiWeekoff", totals.weekoff);

  setText("subWeekoff",
    "Total weekly off employee-days");

  setText("kpiPaid",
    employees.length
      ? (employees.reduce((a, e) =>
          a + e.present + e.leave + e.weekoff, 0) /
          employees.length).toFixed(1)
      : "0.0");

  setText("kpiHours",
    fmtHours(totals.hourDays
      ? totals.minutes / totals.hourDays : 0));

  setText("subAtt",
    totals.present.toFixed(1) + " present / " +
    totals.roster + " rostered days");

  setText("subPunc",
    totals.onTime + " on-time / " +
    totals.judged + " judged punch-ins");

  setText("subLate",
    totals.late + " late days / " +
    totals.judged + " judged punch-ins");

  setText("subEarly", totals.early + " early exits");
  setText("subAbs", totals.absent.toFixed(1) + " absent days");
  setText("subLeave", totals.leave.toFixed(1) + " leave days");

  // Status view
  let displayEmployees = employees;

  if (watchMode === "WATCH") {
    displayEmployees = employees.filter(e =>
      percent(e.present, e.roster) < 80 ||
      (e.judged > 0 &&
       percent(e.judged - e.late - e.early, e.judged) < 50)
    );
  }

  renderAttendanceRegister(displayEmployees);
  renderWeekOffMatrix(displayEmployees);
  renderShiftTable(shifts);
  renderCharts(days, buckets);
}

// ------------------------------------
// SHIFT SUMMARY TABLE
// ------------------------------------

function renderShiftTable(shifts) {

  const body = $("shiftBody");
  body.innerHTML = "";

  Object.keys(shifts).sort().forEach(key => {

    const s = shifts[key];

    addRow(body, [
      makeCell(key),
      makeCell(s.roster),
      makeCell(percent(s.present, s.roster).toFixed(1) + "%"),
      makeCell(s.late),
      makeCell(s.early),
      makeCell(s.absent.toFixed(1)),
      makeCell(s.leave.toFixed(1)),
      makeCell(fmtHours(
        s.hourDays ? s.minutes / s.hourDays : 0
      ))
    ]);
  });
}

// ------------------------------------
// CHARTS
// ------------------------------------

function renderCharts(days, buckets) {

  if (typeof Chart === "undefined") return;

  const ordered = Object.keys(days)
    .map(Number)
    .sort((a, b) => a - b)
    .map(k => days[k]);

  const labels = ordered.map(d => d.label);

  makeChart("trendChart", "line", labels, [
    {
      label: "Attendance %",
      data: ordered.map(d =>
        percent(d.present, d.roster)),
      borderColor: "#16a34a",
      tension: 0.25
    },
    {
      label: "Absence %",
      data: ordered.map(d =>
        percent(d.absent, d.roster)),
      borderColor: "#dc2626",
      tension: 0.25
    },
    {
      label: "Late %",
      data: ordered.map(d =>
        percent(d.late, d.judged)),
      borderColor: "#d97706",
      tension: 0.25
    }
  ], {
    scales: { y: { beginAtZero: true, max: 100 } }
  });

  makeChart("hoursChart", "bar", labels, [
    {
      label: "Average hours per present day",
      data: ordered.map(d =>
        d.hourDays ? d.minutes / d.hourDays / 60 : 0),
      backgroundColor: "#2563eb"
    }
  ]);

  makeChart("punchDistChart", "bar", [
    "15+ min early",
    "0-15 min early",
    "0-15 min late",
    "16-30 min late",
    "31-60 min late",
    "60+ min late"
  ], [
    {
      label: "Punch-in count",
      data: buckets,
      backgroundColor: "#0d9488"
    }
  ], { indexAxis: "y" });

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

  chartInstances[id] = new Chart(
    canvas.getContext("2d"),
    {
      type,
      data: { labels, datasets },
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
    }
  );
}
