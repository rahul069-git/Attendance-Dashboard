
"use strict";

var rawRecords = [];
var chartInstances = {};

const $ = id => document.getElementById(id);

$("statusBadge").textContent = "System Ready - Upload Excel Report";

function normalize(v) {
  return String(v ?? "").trim().toLowerCase().replace(/[\s_-]+/g, "");
}

function toMin(v) {
  if (v === "" || v == null) return null;
  if (typeof v === "number") return Math.round(v * 1440);
  const m = String(v).trim().match(/^(\d{1,2}):(\d{2})/);
  return m ? Number(m[1]) * 60 + Number(m[2]) : null;
}

function fmtHours(m) {
  if (!m || m < 0) return "0:00";
  return Math.floor(m / 60) + ":" +
    String(Math.round(m % 60)).padStart(2, "0");
}

function classifyStatus(value) {
  const s = String(value ?? "").trim().toUpperCase()
    .replace(/\s+/g, "");

  if (!s) return null;

  // Full day weekly off
  if (["O/O", "WO", "WEEKOFF", "OFF/OFF"].includes(s)) {
    return { type: "WO", present: 0, absent: 0, leave: 0 };
  }

  if (["H/H", "H", "HOLIDAY"].includes(s)) {
    return { type: "HOLIDAY", present: 0, absent: 0, leave: 0 };
  }

  const parts = s.split("/");
  const weight = 1 / parts.length;

  let present = 0, absent = 0, leave = 0;
  let leaveType = "";

  parts.forEach(p => {
    if (p === "P") present += weight;
    else if (p === "A" || p === "AR") absent += weight;
    else if (["SL", "CL", "PL", "PLCF", "CO"].includes(p)) {
      leave += weight;
      if (["SL", "CL", "CO"].includes(p)) leaveType = p;
      else if (!leaveType) leaveType = "PL";
    }
  });

  if (!present && !absent && !leave) {
    return { type: "OTHER", present: 0, absent: 0, leave: 0 };
  }

  return {
    type: "WORK", present, absent, leave, leaveType
  };
}

// Add Week Off KPI automatically.
// No index.html editing required.
function addWeekOffCard() {
  if ($("kpiWeekoff")) return;

  const cards = document.querySelectorAll(".kpi-card");
  const absCard = Array.from(cards).find(card =>
    card.querySelector("#kpiAbs")
  );

  if (!absCard) return;

  const card = document.createElement("div");
  card.className = "kpi-card";
  card.innerHTML = `
    <div class="kpi-title">Week Off Days</div>
    <div class="kpi-val" id="kpiWeekoff">0</div>
    <div class="kpi-sub" id="subWeekoff">
      Total weekly off employee-days
    </div>
  `;

  absCard.after(card);
}

addWeekOffCard();

$("excelInput").addEventListener("change", function(e) {
  const file = e.target.files[0];
  if (!file) return;

  if (typeof XLSX === "undefined") {
    $("statusBadge").textContent = "ERROR: Excel library missing";
    return;
  }

  $("statusBadge").textContent = "Reading: " + file.name;

  const reader = new FileReader();

  reader.onload = function(event) {
    try {
      const wb = XLSX.read(
        new Uint8Array(event.target.result),
        { type: "array" }
      );

      const matrix = XLSX.utils.sheet_to_json(
        wb.Sheets[wb.SheetNames[0]],
        { header: 1, defval: "" }
      );

      extractMatrix(matrix, file.name);
    } catch(err) {
      console.error(err);
      $("statusBadge").textContent = "Upload Error: " + err.message;
    }
  };

  reader.readAsArrayBuffer(file);
});

["filterShift", "filterDept", "filterWatch"].forEach(id => {
  $(id).addEventListener("change", applyFilters);
});

$("filterPerson").addEventListener("input", applyFilters);

// Excel import
function extractMatrix(matrix, fileName) {

  const headerIndex = matrix.findIndex(row => {
    const s = row.join("|").toLowerCase();
    return s.includes("punch") && s.includes("code");
  });

  if (headerIndex < 0) {
    throw Error("Punch Type / Emp Code header not found.");
  }

  const headers = matrix[headerIndex].map(v => String(v ?? "").trim());

  const pc = headers.findIndex(v => normalize(v).includes("punch"));
  const cc = headers.findIndex(v => normalize(v).includes("empcode"));
  const nc = headers.findIndex(v => normalize(v).includes("empname"));
  const dc = headers.findIndex(v => normalize(v).includes("department"));

  if (pc < 0 || cc < 0 || nc < 0) {
    throw Error("Required employee columns not found.");
  }

  const dateCols = [];

  headers.forEach((h, i) => {
    if (/^\d{1,2}(st|nd|rd|th)?\s+[A-Za-z]{3,}$/i.test(h)) {
      dateCols.push({ index: i, label: h });
    }
  });

  if (!dateCols.length) {
    throw Error("Attendance date columns not found.");
  }

  const employees = {};
  let currentCode = "";
  let currentName = "";
  let currentDept = "General";

  for (let r = headerIndex + 1; r < matrix.length; r++) {
    const row = matrix[r] || [];
    const code = String(row[cc] ?? "").trim();
    const punch = normalize(row[pc]);

    if (code) {
      currentCode = code;
      if (row[nc]) currentName = String(row[nc]).trim();
      if (dc >= 0 && row[dc]) currentDept = String(row[dc]).trim();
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

  rawRecords = [];

  const shifts = new Set();
  const departments = new Set();

  Object.values(employees).forEach(emp => {
    const rows = emp.rows;

    const shiftRow = rows.shifttime || [];
    const inRow = rows.in || [];
    const outRow = rows.out || [];
    const hoursRow = rows.totalhours || [];
    const statusRow = rows.attendancestatus || [];

    departments.add(emp.dept);

    dateCols.forEach((date, index) => {
      const c = date.index;
      const status = classifyStatus(statusRow[c]);

      if (!status) return;
      if (status.type === "HOLIDAY" || status.type === "OTHER") return;

      const shift = String(shiftRow[c] || "General").trim();
      shifts.add(shift);

      const times = shift.split("-");
      const start = times.length === 2 ? toMin(times[0]) : null;
      const end = times.length === 2 ? toMin(times[1]) : null;
      const night = start !== null && end !== null && end < start;

      const punchIn = toMin(inRow[c]);
      const punchOut = toMin(outRow[c]);

      let workMinutes = toMin(hoursRow[c]);

      if ((workMinutes === null || workMinutes <= 0) &&
          punchIn !== null && punchOut !== null) {
        const adjustedOut =
          night && punchOut < punchIn ? punchOut + 1440 : punchOut;

        if (adjustedOut > punchIn) {
          workMinutes = adjustedOut - punchIn;
        }
      }

      if (workMinutes === null || workMinutes < 0) workMinutes = 0;

      let judged = false;
      let late = false;
      let early = false;
      let difference = null;

      if (status.present > 0 && start !== null && punchIn !== null) {
        const adjustedIn =
          night && punchIn < 720 ? punchIn + 1440 : punchIn;

        difference = adjustedIn - start;
        judged = true;
        late = difference > 10;
      }

      if (status.present > 0 && end !== null && punchOut !== null) {
        const shiftEnd = night ? end + 1440 : end;
        const actualOut =
          night && punchOut < 720 ? punchOut + 1440 : punchOut;

        early = actualOut < shiftEnd;
      }

      rawRecords.push({
        code: emp.code,
        name: emp.name,
        dept: emp.dept,
        dateLabel: date.label,
        dateIndex: index,
        shift,
        type: status.type,
        present: status.present,
        absent: status.absent,
        leave: status.leave,
        leaveType: status.leaveType || "",
        judged,
        late,
        early,
        difference,
        workMinutes
      });
    });
  });

  fillSelect("filterShift", [...shifts], "All Shifts");
  fillSelect("filterDept", [...departments], "All Departments");

  $("statusBadge").textContent =
    "Loaded: " + fileName + " | " +
    Object.keys(employees).length + " Employees";

  $("subSummary").textContent =
    Object.keys(employees).length + " employees • " +
    dateCols.length + " dates • " +
    rawRecords.length + " attendance records loaded";

  applyFilters();
}

function fillSelect(id, values, label) {
  const select = $(id);
  select.innerHTML = "";

  const option = document.createElement("option");
  option.value = "ALL";
  option.textContent = label;
  select.appendChild(option);

  values.sort().forEach(v => {
    const op = document.createElement("option");
    op.value = v;
    op.textContent = v;
    select.appendChild(op);
  });
}

function applyFilters() {
  const shift = $("filterShift").value;
  const dept = $("filterDept").value;
  const person = $("filterPerson").value.toLowerCase().trim();
  const watch = $("filterWatch").value;

  const filtered = rawRecords.filter(r =>
    (shift === "ALL" || r.shift === shift) &&
    (dept === "ALL" || r.dept === dept) &&
    (!person ||
      r.name.toLowerCase().includes(person) ||
      r.code.toLowerCase().includes(person))
  );

  renderDash(filtered, watch);
}

function percent(a, b) {
  return b ? a / b * 100 : 0;
}

function setText(id, value) {
  if ($(id)) $(id).textContent = value;
}

function cell(value) {
  const td = document.createElement("td");
  td.textContent = value;
  return td;
}

function barCell(value, color) {
  const td = document.createElement("td");
  const p = Math.max(0, Math.min(100, value));

  td.innerHTML =
    '<div class="bar-cell">' +
    '<div class="bar-bg"><div class="bar-fill" style="width:' +
    p + '%;background:' + color + '"></div></div>' +
    '<b>' + p.toFixed(1) + '%</b></div>';

  return td;
}

function addRow(body, cells) {
  const tr = document.createElement("tr");
  cells.forEach(c => tr.appendChild(c));
  body.appendChild(tr);
}

// Main dashboard
function renderDash(records, watchMode) {

  const totals = {
    roster: 0,
    present: 0,
    absent: 0,
    leave: 0,
    weekoff: 0,
    judged: 0,
    late: 0,
    early: 0,
    onTime: 0,
    minutes: 0,
    hourDays: 0
  };

  const employees = {};
  const shifts = {};
  const days = {};

  const buckets = [0, 0, 0, 0, 0, 0];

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
        judged: 0,
        late: 0,
        early: 0,
        onTime: 0,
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
        roster: 0, present: 0, absent: 0, leave: 0,
        judged: 0, late: 0, early: 0, onTime: 0,
        minutes: 0, hourDays: 0
      };
    }

    if (!days[r.dateIndex]) {
      days[r.dateIndex] = {
        label: r.dateLabel,
        roster: 0, present: 0, absent: 0,
        leave: 0, judged: 0, late: 0, minutes: 0, hourDays: 0
      };
    }

    const s = shifts[r.shift];
    const d = days[r.dateIndex];

    totals.roster++;
    e.roster++;
    s.roster++;
    d.roster++;

    ["present", "absent", "leave"].forEach(k => {
      totals[k] += r[k];
      e[k] += r[k];
      s[k] += r[k];
      d[k] += r[k];
    });

    if (r.leaveType === "SL") e.sl += r.leave;
    if (r.leaveType === "CL") e.cl += r.leave;
    if (["PL", "PLCF"].includes(r.leaveType)) e.pl += r.leave;

    if (r.judged) {
      totals.judged++;
      e.judged++;
      s.judged++;
      d.judged++;

      if (r.late) {
        totals.late++;
        e.late++;
        s.late++;
        d.late++;
      }

      if (r.early) {
        totals.early++;
        e.early++;
        s.early++;
      }

      if (!r.late && !r.early) {
        totals.onTime++;
        e.onTime++;
        s.onTime++;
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

      if (r.workMinutes > 0) {
        totals.minutes += r.workMinutes;
        totals.hourDays++;

        e.minutes += r.workMinutes;
        e.hourDays++;

        s.minutes += r.workMinutes;
        s.hourDays++;

        d.minutes += r.workMinutes;
        d.hourDays++;
      }
    }
  });

  const emp = Object.values(employees);

  // KPI cards
  setText("kpiAtt", percent(totals.present, totals.roster).toFixed(1) + "%");
  setText("kpiPunc", percent(totals.onTime, totals.judged).toFixed(1) + "%");
  setText("kpiLate", percent(totals.late, totals.judged).toFixed(1) + "%");
  setText("kpiEarly", percent(totals.early, totals.judged).toFixed(1) + "%");
  setText("kpiAbs", percent(totals.absent, totals.roster).toFixed(1) + "%");
  setText("kpiLeave", percent(totals.leave, totals.roster).toFixed(1) + "%");

  setText("kpiWeekoff", totals.weekoff);
  setText("subWeekoff", "Total weekly off employee-days");

  setText(
    "kpiPaid",
    emp.length
      ? (emp.reduce((a, e) =>
          a + e.present + e.leave + e.weekoff, 0) / emp.length).toFixed(1)
      : "0.0"
  );

  setText(
    "kpiHours",
    fmtHours(totals.hourDays ? totals.minutes / totals.hourDays : 0)
  );

  setText("subAtt", totals.present.toFixed(1) + " present / " + totals.roster + " rostered days");
  setText("subPunc", totals.onTime + " on-time / " + totals.judged + " judged days");
  setText("subLate", totals.late + " late days / " + totals.judged + " judged days");
  setText("subEarly", totals.early + " early exits");
  setText("subAbs", totals.absent.toFixed(1) + " absent days");
  setText("subLeave", totals.leave.toFixed(1) + " leave days");

  renderShiftTable(shifts);
  renderTeamTable(emp, watchMode);
  renderCharts(days, buckets);
}

// Shift report
function renderShiftTable(shifts) {
  const body = $("shiftBody");
  body.innerHTML = "";

  Object.keys(shifts).sort().forEach(key => {
    const s = shifts[key];

    addRow(body, [
      cell(key),
      cell(s.roster),
      barCell(percent(s.present, s.roster), "#16a34a"),
      barCell(percent(s.onTime, s.judged), "#2563eb"),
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

// Employee scorecard
function renderTeamTable(employees, watchMode) {
  const body = $("teamBody");
  body.innerHTML = "";

  let list = employees.map(e => {
    e.attPct = percent(e.present, e.roster);
    e.puncPct = percent(e.onTime, e.judged);
    e.paid = e.present + e.leave + e.weekoff;
    return e;
  });

  if (watchMode === "WATCH") {
    list = list.filter(e => e.puncPct < 50 || e.attPct < 80);
  }

  list.sort((a, b) => a.name.localeCompare(b.name));

  setText("watchCountText", list.length + " employees shown");

  list.forEach(e => {
    const remarks = [];

    if (e.attPct < 80) remarks.push("Low attendance");
    if (e.puncPct < 50) remarks.push("Punctuality watch");
    if (!remarks.length) remarks.push("OK");

    addRow(body, [
      cell(e.code),
      cell(e.name),
      cell(e.dept),
      cell(Object.keys(e.shifts).join(", ")),
      cell(e.roster),
      barCell(e.attPct, "#16a34a"),
      barCell(e.puncPct, "#2563eb"),
      cell(e.late),
      cell(e.early),
      cell("SL " + e.sl + " / CL " + e.cl + " / PL " + e.pl),
      cell(e.leave.toFixed(1)),
      cell(e.absent.toFixed(1)),
      cell(e.paid.toFixed(1)),
      cell(fmtHours(e.hourDays ? e.minutes / e.hourDays : 0)),
      cell(remarks.join(" • "))
    ]);
  });

  if (!list.length) {
    body.innerHTML = '<tr><td colspan="15">No employees match this view.</td></tr>';
  }
}

// Charts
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
      label: "Late %",
      data: ordered.map(d => percent(d.late, d.judged)),
      borderColor: "#d97706",
      tension: 0.25
    }
  ], { scales: { y: { beginAtZero: true, max: 100 } } });

  makeChart("hoursChart", "bar", labels, [
    {
      label: "Average hours per present day",
      data: ordered.map(d => d.hourDays ? d.minutes / d.hourDays / 60 : 0),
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
