/* Attendance Dashboard - complete replacement
   Supports the InOut Time Entry Excel layout.
   D Shift: 20:00-05:00. Grace period: 5 minutes.
*/
(function () {
  "use strict";

  const STORAGE_KEY = "attendance_dashboard_report_v3";
  const $ = (id) => document.getElementById(id);
  const state = { employees: [], dates: [], charts: {}, fileName: "" };

  const SHIFT_TIMES = {
    A: [7 * 60, 16 * 60],
    B: [14 * 60, 23 * 60],
    C: [22 * 60, 7 * 60],
    D: [20 * 60, 5 * 60],
    G: [20 * 60, 5 * 60]
  };

  function clean(v) {
    return v === null || v === undefined ? "" : String(v).trim();
  }

  function norm(v) {
    return clean(v).toLowerCase().replace(/[\s_-]+/g, "");
  }

  function esc(v) {
    return clean(v).replace(/[&<>"']/g, c => ({
      "&": "&amp;",
      "<": "&lt;",
      ">": "&gt;",
      '"': "&quot;",
      "'": "&#39;"
    }[c]));
  }

  function isBlank(v) {
    return clean(v) === "";
  }

  function excelDateLabel(v) {
    if (v instanceof Date) {
      return v.toLocaleDateString("en-GB", {
        day: "2-digit",
        month: "short"
      });
    }
    return clean(v);
  }

  function shiftCode(value) {
    const raw = clean(value).toUpperCase().replace(/\s/g, "");

    if (!raw) return "";
    if (SHIFT_TIMES[raw]) return raw;

    const m = raw.match(/^(\d{1,2}):(\d{2})[-–](\d{1,2}):(\d{2})$/);

    if (m) {
      const key =
        `${m[1].padStart(2, "0")}:${m[2]}-${m[3].padStart(2, "0")}:${m[4]}`;

      const map = {
        "07:00-16:00": "A",
        "14:00-23:00": "B",
        "22:00-07:00": "C",
        "20:00-05:00": "D"
      };

      return map[key] || key;
    }

    return "";
  }

  function shiftMinutes(value) {
    const raw = clean(value).toUpperCase().replace(/\s/g, "");
    const code = shiftCode(raw);

    if (SHIFT_TIMES[code]) return SHIFT_TIMES[code];

    const m = raw.match(/^(\d{1,2}):(\d{2})[-–](\d{1,2}):(\d{2})$/);

    if (m) {
      return [
        Number(m[1]) * 60 + Number(m[2]),
        Number(m[3]) * 60 + Number(m[4])
      ];
    }

    return null;
  }

  function timeMinutes(value) {
    if (value === null || value === undefined || value === "") {
      return null;
    }

    if (typeof value === "number" && value >= 0 && value < 1) {
      return Math.round(value * 1440);
    }

    if (value instanceof Date) {
      return value.getHours() * 60 + value.getMinutes();
    }

    const s = clean(value);
    const m = s.match(/^(\d{1,2}):(\d{2})(?::\d{2})?$/);

    if (!m) return null;

    const h = Number(m[1]);
    const min = Number(m[2]);

    if (h > 23 || min > 59) return null;

    return h * 60 + min;
  }

  function hoursValue(value) {
    const s = clean(value);
    const m = s.match(/^(\d{1,3}):(\d{2})$/);

    if (m) {
      return Number(m[1]) + Number(m[2]) / 60;
    }

    if (typeof value === "number") {
      return value * 24;
    }

    return 0;
  }

  function splitStatus(value) {
    const s = clean(value).toUpperCase().replace(/\s/g, "");

    if (!s) return [];

    return s.split(/[\/,]/).filter(Boolean);
  }

  function statusInfo(rawStatus, shiftRaw, inRaw, outRaw, manualRaw) {
    const parts = splitStatus(rawStatus);
    const all = parts.join("/");
    const manual = clean(manualRaw).toUpperCase();

    const leaveCodes = ["SL", "CL", "PL", "C-OFF", "COFF"];
    const leave = parts.find(x => leaveCodes.includes(x)) || "";

    const hasAR = parts.includes("AR") || manual.includes("AR");

    const weekOff =
      all === "O/O" ||
      all === "WO/WO" ||
      all === "O" ||
      all === "WO";

    const holiday =
      parts.includes("H") ||
      parts.includes("HOLIDAY");

    const hasPunch =
      timeMinutes(inRaw) !== null ||
      timeMinutes(outRaw) !== null;

    const absentParts = parts.filter(x => x === "A");
    const presentParts = parts.filter(x => x === "P");

    let code = "—";
    let type = "NA";
    let lwp = 0;

    if (weekOff) {
      code = "OFF";
      type = "WO";
    } else if (holiday) {
      code = "H";
      type = "HOLIDAY";
    } else if (leave) {
      code = leave === "COFF" ? "C-OFF" : leave;
      type = "LEAVE";
    } else if (hasAR) {
      code = "AR";
      type = "AR";
    } else if (presentParts.length || hasPunch) {
      code = "P";
      type = "PRESENT";
    } else if (absentParts.length) {
      code = "LWP";
      type = "LWP";

      if (!hasPunch && shiftCode(shiftRaw)) {
        lwp = 1;
      } else if (hasPunch) {
        code = "P";
        type = "PRESENT";
      }
    } else if (shiftCode(shiftRaw) && !hasPunch) {
      code = "LWP";
      type = "LWP";
      lwp = 1;
    }

    if (
      all === "A/A" &&
      shiftCode(shiftRaw) &&
      !hasPunch &&
      !leave &&
      !weekOff &&
      !hasAR
    ) {
      code = "LWP";
      type = "LWP";
      lwp = 1;
    }

    return {
      code,
      type,
      lwp,
      hasAR,
      leave,
      weekOff,
      holiday,
      hasPunch,
      raw: all
    };
  }

  function punctuality(shiftRaw, inRaw, outRaw) {
    const range = shiftMinutes(shiftRaw);

    if (!range) {
      return {
        judged: 0,
        good: 0,
        late: false,
        early: false
      };
    }

    const [start, end] = range;

    let judged = 0;
    let good = 0;
    let late = false;
    let early = false;

    const im = timeMinutes(inRaw);

    if (im !== null) {
      judged++;

      let delta = im - start;

      if (end < start && im < start - 360) {
        delta += 1440;
      }

      if (delta <= 5) {
        good++;
      } else {
        late = true;
      }
    }

    const om = timeMinutes(outRaw);

    if (om !== null) {
      judged++;

      let delta = om - end;

      if (end < start && om < start - 360) {
        delta += 1440;
      }

      if (delta >= -5) {
        good++;
      } else {
        early = true;
      }
    }

    return {
      judged,
      good,
      late,
      early
    };
  }

  function getCell(row, idx) {
    return row && idx < row.length ? row[idx] : "";
  }

  function parseWorkbook(workbook) {
    const sheet = workbook.Sheets[workbook.SheetNames[0]];

    const rows = XLSX.utils.sheet_to_json(sheet, {
      header: 1,
      raw: true,
      defval: ""
    });

    if (!rows.length) {
      throw new Error("Excel sheet khaali hai.");
    }

    let headerIndex = rows.findIndex(r =>
      r.some(x => norm(x) === "punchtype") &&
      r.some(x => norm(x) === "empcode")
    );

    if (headerIndex < 0) {
      throw new Error(
        "Header row mein Punch Type aur Emp Code nahi mile."
      );
    }

    const header = rows[headerIndex];
    const col = {};

    header.forEach((v, i) => {
      col[norm(v)] = i;
    });

    const codeCol = col.empcode;
    const nameCol = col.empname;
    const deptCol = col.department;
    const typeCol = col.punchtype;

    if (
      codeCol === undefined ||
      nameCol === undefined ||
      typeCol === undefined
    ) {
      throw new Error(
        "Required columns missing: Punch Type, Emp Code, Emp Name."
      );
    }

    const dateCols = [];

    for (let i = 0; i < header.length; i++) {
      const h = clean(header[i]);

      if (
        /^\d{1,2}(st|nd|rd|th)?\s+[A-Za-z]{3,}/i.test(h) ||
        /^\d{1,2}[-/]\d{1,2}/.test(h)
      ) {
        dateCols.push({
          index: i,
          label: excelDateLabel(h)
        });
      }
    }

    if (!dateCols.length) {
      throw new Error("Date columns nahi mile.");
    }

    const employees = new Map();

    for (let r = headerIndex + 1; r < rows.length; r++) {
      const row = rows[r];

      const empCode = clean(getCell(row, codeCol));
      const punchType = norm(getCell(row, typeCol));

      if (!empCode || !punchType) continue;

      const supported = {
        shifttime: "shift",
        in: "in",
        out: "out",
        totalhours: "hours",
        attendancestatus: "status",
        manualattandancestatus: "manual",
        manualattendancestatus: "manual"
      };

      const key = supported[punchType];

      if (!key) continue;

      if (!employees.has(empCode)) {
        employees.set(empCode, {
          code: empCode,
          name: clean(getCell(row, nameCol)),
          dept: clean(getCell(row, deptCol)),
          rows: {}
        });
      }

      const emp = employees.get(empCode);

      if (!emp.name) {
        emp.name = clean(getCell(row, nameCol));
      }

      if (!emp.dept) {
        emp.dept = clean(getCell(row, deptCol));
      }

      emp.rows[key] = row;
    }

    const dates = dateCols.map(d => d.label);
    const result = [];

    for (const emp of employees.values()) {
      const days = dateCols.map(d => {
        const shiftRaw = getCell(emp.rows.shift, d.index);
        const inRaw = getCell(emp.rows.in, d.index);
        const outRaw = getCell(emp.rows.out, d.index);
        const statusRaw = getCell(emp.rows.status, d.index);
        const manualRaw = getCell(emp.rows.manual, d.index);

        const info = statusInfo(
          statusRaw,
          shiftRaw,
          inRaw,
          outRaw,
          manualRaw
        );

        const punc = punctuality(
          shiftRaw,
          inRaw,
          outRaw
        );

        const hours = hoursValue(
          getCell(emp.rows.hours, d.index)
        );

        let display = info.code;

        if (info.type === "PRESENT") {
          display = shiftCode(shiftRaw) || "P";
        }

        if (info.type === "AR") display = "AR";
        if (info.type === "LEAVE") display = info.code;
        if (info.type === "WO") display = "OFF";
        if (info.type === "HOLIDAY") display = "H";
        if (info.type === "LWP") display = "LWP";

        return {
          shift: shiftCode(shiftRaw),
          shiftRaw,
          inRaw,
          outRaw,
          statusRaw,
          display,
          type: info.type,
          lwp: info.lwp,
          ar: info.hasAR ? 1 : 0,
          leave: info.leave,
          hours,
          punc
        };
      });

      const present = days.filter(
        d => d.type === "PRESENT" || d.type === "AR"
      ).length;

      const leave = days.filter(
        d => d.type === "LEAVE"
      ).length;

      const absent = days.filter(
        d => d.type === "LWP"
      ).length;

      const lwp = days.reduce(
        (s, d) => s + d.lwp,
        0
      );

      const ar = days.reduce(
        (s, d) => s + d.ar,
        0
      );

      const late = days.filter(
        d => d.punc.late
      ).length;

      const early = days.filter(
        d => d.punc.early
      ).length;

      const judged = days.reduce(
        (s, d) => s + d.punc.judged,
        0
      );

      const good = days.reduce(
        (s, d) => s + d.punc.good,
        0
      );

      const hourDays = days.filter(
        d => d.hours > 0
      );

      const avgHours = hourDays.length
        ? hourDays.reduce((s, d) => s + d.hours, 0) / hourDays.length
        : 0;

      result.push({
        ...emp,
        days,
        present,
        leave,
        absent,
        lwp,
        ar,
        late,
        early,
        judged,
        good,
        avgHours
      });
    }

    return {
      employees: result,
      dates
    };
  }

  function setText(id, value) {
    const el = $(id);
    if (el) el.textContent = value;
  }

  function renderKpis() {
    const all = state.employees;
    const count = all.length || 1;

    const present = all.reduce((s, e) => s + e.present, 0);
    const late = all.reduce((s, e) => s + e.late, 0);
    const early = all.reduce((s, e) => s + e.early, 0);
    const lwp = all.reduce((s, e) => s + e.lwp, 0);
    const ar = all.reduce((s, e) => s + e.ar, 0);
    const leaves = all.reduce((s, e) => s + e.leave, 0);

    const judged = all.reduce((s, e) => s + e.judged, 0);
    const good = all.reduce((s, e) => s + e.good, 0);

    const hours =
      all.reduce((s, e) => s + e.avgHours, 0) / count;

    setText("kpiEmployees", all.length);
    setText("kpiAtt", present);

    setText(
      "kpiPunc",
      judged ? `${Math.round(good / judged * 100)}%` : "0%"
    );

    setText("kpiLate", late);
    setText("kpiEarly", early);
    setText("kpiAbs", lwp);
    setText("kpiLeave", leaves);
    setText("kpiPaid", present + leaves);
    setText("kpiHours", hours.toFixed(2));

    setText("kpiLwp", lwp);
    setText("kpiAr", ar);

    setText(
      "subPunc",
      `${good} of ${judged} punches within grace`
    );

    setText("subLate", "IN more than 5 min late");
    setText("subEarly", "OUT more than 5 min early");
    setText("subLwp", "Assigned shift, no punch / leave");
    setText("subAr", "Regularized attendance days");
  }

  function renderRegister() {
    const head = $("teamHead");
    const body = $("teamBody");

    if (!head || !body) return;

    head.innerHTML = `
      <tr>
        <th>Employee Code</th>
        <th>Employee Name</th>
        <th>Department</th>
        ${state.dates.map(d => `<th>${esc(d)}</th>`).join("")}
        <th>Remarks</th>
      </tr>
    `;

    body.innerHTML = state.employees.map(e => {
      const cells = e.days.map(d => {
        const cls = d.type.toLowerCase().replace(/[^a-z]/g, "");

        return `
          <td class="day-cell ${cls}"
            title="Shift: ${esc(d.shiftRaw)} | IN: ${esc(d.inRaw)} | OUT: ${esc(d.outRaw)} | Status: ${esc(d.statusRaw)}">
            ${esc(d.display)}
          </td>
        `;
      }).join("");

      const remarks =
        `Late IN: ${e.late} | Early OUT: ${e.early} | LWP: ${e.lwp} | AR: ${e.ar} | Avg: ${e.avgHours.toFixed(2)}h`;

      return `
        <tr>
          <td>${esc(e.code)}</td>
          <td>${esc(e.name)}</td>
          <td>${esc(e.dept)}</td>
          ${cells}
          <td class="remarks">${esc(remarks)}</td>
        </tr>
      `;
    }).join("");

    setText(
      "registerCount",
      `${state.employees.length} employees · ${state.dates.length} days`
    );
  }

  function renderLwpAr() {
    const body = $("lwpBody");

    if (!body) return;

    body.innerHTML = state.employees.map(e => `
      <tr>
        <td>${esc(e.code)}</td>
        <td>${esc(e.name)}</td>
        <td>${esc(e.dept)}</td>
        <td class="num">${e.lwp}</td>
        <td class="num">${e.ar}</td>
      </tr>
    `).join("");
  }

  function renderShiftSummary() {
    const body = $("shiftBody");

    if (!body) return;

    const map = {};

    state.employees.forEach(e => {
      e.days.forEach(d => {
        if (!d.shift) return;

        if (!map[d.shift]) {
          map[d.shift] = {
            shift: d.shift,
            assigned: 0,
            present: 0,
            lwp: 0,
            ar: 0
          };
        }

        map[d.shift].assigned++;

        if (d.type === "PRESENT" || d.type === "AR") {
          map[d.shift].present++;
        }

        map[d.shift].lwp += d.lwp;
        map[d.shift].ar += d.ar;
      });
    });

    body.innerHTML = Object.values(map)
      .sort((a, b) => a.shift.localeCompare(b.shift))
      .map(x => `
        <tr>
          <td>${x.shift}</td>
          <td>${x.assigned}</td>
          <td>${x.present}</td>
          <td>${x.lwp}</td>
          <td>${x.ar}</td>
        </tr>
      `).join("") ||
      `<tr><td colspan="5">No shift data</td></tr>`;
  }

  function renderCharts() {
    if (typeof Chart === "undefined") return;

    const totals = [
      state.employees.reduce((s, e) => s + e.present, 0),
      state.employees.reduce((s, e) => s + e.leave, 0),
      state.employees.reduce((s, e) => s + e.lwp, 0)
    ];

    const byDept = {};

    state.employees.forEach(e => {
      const k = e.dept || "Other";
      byDept[k] = (byDept[k] || 0) + e.present;
    });

    const configs = [
      [
        "attendanceChart",
        {
          type: "doughnut",
          data: {
            labels: ["Present / AR", "Leave", "LWP"],
            datasets: [{ data: totals }]
          },
          options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
              legend: { position: "bottom" }
            }
          }
        }
      ],
      [
        "deptChart",
        {
          type: "bar",
          data: {
            labels: Object.keys(byDept),
            datasets: [{
              label: "Present days",
              data: Object.values(byDept)
            }]
          },
          options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
              legend: { display: false }
            }
          }
        }
      ]
    ];

    configs.forEach(([id, cfg]) => {
      const canvas = $(id);

      if (!canvas) return;

      if (state.charts[id]) {
        state.charts[id].destroy();
      }

      state.charts[id] = new Chart(canvas, cfg);
    });
  }

  function renderAll() {
    renderKpis();
    renderRegister();
    renderLwpAr();
    renderShiftSummary();
    renderCharts();

    setText("fileLabel", state.fileName || "Saved report");

    const panel = $("dashboard");

    if (panel) {
      panel.hidden = false;
    }
  }

  function saveCurrent() {
    try {
      localStorage.setItem(
        STORAGE_KEY,
        JSON.stringify({
          fileName: state.fileName,
          employees: state.employees,
          dates: state.dates
        })
      );

      setText("saveStatus", "Saved in this browser");
    } catch (e) {
      setText(
        "saveStatus",
        "Browser storage full; report is open but not saved"
      );
    }
  }

  function restoreSaved() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);

      if (!raw) return;

      const saved = JSON.parse(raw);

      if (
        !Array.isArray(saved.employees) ||
        !Array.isArray(saved.dates)
      ) {
        return;
      }

      state.employees = saved.employees;
      state.dates = saved.dates;
      state.fileName =
        saved.fileName || "Previously uploaded report";

      renderAll();

      setText("saveStatus", "Previous report restored");
    } catch (e) {
      console.warn("Saved report could not be restored", e);
    }
  }

  async function handleFile(file) {
    if (!file) return;

    if (typeof XLSX === "undefined") {
      alert(
        "XLSX library load nahi hui. xlsx.full.min.js file check karein."
      );
      return;
    }

    setText("saveStatus", "Reading Excel...");

    try {
      const buffer = await file.arrayBuffer();

      const workbook = XLSX.read(buffer, {
        type: "array",
        cellDates: true
      });

      const parsed = parseWorkbook(workbook);

      state.employees = parsed.employees;
      state.dates = parsed.dates;
      state.fileName = file.name;

      renderAll();
      saveCurrent();

    } catch (err) {
      console.error(err);

      alert(
        "Excel read nahi ho payi: " +
        (err.message || err)
      );

      setText("saveStatus", "Upload failed");
    }
  }

  function init() {
    const input = $("excelFile");

    if (input) {
      input.addEventListener("change", e => {
        handleFile(e.target.files[0]);
      });
    }

    const drop = $("uploadArea");

    if (drop) {
      drop.addEventListener("dragover", e => {
        e.preventDefault();
        drop.classList.add("drag");
      });

      drop.addEventListener("dragleave", () => {
        drop.classList.remove("drag");
      });

      drop.addEventListener("drop", e => {
        e.preventDefault();
        drop.classList.remove("drag");

        handleFile(e.dataTransfer.files[0]);
      });
    }

    const clear = $("clearSaved");

    if (clear) {
      clear.addEventListener("click", () => {
        if (confirm("Saved attendance report delete karna hai?")) {
          localStorage.removeItem(STORAGE_KEY);

          state.employees = [];
          state.dates = [];
          state.fileName = "";

          if ($("dashboard")) {
            $("dashboard").hidden = true;
          }

          setText("saveStatus", "Saved report cleared");
        }
      });
    }

    restoreSaved();
  }

  document.addEventListener("DOMContentLoaded", init);
})();
