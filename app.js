```javascript
(function () {
"use strict";

const KEY = "attendance_dashboard_report_v6";
let employees = [], dates = [], charts = {};

const $ = id => document.getElementById(id);
const clean = v => v == null ? "" : String(v).trim();
const norm = v => clean(v).toLowerCase().replace(/[\s_-]/g, "");

function shiftInfo(value) {
  const s = clean(value).toUpperCase().replace(/\s/g, "");

  const shifts = {
    A: {code:"A",start:420,end:960},
    B: {code:"B",start:840,end:1380},
    C: {code:"C",start:1320,end:420},
    G: {code:"G",start:480,end:1020},
    D: {code:"D",start:1200,end:300}
  };

  if (shifts[s]) return shifts[s];

  const times = {
    "07:00-16:00":"A",
    "14:00-23:00":"B",
    "22:00-07:00":"C",
    "08:00-17:00":"G",
    "20:00-05:00":"D"
  };

  if (times[s]) return shifts[times[s]];

  const m = s.match(/^(\d{1,2}):(\d{2})[-–](\d{1,2}):(\d{2})$/);

  if (m) {
    const start = +m[1] * 60 + +m[2];
    const end = +m[3] * 60 + +m[4];

    const found = Object.keys(shifts).find(k =>
      shifts[k].start === start && shifts[k].end === end
    );

    return {code:found || s,start,end};
  }

  return null;
}

function toMinutes(v) {
  if (v === "" || v == null) return null;

  if (typeof v === "number") return Math.round(v * 1440);

  if (v instanceof Date) return v.getHours()*60 + v.getMinutes();

  const m = clean(v).match(/^(\d{1,3}):([0-5]\d)(?::\d{2})?$/);

  return m ? +m[1]*60 + +m[2] : null;
}

function hoursText(m) {
  if (!m || m < 0) return "0:00";
  return Math.floor(m/60) + ":" + String(Math.round(m%60)).padStart(2,"0");
}

function percentage(a,b) {
  return b ? (a*100/b).toFixed(1) + "%" : "0.0%";
}

function statusParts(v) {
  return clean(v).toUpperCase().replace(/\s/g,"").split(/[\/,]/).filter(Boolean);
}

function assessDay(shiftRaw,inRaw,outRaw,statusRaw,manualRaw,hoursRaw) {
  const shift = shiftInfo(shiftRaw);
  const inM = toMinutes(inRaw);
  const outM = toMinutes(outRaw);
  const parts = statusParts(statusRaw).concat(statusParts(manualRaw));
  const hasPunch = inM !== null || outM !== null;

  const offText = (clean(statusRaw) + " " + clean(manualRaw))
    .toUpperCase()
    .replace(/\s/g,"");

  const off = offText.includes("O/O") ||
              parts.includes("WO") ||
              parts.includes("OFF");

  const holiday = parts.includes("H") || parts.includes("HOLIDAY");
  const ar = parts.includes("AR");

  let leave = "";

  ["SL","CL","PL","C-OFF","COFF","CO"].some(code => {
    if (parts.includes(code)) {
      leave = (code === "CO" || code === "COFF") ? "C-OFF" : code;
      return true;
    }
    return false;
  });

  let type = "NA", display = "—", lwp = 0;

  if (off) {
    type = "WO";
    display = "OFF";
  } else if (holiday) {
    type = "HOLIDAY";
    display = "H";
  } else if (leave) {
    type = "LEAVE";
    display = leave;
  } else if (ar) {
    type = "AR";
    display = "AR";
  } else if (hasPunch || parts.includes("P")) {
    type = "PRESENT";
    display = shift ? shift.code : "P";
  } else if (shift || parts.includes("A")) {
    type = "LWP";
    display = "LWP";
    lwp = 1;
  }

  let judged = 0, good = 0, late = false, early = false;
  let inDiff = null;

  if ((type === "PRESENT" || type === "AR") && shift) {
    const overnight = shift.end < shift.start;

    if (inM !== null) {
      let actualIn = inM;
      if (overnight && actualIn < 720) actualIn += 1440;

      inDiff = actualIn - shift.start;
      judged++;

      if (inDiff <= 5) good++;
      else late = true;
    }

    if (outM !== null) {
      let actualOut = outM;
      if (overnight && actualOut < shift.start) actualOut += 1440;

      const shiftEnd = overnight ? shift.end + 1440 : shift.end;

      judged++;

      if (actualOut >= shiftEnd - 5) good++;
      else early = true;
    }
  }

  let work = toMinutes(hoursRaw);

  if ((work === null || work <= 0) && inM !== null && outM !== null) {
    let end = outM;
    if (end < inM) end += 1440;
    work = end - inM;
  }

  if (work === null || work < 0) work = 0;

  return {
    shift: shift ? shift.code : "",
    shiftRaw: clean(shiftRaw),
    inRaw: clean(inRaw),
    outRaw: clean(outRaw),
    statusRaw: clean(statusRaw),
    display,
    type,
    lwp,
    ar: type === "AR" ? 1 : 0,
    leave: type === "LEAVE" ? 1 : 0,
    leaveType: leave,
    judged,
    good,
    late,
    early,
    inDiff,
    workMinutes: work
  };
}

function isDateHeader(v) {
  const s = clean(v);

  return /^\d{1,2}(?:st|nd|rd|th)?\s+[A-Za-z]{3,}$/i.test(s) ||
         /^\d{1,2}[/-]\d{1,2}(?:[/-]\d{2,4})?$/.test(s);
}

function parseExcel(matrix) {
  const headerIndex = matrix.findIndex(row => {
    const values = (row || []).map(norm);
    return values.includes("punchtype") && values.includes("empcode");
  });

  if (headerIndex < 0) {
    throw new Error("Punch Type aur Emp Code wala header nahi mila.");
  }

  const headers = matrix[headerIndex];
  const columns = {};

  headers.forEach((v,i) => columns[norm(v)] = i);

  if (columns.empcode === undefined ||
      columns.empname === undefined ||
      columns.punchtype === undefined) {
    throw new Error("Emp Code, Emp Name aur Punch Type columns required hain.");
  }

  const dateColumns = [];

  headers.forEach((v,i) => {
    if (isDateHeader(v)) dateColumns.push({index:i,label:clean(v)});
  });

  if (!dateColumns.length) throw new Error("Excel date columns nahi mile.");

  const records = {};
  let currentCode = "", currentName = "", currentDept = "General";

  const rowTypes = {
    shifttime:"shift",
    in:"in",
    out:"out",
    totalhours:"hours",
    attendancestatus:"status",
    attandancestatus:"status",
    manualattandancestatus:"manual",
    manualattendancestatus:"manual"
  };

  for (let r = headerIndex+1; r < matrix.length; r++) {
    const row = matrix[r] || [];
    const code = clean(row[columns.empcode]);

    if (code) {
      currentCode = code;
      currentName = clean(row[columns.empname]) || code;
      currentDept = columns.department !== undefined
        ? clean(row[columns.department]) || "General"
        : "General";
    }

    if (!currentCode) continue;

    const rowType = norm(row[columns.punchtype]);
    const key = rowTypes[rowType];

    if (!key) continue;

    if (!records[currentCode]) {
      records[currentCode] = {
        code:currentCode,
        name:currentName,
        dept:currentDept,
        values:{}
      };
    }

    records[currentCode].values[key] = row;
  }

  const result = Object.values(records).map(emp => {
    const days = dateColumns.map(d => {
      const get = key => emp.values[key]
        ? emp.values[key][d.index] : "";

      return assessDay(
        get("shift"),
        get("in"),
        get("out"),
        get("status"),
        get("manual"),
        get("hours")
      );
    });

    const total = {
      present:0,
      lwp:0,
      leave:0,
      ar:0,
      late:0,
      early:0,
      judged:0,
      good:0,
      minutes:0,
      hourDays:0,
      weekoff:0
    };

    days.forEach(d => {
      if (d.type === "PRESENT" || d.type === "AR") total.present++;

      total.lwp += d.lwp;
      total.leave += d.leave;
      total.ar += d.ar;
      total.late += d.late ? 1 : 0;
      total.early += d.early ? 1 : 0;
      total.judged += d.judged;
      total.good += d.good;

      if (d.workMinutes && (d.type === "PRESENT" || d.type === "AR")) {
        total.minutes += d.workMinutes;
        total.hourDays++;
      }

      if (d.type === "WO") total.weekoff++;
    });

    return Object.assign({
      code:emp.code,
      name:emp.name,
      dept:emp.dept,
      days
    },total,{
      avgHours:total.hourDays ? total.minutes/total.hourDays : 0
    });
  });

  return {
    employees:result,
    dates:dateColumns.map(d => d.label)
  };
}

function filteredEmployees() {
  const shift = $("filterShift").value;
  const dept = $("filterDept").value;
  const query = $("filterPerson").value.toLowerCase().trim();
  const watch = $("filterWatch").value;

  return employees.filter(e => {
    if (dept !== "ALL" && e.dept !== dept) return false;

    if (query && !e.name.toLowerCase().includes(query) &&
        !e.code.toLowerCase().includes(query)) return false;

    if (shift !== "ALL" &&
        !e.days.some(d => d.shift === shift)) return false;

    if (watch === "WATCH") {
      const roster = e.present + e.lwp;

      if (Number(percentage(e.good,e.judged).replace("%","")) >= 50 &&
          Number(percentage(e.present,roster).replace("%","")) >= 80) {
        return false;
      }
    }

    return true;
  });
}

function fillSelect(id,values,label) {
  const el = $(id);
  const old = el.value;

  el.innerHTML = `<option value="ALL">${label}</option>`;

  [...new Set(values.filter(Boolean))].sort().forEach(v => {
    const option = document.createElement("option");
    option.value = v;
    option.textContent = v;
    el.appendChild(option);
  });

  if ([...el.options].some(o => o.value === old)) el.value = old;
}

function renderKpis(list) {
  const t = {
    present:0,
    lwp:0,
    leave:0,
    ar:0,
    late:0,
    early:0,
    judged:0,
    good:0,
    roster:0,
    minutes:0,
    hourDays:0,
    paid:0
  };

  list.forEach(e => {
    ["present","lwp","leave","ar","late","early","judged","good",
     "minutes","hourDays"].forEach(k => t[k] += e[k]);

    t.paid += e.present + e.leave + e.weekoff;

    e.days.forEach(d => {
      if (["PRESENT","AR","LWP"].includes(d.type)) t.roster++;
    });
  });

  $("kpiAtt").textContent = percentage(t.present,t.roster);
  $("kpiPunc").textContent = percentage(t.good,t.judged);
  $("kpiLate").textContent = percentage(t.late,t.judged);
  $("kpiEarly").textContent = percentage(t.early,t.judged);
  $("kpiAbs").textContent = percentage(t.lwp,t.roster);
  $("kpiLeave").textContent = percentage(t.leave,t.roster);
  $("kpiLwp").textContent = t.lwp;
  $("kpiAr").textContent = t.ar;
  $("kpiPaid").textContent = list.length ? (t.paid/list.length).toFixed(1) : "0.0";
  $("kpiHours").textContent = hoursText(t.hourDays ? t.minutes/t.hourDays : 0);

  $("subAtt").textContent = `${t.present} present / ${t.roster} rostered days`;
  $("subPunc").textContent = `${t.good} punctual / ${t.judged} IN and OUT punches`;
  $("subLate").textContent = `${t.late} late IN punches`;
  $("subEarly").textContent = `${t.early} early OUT punches`;
  $("subAbs").textContent = `${t.lwp} LWP days`;
  $("subLeave").textContent = `${t.leave} approved leave days`;
  $("subLwp").textContent = "Shift assigned, no punch and no leave";
  $("subAr").textContent = `${t.ar} regularized attendance days`;
  $("subPaid").textContent = "Present + leave + weekly off";
  $("subSummary").textContent = `${list.length} employees • ${dates.length} dates`;
}

function renderTables(list) {
  const shiftMap = {};

  list.forEach(e => e.days.forEach(d => {
    if (!d.shift) return;

    const s = shiftMap[d.shift] || (shiftMap[d.shift] = {
      roster:0,
      present:0,
      lwp:0,
      leave:0,
      judged:0,
      good:0,
      late:0,
      early:0
    });

    if (["PRESENT","AR","LWP"].includes(d.type)) s.roster++;
    if (["PRESENT","AR"].includes(d.type)) s.present++;

    s.lwp += d.lwp;
    s.leave += d.leave;
    s.judged += d.judged;
    s.good += d.good;
    s.late += d.late ? 1 : 0;
    s.early += d.early ? 1 : 0;
  }));

  $("shiftBody").innerHTML = "";

  Object.keys(shiftMap).sort().forEach(k => {
    const s = shiftMap[k];
    const tr = document.createElement("tr");

    [k,s.roster,percentage(s.present,s.roster),
     percentage(s.good,s.judged),s.late,s.early,s.lwp,s.leave]
      .forEach(v => {
        const td = document.createElement("td");
        td.textContent = v;
        tr.appendChild(td);
      });

    $("shiftBody").appendChild(tr);
  });

  $("lwpBody").innerHTML = "";
  $("registerBody").innerHTML = "";

  list.forEach(e => {
    const lr = document.createElement("tr");

    [e.code,e.name,e.dept,e.lwp,e.weekoff,e.ar].forEach(v => {
      const td = document.createElement("td");
      td.textContent = v;
      lr.appendChild(td);
    });

    $("lwpBody").appendChild(lr);

    const rr = document.createElement("tr");

    [e.code,e.name,e.dept].forEach(v => {
      const td = document.createElement("td");
      td.textContent = v;
      rr.appendChild(td);
    });

    e.days.forEach(d => {
      const td = document.createElement("td");
      td.className = "day-cell " + d.type.toLowerCase();
      td.textContent = d.display;
      td.title = `Shift ${d.shiftRaw} | IN ${d.inRaw} | OUT ${d.outRaw} | ${d.statusRaw}`;
      rr.appendChild(td);
    });

    const remark = document.createElement("td");
    remark.className = "remarks";
    remark.textContent =
      `Late IN: ${e.late} | Early OUT: ${e.early} | Avg Hours: ${hoursText(e.avgHours)} | LWP: ${e.lwp} | OFF: ${e.weekoff} | AR: ${e.ar}`;

    rr.appendChild(remark);
    $("registerBody").appendChild(rr);
  });

  $("registerHead").innerHTML =
    "<tr><th>Employee Code</th><th>Employee Name</th><th>Department</th>" +
    dates.map(d => `<th>${d}</th>`).join("") +
    "<th>Remarks</th></tr>";

  $("registerCount").textContent = `${list.length} employees • ${dates.length} dates`;
}

function renderCharts(list) {
  if (typeof Chart === "undefined") return;

  const daily = dates.map((label,i) => {
    const d = {
      label,
      roster:0,
      present:0,
      lwp:0,
      leave:0,
      late:0,
      minutes:0,
      hourDays:0
    };

    list.forEach(e => {
      const x = e.days[i];
      if (!x) return;

      if (["PRESENT","AR","LWP"].includes(x.type)) d.roster++;
      if (["PRESENT","AR"].includes(x.type)) d.present++;

      d.lwp += x.lwp;
      d.leave += x.leave;
      d.late += x.late ? 1 : 0;

      if (x.workMinutes && ["PRESENT","AR"].includes(x.type)) {
        d.minutes += x.workMinutes;
        d.hourDays++;
      }
    });

    return d;
  });

  function draw(id,type,labels,datasets,options) {
    const canvas = $(id);
    if (!canvas) return;

    if (charts[id]) charts[id].destroy();

    charts[id] = new Chart(canvas,{
      type,
      data:{labels,datasets},
      options:Object.assign({
        responsive:true,
        maintainAspectRatio:false,
        plugins:{legend:{position:"bottom"}},
        scales:{y:{beginAtZero:true}}
      },options || {})
    });
  }

  const labels = daily.map(d => d.label);

  draw("trendChart","line",labels,[
    {
      label:"Attendance %",
      data:daily.map(d=>d.roster ? d.present*100/d.roster : 0),
      borderColor:"#16a34a",
      tension:.25
    },
    {
      label:"Absence %",
      data:daily.map(d=>d.roster ? d.lwp*100/d.roster : 0),
      borderColor:"#dc2626",
      tension:.25
    },
    {
      label:"Late %",
      data:daily.map(d=>d.roster ? d.late*100/d.roster : 0),
      borderColor:"#d97706",
      tension:.25
    }
  ],{scales:{y:{beginAtZero:true,max:100}}});

  draw("hoursChart","bar",labels,[
    {
      label:"Average working hours",
      data:daily.map(d=>d.hourDays ? d.minutes/d.hourDays/60 : 0),
      backgroundColor:"#2563eb"
    }
  ]);

  const buckets = [0,0,0,0,0,0];

  list.forEach(e=>e.days.forEach(d=>{
    if(d.inDiff === null) return;

    if(d.inDiff < -15) buckets[0]++;
    else if(d.inDiff <= 0) buckets[1]++;
    else if(d.inDiff <= 15) buckets[2]++;
    else if(d.inDiff <= 30) buckets[3]++;
    else if(d.inDiff <= 60) buckets[4]++;
    else buckets[5]++;
  }));

  draw("punchDistChart","bar",[
    "15+ min early",
    "0-15 min early",
    "0-15 min late",
    "16-30 min late",
    "31-60 min late",
    "60+ min late"
  ],[
    {
      label:"Punch-in count",
      data:buckets,
      backgroundColor:"#0d9488"
    }
  ],{indexAxis:"y"});

  draw("leaveChart","line",labels,[
    {
      label:"Leave",
      data:daily.map(d=>d.leave),
      borderColor:"#7c3aed",
      tension:.25
    },
    {
      label:"LWP",
      data:daily.map(d=>d.lwp),
      borderColor:"#dc2626",
      tension:.25
    }
  ]);
}

function render() {
  const list = filteredEmployees();

  renderKpis(list);
  renderTables(list);
  renderCharts(list);

  $("dashboardContent").hidden = false;
  $("statusBadge").textContent = "Attendance report loaded";
}

function saveReport() {
  localStorage.setItem(KEY,JSON.stringify({
    employees,
    dates,
    fileName:window.attFile || "Saved report"
  }));

  $("saveStatus").textContent = "Report saved in this browser";
}

function uploadFile(file) {
  if (!file) return;

  if (typeof XLSX === "undefined") {
    alert("xlsx.full.min.js load nahi hui. GitHub file check karein.");
    return;
  }

  $("statusBadge").textContent = "Reading " + file.name;

  const reader = new FileReader();

  reader.onload = event => {
    try {
      const workbook = XLSX.read(new Uint8Array(event.target.result),{type:"array"});
      const sheet = workbook.Sheets[workbook.SheetNames[0]];
      const matrix = XLSX.utils.sheet_to_json(sheet,{
        header:1,
        raw:true,
        defval:""
      });

      const result = parseExcel(matrix);

      employees = result.employees;
      dates = result.dates;
      window.attFile = file.name;

      fillSelect("filterShift",employees.flatMap(e=>e.days.map(d=>d.shift)),"All Shifts");
      fillSelect("filterDept",employees.map(e=>e.dept),"All Departments");

      render();
      saveReport();

    } catch (error) {
      console.error(error);
      $("statusBadge").textContent = "Upload error";
      alert("Excel upload error: " + error.message);
    }
  };

  reader.onerror = () => alert("Excel file read nahi ho payi.");
  reader.readAsArrayBuffer(file);
}

document.addEventListener("DOMContentLoaded",() => {
  $("excelInput").addEventListener("change",e => {
    uploadFile(e.target.files[0]);
    e.target.value = "";
  });

  ["filterShift","filterDept","filterWatch"].forEach(id => {
    $(id).addEventListener("change",render);
  });

  $("filterPerson").addEventListener("input",render);

  $("clearSaved").addEventListener("click",() => {
    if (!confirm("Saved attendance report clear karni hai?")) return;

    localStorage.removeItem(KEY);
    employees = [];
    dates = [];

    $("dashboardContent").hidden = true;
    $("statusBadge").textContent = "Ready: Upload Excel Report";
    $("saveStatus").textContent = "Saved report cleared";
  });

  try {
    const saved = JSON.parse(localStorage.getItem(KEY) || "null");

    if (saved && saved.employees && saved.dates) {
      employees = saved.employees;
      dates = saved.dates;
      window.attFile = saved.fileName || "Saved report";

      fillSelect("filterShift",employees.flatMap(e=>e.days.map(d=>d.shift)),"All Shifts");
      fillSelect("filterDept",employees.map(e=>e.dept),"All Departments");

      render();
      $("saveStatus").textContent = "Previous report restored";
    }
  } catch (error) {
    console.warn("Saved report restore error",error);
  }
});

})();
```
