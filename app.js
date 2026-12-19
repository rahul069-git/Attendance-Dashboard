
var rawRecords = [];
var chartInstances = {};

(function () {
  const $ = id => document.getElementById(id);
  const status = $("statusBadge");

  $("excelInput").addEventListener("change", function (e) {
    const file = e.target.files[0];
    if (!file) return;

    status.textContent = "Reading Excel...";
    const reader = new FileReader();

    reader.onload = function (ev) {
      try {
        const wb = XLSX.read(new Uint8Array(ev.target.result), {type:"array"});
        const matrix = XLSX.utils.sheet_to_json(
          wb.Sheets[wb.SheetNames[0]],
          {header:1, defval:""}
        );
        extractMatrix(matrix, file.name);
      } catch (err) {
        console.error(err);
        status.textContent = "Upload error: " + err.message;
      }
    };
    reader.readAsArrayBuffer(file);
  });

  ["filterShift","filterDept","filterWatch","filterPerson"].forEach(id => {
    $(id).addEventListener(id === "filterPerson" ? "input" : "change", applyFilters);
  });
})();

function norm(v) {
  return String(v ?? "").trim().toLowerCase().replace(/[\s_-]+/g,"");
}

function toMin(v) {
  if (v === "" || v == null) return null;
  if (typeof v === "number") return Math.round(v * 1440);
  const m = String(v).trim().match(/^(-?\d{1,3}):([0-5]\d)(?::([0-5]\d))?$/);
  return m ? Number(m[1])*60 + Number(m[2]) : null;
}

function fmtHours(m) {
  if (!isFinite(m) || m <= 0) return "0:00";
  let h = Math.floor(m/60), min = Math.round(m%60);
  if (min === 60) { h++; min = 0; }
  return h + ":" + String(min).padStart(2,"0");
}

function isDateHeader(v) {
  return /^\d{1,2}(?:st|nd|rd|th)?\s+[A-Za-z]{3,}$/i.test(String(v).trim());
}

function classifyStatus(value) {
  const st = String(value ?? "").trim().toUpperCase().replace(/\s+/g,"");
  if (!st) return null;

  if (["O/O","WO","WEEKOFF"].includes(st))
    return {type:"WO",present:0,absent:0,leave:0};

  if (["H/H","H","HOLIDAY"].includes(st))
    return {type:"HOLIDAY",present:0,absent:0,leave:0};

  const parts = st.split("/");
  const weight = 1 / parts.length;
  let present=0, absent=0, leave=0, leaveType="";

  parts.forEach(p => {
    if (p === "P") present += weight;
    else if (p === "A" || p === "AR") absent += weight;
    else if (["SL","CL","PL","PLCF","CO"].includes(p)) {
      leave += weight;
      if (p === "SL" || p === "CL" || p === "CO") leaveType=p;
      else if (!leaveType) leaveType="PL";
    }
  });

  if (!present && !absent && !leave) return {type:"OTHER",present:0,absent:0,leave:0};
  return {type:"WORK",present,absent,leave,leaveType};
}

function extractMatrix(matrix, fileName) {
  const headerIndex = matrix.findIndex(row => {
    const s = row.join("|").toLowerCase();
    return s.includes("punch") && s.includes("code");
  });
  if (headerIndex < 0) throw Error("Punch Type / Emp Code header not found.");

  const headers = matrix[headerIndex].map(v => String(v ?? "").trim());
  const col = {
    punch: headers.findIndex(v => norm(v).includes("punch")),
    code: headers.findIndex(v => norm(v).includes("empcode")),
    name: headers.findIndex(v => norm(v).includes("empname")),
    dept: headers.findIndex(v => norm(v).includes("department"))
  };

  // Only date columns: 01st Nov, 02nd Nov ... 30th Nov.
  const dateCols = [];
  headers.forEach((h,i) => {
    if (isDateHeader(h)) dateCols.push({index:i,label:h});
  });
  if (!dateCols.length) throw Error("No date columns found.");

  const employees = {};
  let currentCode="", currentName="", currentDept="General";

  for (let r=headerIndex+1; r<matrix.length; r++) {
    const row = matrix[r] || [];
    const code = String(row[col.code] ?? "").trim();
    const punch = norm(row[col.punch]);

    if (code) {
      currentCode=code;
      if (col.name >= 0 && row[col.name]) currentName=String(row[col.name]).trim();
      if (col.dept >= 0 && row[col.dept]) currentDept=String(row[col.dept]).trim();
    }
    if (!currentCode || !punch) continue;

    if (!employees[currentCode]) employees[currentCode]={
      code:currentCode,name:currentName || currentCode,
      dept:currentDept,rows:{}
    };
    employees[currentCode].rows[punch]=row;
  }

  rawRecords=[];
  const shifts=new Set(), departments=new Set();

  Object.values(employees).forEach(emp => {
    const rows=emp.rows;
    const shiftRow=rows.shifttime || [];
    const inRow=rows.in || [];
    const outRow=rows.out || [];
    const hoursRow=rows.totalhours || [];
    const statusRow=rows.attendancestatus || [];

    departments.add(emp.dept);

    dateCols.forEach((date,di) => {
      const c=date.index;
      const st=classifyStatus(statusRow[c]);
      if (!st || st.type==="OTHER" || st.type==="HOLIDAY") return;

      const shift=String(shiftRow[c] ?? "").trim() || "General";
      const times=shift.split("-");
      const start=times.length===2 ? toMin(times[0]) : null;
      const end=times.length===2 ? toMin(times[1]) : null;
      const night=start!==null && end!==null && end<start;

      const pin=toMin(inRow[c]);
      const pout=toMin(outRow[c]);
      let mins=toMin(hoursRow[c]);

      if ((mins===null || mins<=0) && pin!==null && pout!==null) {
        const adjusted=(night && pout<pin) ? pout+1440 : pout;
        if (adjusted>pin) mins=adjusted-pin;
      }
      if (mins===null || mins<0) mins=0;

      let judged=st.present>0 && start!==null && pin!==null;
      let late=false, early=false, diff=null;

      if (judged) {
        let adjustedPin=(night && pin<720) ? pin+1440 : pin;
        diff=adjustedPin-start;
        late=diff>10;
      }

      if (st.present>0 && end!==null && pout!==null) {
        const shiftEnd=night ? end+1440 : end;
        const actualOut=(night && pout<720) ? pout+1440 : pout;
        early=actualOut<shiftEnd;
      }

      shifts.add(shift);
      rawRecords.push({
        code:emp.code,name:emp.name,dept:emp.dept,
        dateLabel:date.label,dateIndex:di,shift,
        type:st.type,present:st.present,absent:st.absent,
        leave:st.leave,leaveType:st.leaveType || "",
        judged,late,early,startDifference:diff,workMinutes:mins
      });
    });
  });

  fillSelect("filterShift",[...shifts],"All Shifts");
  fillSelect("filterDept",[...departments],"All Departments");

  document.getElementById("statusBadge").textContent =
    "Loaded: "+fileName+" ("+Object.keys(employees).length+
    " employees, "+rawRecords.length+" attendance records)";

  document.getElementById("subSummary").textContent =
    Object.keys(employees).length+" employees • "+dateCols.length+
    " dates • "+rawRecords.length+" attendance records loaded";

  applyFilters();
}

function fillSelect(id,values,label) {
  const select=document.getElementById(id);
  const previous=select.value;
  select.innerHTML="";
  const first=document.createElement("option");
  first.value="ALL";
  first.textContent=label;
  select.appendChild(first);

  values.sort().forEach(v => {
    const op=document.createElement("option");
    op.value=v; op.textContent=v;
    select.appendChild(op);
  });
  if ([...select.options].some(o=>o.value===previous)) select.value=previous;
}

function applyFilters() {
  const shift=document.getElementById("filterShift").value;
  const dept=document.getElementById("filterDept").value;
  const person=document.getElementById("filterPerson").value.toLowerCase().trim();
  const watch=document.getElementById("filterWatch").value;

  const filtered=rawRecords.filter(r =>
    (shift==="ALL" || r.shift===shift) &&
    (dept==="ALL" || r.dept===dept) &&
    (!person || r.name.toLowerCase().includes(person) || r.code.toLowerCase().includes(person))
  );
  renderDash(filtered,watch);
}

function pct(a,b) { return b ? a/b*100 : 0; }
function setText(id,v) {
  const el=document.getElementById(id);
  if(el) el.textContent=v;
}
function cell(v) {
  const td=document.createElement("td");
  td.textContent=v;
  return td;
}
function barCell(v,color) {
  const td=document.createElement("td");
  const p=Math.max(0,Math.min(100,v));
  td.innerHTML='<div class="bar-cell"><div class="bar-bg"><div class="bar-fill" style="width:'+p+'%;background:'+color+'"></div></div><b>'+p.toFixed(1)+'%</b></div>';
  return td;
}
function addRow(body,cells) {
  const tr=document.createElement("tr");
  cells.forEach(c=>tr.appendChild(c));
  body.appendChild(tr);
}

function renderDash(records,watchMode) {
  const t={roster:0,present:0,absent:0,leave:0,judged:0,late:0,early:0,onTime:0,minutes:0,hourDays:0,weekoff:0};
  const employees={},shifts={},days={};
  const buckets=[0,0,0,0,0,0];

  records.forEach(r=>{
    if(!employees[r.code]) employees[r.code]={
      code:r.code,name:r.name,dept:r.dept,shifts:{},
      roster:0,present:0,absent:0,leave:0,judged:0,
      late:0,early:0,onTime:0,minutes:0,hourDays:0,weekoff:0,
      sl:0,cl:0,pl:0
    };
    const e=employees[r.code];

    if(r.type==="WO") {
      e.weekoff++; t.weekoff++;
      return;
    }

    e.shifts[r.shift]=true;
    if(!shifts[r.shift]) shifts[r.shift]={
      roster:0,present:0,absent:0,leave:0,judged:0,
      late:0,early:0,onTime:0,minutes:0,hourDays:0
    };
    if(!days[r.dateIndex]) days[r.dateIndex]={
      label:r.dateLabel,roster:0,present:0,absent:0,
      leave:0,judged:0,late:0,early:0,minutes:0,hourDays:0
    };

    const s=shifts[r.shift],d=days[r.dateIndex];
    ["roster"].forEach(k=>{t[k]++;e[k]++;s[k]++;d[k]++;});
    ["present","absent","leave"].forEach(k=>{
      t[k]+=r[k];e[k]+=r[k];s[k]+=r[k];d[k]+=r[k];
    });

    if(r.leaveType==="SL") e.sl+=r.leave;
    else if(r.leaveType==="CL") e.cl+=r.leave;
    else if(r.leave>0) e.pl+=r.leave;

    if(r.judged) {
      t.judged++;e.judged++;s.judged++;d.judged++;
      if(r.late){t.late++;e.late++;s.late++;d.late++;}
      if(r.early){t.early++;e.early++;s.early++;d.early++;}
      if(!r.late && !r.early){t.onTime++;e.onTime++;s.onTime++;}
      if(r.startDifference!==null) {
        const x=r.startDifference;
        if(x < -15) buckets[0]++;
        else if(x<=0) buckets[1]++;
        else if(x<=15) buckets[2]++;
        else if(x<=30) buckets[3]++;
        else if(x<=60) buckets[4]++;
        else buckets[5]++;
      }
      if(r.workMinutes>0) {
        t.minutes+=r.workMinutes;t.hourDays++;
        e.minutes+=r.workMinutes;e.hourDays++;
        s.minutes+=r.workMinutes;s.hourDays++;
        d.minutes+=r.workMinutes;d.hourDays++;
      }
    }
  });

  const emp=Object.values(employees);
  setText("kpiAtt",pct(t.present,t.roster).toFixed(1)+"%");
  setText("kpiPunc",pct(t.onTime,t.judged).toFixed(1)+"%");
  setText("kpiLate",pct(t.late,t.judged).toFixed(1)+"%");
  setText("kpiEarly",pct(t.early,t.judged).toFixed(1)+"%");
  setText("kpiAbs",pct(t.absent,t.roster).toFixed(1)+"%");
  setText("kpiLeave",pct(t.leave,t.roster).toFixed(1)+"%");
  setText("kpiPaid",emp.length?(emp.reduce((a,e)=>a+e.present+e.leave+e.weekoff,0)/emp.length).toFixed(1):"0.0");
  setText("kpiHours",fmtHours(t.hourDays?t.minutes/t.hourDays:0));

  setText("subAtt",t.present.toFixed(1)+" present days / "+t.roster+" rostered days");
  setText("subPunc",t.onTime+" on-time days / "+t.judged+" judged punch-ins");
  setText("subLate",t.late+" late days / "+t.judged+" judged punch-ins (10m grace)");
  setText("subEarly",t.early+" early exits / "+t.judged+" judged days");
  setText("subAbs",t.absent.toFixed(1)+" absent days / "+t.roster+" rostered days");
  setText("subLeave",t.leave.toFixed(1)+" leave days (SL / CL / PL / CO)");

  renderShiftTable(shifts);
  renderTeamTable(emp,watchMode);
  renderCharts(days,buckets);
}

function renderShiftTable(shifts) {
  const body=document.getElementById("shiftBody");
  body.innerHTML="";
  Object.keys(shifts).sort().forEach(key=>{
    const s=shifts[key];
    addRow(body,[
      cell(key),cell(s.roster),
      barCell(pct(s.present,s.roster),"#16a34a"),
      barCell(pct(s.onTime,s.judged),"#2563eb"),
      cell(s.late),cell(s.early),cell(s.absent.toFixed(1)),
      cell(s.leave.toFixed(1)),
      cell(fmtHours(s.hourDays?s.minutes/s.hourDays:0))
    ]);
  });
  if(!Object.keys(shifts).length)
    body.innerHTML='<tr><td colspan="9">No matching records</td></tr>';
}

function renderTeamTable(employees,watchMode) {
  const body=document.getElementById("teamBody");
  body.innerHTML="";
  let list=employees.map(e=>{
    e.attPct=pct(e.present,e.roster);
    e.puncPct=pct(e.onTime,e.judged);
    e.paid=e.present+e.leave+e.weekoff;
    return e;
  });
  if(watchMode==="WATCH")
    list=list.filter(e=>e.puncPct<50 || e.attPct<80);

  list.sort((a,b)=>a.name.localeCompare(b.name));
  setText("watchCountText",list.length+" employees shown");

  list.forEach(e=>{
    const remarks=[];
    if(e.attPct<80) remarks.push("Low attendance");
    if(e.puncPct<50) remarks.push("Punctuality watch");
    if(!remarks.length) remarks.push("OK");

    addRow(body,[
      cell(e.code),cell(e.name),cell(e.dept),
      cell(Object.keys(e.shifts).join(", ")),
      cell(e.roster),barCell(e.attPct,"#16a34a"),
      barCell(e.puncPct,"#2563eb"),
      cell(e.late),cell(e.early),
      cell("SL "+e.sl.toFixed(1)+" / CL "+e.cl.toFixed(1)+" / PL "+e.pl.toFixed(1)),
      cell(e.leave.toFixed(1)),cell(e.absent.toFixed(1)),
      cell(e.paid.toFixed(1)),
      cell(fmtHours(e.hourDays?e.minutes/e.hourDays:0)),
      cell(remarks.join(" • "))
    ]);
  });

  if(!list.length)
    body.innerHTML='<tr><td colspan="15">No employees match this view.</td></tr>';
}

function renderCharts(days,buckets) {
  if(typeof Chart==="undefined") return;
  const ordered=Object.keys(days).map(Number).sort((a,b)=>a-b).map(k=>days[k]);
  const labels=ordered.map(d=>d.label);

  makeChart("trendChart","line",labels,[
    {label:"Attendance %",data:ordered.map(d=>pct(d.present,d.roster)),borderColor:"#16a34a",tension:.25},
    {label:"Absence %",data:ordered.map(d=>pct(d.absent,d.roster)),borderColor:"#dc2626",tension:.25},
    {label:"Late %",data:ordered.map(d=>pct(d.late,d.judged)),borderColor:"#d97706",tension:.25}
  ],{scales:{y:{beginAtZero:true,max:100}}});

  makeChart("hoursChart","bar",labels,[
    {label:"Average hours per present day",data:ordered.map(d=>d.hourDays?d.minutes/d.hourDays/60:0),backgroundColor:"#2563eb"}
  ]);

  makeChart("punchDistChart","bar",[
    "15+ min early","0-15 min early","0-15 min late",
    "16-30 min late","31-60 min late","60+ min late"
  ],[{label:"Punch-in count",data:buckets,backgroundColor:"#0d9488"}],
  {indexAxis:"y"});

  makeChart("weekdayChart","line",labels,[
    {label:"Leave days",data:ordered.map(d=>d.leave),borderColor:"#7c3aed",tension:.25},
    {label:"Absent days",data:ordered.map(d=>d.absent),borderColor:"#dc2626",tension:.25}
  ]);
}

function makeChart(id,type,labels,datasets,extra) {
  const canvas=document.getElementById(id);
  if(!canvas) return;
  if(chartInstances[id]) chartInstances[id].destroy();

  chartInstances[id]=new Chart(canvas.getContext("2d"),{
    type,
    data:{labels,datasets},
    options:Object.assign({
      responsive:true,maintainAspectRatio:false,
      interaction:{mode:"index",intersect:false},
      plugins:{legend:{display:true,position:"bottom"}},
      scales:{y:{beginAtZero:true}}
    },extra||{})
  });
}
