'use strict';
const GRACE=10, KEY='attendance_dashboard_fixed_v1', PERF_KEY='attendance_performance_v1';
const SHIFTS={A:[420,960],G:[480,1020],B:[840,1380],D:[1200,300],C:[1320,420]};
let records=[],performanceRecords=[],performanceReportMonth="",charts={};
const $=id=>document.getElementById(id), esc=v=>String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const mins=v=>{if(v==null||v==='')return null;let m=String(v).match(/^(\d{1,3}):(\d{2})/);if(m)return +m[1]*60 + +m[2];if(typeof v==='number'&&v>0&&v<1)return Math.round(v*1440);return null};
const hh=v=>v==null?'—':Math.floor(v/60)+':'+String(Math.round(v%60)).padStart(2,'0');
const pct=(a,b)=>b?100*a/b:0;
const fmt=v=>v.toFixed(1)+'%';
function shiftOf(v){let m=String(v||'').match(/(\d{1,2}):\d\d\s*[-–]/);if(m)return ({7:'A',8:'G',14:'B',20:'D',22:'C'})[+m[1]]||'OTHER';return /^[ABCDG]$/.test(String(v||''))?String(v):'OTHER'}
function statusOf(v){let s=String(v||'').trim().toUpperCase();if(!s)return 'UNKNOWN';if(s==='O/O'||s==='OFF'||s==='WO')return 'OFF';if(s==='H/H'||s==='H')return 'H';if(s.includes('/'))return s;if(s==='CO'||s==='COFF')return 'C-OFF';if(s==='PLCF')return 'PLCF';if(s==='A')return 'A/A';return s}
function weights(s){const map={P:[1,0,0,0],AR:[1,0,0,1],A:[0,1,0,0],LWP:[0,1,0,0],CL:[0,0,1,0],SL:[0,0,1,0],PL:[0,0,1,0],PLCF:[0,0,1,0],CO:[0,0,1,0],'C-OFF':[0,0,1,0],OFF:[0,0,0,0],O:[0,0,0,0],H:[0,0,0,0]};let parts=s.split('/');let sums=[0,0,0,0];for(const p of parts){let a=map[p]||[0,0,0,0];a.forEach((v,i)=>sums[i]+=v/parts.length)}return sums}
function parseMatrix(matrix,filename){let h=matrix.findIndex(r=>String(r[1]||'').toLowerCase().includes('punch type')&&String(r[2]||'').toLowerCase().includes('emp code'));if(h<0)return [];
let header=matrix[h], cols=[];let year=(filename.match(/20\d{2}/)||[])[0]||(filename.match(/(?:november|nov|october|december|january|february|march|april|may|june|july|august|september)\s*[- ]*(\d{2})(?!\d)/i)||[])[1];year=year?(year.length===2?'20'+year:year):'2026';
const months={jan:1,feb:2,mar:3,apr:4,may:5,jun:6,jul:7,aug:8,sep:9,oct:10,nov:11,dec:12};
header.forEach((v,i)=>{let m=String(v||'').match(/^(\d{1,2})(?:st|nd|rd|th)?\s*([a-z]{3})/i);if(m&&months[m[2].toLowerCase()])cols.push([i,year+'-'+String(months[m[2].toLowerCase()]).padStart(2,'0')+'-'+m[1].padStart(2,'0')])});if(!cols.length)return [];
let people=new Map();for(let i=h+1;i<matrix.length;i++){let r=matrix[i],code=String(r[2]||'').trim(),type=String(r[1]||'').trim().toLowerCase();if(!code||!type)continue;if(!people.has(code))people.set(code,{code,name:String(r[3]||code),dept:String(r[4]||'General'),rows:{}});let p=people.get(code);p.rows[type]=r}
let out=[];for(const p of people.values()){let get=(type,i)=>p.rows[type]?.[i]??'';for(const [col,date] of cols){let st=statusOf(get('attendance status',col)),shift=shiftOf(get('shifttime',col)),inTime=mins(get('in',col)),outTime=mins(get('out',col)),work=mins(get('total hours',col));let w=weights(st),cfg=SHIFTS[shift];let late=null,early=null,diff=null;
if(cfg&&inTime!==null&&w[0]>0){diff=inTime-cfg[0];if(diff < -720)diff+=1440;if(diff>720)diff-=1440;late=Math.max(0,diff-GRACE)}
if(cfg&&outTime!==null&&w[0]>0){let end=cfg[1],actual=outTime;if(end<cfg[0]&&actual<720)actual+=1440;early=Math.max(0,end+(end<cfg[0]?1440:0)-actual);if(early>720)early=null}
out.push({empCode:p.code,empName:p.name,dept:p.dept,date,shift,status:st,weights:w,inTime:inTime===null?'':hh(inTime),outTime:outTime===null?'':hh(outTime),workMins:work||0,lateMins:late,earlyMins:early,inDiff:diff});}}
return out}
function parseDaily(matrix){let hi=matrix.findIndex(r=>r.some(c=>/^emp(?:loyee)?\s*code$/i.test(String(c)))&&r.some(c=>/^date$/i.test(String(c))));if(hi<0)return [];let heads=matrix[hi].map(x=>String(x).toLowerCase().trim()),idx=(...names)=>heads.findIndex(x=>names.includes(x));let c=idx('emp code','employee code'),n=idx('emp name','employee name','name'),d=idx('date'),s=idx('status','attendance status'),sh=idx('shift'),dept=idx('department','dept'),ii=idx('in','in time'),oo=idx('out','out time'),ww=idx('total hours','worked hours');return matrix.slice(hi+1).flatMap(r=>{let date=String(r[d]||'');if(!/^\d{4}-\d\d-\d\d$/.test(date)){let m=date.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/);if(!m)return [];date=m[3]+'-'+m[2].padStart(2,'0')+'-'+m[1].padStart(2,'0')}let status=statusOf(r[s]),shift=shiftOf(r[sh]),w=weights(status),tin=mins(r[ii]),tout=mins(r[oo]),cfg=SHIFTS[shift],diff=cfg&&tin!=null?((tin-cfg[0]+2160)%1440)-720:null;return [{empCode:String(r[c]||''),empName:String(r[n]||''),dept:String(r[dept]||'General'),date,status,shift,weights:w,inTime:tin==null?'':hh(tin),outTime:tout==null?'':hh(tout),workMins:mins(r[ww])||0,inDiff:diff,lateMins:diff==null?null:Math.max(0,diff-GRACE),earlyMins:cfg&&tout!=null?Math.max(0,((cfg[1]-tout+2160)%1440)-720):null}]})}
function loadRecords(arr,persist=true){let merged=new Map(records.map(r=>[String(r.empCode)+'|'+String(r.date),r]));arr.filter(r=>r.date&&r.empCode).forEach(r=>merged.set(String(r.empCode)+'|'+String(r.date),{...r,weights:r.weights||weights(r.status)}));records=[...merged.values()];let dates=records.map(r=>r.date).sort();$('filterFrom').value=dates[0]||'';$('filterTo').value=dates.at(-1)||'';const opts=(id,items,label)=>{$(id).innerHTML='<option value="ALL">All '+label+'</option>'+items.map(([v,t])=>'<option value="'+esc(v)+'">'+esc(t)+'</option>').join('')};opts('filterDept',[...new Set(records.map(r=>r.dept))].sort().map(v=>[v,v]),'Departments');$('filterEmp').value='';$('reportRangeText').textContent=records.length+' daily records loaded | '+(dates[0]||'')+' to '+(dates.at(-1)||'');if(persist){try{localStorage.setItem(KEY,JSON.stringify(records))}catch(e){console.warn('Storage full; export data.json for persistence')}}renderDashboard()}
function filtered(){let from=$('filterFrom').value,to=$('filterTo').value,sh=$('filterShift').value,d=$('filterDept').value,q=$('filterEmp').value.trim().toLowerCase();return records.filter(r=>(!from||r.date>=from)&&(!to||r.date<=to)&&(sh==='ALL'||r.shift===sh)&&(d==='ALL'||r.dept===d)&&(!q||String(r.empCode).toLowerCase().includes(q)||String(r.empName).toLowerCase().includes(q)))}
function stats(rs){let x={rostered:0,present:0,ar:0,absent:0,leave:0,offDays:0,lateDays:0,earlyDays:0,judgedIn:0,judgedOut:0,good:0,total:0,workDays:0};for(let r of rs){let w=r.weights||weights(r.status);if(String(r.status||'').toUpperCase()==='OFF')x.offDays+=1;x.rostered+=w[0]+w[1]+w[2];x.present+=w[0];x.absent+=w[1];x.leave+=w[2];x.ar+=w[3];if(w[0]){if(r.workMins>0){x.total+=r.workMins;x.workDays+=w[0]}if(r.lateMins!=null){x.judgedIn+=w[0];if(r.lateMins>0)x.lateDays+=w[0]}if(r.earlyMins!=null){x.judgedOut+=w[0];if(r.earlyMins>0)x.earlyDays+=w[0]}if(r.lateMins!=null&&r.earlyMins!=null&&r.lateMins===0&&r.earlyMins===0)x.good+=w[0]}}x.attPct=pct(x.present,x.rostered);x.puncPct=pct(x.good,Math.min(x.judgedIn,x.judgedOut));x.latePct=pct(x.lateDays,x.judgedIn);x.earlyPct=pct(x.earlyDays,x.judgedOut);x.absPct=pct(x.absent,x.rostered);x.leavePct=pct(x.leave,x.rostered);x.arPct=pct(x.ar,x.rostered);x.avgMins=x.workDays?x.total/x.workDays:0;return x}
function chart(id,type,labels,datasets,opts={}){if(typeof Chart==='undefined')return;if(charts[id])charts[id].destroy();charts[id]=new Chart($(id),{type,data:{labels,datasets},options:{responsive:true,maintainAspectRatio:false,plugins:{legend:{position:'bottom'}},...opts}})}
function renderDashboard(){let rs=filtered(),s=stats(rs);[['kpiAttendance',s.attPct],['kpiPunctuality',s.puncPct],['kpiLate',s.latePct],['kpiEarly',s.earlyPct],['kpiAbsent',s.absPct],['kpiLeave',s.leavePct],['kpiAR',s.arPct]].forEach(([id,v])=>$(id).textContent=fmt(v));$('kpiAvgHours').textContent=hh(s.avgMins);$('kpiOffDays').textContent=s.offDays.toFixed(1);$('kpiLwpDays').textContent=s.absent.toFixed(1);$('kpiLateSub').textContent=s.lateDays+' of '+s.judgedIn+' judged punch-ins';$('kpiEarlySub').textContent=s.earlyDays+' of '+s.judgedOut+' judged punch-outs';$('kpiARSub').textContent=s.ar+' AR-equivalent days';
let byMonth={};rs.forEach(r=>(byMonth[r.date.slice(0,7)]??=[]).push(r));let ms=Object.keys(byMonth).sort(),ss=ms.map(m=>stats(byMonth[m]));chart('chartTrend','line',ms,[['Attendance', 'attPct','#2563eb'],['Punctuality','puncPct','#16a34a'],['Absenteeism','absPct','#dc2626']].map(([label,key,color])=>({label,data:ss.map(s=>s[key]),borderColor:color,backgroundColor:color})));chart('chartHours','bar',ms,[{label:'Average hours',data:ss.map(s=>s.avgMins/60),backgroundColor:'#0ea5e9'}]);let buckets=[0,0,0,0];rs.forEach(r=>{if(r.inDiff==null||!(r.weights||weights(r.status))[0])return;buckets[r.inDiff< -5?0:r.inDiff<=10?1:r.inDiff<=30?2:3]++});chart('chartPunchDist','bar',['Early >5m','On time','Late 11–30m','Late >30m'],[{label:'Punch-ins',data:buckets,backgroundColor:['#38bdf8','#16a34a','#f59e0b','#dc2626']}]);let weekdays=Array.from({length:7},()=>[]);rs.forEach(r=>weekdays[new Date(r.date+'T00:00:00').getDay()].push(r));chart('chartWeekday','bar',['Sun','Mon','Tue','Wed','Thu','Fri','Sat'],[{label:'Leave + absent %',data:weekdays.map(a=>{let z=stats(a);return pct(z.leave+z.absent,z.rostered)}),backgroundColor:'#8b5cf6'}]);
const row=(cells)=>'<tr>'+cells.map(c=>'<td>'+c+'</td>').join('')+'</tr>';let shiftRows=['A','G','B','D','C','OTHER'].map(sh=>{let sub=rs.filter(r=>r.shift===sh);if(!sub.length)return '';let z=stats(sub);return row(['Shift '+sh,z.rostered.toFixed(1),fmt(z.attPct),fmt(z.puncPct),z.lateDays.toFixed(1),z.earlyDays.toFixed(1),z.absent.toFixed(1),z.leave.toFixed(1),z.ar.toFixed(1),hh(z.avgMins)])}).join('');$('shiftTableBody').innerHTML=shiftRows||'<tr><td>No data</td></tr>';
let emp=new Map();rs.forEach(r=>{if(!emp.has(r.empCode))emp.set(r.empCode,[]);emp.get(r.empCode).push(r)});$('scorecardTableBody').innerHTML=[...emp.values()].sort((a,b)=>a[0].empName.localeCompare(b[0].empName)).map(a=>{let z=stats(a),r=a[0];return row([esc(r.empCode),esc(r.empName),esc(r.dept),fmt(z.attPct),fmt(z.puncPct),z.lateDays.toFixed(1),z.earlyDays.toFixed(1),z.ar.toFixed(1),z.leave.toFixed(1),z.absent.toFixed(1),hh(z.avgMins)])}).join('');let dates=[...new Set(rs.map(r=>r.date))].sort();$('registerHead').innerHTML='<tr>'+['Code','Name','Department',...dates.map(d=>d.slice(5))].map(x=>'<th>'+esc(x)+'</th>').join('')+'</tr>';$('registerBody').innerHTML=[...emp.values()].sort((a,b)=>a[0].empName.localeCompare(b[0].empName)).map(a=>{let r=a[0],map=new Map(a.map(t=>[t.date,t]));return row([esc(r.empCode),esc(r.empName),esc(r.dept),...dates.map(d=>{let v=map.get(d);return v?'<span title="'+esc([v.status,v.shift,'IN '+v.inTime,'OUT '+v.outTime,'Hours '+hh(v.workMins)].join(' | '))+'" class="badge st-'+esc(v.status.split('/')[0])+'">'+esc(v.status==='P/P'?v.shift:v.status)+'</span>':'–'})])}).join('')}
function numVal(v){if(v==null||v==='')return 0;if(typeof v==='number')return Number.isFinite(v)?v:0;let n=Number(String(v).replace(/[% ,]/g,'').trim());return Number.isFinite(n)?n:0}
function pctVal(v){if(v==null||v==='')return null;let raw=String(v).trim();return raw.includes('%')?numVal(raw):numVal(v)*100}
function parsePerformance(matrix,filename){let hi=matrix.findIndex(r=>String(r[1]||'').trim().toLowerCase()==='empcode'&&String(r[2]||'').trim().toLowerCase()==='empname');if(hi<0)return [];let heads=matrix[hi].map(v=>String(v||'').trim().toLowerCase()),ix=(...names)=>heads.findIndex(v=>names.includes(v));let c={code:ix('empcode','emp code','employee code'),name:ix('empname','emp name','employee name'),dept:ix('sub-department','sub department','department'),units:ix('total units'),adj:ix('total adjustment'),prod:ix('productivity (%)','productivity'),eff:ix('efficiency (%)','efficiency'),present:ix('present day','present days'),leaves:ix('planned leaves','planned leave'),lwp:ix('lwp'),score:ix('perf score (%)','performance score (%)'),remarks:ix('remarks')};if(c.code<0||c.name<0)return [];let monthMatch=filename.match(/(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[-_ ]?(20\d{2})/i),monthMap={jan:'01',feb:'02',mar:'03',apr:'04',may:'05',jun:'06',jul:'07',aug:'08',sep:'09',oct:'10',nov:'11',dec:'12'};let reportMonth=monthMatch?monthMatch[2]+'-'+monthMap[monthMatch[1].slice(0,3).toLowerCase()]:(filename.match(/20\d{2}[-_](0[1-9]|1[0-2])/)||[]).slice(0,3).join('-');performanceReportMonth=reportMonth||'';return matrix.slice(hi+1).filter(r=>r[c.code]&&r[c.name]).map(r=>({reportMonth:performanceReportMonth,empCode:String(r[c.code]).trim(),empName:String(r[c.name]).trim(),dept:String(r[c.dept]??'Unassigned').trim()||'Unassigned',units:numVal(r[c.units]),adjustment:numVal(r[c.adj]),productivity:pctVal(r[c.prod]),efficiency:pctVal(r[c.eff]),present:numVal(r[c.present]),leaves:numVal(r[c.leaves]),lwp:numVal(r[c.lwp]),score:pctVal(r[c.score])||0,remarks:String(r[c.remarks]??'')}))}
function filteredPerformance(){let from=$('perfFrom').value,to=$('perfTo').value,dept=$('perfDept').value,q=$('perfSearch').value.trim().toLowerCase();return performanceRecords.filter(r=>{let start=r.reportMonth?r.reportMonth+'-01':'',end=start?new Date(Number(r.reportMonth.slice(0,4)),Number(r.reportMonth.slice(5,7)),0).toISOString().slice(0,10):'';return (!start||(!from||end>=from)&&(!to||start<=to))&&(dept==='ALL'||r.dept===dept)&&(!q||r.empCode.toLowerCase().includes(q)||r.empName.toLowerCase().includes(q))})}
function loadPerformance(arr,persist=true,month=''){let incoming=arr.map(r=>({...r,reportMonth:r.reportMonth||month||performanceReportMonth||''}));let merged=new Map(performanceRecords.map(r=>[(r.reportMonth||'')+'|'+r.empCode,r]));incoming.forEach(r=>merged.set((r.reportMonth||'')+'|'+r.empCode,r));performanceRecords=[...merged.values()];performanceReportMonth=month||performanceReportMonth;let months=performanceRecords.map(r=>r.reportMonth).filter(Boolean).sort();if(months.length){$('perfFrom').value=months[0]+'-01';$('perfTo').value=new Date(Number(months.at(-1).slice(0,4)),Number(months.at(-1).slice(5,7)),0).toISOString().slice(0,10)}let depts=[...new Set(performanceRecords.map(r=>r.dept))].sort();$('perfDept').innerHTML='<option value="ALL">All Sub-departments</option>'+depts.map(d=>'<option value="'+esc(d)+'">'+esc(d)+'</option>').join('');$('perfSearch').value='';if(persist){try{localStorage.setItem(PERF_KEY,JSON.stringify({month:performanceReportMonth,records:performanceRecords}))}catch(e){console.warn('Performance data too large for local storage')}}renderPerformance()}
function renderPerformance(){let rs=filteredPerformance(),sum=k=>rs.reduce((a,r)=>a+(Number(r[k])||0),0),avg=k=>{let vals=rs.map(r=>r[k]).filter(v=>v!=null&&Number.isFinite(Number(v)));return vals.length?vals.reduce((a,b)=>a+Number(b),0)/vals.length:0};const set=(id,v)=>$(id).textContent=v;set('perfUnits',Math.round(sum('units')).toLocaleString('en-IN'));set('perfAdjustment',Math.round(sum('adjustment')).toLocaleString('en-IN'));set('perfProductivity',avg('productivity').toFixed(1)+'%');set('perfEfficiency',avg('efficiency').toFixed(1)+'%');set('perfPresent',sum('present').toFixed(1));set('perfLeaves',sum('leaves').toFixed(1));set('perfLwp',sum('lwp').toFixed(1));let ranked=[...rs].sort((a,b)=>b.score-a.score);let top=ranked[0];set('perfTopName',top?top.empName:'No matching employee');set('perfTopMeta',top?top.empCode+' • '+top.dept:'Adjust filters or upload performance data');set('perfTopScore',top?top.score.toFixed(1)+'%':'—');set('perfTableSub',rs.length+' employees'+(performanceReportMonth?' • Report month: '+performanceReportMonth:''));$('perfTableBody').innerHTML=ranked.map(r=>'<tr><td>'+esc(r.empCode)+'</td><td>'+esc(r.empName)+'</td><td>'+esc(r.dept)+'</td><td>'+r.units.toLocaleString('en-IN')+'</td><td>'+r.adjustment.toLocaleString('en-IN')+'</td><td>'+(r.productivity==null?'—':r.productivity.toFixed(1)+'%')+'</td><td>'+(r.efficiency==null?'—':r.efficiency.toFixed(1)+'%')+'</td><td>'+r.present.toFixed(1)+'</td><td>'+r.leaves.toFixed(1)+'</td><td>'+r.lwp.toFixed(1)+'</td><td><strong>'+r.score.toFixed(1)+'%</strong></td><td>'+esc(r.remarks)+'</td></tr>').join('')||'<tr><td colspan="12">No performance records match these filters</td></tr>';let groups={};rs.forEach(r=>{if(r.productivity!=null)(groups[r.dept]??=[]).push(r.productivity)});let labels=Object.keys(groups).sort(),values=labels.map(k=>groups[k].reduce((a,b)=>a+b,0)/groups[k].length);chart('perfDeptChart','bar',labels,[{label:'Productivity (%)',data:values,backgroundColor:'#2563eb'}],{scales:{y:{beginAtZero:true,max:100}}});let top10=ranked.slice(0,10).reverse();chart('perfTopChart','bar',top10.map(r=>r.empName),[{label:'Performance score (%)',data:top10.map(r=>r.score),backgroundColor:'#16a34a'}],{indexAxis:'y',scales:{x:{beginAtZero:true,max:100}}})}
const HOURLY_MASTER={"Wax S/F":{"step":"Wax S/F","dept":"Emax"},"[R] Wax S/F":{"step":"Wax S/F","dept":"Emax"},"Washing":{"step":"Washing","dept":"Washing"},"Washing & ETCH":{"step":"Washing","dept":"Washing"},"[R] Washing":{"step":"Washing","dept":"Washing"},"[A] Washing":{"step":"Washing","dept":"Washing"},"[R] Washing & ETCH":{"step":"Washing","dept":"Washing"},"[A] Washing & ETCH":{"step":"Washing","dept":"Washing"},"Thermopressing":{"step":"Thermopressing","dept":"Removable"},"[R] Thermopressing":{"step":"Thermopressing","dept":"Removable"},"[A] Thermopressing":{"step":"Thermopressing","dept":"Removable"},"Stain & Glaze":{"step":"Stain & Glaze","dept":"Stain & Glaze"},"[R] Stain & Glaze":{"step":"Stain & Glaze","dept":"Stain & Glaze"},"[A] Stain & Glaze":{"step":"Stain & Glaze","dept":"Stain & Glaze"},"SG In-process QC":{"step":"SG In-process QC","dept":"SG In-process QC"},"[R] SG In-process QC":{"step":"SG In-process QC","dept":"SG In-process QC"},"SF In-process QC":{"step":"SF In-process QC","dept":"SF In-process QC"},"[R] SF In-process QC":{"step":"SF In-process QC","dept":"SF In-process QC"},"[A] SF In-process QC":{"step":"SF In-process QC","dept":"SF In-process QC"},"Seat & Finish":{"step":"Seat & Finish","dept":"Seat & Finish"},"[A] Seat & Finish":{"step":"Seat & Finish","dept":"Seat & Finish"},"Seat & Finish For Reduction Coping":{"step":"Seat & Finish","dept":"Seat & Finish"},"[R] Seat & Finish":{"step":"Seat & Finish","dept":"Seat & Finish"},"[A] Seat & Finish For Reduction Coping":{"step":"Seat & Finish","dept":"Seat & Finish"},"[R] Seat & Finish For Reduction Coping":{"step":"Seat & Finish","dept":"Seat & Finish"},"Sand Blasting 2":{"step":"Sand Blasting 2","dept":"Sand Blasting 2"},"[R] Sand Blasting 2":{"step":"Sand Blasting 2","dept":"Sand Blasting 2"},"[A] Sand Blasting 2":{"step":"Sand Blasting 2","dept":"Sand Blasting 2"},"Sand Blasting 1":{"step":"Sand Blasting 1","dept":"Sand Blasting 1"},"Sand Blasting 1a":{"step":"Sand Blasting 1","dept":"Sand Blasting 1"},"[R] Sand Blasting 1":{"step":"Sand Blasting 1","dept":"Sand Blasting 1"},"[A] Sand Blasting 1":{"step":"Sand Blasting 1","dept":"Sand Blasting 1"},"[R] Sand Blasting 1a":{"step":"Sand Blasting 1","dept":"Sand Blasting 1"},"Polish and Touch up":{"step":"Polish and Touch up","dept":"Polish and Touch up"},"[A] Polish and Touch up":{"step":"Polish and Touch up","dept":"Polish and Touch up"},"[R] Polish and Touch up":{"step":"Polish and Touch up","dept":"Polish and Touch up"},"Model Match":{"step":"Model Match","dept":"Model Match"},"[R] Model Match":{"step":"Model Match","dept":"Model Match"},"Finishing & Polishing":{"step":"Finishing & Polishing","dept":"Removable"},"[R] Finishing & Polishing":{"step":"Finishing & Polishing","dept":"Removable"},"[A] Finishing & Polishing":{"step":"Finishing & Polishing","dept":"Removable"},"Final QC":{"step":"Final QC","dept":"Final QC"},"[R] Final QC":{"step":"Final QC","dept":"Final QC"},"Divest":{"step":"Divest","dept":"Emax"},"[R] Divest":{"step":"Divest","dept":"Emax"},"Crown & Model Match":{"step":"Crown & Model Match","dept":"C&MM"},"[R] Crown & Model Match":{"step":"Crown & Model Match","dept":"C&MM"},"[A] Crown & Model Match":{"step":"Crown & Model Match","dept":"C&MM"},"Post Sinter QC":{"step":"Crown & Model Match","dept":"C&MM"},"Contouring":{"step":"Contouring","dept":"Layering"},"Contour":{"step":"Contouring","dept":"Layering"},"[R] Contouring":{"step":"Contouring","dept":"Layering"},"[R] Contour":{"step":"Contouring","dept":"Layering"},"Case Design":{"step":"Case Design","dept":"Design"},"[A] Case Design":{"step":"Case Design","dept":"Design"},"[R] Case Design":{"step":"Case Design","dept":"Design"},"Case Design 2":{"step":"Case Design","dept":"Design"},"Build for Cutback":{"step":"Build for Cutback","dept":"Layering"},"[R] Build for Cutback":{"step":"Build for Cutback","dept":"Layering"}};


let hourlyRecords=[], hourlyMasterMap={}, hourlyAdjustmentRecords=[];
let bookingRecords=[], bookingMasterMap={};
function hourlyDateParts(v){
 // Reject Excel's empty/zero-date serials (1899/1900) and any date before 2000.
 // Valid reporting records in this dashboard are modern production dates.
 let date='',hour=0;
 if(v instanceof Date&&!isNaN(v)){
  date=v.getFullYear()+'-'+String(v.getMonth()+1).padStart(2,'0')+'-'+String(v.getDate()).padStart(2,'0');hour=v.getHours();
 }else if(typeof v==='number'&&Number.isFinite(v)&&window.XLSX?.SSF?.parse_date_code){
  if(v<36526)return null; // Excel serial before 2000-01-01
  const z=XLSX.SSF.parse_date_code(v);if(!z)return null;
  date=z.y+'-'+String(z.m).padStart(2,'0')+'-'+String(z.d).padStart(2,'0');hour=z.H||0;
 }else{
  const s=String(v??'').trim();if(!s)return null;
  // Do not let JS parse a bare number as a strange 1899-era date.
  if(/^\d+(?:\.\d+)?$/.test(s))return null;
  let m=s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::\d{2})?)?/);
  if(m){date=m[1]+'-'+String(+m[2]).padStart(2,'0')+'-'+String(+m[3]).padStart(2,'0');hour=m[4]==null?0:+m[4];}
  else{
   m=s.match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{2,4})(?:\s+(\d{1,2}):(\d{2})(?::\d{2})?\s*(AM|PM)?)?/i);
   if(m){let a=+m[1],b=+m[2],y=+m[3];if(y<100)y+=2000;let day,mon;if(a>12){day=a;mon=b}else if(b>12){mon=a;day=b}else{mon=a;day=b}hour=m[4]==null?0:+m[4];if((m[6]||'').toUpperCase()==='PM'&&hour<12)hour+=12;if((m[6]||'').toUpperCase()==='AM'&&hour===12)hour=0;date=y+'-'+String(mon).padStart(2,'0')+'-'+String(day).padStart(2,'0');}
   else{const d=new Date(s);if(isNaN(d))return null;date=d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0');hour=d.getHours();}
  }
 }
 const [y,mo,da]=date.split('-').map(Number);
 const check=new Date(y,mo-1,da);
 if(y<2000||y>2100||!Number.isInteger(hour)||hour<0||hour>23||check.getFullYear()!==y||check.getMonth()!==mo-1||check.getDate()!==da)return null;
 return {date,hour};
}
function hourlyDateValue(v){return hourlyDateParts(v)?.date||''}
function hourlyNumber(v){if(v==null||v==='')return 0;let n=Number(String(v).replace(/[, ]/g,''));return Number.isFinite(n)?n:0}
function normalizeTech(v){return String(v||'').toLowerCase().replace(/^\s*[a-z]*\d+\s*[-–]\s*/,'').replace(/\s+/g,' ').trim()}
function parseMasterProcedure(matrix){
 let hi=matrix.findIndex(r=>r.some(v=>String(v).trim().toLowerCase()==='procedure')&&r.some(v=>/master\s*steps|procedure\s*step/i.test(String(v))));
 if(hi<0)throw Error('Master Procedure Data mein Procedure aur Master Steps headers nahi mile.');
 let h=matrix[hi].map(v=>String(v||'').trim().toLowerCase()),p=h.indexOf('procedure'),s=h.findIndex(v=>/master\s*steps|procedure\s*step/i.test(v));
 let map={};for(let r of matrix.slice(hi+1)){let key=String(r[p]||'').trim(),step=String(r[s]||'').trim();if(key&&step)map[key]=step;}
 if(!Object.keys(map).length)throw Error('Master Procedure Data mein mapping rows nahi mili.');return map;
}
function parseAdjustmentMatrix(matrix){
 let current='',out=[];
 for(const r of matrix){
  const a=String(r[0]??'').trim(),b=r[1];
  if(!a)continue; // blank Column A: ignore its Column B units as requested
  const numericA=Number(a.replace(/[, ]/g,''));
  if(Number.isFinite(numericA)&&a!=='')continue; // subtotal/total row
  const units=hourlyNumber(b);
  if((b==null||b==='')&&/[a-z]/i.test(a)){current=a;continue;}
  if(current&&b!==''&&b!=null&&units!==0){
   out.push({employee:current,employeeKey:normalizeTech(current),reason:a,units});
  }
 }
 return out;
}
function parseHourlyMatrix(matrix){
 let hi=matrix.findIndex(r=>r.some(v=>String(v).trim().toLowerCase()==='procedure')&&r.some(v=>String(v).trim().toLowerCase().includes('booked off')));
 if(hi<0)return [];
 const heads=matrix[hi].map(v=>String(v??'').trim().toLowerCase()),ix=(...n)=>heads.findIndex(v=>n.includes(v));
 const c={procedure:ix('procedure'),booked:ix('booked off'),employee:ix('tech id - name','tech id-name'),units:10,remake:12,empId:ix('initials - userid','initials - user id'),caseId:ix('case id'),dept:ix('dept','department')};
 // The approved source layout is fixed: Column K = Units, Column M = Remake Units.
 if([c.procedure,c.booked,c.employee].some(v=>v<0)||String(heads[10]||'').trim()!=='units'||String(heads[12]||'').trim()!=='remake units')return [];
 const out=[];
 for(let sourceRow=hi+1;sourceRow<matrix.length;sourceRow++){
  const row=matrix[sourceRow];
  const parts=hourlyDateParts(row[c.booked]);if(!parts)continue;
  const date=parts.date,hour=parts.hour;
  if(!date||!Number.isInteger(hour)||hour<0||hour>23)continue;
  // 24-hour plant day: reporting date runs 07:00 through next day 06:59.
  const reportDate=hour<7?(()=>{let d=new Date(date+'T00:00:00');d.setDate(d.getDate()-1);return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0')})():date;
  const hourSlot=(hour-7+24)%24;
  const employee=String(row[c.employee]??'').trim();if(!employee)continue;
  const procedure=String(row[c.procedure]??'').trim(),step=hourlyMasterMap[procedure]||'Not Mapped';
  const units=hourlyNumber(row[10]),remake=hourlyNumber(row[12]); // K + M only; UTA columns are intentionally excluded.
  out.push({date:reportDate,actualDate:date,hour,hourSlot,employee,empId:c.empId>=0?String(row[c.empId]??'').trim():'',procedure,step,dept:c.dept>=0?String(row[c.dept]??'').trim():'Not Mapped',output:units+remake,units,remake,caseId:c.caseId>=0?String(row[c.caseId]??''):'',sourceRow});
 }
 return out;
}
function filteredHourly(){
 const from=$('hourlyFrom')?.value||'',to=$('hourlyTo')?.value||'',dept=$('hourlyDept').value,step=$('hourlyStep').value,q=$('hourlySearch').value.trim().toLowerCase();
 return hourlyRecords.filter(r=>(!from||r.date>=from)&&(!to||r.date<=to)&&(dept==='ALL'||r.dept===dept)&&(step==='ALL'||r.step===step)&&(!q||r.employee.toLowerCase().includes(q)||r.empId.toLowerCase().includes(q)));
}
function refreshHourlyFilters(){
 const dates=[...new Set(hourlyRecords.map(r=>r.date).filter(d=>/^20\d{2}-\d{2}-\d{2}$/.test(String(d))))].sort();
 const minDate=dates[0]||'',maxDate=dates.at(-1)||'';
 $('hourlyFrom').min=minDate;$('hourlyFrom').max=maxDate;$('hourlyTo').min=minDate;$('hourlyTo').max=maxDate;
 if(!dates.includes($('hourlyFrom').value))$('hourlyFrom').value=minDate;
 if(!dates.includes($('hourlyTo').value))$('hourlyTo').value=maxDate;
 const fill=(id,vals,label,selected)=>{const el=$(id),old=el.value;el.innerHTML='<option value="ALL">All '+label+'</option>'+vals.map(v=>'<option value="'+esc(v)+'">'+esc(v)+'</option>').join('');el.value=vals.includes(old)?old:'ALL';};
 fill('hourlyDept',[...new Set(hourlyRecords.map(r=>r.dept).filter(Boolean))].sort(),'Departments');
 fill('hourlyStep',[...new Set(hourlyRecords.map(r=>r.step).filter(Boolean))].sort(),'Processes');
}
function loadHourly(arr,append=true){
 // Remove invalid legacy dates (especially Excel 1899/1900 zero-date rows) from incoming and saved data.
 arr=(Array.isArray(arr)?arr:[]).filter(r=>r&&/^20\d{2}-\d{2}-\d{2}$/.test(String(r.date||''))&&hourlyDateParts(String(r.date)+'T'+String(r.hour??0).padStart(2,'0')+':00'));
 hourlyRecords=hourlyRecords.filter(r=>r&&/^20\d{2}-\d{2}-\d{2}$/.test(String(r.date||'')));
 // Prevent the same tracker workbook being counted twice when it exists in both
 // the legacy dashboard_uploads pointer and the newer upload-history table.
 // sourceRow distinguishes genuinely repeated-looking rows within one workbook.
 const rowKey=r=>JSON.stringify([r.sourceRow??'',r.actualDate||r.date,r.hour,r.employee,r.empId,r.procedure,r.caseId,r.units,r.remake]);
 if(append){
  const seen=new Set(hourlyRecords.map(rowKey));
  for(const r of arr){const k=rowKey(r);if(!seen.has(k)){hourlyRecords.push(r);seen.add(k);}}
 }else hourlyRecords=arr;
 refreshHourlyFilters();
 $('hourlyUploadStatus').textContent=hourlyRecords.length.toLocaleString('en-IN')+' procedure rows loaded • '+(hourlyRecords.map(r=>r.date).sort()[0]||'')+' to '+(hourlyRecords.map(r=>r.date).sort().at(-1)||'')+' • New uploads added to existing data';
 try{localStorage.setItem('hourly_output_data_v2',JSON.stringify(hourlyRecords));}catch(e){$('hourlyUploadStatus').textContent+=' • Browser cache full; cloud copies remain saved'}
 renderHourly();
}
function renderHourly(){
 if(!$('hourlyFrom'))return;
 const rs=filteredHourly(),sum=rs.reduce((a,r)=>a+r.output,0),hours=Array.from({length:24},(_,i)=>i);
 const activeHours=new Set(rs.filter(r=>r.output>0).map(r=>r.hourSlot??((r.hour-7+24)%24))).size;
 $('hourlyTotal').textContent=sum.toLocaleString('en-IN',{maximumFractionDigits:2});
 $('hourlyAverage').textContent=(activeHours?sum/activeHours:0).toLocaleString('en-IN',{maximumFractionDigits:1});
 const deptTotals=[...new Set(rs.map(r=>r.dept))].sort();
 const ds=deptTotals.map(d=>({label:d,data:hours.map(h=>rs.filter(r=>r.dept===d&&(r.hourSlot??((r.hour-7+24)%24))===h).reduce((a,r)=>a+r.output,0)),borderWidth:2,tension:.25}));
 chart('hourlyDeptChart','line',hours.map(h=>{let clock=(h+7)%24;return String(clock).padStart(2,'0')+':00'}),ds,{scales:{y:{beginAtZero:true,title:{display:true,text:'Units + Remake Units'}},x:{title:{display:true,text:'Reporting hour (07:00 to 06:59)'}}}});
 $('hourlyTableHead').innerHTML='<tr><th>Emp ID</th><th>Employee Name</th>'+hours.map(h=>'<th>'+String((h+7)%24).padStart(2,'0')+':00</th>').join('')+'<th>Total Units</th></tr>';
 // Split the source field "Tech ID - Name" into two independent table columns.
 const splitTech=(r)=>{const raw=String(r.employee??'').trim();const m=raw.match(/^\s*(.*?)\s+-\s+(.+?)\s*$/);const id=String(r.empId??'').trim()||(m?m[1]:'');const name=m?m[2]:raw;return {id,name};};
 const groups=new Map();rs.forEach(r=>{const t=splitTech(r),k=t.id+'|'+t.name;if(!groups.has(k))groups.set(k,{empId:t.id,employee:t.name,hours:Array(24).fill(0),total:0});const g=groups.get(k);g.hours[r.hourSlot??((r.hour-7+24)%24)]+=r.output;g.total+=r.output});
 const rows=[...groups.values()].sort((a,b)=>b.total-a.total||a.employee.localeCompare(b.employee));
 $('hourlyTableBody').innerHTML=rows.map(g=>'<tr><td>'+esc(g.empId)+'</td><td>'+esc(g.employee)+'</td>'+g.hours.map(v=>'<td>'+(v?Number(v.toFixed(2)).toLocaleString('en-IN'):'–')+'</td>').join('')+'<td><strong>'+Number(g.total.toFixed(2)).toLocaleString('en-IN')+'</strong></td></tr>').join('')||'<tr><td colspan="27">No hourly output matches the selected filters.</td></tr>';
 $('hourlyTableSub').textContent=rows.length+' technicians • '+($('hourlyFrom').value||'All dates')+' to '+($('hourlyTo').value||'All dates')+' • Reporting day = 07:00 to next day 06:59 • Hourly output = Units + Remake Units';
}
function renderAdjustments(){
 const data=hourlyAdjustmentRecords||[],total=data.reduce((a,r)=>a+(Number(r.units)||0),0);
 const techs=new Set(data.map(r=>r.employee).filter(Boolean));
 const reasons=new Map();data.forEach(r=>reasons.set(r.reason,(reasons.get(r.reason)||0)+(Number(r.units)||0)));
 const byTech=new Map();data.forEach(r=>byTech.set(r.employee,(byTech.get(r.employee)||0)+(Number(r.units)||0)));
 if($('adjTotal'))$('adjTotal').textContent=total.toLocaleString('en-IN',{maximumFractionDigits:2});
 if($('adjTechCount'))$('adjTechCount').textContent=techs.size.toLocaleString('en-IN');
 if($('adjReasonCount'))$('adjReasonCount').textContent=reasons.size.toLocaleString('en-IN');
 const rr=[...reasons.entries()].sort((a,b)=>b[1]-a[1]).slice(0,18);
 const tt=[...byTech.entries()].sort((a,b)=>b[1]-a[1]).slice(0,15);
 chart('adjReasonChart','bar',rr.map(x=>x[0]),[{label:'Adjustment Units',data:rr.map(x=>x[1]),backgroundColor:'#60a5fa'}],{indexAxis:'y',scales:{x:{beginAtZero:true}}});
 chart('adjTechChart','bar',tt.map(x=>x[0]),[{label:'Adjustment Units',data:tt.map(x=>x[1]),backgroundColor:'#0d9488'}],{indexAxis:'y',scales:{x:{beginAtZero:true}}});
 if($('adjustmentUploadStatus')&&data.length)$('adjustmentUploadStatus').textContent=data.length.toLocaleString('en-IN')+' adjustment entries loaded • Total valid units: '+total.toLocaleString('en-IN')+' • Blank employee/reason rows ignored.';
}

// ---------------- HOURLY IN AND OUT (BOOKING REPORTS) ----------------
function bookingKey(v){return String(v??'').replace(/^\s+|\s+$/g,'').replace(/\s+/g,' ').toLowerCase();}
function parseBookingMaster(matrix){
 const hi=matrix.findIndex(r=>r.some(v=>bookingKey(v)==='procedure')&&r.some(v=>bookingKey(v)==='process step')&&r.some(v=>bookingKey(v)==='sub department'));
 if(hi<0)throw new Error('Booking master mein Procedure, Process Step aur Sub Department headers nahi mile.');
 const h=matrix[hi].map(bookingKey),p=h.indexOf('procedure'),s=h.indexOf('process step'),d=h.indexOf('sub department');
 const map={};
 for(const row of matrix.slice(hi+1)){
  const procedure=String(row[p]??'').trim(),step=String(row[s]??'').trim(),dept=String(row[d]??'').trim();
  if(procedure&&step&&dept)map[bookingKey(procedure)]={procedure,step,dept};
 }
 if(!Object.keys(map).length)throw new Error('Booking master mein valid procedure mappings nahi mili.');
 return map;
}
function bookingEmployee(v){
 const s=String(v??'').trim(),m=s.match(/^([A-Z]{1,4}\d{3,})\s*-\s*(.+?)\s*$/i);
 return m?{empId:m[1].toUpperCase(),name:m[2].trim()}:null;
}
function bookingReportingTime(value){
 const p=hourlyDateParts(value);if(!p)return null;
 let reportDate=p.date;
 if(p.hour<7){const d=new Date(reportDate+'T00:00:00');d.setDate(d.getDate()-1);reportDate=d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0');}
 return {date:p.date,hour:p.hour,reportDate,hourSlot:(p.hour-7+24)%24};
}
function parseProcedureBookings(matrix){
 const out=[];let employee=null;
 for(let i=0;i<matrix.length;i++){
  const row=matrix[i]||[],a=row[0],first=bookingKey(a);
  if(first==='procedure'&&bookingKey(row[1]).replace(/\s/g,'')==='bookedon'){
   employee=bookingEmployee(matrix[i-1]?.[0]);
   continue;
  }
  if(!employee||typeof a!=='string')continue;
  const procedure=String(a).trim(),mapping=bookingMasterMap[bookingKey(procedure)];
  if(!mapping)continue; // Only procedures present in Booking.xlsx are allowed; no Unmapped bucket.
  const bookedOn=bookingReportingTime(row[1]);
  if(!bookedOn)continue; // No Booked On date/time: ignore the entire row.
  const caseId=String(row[4]??'').trim();
  if(!caseId)continue; // Count only rows carrying a case number in Column E.
  const bookedOff=bookingReportingTime(row[3]);
  out.push({empId:employee.empId,employee:employee.name,procedure:mapping.procedure,step:mapping.step,dept:mapping.dept,caseId,bookedOn,bookedOff});
 }
 return out;
}
function loadBookingRows(rows){
 if(!Array.isArray(rows)||!rows.length)throw new Error('Procedure Bookings report mein valid mapped cases nahi mile. Booking.xlsx master pehle upload karein.');
 bookingRecords.push(...rows);
 refreshBookingFilters();renderBooking();
 $('bookingUploadStatus').textContent=bookingRecords.length.toLocaleString('en-IN')+' mapped booking rows loaded • '+Object.keys(bookingMasterMap).length+' master procedures • Reporting day 07:00 to next day 06:59';
}
function refreshBookingFilters(){
 const dates=[];
 for(const r of bookingRecords){if(r.bookedOn?.reportDate)dates.push(r.bookedOn.reportDate);if(r.bookedOff?.reportDate)dates.push(r.bookedOff.reportDate);}
 const valid=[...new Set(dates.filter(d=>/^20\d{2}-\d{2}-\d{2}$/.test(d)))].sort();
 const from=$('bookingFrom'),to=$('bookingTo');
 if(from&&to){from.min=valid[0]||'';from.max=valid.at(-1)||'';to.min=valid[0]||'';to.max=valid.at(-1)||'';if(valid.length){if(!valid.includes(from.value))from.value=valid[0];if(!valid.includes(to.value))to.value=valid.at(-1);}else{from.value='';to.value='';}}
 const fill=(id,values,label)=>{const el=$(id);if(!el)return;const old=el.value;el.innerHTML='<option value="ALL">All '+label+'</option>'+values.map(v=>'<option value="'+esc(v)+'">'+esc(v)+'</option>').join('');el.value=values.includes(old)?old:'ALL';};
 fill('bookingDept',[...new Set(bookingRecords.map(r=>r.dept).filter(Boolean))].sort(),'Sub Departments');
 fill('bookingStep',[...new Set(bookingRecords.map(r=>r.step).filter(Boolean))].sort(),'Procedure Steps');
}
function filteredBookingEvents(type){
 const from=$('bookingFrom')?.value||'',to=$('bookingTo')?.value||'',dept=$('bookingDept')?.value||'ALL',step=$('bookingStep')?.value||'ALL',q=($('bookingSearch')?.value||'').trim().toLowerCase();
 const key=type==='on'?'bookedOn':'bookedOff';
 return bookingRecords.filter(r=>{
  const ev=r[key];if(!ev)return false;
  return (!from||ev.reportDate>=from)&&(!to||ev.reportDate<=to)&&(dept==='ALL'||r.dept===dept)&&(step==='ALL'||r.step===step)&&(!q||r.employee.toLowerCase().includes(q)||r.empId.toLowerCase().includes(q));
 });
}
function bookingHourLabels(){return Array.from({length:24},(_,i)=>String((i+7)%24).padStart(2,'0')+':00');}
function bookingEmployeeTable(rows,headId,bodyId,subId,eventLabel){
 const labels=bookingHourLabels(),groups=new Map();
 rows.forEach(r=>{const k=r.empId+'|'+r.employee;if(!groups.has(k))groups.set(k,{empId:r.empId,employee:r.employee,hours:Array(24).fill(0),total:0});const g=groups.get(k);g.hours[r[eventLabel].hourSlot]++;g.total++;});
 const data=[...groups.values()].sort((a,b)=>b.total-a.total||a.employee.localeCompare(b.employee));
 $(headId).innerHTML='<tr><th>EMP ID</th><th>EMPLOYEE NAME</th>'+labels.map(h=>'<th>'+h+'</th>').join('')+'<th>TOTAL CASES</th></tr>';
 $(bodyId).innerHTML=data.map(g=>'<tr><td>'+esc(g.empId)+'</td><td>'+esc(g.employee)+'</td>'+g.hours.map(v=>'<td>'+(v||'–')+'</td>').join('')+'<td><strong>'+g.total.toLocaleString('en-IN')+'</strong></td></tr>').join('')||'<tr><td colspan="27">No cases match the selected filters.</td></tr>';
 $(subId).textContent=data.length+' employees • '+eventLabel+' cases • Reporting day = 07:00 to next day 06:59';
}
function bookingEmployeeInOutTable(onRows,offRows){
 const labels=bookingHourLabels(),groups=new Map();
 const add=(rows,eventKey,type)=>rows.forEach(r=>{
  const k=r.empId+'|'+r.employee;
  if(!groups.has(k))groups.set(k,{empId:r.empId,employee:r.employee,inHours:Array(24).fill(0),outHours:Array(24).fill(0),inTotal:0,outTotal:0});
  const g=groups.get(k),slot=r[eventKey].hourSlot;
  if(type==='IN'){g.inHours[slot]++;g.inTotal++;}else{g.outHours[slot]++;g.outTotal++;}
 });
 add(onRows,'bookedOn','IN');add(offRows,'bookedOff','OUT');
 const data=[...groups.values()].sort((a,b)=>(b.inTotal+b.outTotal)-(a.inTotal+a.outTotal)||a.employee.localeCompare(b.employee));
 $('bookingInOutTableHead').innerHTML='<tr><th rowspan="2">EMP ID</th><th rowspan="2">EMPLOYEE NAME</th>'+labels.map(h=>'<th colspan="2">'+h+'</th>').join('')+'<th colspan="2">TOTAL</th></tr><tr>'+labels.map(()=>'<th>IN</th><th>OUT</th>').join('')+'<th>IN</th><th>OUT</th></tr>';
 $('bookingInOutTableBody').innerHTML=data.map(g=>'<tr><td>'+esc(g.empId)+'</td><td>'+esc(g.employee)+'</td>'+g.inHours.map((v,i)=>'<td>'+(v||'–')+'</td><td>'+(g.outHours[i]||'–')+'</td>').join('')+'<td><strong>'+g.inTotal.toLocaleString('en-IN')+'</strong></td><td><strong>'+g.outTotal.toLocaleString('en-IN')+'</strong></td></tr>').join('')||'<tr><td colspan="52">No cases match the selected filters.</td></tr>';
 $('bookingInOutTableSub').textContent=data.length+' employees • IN = Booked On (Column B) • OUT = Booked Off (Column D) • Reporting day = 07:00 to next day 06:59';
}
function renderBooking(){
 if(!$('bookingFrom'))return;
 const on=filteredBookingEvents('on'),off=filteredBookingEvents('off');
 $('bookingOnTotal').textContent=on.length.toLocaleString('en-IN');
 $('bookingOffTotal').textContent=off.length.toLocaleString('en-IN');
 $('bookingEmployees').textContent=new Set([...on,...off].map(r=>r.empId)).size.toLocaleString('en-IN');
 $('bookingSteps').textContent=new Set([...on,...off].map(r=>r.step)).size.toLocaleString('en-IN');
 const labels=bookingHourLabels();
 const buildSets=rows=>[...new Set(rows.map(r=>r.dept))].sort().map(d=>({label:d,data:Array.from({length:24},(_,h)=>rows.filter(r=>r.dept===d&&r.bookedOn&&r.bookedOn.hourSlot===h).length),borderWidth:2,tension:.22}));
 const buildEventSets=(rows,key)=>[...new Set(rows.map(r=>r.dept))].sort().map(d=>({label:d,data:Array.from({length:24},(_,h)=>rows.filter(r=>r.dept===d&&r[key]&&r[key].hourSlot===h).length),borderWidth:2,tension:.22}));
 chart('bookingOnChart','line',labels,buildEventSets(on,'bookedOn'),{scales:{y:{beginAtZero:true,title:{display:true,text:'Booked On Cases'}},x:{title:{display:true,text:'Reporting hour (07:00 to 06:59)'}}}});
 chart('bookingOffChart','line',labels,buildEventSets(off,'bookedOff'),{scales:{y:{beginAtZero:true,title:{display:true,text:'Booked Off Cases'}},x:{title:{display:true,text:'Reporting hour (07:00 to 06:59)'}}}});
 bookingEmployeeInOutTable(on,off);
}
function setupBooking(){
 ['bookingFrom','bookingTo','bookingDept','bookingStep'].forEach(id=>$(id)?.addEventListener('change',renderBooking));
 $('bookingSearch')?.addEventListener('input',renderBooking);
}

function setupHourly(){
 ['hourlyFrom','hourlyTo','hourlyDept','hourlyStep'].forEach(id=>$(id)?.addEventListener('change',renderHourly));
 $('hourlySearch')?.addEventListener('input',renderHourly);
}

function switchTab(tab,btn){document.querySelectorAll('.subnav button').forEach(b=>b.classList.remove('active'));btn?.classList.add('active');$('tab-overview').classList.toggle('hidden',tab!=='overview');$('tab-performance').classList.toggle('hidden',tab!=='performance');$('tab-hourly').classList.toggle('hidden',tab!=='hourly');$('tab-booking').classList.toggle('hidden',tab!=='booking');if(tab==='performance')renderPerformance();if(tab==='hourly')renderHourly();if(tab==='booking')renderBooking();}
function exportDataJson(){if(!records.length)return alert('Upload Excel first');let a=document.createElement('a'),u=URL.createObjectURL(new Blob([JSON.stringify(records)],{type:'application/json'}));a.href=u;a.download='data.json';a.click();setTimeout(()=>URL.revokeObjectURL(u),1000)}
function resetDashboard(){records=[];localStorage.removeItem(KEY);['filterFrom','filterTo'].forEach(id=>$(id).value='');$('filterShift').value='ALL';$('filterDept').innerHTML='<option value="ALL">All Departments</option>';$('filterEmp').value='';$('reportRangeText').textContent='Ready — Upload Excel or load data.json';renderDashboard()}

async function initDashboard(){setupHourly();$('excelInput').addEventListener('change',async e=>{let f=e.target.files[0];if(!f)return;try{if(typeof XLSX==='undefined')throw Error('Excel reader library unavailable. Check internet.');let wb=XLSX.read(await f.arrayBuffer(),{type:'array',raw:false}),all=[],perf=[];for(let sn of wb.SheetNames){let m=XLSX.utils.sheet_to_json(wb.Sheets[sn],{header:1,defval:'',raw:false});all.push(...parseMatrix(m,f.name),...parseDaily(m));perf.push(...parsePerformance(m,f.name))}if(perf.length){loadPerformance(perf,true,performanceReportMonth);$('reportRangeText').textContent='Performance report loaded: '+perf.length+' employees';alert('Team Performance data successfully imported: '+perf.length+' employees. Open the Team Performance tab.')}else if(all.length){loadRecords(all);alert('Attendance data successfully imported: '+all.length+' daily records.')}else throw Error('No compatible attendance or performance data found.');}catch(err){$('reportRangeText').textContent='Import error: '+err.message;alert(err.message)}e.target.value=''});['filterFrom','filterTo','filterShift','filterDept'].forEach(id=>$(id).addEventListener('change',renderDashboard));$('filterEmp').addEventListener('input',renderDashboard);['perfFrom','perfTo','perfDept'].forEach(id=>$(id).addEventListener('change',renderPerformance));$('perfSearch').addEventListener('input',renderPerformance);try{let res=await fetch('./data.json?v='+Date.now());if(res.ok){let data=await res.json();if(Array.isArray(data)&&data.length)loadRecords(data,false)}}catch(e){}try{let a=JSON.parse(localStorage.getItem(KEY)||'[]');if(!records.length&&a.length)loadRecords(a,false)}catch(e){}try{let p=JSON.parse(localStorage.getItem(PERF_KEY)||'null');if(p&&Array.isArray(p.records)&&p.records.length)loadPerformance(p.records,false,p.month||'')}catch(e){}renderDashboard()}



// ---------------- SUPABASE CLOUD LOGIN + PER-TAB FILE PERSISTENCE ----------------
// The URL below is the project root (without /rest/v1/). Publishable keys are safe
// for browser use when Row Level Security and Storage policies are enabled.
const SUPABASE_URL = 'https://lwggwlwkhoyqvgullkjq.supabase.co';
const SUPABASE_PUBLISHABLE_KEY = 'sb_publishable_00t0tenjKd9V4yS-HtgW9g_CK1LoCai';
const STORAGE_BUCKET = 'Github Dashboard files';
let supabaseClient = null;
let cloudUser = null;

function setLoginMessage(message){ const el=$('loginError'); if(el) el.textContent=message||''; }
function showAuthenticatedUI(user){
  cloudUser=user||null;
  $('authGate')?.classList.toggle('hidden',!!user);
  $('userBar')?.classList.toggle('hidden',!user);
  if($('userEmail')) $('userEmail').textContent=user?.email||'';
}
function safeObjectName(name){ return String(name||'report.xlsx').replace(/[^a-zA-Z0-9._-]+/g,'_').slice(-100)||'report.xlsx'; }
async function cloudSaveFile(tabKey,file,fileRole='main'){
  if(!supabaseClient||!cloudUser) throw new Error('Please login again before uploading.');
  const path=tabKey+'/'+Date.now()+'_'+Math.random().toString(36).slice(2,8)+'_'+safeObjectName(file.name);
  const uploaded=await supabaseClient.storage.from(STORAGE_BUCKET).upload(path,file,{upsert:false,contentType:file.type||'application/octet-stream'});
  if(uploaded.error)throw uploaded.error;
  const meta={tab_key:tabKey,file_role:fileRole,bucket_id:STORAGE_BUCKET,object_path:path,original_filename:file.name,uploaded_by:cloudUser.id,uploaded_at:new Date().toISOString()};
  const saved=await supabaseClient.from('dashboard_upload_history').insert(meta);
  if(saved.error){await supabaseClient.storage.from(STORAGE_BUCKET).remove([path]);throw saved.error;}
  return path;
}
async function cloudLoadHistory(tabKey){
  const q=await supabaseClient.from('dashboard_upload_history').select('tab_key,file_role,bucket_id,object_path,original_filename,uploaded_at').eq('tab_key',tabKey).order('uploaded_at',{ascending:true});
  if(q.error)throw q.error;
  const out=[];
  for(const row of (q.data||[])){
    const dl=await supabaseClient.storage.from(row.bucket_id).download(row.object_path);
    if(dl.error)throw dl.error;
    out.push({row,file:new File([dl.data],row.original_filename||'saved-report.xlsx',{type:dl.data.type||'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})});
  }
  return out;
}
async function cloudLoadTab(tabKey){
  const q=await supabaseClient.from('dashboard_uploads').select('bucket_id,object_path,original_filename').eq('tab_key',tabKey).maybeSingle();
  if(q.error) throw q.error;
  if(!q.data) return null;
  const dl=await supabaseClient.storage.from(q.data.bucket_id).download(q.data.object_path);
  if(dl.error) throw dl.error;
  return new File([dl.data],q.data.original_filename||'saved-report.xlsx',{type:dl.data.type||'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
}
async function parseAndLoadMainFile(file,showMessage=false){
  if(typeof XLSX==='undefined') throw new Error('Excel reader library unavailable. Check internet connection.');
  const wb=XLSX.read(await file.arrayBuffer(),{type:'array',raw:false}); let all=[],perf=[];
  for(const sn of wb.SheetNames){ const m=XLSX.utils.sheet_to_json(wb.Sheets[sn],{header:1,defval:'',raw:false}); all.push(...parseMatrix(m,file.name),...parseDaily(m)); perf.push(...parsePerformance(m,file.name)); }
  if(perf.length){ loadPerformance(perf,false,performanceReportMonth); $('reportRangeText').textContent='Performance report loaded: '+perf.length+' employees'; if(showMessage) alert('Team Performance data successfully imported and saved.'); return 'performance'; }
  if(all.length){ loadRecords(all,false); $('reportRangeText').textContent='Attendance report loaded: '+all.length+' daily records'; if(showMessage) alert('Attendance data successfully imported and saved.'); return 'overview'; }
  throw new Error('No compatible attendance or performance data found.');
}
async function parseAndLoadHourlyFile(file,showMessage=false){
 if(typeof XLSX==='undefined')throw new Error('Excel reader library unavailable.');
 const wb=XLSX.read(await file.arrayBuffer(),{type:'array',cellDates:true});let rows=[];
 for(const sn of wb.SheetNames){const matrix=XLSX.utils.sheet_to_json(wb.Sheets[sn],{header:1,defval:'',raw:true});rows=parseHourlyMatrix(matrix);if(rows.length)break;}
 if(!rows.length)throw new Error('Procedure Tracker mein Procedure, Booked Off, Tech ID - Name, Units aur Remake Units headers nahi mile.');
 loadHourly(rows,true);if(showMessage)alert('Procedure Tracker added successfully.');
}
async function readWorkbookMatrices(file){
 const wb=XLSX.read(await file.arrayBuffer(),{type:'array',cellDates:true});
 return wb.SheetNames.map(sn=>XLSX.utils.sheet_to_json(wb.Sheets[sn],{header:1,defval:'',raw:false}));
}
async function restoreCloudReports(){
 $('reportRangeText').textContent='Loading saved reports from cloud…';
 try{
  // Restore the original single-file pointers first for backward compatibility.
  const overview=await cloudLoadTab('overview');if(overview)await parseAndLoadMainFile(overview,false);
  const performance=await cloudLoadTab('performance');if(performance)await parseAndLoadMainFile(performance,false);
  const legacyHourly=await cloudLoadTab('hourly');
  // Restore all appended uploads from history. The master mapping is loaded before tracker rows.
  for(const tab of ['overview','performance']){
   const items=await cloudLoadHistory(tab);
   for(const item of items)if(item.row.file_role==='main')await parseAndLoadMainFile(item.file,false);
  }
  const hourlyItems=await cloudLoadHistory('hourly');
  for(const item of hourlyItems.filter(x=>x.row.file_role==='master')){
   const mats=await readWorkbookMatrices(item.file);for(const m of mats){try{hourlyMasterMap={...hourlyMasterMap,...parseMasterProcedure(m)}}catch(e){}}
  }
  if(legacyHourly)await parseAndLoadHourlyFile(legacyHourly,false);
  for(const item of hourlyItems.filter(x=>x.row.file_role==='tracker'))await parseAndLoadHourlyFile(item.file,false);
  // Restore the Hourly IN and OUT booking master before its procedure-booking reports.
  for(const item of hourlyItems.filter(x=>x.row.file_role==='booking-master')){
   const mats=await readWorkbookMatrices(item.file);for(const m of mats){try{bookingMasterMap={...bookingMasterMap,...parseBookingMaster(m)}}catch(e){}}
  }
  for(const item of hourlyItems.filter(x=>x.row.file_role==='booking-data')){
   const wb=XLSX.read(await item.file.arrayBuffer(),{type:'array',cellDates:true});
   for(const sn of wb.SheetNames){const matrix=XLSX.utils.sheet_to_json(wb.Sheets[sn],{header:1,defval:'',raw:true});const rows=parseProcedureBookings(matrix);if(rows.length)loadBookingRows(rows);}
  }
  // Apply any mapping loaded after legacy tracker restoration.
  hourlyRecords=hourlyRecords.map(r=>({...r,step:hourlyMasterMap[r.procedure]||r.step||'Not Mapped'}));
  refreshHourlyFilters();renderHourly();renderBooking();
  if(!overview&&!performance&&!legacyHourly&&!hourlyItems.length)$('reportRangeText').textContent='Login successful — upload your first Excel report.';
  else $('reportRangeText').textContent='Saved cloud reports restored successfully.';
 }catch(err){console.error(err);$('reportRangeText').textContent='Cloud load error: '+err.message;alert('Cloud se data load nahi ho paya: '+err.message+'\nSupabase table/policies check karein.');}
 renderDashboard();
}
async function handleCloudLogin(email,password){
  setLoginMessage('Signing in…');
  const {data,error}=await supabaseClient.auth.signInWithPassword({email,password});
  if(error){setLoginMessage(error.message);return;}
  showAuthenticatedUI(data.user); setLoginMessage(''); await restoreCloudReports();
}

function toggleUploadMenu(){const m=$('uploadMenu');if(m)m.classList.toggle('hidden');}
function chooseUpload(inputId){$('uploadMenu')?.classList.add('hidden');$(inputId)?.click();}
document.addEventListener('click',e=>{const wrap=e.target.closest('.upload-menu-wrap');if(!wrap)$('uploadMenu')?.classList.add('hidden');});

async function initDashboard(){
  if(!window.supabase?.createClient){ setLoginMessage('Supabase library load nahi hui. Internet/CDN check karein.'); return; }
  supabaseClient=window.supabase.createClient(SUPABASE_URL,SUPABASE_PUBLISHABLE_KEY);
  $('loginForm').addEventListener('submit',async e=>{e.preventDefault();$('loginButton').disabled=true;try{await handleCloudLogin($('loginEmail').value.trim(),$('loginPassword').value)}catch(err){setLoginMessage(err.message)}finally{$('loginButton').disabled=false;}});
  $('logoutButton').addEventListener('click',async()=>{await supabaseClient.auth.signOut();showAuthenticatedUI(null);});
  $('excelInput').addEventListener('change',async e=>{
    const file=e.target.files?.[0]; if(!file)return;
    try{const tab=await parseAndLoadMainFile(file,false);await cloudSaveFile(tab,file);$('reportRangeText').textContent=(tab==='overview'?'Attendance':'Performance')+' report uploaded and saved to cloud.';alert('Report successfully uploaded and saved in Supabase Cloud.');}
    catch(err){$('reportRangeText').textContent='Upload error: '+err.message;alert('Upload failed: '+err.message);}
    e.target.value='';
  });
  setupHourly();
  setupBooking();
  $('hourlyMasterInput')?.addEventListener('change',async e=>{
   const file=e.target.files?.[0];if(!file)return;
   try{
    const mats=await readWorkbookMatrices(file);let map={};
    for(const m of mats){try{map={...map,...parseMasterProcedure(m)}}catch(err){}}
    if(!Object.keys(map).length)throw new Error('Master Procedure Data mein valid Procedure / Master Steps mapping nahi mili.');
    hourlyMasterMap={...hourlyMasterMap,...map};
    hourlyRecords=hourlyRecords.map(r=>({...r,step:hourlyMasterMap[r.procedure]||'Not Mapped'}));
    refreshHourlyFilters();renderHourly();
    await cloudSaveFile('hourly',file,'master');
    $('hourlyUploadStatus').textContent='Master Procedure Data uploaded and saved to Supabase Cloud. '+Object.keys(hourlyMasterMap).length+' mappings loaded.';
    alert('Master Procedure Data successfully uploaded and saved in Supabase Cloud.');
   }catch(err){alert('Master upload failed: '+err.message);$('hourlyUploadStatus').textContent='Master upload error: '+err.message;}
   e.target.value='';
  });
  $('hourlyTrackerInput')?.addEventListener('change',async e=>{
   const file=e.target.files?.[0];if(!file)return;
   try{
    await parseAndLoadHourlyFile(file,false);
    await cloudSaveFile('hourly',file,'tracker');
    $('hourlyUploadStatus').textContent+=' • Procedure Tracker saved to Supabase Cloud';
    alert('Procedure Tracker successfully added and saved in Supabase Cloud.');
   }catch(err){$('hourlyUploadStatus').textContent='Tracker upload error: '+err.message;alert('Tracker upload failed: '+err.message);}
   e.target.value='';
  });
  $('bookingMasterInput')?.addEventListener('change',async e=>{
   const file=e.target.files?.[0];if(!file)return;
   try{
    const wb=XLSX.read(await file.arrayBuffer(),{type:'array',cellDates:true});let map={};
    for(const sn of wb.SheetNames){const matrix=XLSX.utils.sheet_to_json(wb.Sheets[sn],{header:1,defval:'',raw:true});try{map={...map,...parseBookingMaster(matrix)}}catch(err){}}
    if(!Object.keys(map).length)throw new Error('Booking.xlsx mein Procedure, Process Step aur Sub Department mapping nahi mili.');
    bookingMasterMap={...bookingMasterMap,...map};
    await cloudSaveFile('hourly',file,'booking-master');
    $('bookingUploadStatus').textContent=Object.keys(bookingMasterMap).length+' booking procedures mapped and saved to Supabase Cloud. Now upload Procedure Bookings report.';
    alert('Booking master uploaded and saved to Supabase Cloud. Now upload Procedure Bookings.xlsx.');
   }catch(err){$('bookingUploadStatus').textContent='Booking master upload error: '+err.message;alert('Booking master upload failed: '+err.message);}
   e.target.value='';
  });
  $('bookingDataInput')?.addEventListener('change',async e=>{
   const file=e.target.files?.[0];if(!file)return;
   try{
    if(!Object.keys(bookingMasterMap).length)throw new Error('Please upload Booking.xlsx master first.');
    const wb=XLSX.read(await file.arrayBuffer(),{type:'array',cellDates:true});let parsed=[];
    for(const sn of wb.SheetNames){const matrix=XLSX.utils.sheet_to_json(wb.Sheets[sn],{header:1,defval:'',raw:true});parsed.push(...parseProcedureBookings(matrix));}
    if(!parsed.length)throw new Error('No matching cases found. Check that Booked On is in Column B, Booked Off in Column D, Case ID in Column E, and procedures exist in Booking.xlsx.');
    await cloudSaveFile('hourly',file,'booking-data');
    loadBookingRows(parsed);
    $('bookingUploadStatus').textContent+=' • Latest Procedure Bookings report saved to Supabase Cloud ('+parsed.length.toLocaleString('en-IN')+' rows).';
    alert('Procedure Bookings report successfully added and saved to Supabase Cloud.');
   }catch(err){$('bookingUploadStatus').textContent='Procedure Bookings upload error: '+err.message;alert('Procedure Bookings upload failed: '+err.message);}
   e.target.value='';
  });
  ['filterFrom','filterTo','filterShift','filterDept'].forEach(id=>$(id).addEventListener('change',renderDashboard));
  $('filterEmp').addEventListener('input',renderDashboard);
  ['perfFrom','perfTo','perfDept'].forEach(id=>$(id).addEventListener('change',renderPerformance));
  $('perfSearch').addEventListener('input',renderPerformance);
  $('hourlySearch')?.addEventListener('input',renderHourly);
  const {data:{session}}=await supabaseClient.auth.getSession();
  if(session?.user){showAuthenticatedUI(session.user);await restoreCloudReports();}
  else showAuthenticatedUI(null);
  supabaseClient.auth.onAuthStateChange((event,session)=>{ if(event==='SIGNED_OUT') showAuthenticatedUI(null); });
}
document.addEventListener('DOMContentLoaded',initDashboard);
