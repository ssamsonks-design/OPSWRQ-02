# OPSWRQ-02
Operations Work Management 
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>PUMA ENERGY OPERATIONS - Work Request</title>
<style>
*{box-sizing:border-box} body{font-family:Arial,sans-serif;margin:0;background:#eef2f7}
header{background:#c8102e;color:#fff;padding:14px 16px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px;position:sticky;top:0;z-index:10}
header b{font-size:20px} header b span{color:#ffcc00}
.topbtn{background:#fff;border:none;padding:9px 14px;border-radius:20px;font-weight:bold;cursor:pointer}
.wrap{max-width:950px;margin:auto;padding:14px}
.box{background:#fff;padding:16px;border-radius:12px;margin-bottom:14px;box-shadow:0 1px 5px rgba(0,0,0,.08)}
h2{margin:0 0 8px} h3{margin:16px 0 6px;border-bottom:2px solid #c8102e;padding-bottom:4px}
label{font-size:12px;font-weight:bold;display:block;margin:10px 0 3px} input,select,textarea{width:100%;padding:11px;border:1px solid #ccc;border-radius:8px;font-size:14px}
input[readonly]{background:#f1f5f9;font-weight:bold;border:2px solid #c8102e}
.row{display:grid;grid-template-columns:1fr 1fr;gap:10px} .row3{display:grid;grid-template-columns:1fr 1fr 1fr;gap:10px}
.btn{padding:12px 14px;border:none;border-radius:8px;font-weight:bold;cursor:pointer;font-size:14px} .green{background:#16a34a;color:#fff} .blue{background:#2563eb;color:#fff} .dark{background:#111;color:#fff} .yellow{background:#ffcc00} .red{background:#c8102e;color:#fff}
.badge{padding:4px 10px;border-radius:20px;font-size:12px;font-weight:bold} .open{background:#fee2e2;color:#991b1b} .progress{background:#fef9c3;color:#854d0e} .closed{background:#dcfce7;color:#166534} .pending{background:#dbeafe;color:#1e40af} .overdue{background:#111;color:#fff}
.report{border:1px solid #ddd;border-radius:10px;padding:12px;margin-bottom:10px}
.report img{width:100%;max-height:200px;object-fit:cover;border-radius:8px;margin-top:8px}
.preview{border:2px solid #111;padding:16px;border-radius:8px;background:#fff}
.auto-note{background:#fef9c3;border:1px solid #facc15;padding:8px 10px;border-radius:8px;font-size:12px;font-weight:bold}
.overdue-banner{background:#c8102e;color:#fff;padding:12px;border-radius:10px;font-weight:bold;margin-bottom:12px;display:none}
.stats{display:grid;grid-template-columns:1fr 1fr 1fr 1fr;gap:10px;margin-bottom:12px}
.stat{background:#fff;padding:12px;border-radius:10px;text-align:center;box-shadow:0 1px 5px rgba(0,0,0,.08)} .stat b{font-size:22px;color:#c8102e} .stat span{font-size:12px;color:#666;display:block}
.staff-card{border:1px solid #ddd;border-radius:12px;padding:12px;margin-bottom:10px;background:#fff}
.bar{height:10px;background:#e5e7eb;border-radius:10px;overflow:hidden;margin:6px 0} .barFill{height:100%;background:#16a34a}
.photo-grid{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-top:10px}
.photo-slot{border:2px dashed #c8102e;border-radius:12px;padding:10px;text-align:center;background:#fff7f7;position:relative}
.photo-slot img{width:100%;max-height:160px;object-fit:cover;border-radius:8px;display:none;margin-top:8px}
.add-photo-btn{width:100%;padding:13px;border:2px dashed #16a34a;background:#f0fdf4;color:#166534;border-radius:12px;font-weight:bold;font-size:15px;cursor:pointer;margin-top:10px}
@media(max-width:700px){.row,.row3,.photo-grid,.stats{grid-template-columns:1fr 1fr}}
#printArea{display:none}
@media print{ body{background:#fff} header,.noPrint,.stats,#historyTab,#formTab,#staffTab,.topbtn{display:none!important} .wrap{max-width:100%;padding:0} #printArea{display:block!important} #printArea .preview{border:none;padding:0} #printArea img{max-height:280px} }
</style>
</head>
<body>
<header><div><b>PUMA <span>ENERGY OPERATIONS</span></b><br><small>Work Request</small></div>
<div><button class="topbtn" onclick="showTab('form')">+ New Work Order</button> <button class="topbtn" onclick="showTab('history')">📋 History (<span id="count">0</span>)</button> <button class="topbtn" onclick="showTab('staff')">👥 Staff Performance</button> <button class="topbtn" onclick="exportExcel()">📊 Export Excel</button> <button class="topbtn" onclick="printCurrentForm()">🖨️ Print Complete Form PDF</button></div>
</header>

<div class="wrap">

<div id="overdueBanner" class="overdue-banner noPrint">⚠️ OVERDUE ALERT: <span id="overdueText"></span></div>

<div class="stats noPrint">
<div class="stat"><b id="sTotal">0</b><span>Total Work Orders</span></div>
<div class="stat"><b id="sOpen">0</b><span>Open</span></div>
<div class="stat"><b id="sOverdue">0</b><span style="color:#c8102e;font-weight:bold">Overdue</span></div>
<div class="stat"><b id="sClosed">0</b><span>Completed / Closed</span></div>
</div>

<!-- FORM TAB -->
<div id="formTab">
<div class="box">
<h2>📝 Work Request</h2>
<p style="color:#666;font-size:13px">PUMA ENERGY OPERATIONS</p>
<div class="auto-note">🔢 AUTO NUMBERING ON — Work Order No is generated automatically. Data saved — will NOT disappear on refresh.</div>

<div class="row3">
<div><label>Work Order No (Auto)</label><input id="woNo" readonly></div>
<div><label>Date Raised</label><input id="date" type="date"></div>
<div><label>Required By Date *</label><input id="dueDate" type="date"></div>
</div>

<div class="row">
<div><label>Site Name *</label><input id="site" placeholder="e.g. Timbur, Kokopo, Rabaul..."></div>
<div><label>Location / Area</label><input id="loc" placeholder="e.g. Tank Farm, Pump Bay, Office"></div>
</div>

<div class="row">
<div><label>Requested By *</label><input id="requestedBy" placeholder="Your name"></div>
<div><label>Department</label><select id="dept"><option>Operations</option><option>Maintenance</option><option>HSE</option><option>Engineering</option><option>Logistics</option><option>Other</option></select></div>
</div>

<div class="row">
<div><label>Equipment / Asset</label><input id="equipment" placeholder="e.g. Pump 2, Dispenser 1, Generator"></div>
<div><label>Priority</label><select id="priority"><option>🟢 Low</option><option selected>🟡 Medium</option><option>🟠 High</option><option>🔴 Urgent / Critical</option></select></div>
</div>

<h3>Source of Hazard</h3>
<select id="source">
<option value="">-- Select Source of Hazard --</option>
<option>1. PM Inspections</option><option>2. Shutdown and Startup</option><option>3. Planned Inspection</option><option>4. Critical Inspections</option><option>5. Office Inspections</option><option>6. Unsafe Practice</option><option>7. Unsafe Condition</option>
</select>

<label>Hazard / Problem Found *</label>
<textarea id="problem" rows="3" placeholder="What is the hazard / problem?"></textarea>
<label>Work Required / Description of Work *</label>
<textarea id="workReq" rows="3" placeholder="What work needs to be done?"></textarea>

<div class="row">
<div><label>Assigned To (Staff)</label><select id="assignedTo"></select></div>
<div><label>Status</label><select id="status"><option>OPEN</option><option>IN PROGRESS</option><option>PENDING PARTS</option><option>COMPLETED</option><option>CLOSED</option></select></div>
</div>

<h3>Photo Evidence</h3>
<div id="photoGrid" class="photo-grid"></div>
<button type="button" class="add-photo-btn" onclick="addPhotoSlot()">➕ Add Another Photo</button>
<div id="photoCount" style="font-size:12px;color:#666;margin-top:6px">Photos: 0</div>

<h3>Completion / Remarks</h3>
<textarea id="remarks" rows="2" placeholder="Work done, parts used, verification..."></textarea>

<div style="display:flex;gap:8px;margin-top:16px;flex-wrap:wrap">
<button class="btn green" style="flex:1" onclick="saveWO()">✅ Save Work Order</button>
<button class="btn blue" onclick="previewWO()">👁️ Preview Complete Form</button>
<button class="btn dark" onclick="printCurrentForm()">🖨️ Print Complete Form PDF</button>
<button class="btn yellow" onclick="clearForm()">Clear</button>
</div>
<div id="msg"></div>
</div>
<div id="previewBox" class="box" style="display:none"></div>
</div>

<!-- HISTORY TAB -->
<div id="historyTab" style="display:none">
<div class="box">
<h2>📋 Work Order History</h2>
<div class="row">
<div><input id="search" placeholder="🔍 Search by WO No, site, hazard, staff..." oninput="renderList()"></div>
<div><select id="filterSource" onchange="renderList()"><option value="">All Sources of Hazard</option><option>1. PM Inspections</option><option>2. Shutdown and Startup</option><option>3. Planned Inspection</option><option>4. Critical Inspections</option><option>5. Office Inspections</option><option>6. Unsafe Practice</option><option>7. Unsafe Condition</option></select></div>
</div>
<div class="row">
<div><select id="filterStatus" onchange="renderList()"><option value="">All Status</option><option>OPEN</option><option>IN PROGRESS</option><option>PENDING PARTS</option><option>COMPLETED</option><option>CLOSED</option><option>OVERDUE</option></select></div>
<div><select id="filterStaff" onchange="renderList()"><option value="">All Staff</option></select></div>
</div>
<div style="display:flex;gap:8px;margin-top:10px"><button class="btn green" style="flex:1" onclick="exportExcel()">📊 Export Excel (CSV)</button><button class="btn dark" onclick="printHistoryList()">🖨️ Print List PDF</button></div>
<div id="list" style="margin-top:12px"></div>
<button class="btn red" onclick="clearAll()">🗑️ Delete All Work Orders</button>
</div>
</div>

<!-- STAFF PERFORMANCE TAB - FOR OPERATIONS MANAGER -->
<div id="staffTab" style="display:none">
<div class="box">
<h2>👥 Staff Performance — Operations Manager Monitoring</h2>
<p style="color:#666;font-size:13px">Close-out + Overdue monitoring. Overdue = Due Date passed and NOT Completed / Closed.</p>
<div class="row">
<div><button class="btn green" style="width:100%" onclick="exportStaffExcel()">📊 Export Staff Performance to Excel</button></div>
<div><button class="btn dark" style="width:100%" onclick="printStaffReport()">🖨️ Print Staff Report PDF</button></div>
</div>
<div id="staffList" style="margin-top:14px"></div>
<h3>⚠️ Overdue Work Orders — Needs Action</h3>
<div id="overdueList"></div>
</div>
</div>

<div id="printArea"></div>
</div>

<script>
const STAFF = ["Daniel Waninara","Simon Babate","Clyde Dickson","Lolo Bellie","Patricia Innamette","Max Tom","Levi Magilang","Alkan Nakikus","Denise Vovolo","Charlie Riu","Kenneth Tokunai"];
let orders = JSON.parse(localStorage.getItem('puma_work_orders')||'[]');
let photos=[]; let photoSlotCount=0;
document.getElementById('date').valueAsDate=new Date();
let d=new Date(); d.setDate(d.getDate()+7); document.getElementById('dueDate').valueAsDate=d;

// Fill staff dropdowns
function fillStaff(){
  document.getElementById('assignedTo').innerHTML='<option value="">-- Select Staff --</option>'+STAFF.map(s=>`<option>${s}</option>`).join('')+'<option>Other / Contractor</option>';
  document.getElementById('filterStaff').innerHTML='<option value="">All Staff</option>'+STAFF.map(s=>`<option>${s}</option>`).join('');
}
fillStaff();

function isOverdue(o){
  if(!o.dueDate) return false;
  if(o.status==='COMPLETED'||o.status==='CLOSED') return false;
  const today=new Date(); today.setHours(0,0,0,0);
  return new Date(o.dueDate) < today;
}
function isDone(o){ return o.status==='COMPLETED'||o.status==='CLOSED'; }

function getCounter(){ let c=JSON.parse(localStorage.getItem('puma_wo_counter')||'null'); if(!c) c={n:orders.length, year:new Date().getFullYear()}; if(c.year!==new Date().getFullYear()) c={n:0, year:new Date().getFullYear()}; return c; }
function pad(n){return String(n).padStart(3,'0');}
function genNext(){ const c=getCounter(); document.getElementById('woNo').value='WO-'+new Date().getFullYear()+'-'+pad(c.n+1); }
function commit(){ let c=getCounter(); c.n+=1; c.year=new Date().getFullYear(); localStorage.setItem('puma_wo_counter',JSON.stringify(c)); }
genNext();

function addPhotoSlot(){ photoSlotCount++; const idx=photoSlotCount-1; photos[idx]=''; const div=document.createElement('div'); div.className='photo-slot'; div.id='slot-'+idx; div.innerHTML=`<div style="font-weight:bold;color:#c8102e;font-size:12px">📷 Photo ${photoSlotCount}</div><input type="file" accept="image/*" capture="environment" onchange="onPhoto(event,${idx})"><img id="preview-${idx}"><button type="button" class="btn red" style="padding:6px;margin-top:6px" onclick="removeSlot(${idx})">Remove</button>`; document.getElementById('photoGrid').appendChild(div); updateCount(); }
function onPhoto(e,idx){ const f=e.target.files[0]; if(!f) return; const r=new FileReader(); r.onload=()=>{photos[idx]=r.result; const im=document.getElementById('preview-'+idx); im.src=r.result; im.style.display='block'; updateCount();}; r.readAsDataURL(f); }
function removeSlot(idx){ const el=document.getElementById('slot-'+idx); if(el) el.remove(); photos[idx]=null; updateCount(); }
function updateCount(){ document.getElementById('photoCount').textContent='Photos: '+photos.filter(p=>p).length; }
function resetPhotos(){ document.getElementById('photoGrid').innerHTML=''; photos=[]; photoSlotCount=0; addPhotoSlot(); }
addPhotoSlot();

function showTab(t){ ['formTab','historyTab','staffTab'].forEach(id=>document.getElementById(id).style.display='none'); document.getElementById(t+'Tab').style.display='block'; if(t==='history') renderList(); if(t==='staff') renderStaff(); window.scrollTo(0,0); }

function collect(){
  const clean=[]; for(let i=0;i<photos.length;i++) if(photos[i]) clean.push({src:photos[i]});
  return { id:Date.now(), woNo:document.getElementById('woNo').value, date:document.getElementById('date').value, dueDate:document.getElementById('dueDate').value, site:document.getElementById('site').value, loc:document.getElementById('loc').value, requestedBy:document.getElementById('requestedBy').value, dept:document.getElementById('dept').value, equipment:document.getElementById('equipment').value, priority:document.getElementById('priority').value, source:document.getElementById('source').value, problem:document.getElementById('problem').value, workReq:document.getElementById('workReq').value, assignedTo:document.getElementById('assignedTo').value, status:document.getElementById('status').value, remarks:document.getElementById('remarks').value, photos:clean };
}
function saveWO(){
  const r=collect();
  if(!r.site||!r.problem||!r.workReq||!r.source){ document.getElementById('msg').innerHTML='<p style="color:red">Fill Site, Source of Hazard, Problem and Work Required</p>'; return; }
  orders.unshift(r); localStorage.setItem('puma_work_orders',JSON.stringify(orders)); commit();
  document.getElementById('msg').innerHTML='<p style="color:green">✅ Saved! '+r.woNo+' → Assigned to: '+(r.assignedTo||'Not assigned')+'</p>';
  document.getElementById('site').value=''; document.getElementById('problem').value=''; document.getElementById('workReq').value=''; document.getElementById('remarks').value=''; resetPhotos(); genNext(); renderList(); setTimeout(()=>showTab('history'),600);
}
function getFiltered(){
  const q=(document.getElementById('search')?.value||'').toLowerCase(); const fs=document.getElementById('filterSource')?.value||''; const fst=document.getElementById('filterStatus')?.value||''; const fstaff=document.getElementById('filterStaff')?.value||'';
  return orders.filter(o=>{
    if(fst==='OVERDUE' && !isOverdue(o)) return false;
    if(fst && fst!=='OVERDUE' && o.status!==fst) return false;
    return (o.site+o.woNo+o.problem+o.source+o.equipment+(o.assignedTo||'')).toLowerCase().includes(q) && (!fs||o.source===fs) && (!fstaff||o.assignedTo===fstaff);
  });
}
function renderList(){
  document.getElementById('count').textContent=orders.length;
  document.getElementById('sTotal').textContent=orders.length;
  document.getElementById('sOpen').textContent=orders.filter(o=>o.status==='OPEN'||o.status==='IN PROGRESS').length;
  document.getElementById('sOverdue').textContent=orders.filter(isOverdue).length;
  document.getElementById('sClosed').textContent=orders.filter(isDone).length;
  const overdue=orders.filter(isOverdue);
  const banner=document.getElementById('overdueBanner');
  if(overdue.length){ banner.style.display='block'; document.getElementById('overdueText').textContent=overdue.length+' work order(s) OVERDUE — '+overdue.map(o=>o.woNo+' ('+(o.assignedTo||'Unassigned')+')').join(', '); } else banner.style.display='none';
  const list=getFiltered();
  document.getElementById('list').innerHTML=list.map(o=>{
    const over=isOverdue(o);
    const cls=over?'overdue':o.status==='OPEN'?'open':isDone(o)?'closed':o.status==='PENDING PARTS'?'pending':'progress';
    const label=over?'OVERDUE':o.status;
    return `<div class="report" style="${over?'border:2px solid #c8102e':''}"><b>${o.woNo}</b> | <span class="badge ${cls}">${label}</span> | ${o.priority}<br><b>Site:</b> ${o.site} - ${o.loc} | <b>Date:</b> ${o.date} | <b>Due:</b> ${o.dueDate} ${over?'⚠️':''}<br><b>Source:</b> ${o.source}<br><b>Hazard:</b> ${o.problem}<br><b>Work:</b> ${o.workReq}<br><b>👤 Assigned To:</b> ${o.assignedTo||'Not assigned'} | <b>By:</b> ${o.requestedBy}<br>${o.photos?.map(p=>`<img src="${p.src}">`).join('')||''}
    <div style="display:flex;gap:6px;margin-top:8px;flex-wrap:wrap" class="noPrint">
      <button class="btn blue" style="padding:8px 10px" onclick="viewWO(${o.id})">View Complete Form</button>
      <button class="btn dark" style="padding:8px 10px" onclick="printSingle(${o.id})">🖨️ Print Complete Form PDF</button>
      <button class="btn yellow" style="padding:8px 10px" onclick="editWO(${o.id})">✏️ Edit</button>
      <button class="btn red" style="padding:8px 10px" onclick="deleteWO(${o.id})">Delete</button>
      <select onchange="changeStatus(${o.id}, this.value)" style="width:auto;padding:8px"><option>Change Status</option><option>OPEN</option><option>IN PROGRESS</option><option>PENDING PARTS</option><option>COMPLETED</option><option>CLOSED</option></select>
    </div></div>`;
  }).join('')||'<p>No work orders yet. Create one.</p>';
}
function changeStatus(id,val){ if(val==='Change Status') return; const o=orders.find(x=>x.id===id); if(o){o.status=val; localStorage.setItem('puma_work_orders',JSON.stringify(orders)); renderList(); if(document.getElementById('staffTab').style.display==='block') renderStaff();} }
function deleteWO(id){ if(!confirm('Delete this work order?')) return; orders=orders.filter(x=>x.id!==id); localStorage.setItem('puma_work_orders',JSON.stringify(orders)); renderList(); }
function clearAll(){ if(!confirm('Delete ALL? This resets numbers too.')) return; orders=[]; localStorage.removeItem('puma_work_orders'); localStorage.removeItem('puma_wo_counter'); renderList(); genNext(); }
function clearForm(){ ['site','loc','requestedBy','equipment','problem','workReq','remarks'].forEach(id=>document.getElementById(id).value=''); document.getElementById('msg').innerHTML=''; resetPhotos(); genNext(); }
function editWO(id){ const o=orders.find(x=>x.id===id); if(!o) return; orders=orders.filter(x=>x.id!==id); localStorage.setItem('puma_work_orders',JSON.stringify(orders)); showTab('form'); document.getElementById('woNo').value=o.woNo; document.getElementById('date').value=o.date; document.getElementById('dueDate').value=o.dueDate; document.getElementById('site').value=o.site; document.getElementById('loc').value=o.loc; document.getElementById('requestedBy').value=o.requestedBy; document.getElementById('dept').value=o.dept; document.getElementById('equipment').value=o.equipment; document.getElementById('priority').value=o.priority; document.getElementById('source').value=o.source; document.getElementById('problem').value=o.problem; document.getElementById('workReq').value=o.workReq; document.getElementById('assignedTo').value=o.assignedTo; document.getElementById('status').value=o.status; document.getElementById('remarks').value=o.remarks; window.scrollTo(0,0); }

// --- STAFF PERFORMANCE ---
function getStaffStats(){
  return STAFF.map((name,i)=>{
    const mine=orders.filter(o=>o.assignedTo===name);
    const done=mine.filter(isDone).length;
    const over=mine.filter(isOverdue).length;
    const open=mine.filter(o=>!isDone(o)).length;
    const pct=mine.length?Math.round(done/mine.length*100):0;
    return {no:i+1, name, total:mine.length, done, open, over, pct, list:mine};
  }).sort((a,b)=>b.pct-a.pct || b.total-a.total);
}
function renderStaff(){
  const stats=getStaffStats();
  const overdue=orders.filter(isOverdue);
  document.getElementById('staffList').innerHTML=stats.map(s=>{
    const color=s.pct>=80?'#16a34a':s.pct>=50?'#f59e0b':'#c8102e';
    return `<div class="staff-card"><div style="display:flex;justify-content:space-between"><b>${s.no}. ${s.name}</b><b style="color:${color}">${s.pct}% Closed</b></div>
    <div class="bar"><div class="barFill" style="width:${s.pct}%;background:${color}"></div></div>
    <div style="display:grid;grid-template-columns:1fr 1fr 1fr 1fr;gap:8px;text-align:center;font-size:13px"><div><b>${s.total}</b><br>Assigned</div><div><b style="color:#16a34a">${s.done}</b><br>Closed Out</div><div><b style="color:#d97706">${s.open}</b><br>Still Open</div><div><b style="color:#c8102e">${s.over}</b><br>Overdue</div></div>
    ${s.over?`<div style="color:#c8102e;font-size:12px;margin-top:6px">⚠️ Overdue: ${s.list.filter(isOverdue).map(o=>o.woNo).join(', ')}</div>`:''}
    <button class="btn blue" style="padding:7px 10px;margin-top:8px" onclick="filterByStaff('${s.name}')">View ${s.name.split(' ')[0]}'s Work Orders</button>
    </div>`;
  }).join('');
  document.getElementById('overdueList').innerHTML=overdue.length?overdue.map(o=>`<div class="report" style="border:2px solid #c8102e"><b>${o.woNo}</b> — ${o.site} | Due: ${o.dueDate} | Assigned: ${o.assignedTo||'Unassigned'} | ${o.status}<br>${o.problem}<br><button class="btn dark" style="padding:7px 10px;margin-top:6px" onclick="printSingle(${o.id})">🖨️ Print PDF</button> <button class="btn green" style="padding:7px 10px" onclick="changeStatus(${o.id},'COMPLETED');renderStaff()">✅ Mark Completed</button></div>`).join(''):'<p style="color:green;font-weight:bold">✅ No overdue work orders. Good!</p>';
}
function filterByStaff(name){ document.getElementById('filterStaff').value=name; document.getElementById('filterStatus').value=''; showTab('history'); renderList(); }
function exportStaffExcel(){
  const stats=getStaffStats();
  let csv='No,Staff Name,Total Assigned,Closed Out,Still Open,Overdue,Completion %\n';
  stats.forEach(s=>{ csv+=`${s.no},"${s.name}",${s.total},${s.done},${s.open},${s.over},${s.pct}%\n`; });
  csv+='\nOverdue Work Orders\nWO No,Site,Due Date,Assigned To,Status,Problem\n';
  orders.filter(isOverdue).forEach(o=>{ csv+=`"${o.woNo}","${o.site}","${o.dueDate}","${o.assignedTo}","${o.status}","${o.problem.replace(/"/g,'')}"\n`; });
  const blob=new Blob(['\ufeff'+csv],{type:'text/csv'}); const a=document.createElement('a'); a.href=URL.createObjectURL(blob); a.download='PUMA_Staff_Performance_'+new Date().toISOString().slice(0,10)+'.csv'; a.click();
}
function printStaffReport(){
  const stats=getStaffStats();
  let html=`<div class="preview"><div style="text-align:center;border-bottom:3px solid #c8102e;padding-bottom:10px"><div style="color:#c8102e;font-size:26px;font-weight:bold">PUMA ENERGY OPERATIONS</div><div style="letter-spacing:3px;font-weight:bold">STAFF PERFORMANCE REPORT</div><p>Operations Manager Monitoring | Date: ${new Date().toLocaleDateString()} | Total WO: ${orders.length} | Overdue: ${orders.filter(isOverdue).length}</p></div><table style="width:100%;font-size:13px;border-collapse:collapse" border="1" cellpadding="6"><tr><th>No</th><th>Staff</th><th>Assigned</th><th>Closed</th><th>Open</th><th>Overdue</th><th>% Closed</th></tr>${stats.map(s=>`<tr><td>${s.no}</td><td>${s.name}</td><td>${s.total}</td><td>${s.done}</td><td>${s.open}</td><td>${s.over}</td><td>${s.pct}%</td></tr>`).join('')}</table><h3>Overdue List</h3>${orders.filter(isOverdue).map(o=>`<p>${o.woNo} - ${o.site} - Due ${o.dueDate} - ${o.assignedTo} - ${o.problem}</p>`).join('')||'<p>None</p>'}<br><p>Operations Manager: ____________________ &nbsp; Date: __________</p></div>`;
  document.getElementById('printArea').innerHTML=html; window.print();
}

function buildPrintHTML(o){
  const over=isOverdue(o)?' <span style="color:#fff;background:#c8102e;padding:2px 8px;border-radius:10px;font-size:12px">OVERDUE</span>':'';
  return `<div class="preview"><div style="text-align:center;border-bottom:3px solid #c8102e;padding-bottom:10px;margin-bottom:12px"><div style="color:#c8102e;font-size:28px;font-weight:bold">PUMA <span style="color:#111">ENERGY OPERATIONS</span></div><div style="font-size:13px;letter-spacing:3px;font-weight:bold">WORK REQUEST</div></div>
  <table style="width:100%;font-size:14px;border-collapse:collapse" border="1" cellpadding="7"><tr><td><b>Work Order No:</b> ${o.woNo}</td><td><b>Date Raised:</b> ${o.date}</td></tr><tr><td><b>Required By:</b> ${o.dueDate} ${over}</td><td><b>Status:</b> ${o.status}</td></tr><tr><td><b>Site:</b> ${o.site}</td><td><b>Location:</b> ${o.loc}</td></tr><tr><td><b>Requested By:</b> ${o.requestedBy}</td><td><b>Dept:</b> ${o.dept}</td></tr><tr><td><b>Equipment:</b> ${o.equipment}</td><td><b>Priority:</b> ${o.priority}</td></tr><tr><td colspan="2"><b>Assigned To:</b> ${o.assignedTo||'-'}</td></tr><tr><td colspan="2"><b>Source of Hazard:</b> ${o.source}</td></tr></table>
  <h3>1. Hazard / Problem</h3><p style="white-space:pre-line">${o.problem||'-'}</p><h3>2. Work Required</h3><p style="white-space:pre-line">${o.workReq||'-'}</p><h3>3. Photo Evidence</h3>${o.photos?.map((p,i)=>`<div><div style="font-size:12px;font-weight:bold">Photo ${i+1}</div><img src="${p.src}" style="width:100%;max-height:300px;object-fit:cover"></div>`).join('')||'No photo'}<h3>4. Completion / Remarks</h3><p>${o.remarks||'-'}</p><br><table style="width:100%"><tr><td>Requested By:<br><br>_________________________</td><td>Supervisor:<br><br>_________________________</td><td>Completed By:<br><br>_________________________</td></tr></table></div>`;
}
function viewWO(id){ const o=orders.find(x=>x.id===id); if(!o) return; document.getElementById('previewBox').innerHTML=buildPrintHTML(o)+'<button class="btn dark noPrint" style="margin-top:10px" onclick="printSingle('+o.id+')">🖨️ Print Complete Form PDF</button>'; document.getElementById('previewBox').style.display='block'; showTab('form'); window.scrollTo(0,document.getElementById('previewBox').offsetTop); }
function previewWO(){ const o=collect(); document.getElementById('previewBox').innerHTML=buildPrintHTML(o); document.getElementById('previewBox').style.display='block'; window.scrollTo(0,document.getElementById('previewBox').offsetTop); }
function printCurrentForm(){ const o=collect(); if(!o.site && !o.problem){ if(!confirm('Form is empty. Print blank complete form?')) return; } document.getElementById('printArea').innerHTML=buildPrintHTML(o); window.print(); }
function printSingle(id){ const o=orders.find(x=>x.id===id); if(!o) return; document.getElementById('printArea').innerHTML=buildPrintHTML(o); window.print(); }
function printHistoryList(){ const list=getFiltered(); let html=`<div class="preview"><div style="text-align:center"><div style="color:#c8102e;font-size:24px;font-weight:bold">PUMA ENERGY OPERATIONS</div><div style="letter-spacing:3px">WORK REQUEST - HISTORY LIST</div><p>Date: ${new Date().toLocaleDateString()} | Total: ${list.length}</p></div><table style="width:100%;font-size:12px;border-collapse:collapse" border="1" cellpadding="5"><tr><th>WO No</th><th>Date</th><th>Site</th><th>Assigned</th><th>Due</th><th>Status</th></tr>${list.map(o=>`<tr><td>${o.woNo}</td><td>${o.date}</td><td>${o.site}</td><td>${o.assignedTo||''}</td><td>${o.dueDate} ${isOverdue(o)?'(OVERDUE)':''}</td><td>${o.status}</td></tr>`).join('')}</table></div>`; document.getElementById('printArea').innerHTML=html; window.print(); }
function exportExcel(){
  const list=getFiltered().length?getFiltered():orders;
  if(!list.length){ alert('No work orders to export'); return; }
  let csv='Work Order No,Date Raised,Due Date,Site,Location,Requested By,Department,Equipment,Priority,Source of Hazard,Hazard / Problem,Work Required,Assigned To,Status,Overdue,Remarks,Photos Count\n';
  list.forEach(o=>{ const esc=v=>'"'+String(v||'').replace(/"/g,'""').replace(/\n/g,' ')+'"'; csv+=[o.woNo,o.date,o.dueDate,o.site,o.loc,o.requestedBy,o.dept,o.equipment,o.priority,o.source,o.problem,o.workReq,o.assignedTo,o.status,isOverdue(o)?'YES':'NO',o.remarks,(o.photos||[]).length].map(esc).join(',')+'\n'; });
  const blob=new Blob(['\ufeff'+csv],{type:'text/csv'}); const a=document.createElement('a'); a.href=URL.createObjectURL(blob); a.download='PUMA_Work_Orders_'+new Date().toISOString().slice(0,10)+'.csv'; a.click();
}
renderList();
</script>
</body>
</html>
