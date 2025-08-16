// Register SW
if ('serviceWorker' in navigator) window.addEventListener('load', () => navigator.serviceWorker.register('service-worker.js'));

const byId = (id) => document.getElementById(id);
const statusEl = byId('status');
const preview = byId('preview');
const runBtn = byId('runBtn');
const dlBtn = byId('downloadBtn');
const fileInput = byId('fileInput');
const timingsContainer = byId('timingsContainer');

let subjectsRows = [];
let classGroups = [];
let outputWorkbookBlob = null;

function logStatus(m){ statusEl.textContent = m; }
function parseMins(t){ const s=String(t||'').trim(); const m=s.match(/^(\d{1,2}):(\d{2})$/); if(!m) throw new Error(`Invalid time: ${t}`); return parseInt(m[1])*60+parseInt(m[2]); }
function toHHMM(min){ const h=Math.floor(min/60), mm=min%60; return `${String(h).padStart(2,'0')}:${String(mm).padStart(2,'0')}`; }

async function readWorkbook(file){
  const ab = await file.arrayBuffer();
  const wb = XLSX.read(ab,{type:'array'});
  const ws = wb.Sheets['Subjects']; if(!ws) throw new Error('Subjects sheet not found');
  return XLSX.utils.sheet_to_json(ws,{defval:''});
}
function detectClasses(rows){
  const map=new Map();
  for(const r of rows){
    const school=String(r['School Name']||'').trim();
    const program=String(r['Program']||'').trim();
    const year=r['Year'], semester=r['Semester'], section=String(r['Section']||'').trim();
    const key = `${school}||${program}||${year}||${semester}||${section}`;
    if(!map.has(key)) map.set(key,{key,school,program,year,semester,section});
  }
  return Array.from(map.values());
}

function buildDayEditor(id, day){
  const wrap=document.createElement('div'); wrap.className='daycard';
  const head=document.createElement('div'); head.className='dayhead';
  head.innerHTML=`<strong>${day}</strong> <button type="button" class="iconbtn" id="${id}-${day}-add">+ Add slot</button>`;
  wrap.appendChild(head);
  const list=document.createElement('div'); list.id=`${id}-${day}-list`; wrap.appendChild(list);
  function addSlot(def={start:'09:00',end:'10:00',type:'Teaching'}){
    if(list.children.length>=10) return alert('Max 10 slots per day');
    const idx=list.children.length, sid=`${id}-${day}-${idx}`;
    const row=document.createElement('div'); row.className='slot';
    row.innerHTML=`
      <input type="time" id="${sid}-start" value="${def.start}">
      <input type="time" id="${sid}-end" value="${def.end}">
      <select id="${sid}-type">
        <option value="Teaching"${def.type==='Teaching'?' selected':''}>Teaching</option>
        <option value="Break"${def.type==='Break'?' selected':''}>Break</option>
        <option value="Lunch"${def.type==='Lunch'?' selected':''}>Lunch</option>
      </select>
      <button type="button" class="iconbtn" id="${sid}-del">✕</button>`;
    list.appendChild(row);
    byId(`${sid}-del`).onclick = () => row.remove();
  }
  byId(`${id}-${day}-add`).onclick = () => addSlot();
  return {wrap, addSlot, getSlots:() => {
    const arr=[]; Array.from(list.children).forEach((row,i)=>{
      const sid=`${id}-${day}-${i}`;
      const start=row.querySelector(`#${sid}-start`)?.value;
      const end=row.querySelector(`#${sid}-end`)?.value;
      const type=row.querySelector(`#${sid}-type`)?.value||'Teaching';
      if(start&&end) arr.push({start,end,type});
    });
    arr.sort((a,b)=>parseMins(a.start)-parseMins(b.start));
    return arr;
  }};
}

function buildClassCard(group, idx){
  const id=`cls${idx}`;
  const card=document.createElement('div'); card.className='card2';
  const title=document.createElement('div'); title.className='group-title';
  title.innerHTML=`<div><span class="badge">${group.school}</span> — <b>${group.program}</b> | Y${group.year} S${group.semester} | Sec ${group.section}</div>`;
  card.appendChild(title);

  const days=['Mon','Tue','Wed','Thu','Fri','Sat'];
  const wd=document.createElement('div'); wd.className='weekdays';
  days.forEach(d=>{
    const lbl=document.createElement('label');
    const cb=Object.assign(document.createElement('input'),{type:'checkbox',checked:['Mon','Tue','Wed','Thu','Fri'].includes(d),id:`${id}-wd-${d}`});
    lbl.appendChild(cb); lbl.appendChild(document.createTextNode(d)); wd.appendChild(lbl);
  });
  card.appendChild(wd);

  const row=document.createElement('div'); row.className='weekdays';
  const room=Object.assign(document.createElement('input'),{placeholder:'Classroom (optional)',id:`${id}-room`});
  room.style.minWidth='220px';
  const copyBtn=Object.assign(document.createElement('button'),{textContent:'Copy Monday to selected days',className:'iconbtn',type:'button'});
  row.appendChild(room); row.appendChild(copyBtn); card.appendChild(row);

  const daygrid=document.createElement('div'); daygrid.className='daygrid';
  const editors={};
  days.forEach(d=>{ const ed=buildDayEditor(id,d); editors[d]=ed; daygrid.appendChild(ed.wrap); });
  card.appendChild(daygrid);

  copyBtn.onclick=()=>{
    const src=editors['Mon'].getSlots();
    days.forEach(d=>{
      if(!byId(`${id}-wd-${d}`).checked || d==='Mon') return;
      const list=document.getElementById(`${id}-${d}-list`); list.innerHTML='';
      src.forEach(s=>editors[d].addSlot(s));
    });
  };

  card.getConfig=()=>{
    const weekdays=days.filter(d=>byId(`${id}-wd-${d}`).checked);
    const perDay={}; weekdays.forEach(d=>perDay[d]=editors[d].getSlots());
    return {weekdays, perDay, room:byId(`${id}-room`).value};
  };
  return card;
}

function renderClassForms(groups){ timingsContainer.innerHTML=''; groups.forEach((g,i)=>timingsContainer.appendChild(buildClassCard(g,i))); runBtn.disabled=groups.length===0; }

function schedule(groups, configs, subjects){
  const idx={};
  for(const s of subjects){
    const key=`${s.school}||${s.program}||${s.year}||${s.semester}||${s.section}`;
    if(!idx[key]) idx[key]=[];
    idx[key].push({code:s.code,name:s.name,faculty:s.faculty,hoursWeek:Number(s.hoursWeek||0),remaining:Number(s.hoursWeek||0)});
  }
  const timetables={}; const facultySummary={}; const classroomUsage={};
  const facultyDaily={}; const roomDaily={};

  function canPlaceFaculty(faculty, day, start, end, classKey){
    if(!facultyDaily[faculty]) facultyDaily[faculty]={};
    const arr=facultyDaily[faculty][day]||[];
    let continuous=1;
    for(const b of arr){
      if(Math.max(b.start,start)<Math.min(b.end,end)) return false; // overlap
      const gap=Math.min(Math.abs(b.start-end), Math.abs(start-b.end));
      const same=b.classKey===classKey;
      if(!same && gap<60) return false; // ≥60 min across different classes
      if(same && gap===0) continuous+=1;
    }
    if(continuous>2) return false;
    return true;
  }
  function placeFaculty(faculty, day, start, end, classKey){
    if(!facultyDaily[faculty]) facultyDaily[faculty]={};
    if(!facultyDaily[faculty][day]) facultyDaily[faculty][day]=[];
    facultyDaily[faculty][day].push({start,end,classKey});
  }
  function canUseRoom(room, day, start, end){
    if(!room) return true;
    if(!roomDaily[room]) roomDaily[room]={};
    const arr=roomDaily[room][day]||[];
    for(const b of arr) if(Math.max(b.start,start)<Math.min(b.end,end)) return false;
    return true;
  }
  function useRoom(room, day, start, end){
    if(!room) return;
    if(!roomDaily[room]) roomDaily[room]={};
    if(!roomDaily[room][day]) roomDaily[room][day]=[];
    roomDaily[room][day].push({start,end});
  }

  groups.forEach((g,i)=>{
    const cfg=configs[i]; const weekdays=cfg.weekdays;
    const classKey=`${g.school}||${g.program}||${g.year}||${g.semester}||${g.section}`;
    const title=`${g.school} — ${g.program} | Y${g.year} S${g.semester} | Sec ${g.section}`;

    const slotsByDay={};
    weekdays.forEach(d=>{
      const teaching=(cfg.perDay[d]||[]).filter(s=>s.type==='Teaching').map(s=>({start:parseMins(s.start),end:parseMins(s.end)})).sort((a,b)=>a.start-b.start);
      for(let k=1;k<teaching.length;k++) if(teaching[k-1].end>teaching[k].start) throw new Error(`Overlapping slots in ${title} ${d}`);
      if(teaching.some(s=>s.end<=s.start)) throw new Error(`Invalid slot in ${title} ${d}`);
      if(teaching.length>10) throw new Error(`More than 10 slots in ${title} ${d}`);
      slotsByDay[d]=teaching;
    });

    timetables[title]={weekdays, slotsByDay, room:cfg.room, rows:[]};
    const subs=(idx[classKey]||[]).map(x=>({...x}));

    function pickNext(){ subs.sort((a,b)=>b.remaining-a.remaining); return subs.find(s=>s.remaining>0)||null; }

    const maxRows=Math.max(...weekdays.map(d=>slotsByDay[d].length),0);
    for(let r=0;r<maxRows;r++){
      const row={time:null,cells:{}};
      for(const d of weekdays){
        const slot=slotsByDay[d][r];
        if(!slot){ row.cells[d]=''; continue; }
        row.time=row.time||`${toHHMM(slot.start)}-${toHHMM(slot.end)}`;
        let placed='';
        for(let attempt=0;attempt<subs.length;attempt++){
          const sub=pickNext(); if(!sub) break;
          if(sub.remaining<=0){ subs.push(subs.shift()); continue; }
          if(!canPlaceFaculty(sub.faculty,d,slot.start,slot.end,classKey)){ subs.push(subs.shift()); continue; }
          if(!canUseRoom(cfg.room,d,slot.start,slot.end)){ subs.push(subs.shift()); continue; }
          placeFaculty(sub.faculty,d,slot.start,slot.end,classKey);
          useRoom(cfg.room,d,slot.start,slot.end);
          const hours=(slot.end-slot.start)/60; sub.remaining-=hours;
          placed=`${sub.code} ${sub.name} — ${sub.faculty}${cfg.room?` (${cfg.room})`:''}`;
          if(!facultySummary[sub.faculty]) facultySummary[sub.faculty]={hours:0,subjects:new Set(),classes:new Set()};
          facultySummary[sub.faculty].hours+=hours;
          facultySummary[sub.faculty].subjects.add(`${sub.code} ${sub.name}`);
          facultySummary[sub.faculty].classes.add(title);
          const rk=cfg.room||'Unassigned'; if(!classroomUsage[rk]) classroomUsage[rk]={used:new Set(),total:0};
          classroomUsage[rk].used.add(`${d}@${slot.start}-${slot.end}`);
          break;
        }
        row.cells[d]=placed;
      }
      timetables[title].rows.push(row);
    }
  });

  const facultyArr=Object.entries(facultySummary).map(([k,v])=>({'Faculty Name':k,'Total Hours':v.hours,'Subjects':Array.from(v.subjects).join('; '),'Classes':Array.from(v.classes).join('; ')}));
  const totals={};
  for(const [k,tt] of Object.entries(timetables)){
    const room=tt.room||'Unassigned';
    totals[room]=(totals[room]||0)+tt.weekdays.reduce((a,d)=>a+(tt.slotsByDay[d]?.length||0),0);
  }
  const classArr=Object.keys({...totals,...Object.fromEntries(Object.keys(timetables).map(k=>[k,0]))}); // ensure key set
  const rooms=set=>Object.keys(totals).concat(Object.keys(classroomUsage)).reduce((a,b)=>{a.add(b);return a;}, new Set());
  const allRooms=rooms(new Set());
  const classUsageArr=Array.from(allRooms).map(room=>({'Classroom':room,'Used Slots (weekly)':classroomUsage[room]?.used?.size||0,'Free Slots (weekly)':Math.max((totals[room]||0)-(classroomUsage[room]?.used?.size||0),0),'Total Slots (weekly)':totals[room]||0}));

  return {timetables, facultySummary: facultyArr, classroomUsage: classUsageArr};
}

function renderPreview(timetables){
  preview.innerHTML='';
  for(const [key,tt] of Object.entries(timetables)){
    const card=document.createElement('div'); card.className='card container';
    const title=document.createElement('h2'); title.innerHTML=`Timetable — <span class="badge">${key}</span>`; card.appendChild(title);
    const table=document.createElement('table');
    const thead=document.createElement('thead'); const trh=document.createElement('tr');
    trh.appendChild(Object.assign(document.createElement('th'),{textContent:'Time'}));
    for(const d of tt.weekdays) trh.appendChild(Object.assign(document.createElement('th'),{textContent:d}));
    thead.appendChild(trh); table.appendChild(thead);
    const tbody=document.createElement('tbody');
    for(const row of tt.rows){
      const tr=document.createElement('tr');
      const tdT=document.createElement('td'); tdT.className='timecol'; tdT.textContent=row.time||''; tr.appendChild(tdT);
      for(const d of tt.weekdays){ const td=document.createElement('td'); td.textContent=row.cells[d]||''; tr.appendChild(td); }
      tbody.appendChild(tr);
    }
    table.appendChild(tbody); card.appendChild(table); preview.appendChild(card);
  }
}

function buildOutputWorkbook(timetables, facultySummary, classroomUsage){
  const wb=XLSX.utils.book_new();
  const out=[];
  for(const [key,tt] of Object.entries(timetables)){
    out.push([`Timetable — ${key}`]);
    out.push(['Time',...tt.weekdays]);
    for(const row of tt.rows){
      const r=[row.time||'']; for(const d of tt.weekdays) r.push(row.cells[d]||''); out.push(r);
    }
    out.push(['']);
  }
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(out), 'Timetables');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(facultySummary), 'Faculty Summary');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(classroomUsage), 'Classroom Usage');
  const wbout=XLSX.write(wb,{bookType:'xlsx',type:'array'});
  return new Blob([wbout],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
}

fileInput.addEventListener('change', async () => {
  outputWorkbookBlob=null; dlBtn.disabled=true; runBtn.disabled=true; preview.innerHTML=''; timingsContainer.innerHTML='';
  try{
    logStatus('Reading workbook…');
    const rows=await readWorkbook(fileInput.files[0]);
    subjectsRows=rows.map(r=>({
      school:String(r['School Name']||'').trim(),
      program:String(r['Program']||'').trim(),
      year:r['Year'],
      semester:r['Semester'],
      section:String(r['Section']||'').trim(),
      code:String(r['Subject Code']||'').trim(),
      name:String(r['Subject Name']||'').trim(),
      faculty:String(r['Faculty Name']||'').trim(),
      hoursWeek:Number(r['Hours/Week']||0)
    })).filter(r=>r.program && r.section && r.code && r.name && r.faculty && r.hoursWeek>0);
    if(!subjectsRows.length){ logStatus('No valid rows found.'); return; }
    classGroups=detectClasses(rows);
    renderClassForms(classGroups);
    logStatus('Define per-day slots for each class, then Generate.');
  }catch(e){ console.error(e); logStatus('Error: '+e.message); }
});

runBtn.addEventListener('click', () => {
  try{
    const cards=Array.from(timingsContainer.children);
    const configs=cards.map(c=>c.getConfig());
    logStatus('Scheduling…');
    const {timetables, facultySummary, classroomUsage} = schedule(classGroups, configs, subjectsRows);
    renderPreview(timetables);
    logStatus('Building Excel…');
    outputWorkbookBlob = buildOutputWorkbook(timetables, facultySummary, classroomUsage);
    dlBtn.disabled=false; logStatus('Done ✔️');
  }catch(e){ console.error(e); logStatus('Error: '+e.message); }
});

dlBtn.addEventListener('click', () => {
  if(!outputWorkbookBlob) return;
  const url=URL.createObjectURL(outputWorkbookBlob);
  const a=document.createElement('a'); a.href=url; a.download='timetables.xlsx'; a.click();
  URL.revokeObjectURL(url);
});
