function parseDate(raw){
  if(raw===undefined||raw===null||raw==='') return null;
  // Numeric string -> number
  if(typeof raw === 'string' && /^\d+(\.\d+)?$/.test(raw)) raw = Number(raw);
  if(typeof raw === 'number' && !Number.isNaN(raw)){
    const epoch = new Date(Date.UTC(1899,11,30));
    const msPerDay = 24*60*60*1000;
    const d = new Date(epoch.getTime() + raw*msPerDay);
    return isNaN(d)?null:d;
  }
  const d=new Date(raw);
  return isNaN(d)?null:d;
}
function formatYMD(d){ if(!(d instanceof Date)||isNaN(d))return ''; const y=d.getFullYear(); const m=String(d.getMonth()+1).padStart(2,'0'); const day=String(d.getDate()).padStart(2,'0'); return `${y}-${m}-${day}`; }
function addDays(d,n){ const x=new Date(d.getTime()); x.setDate(x.getDate()+n); return x; }
function daysBetween(start,end){ const ms=24*60*60*1000; return Math.max((end-start)/ms,0); }

let dayWidth = 48; // px per day (zoomable)
const MIN_DAY_WIDTH = 12;
const MAX_DAY_WIDTH = 128;

function updateZoomLabel(){
  const label = document.getElementById('zoomLevelLabel');
  if(label) label.textContent = `Day Width: ${dayWidth}px`;
  document.documentElement.style.setProperty('--day-width', dayWidth+'px');
}

function zoom(delta){
  dayWidth = Math.min(MAX_DAY_WIDTH, Math.max(MIN_DAY_WIDTH, dayWidth + delta));
  updateZoomLabel();
  // Re-render with current cached tasks
  if(window.__lastTasks) render(window.__lastTasks);
}

function zoomFit(){
  // Attempt to fit entire range into visible width (timeline-col client width).
  const col = document.querySelector('.timeline-col');
  const tasks = window.__lastTasks || [];
  if(!col || tasks.length===0) return;
  let minStart=tasks[0].start; let maxEnd=tasks[0].end;
  for(const t of tasks){ if(t.start<minStart)minStart=t.start; if(t.end>maxEnd)maxEnd=t.end; }
  const totalDays = daysBetween(minStart, maxEnd)||1;
  const padding = 40; // px margin
  const available = col.clientWidth - padding;
  if(available <= 0) return;
  const target = Math.floor(available / totalDays);
  dayWidth = Math.min(MAX_DAY_WIDTH, Math.max(MIN_DAY_WIDTH, target));
  updateZoomLabel();
  render(tasks);
}

function render(tasksRaw){
  const tasks=tasksRaw.map(t=>({
    task:String(t.task||'').trim(),
    owner:String(t.owner||'').trim(),
    priority:String(t.priority||'').trim(),
    status:String(t.status||'').trim(),
    start:parseDate(t.start),
    end:parseDate(t.end)
  })).filter(t=>t.task&&t.start&&t.end);

  if(tasks.length===0){ setStatus('No valid tasks found.'); clearUI(); return; }

  let minStart=tasks[0].start; let maxEnd=tasks[0].end;
  for(const t of tasks){ if(t.start<minStart)minStart=t.start; if(t.end>maxEnd)maxEnd=t.end; }

  const totalDays=daysBetween(minStart,maxEnd)||1;

  window.__lastTasks = tasks; // cache for zoom re-render
  const headerEl=document.getElementById('timelineHeader');
  headerEl.style.gridTemplateColumns=`repeat(${totalDays}, ${dayWidth}px)`;
  headerEl.innerHTML='';
  let lastMonth=null, monthStartIndex=0;
  function injectMonth(endIdx){
    if(lastMonth===null) return;
    const span=endIdx-monthStartIndex;
    const mEl=document.createElement('div');
    mEl.className='timeline-header-month';
    mEl.style.gridColumn=`${monthStartIndex+1} / span ${span}`;
    mEl.textContent=lastMonth;
    headerEl.appendChild(mEl);
  }
  const skipEvery = dayWidth < 28 ? 2 : (dayWidth < 20 ? 3 : 1);
  for(let i=0;i<totalDays;i++){
    const dayDate=addDays(minStart,i);
    const monthLabel=dayDate.toLocaleString('default',{month:'short', year:'numeric'});
    if(monthLabel!==lastMonth){
      injectMonth(i);
      lastMonth=monthLabel;
      monthStartIndex=i;
    }
    const dCell=document.createElement('div');
    dCell.className='timeline-header-day';
    if(dayWidth < 16){
      // ultra compact: show just a dot every day and numeric every 5th
      const dayNum = dayDate.getDate();
      dCell.textContent = (dayNum % 5 === 0) ? String(dayNum) : '·';
    } else if(skipEvery > 1 && (i % skipEvery) !== 0){
      dCell.textContent='';
    } else {
      dCell.textContent=String(dayDate.getDate());
    }
    if(dayDate.getDay()===0 || dayDate.getDay()===6){
      dCell.classList.add('weekend');
    }
    dCell.style.gridColumn=(i+1);
    headerEl.appendChild(dCell);
  }
  injectMonth(totalDays);

  const listEl=document.getElementById('taskList'); listEl.innerHTML='';
  tasks.forEach((t, idx)=>{ const item=document.createElement('div'); item.className='task-item'; item.dataset.row=idx; item.dataset.key=t.task.toLowerCase(); const metaOwner=t.owner?` • ${t.owner}`:''; const metaPri=t.priority?` • ${t.priority}`:''; const metaStat=t.status?` • ${t.status}`:''; item.innerHTML=`<div class="task-name">${escapeHtml(t.task)}</div><div class="task-meta">${formatYMD(t.start)} → ${formatYMD(t.end)}${escapeHtml(metaOwner)}${escapeHtml(metaPri)}${escapeHtml(metaStat)}</div>`; listEl.appendChild(item); });

  const bodyEl=document.getElementById('timelineBody'); bodyEl.innerHTML=''; bodyEl.style.gridTemplateColumns=`repeat(${totalDays}, ${dayWidth}px)`; bodyEl.style.gridTemplateRows=`repeat(${tasks.length}, 48px)`;
  for(let r=0;r<tasks.length;r++){ for(let c=0;c<totalDays;c++){ const cell=document.createElement('div'); cell.className='timeline-cell'; const dayDate = addDays(minStart,c); if(dayDate.getDay()===0 || dayDate.getDay()===6) cell.classList.add('weekend'); cell.style.gridRow=(r+1); cell.style.gridColumn=(c+1); bodyEl.appendChild(cell); }}

  const allTaskItems = Array.from(document.querySelectorAll('.task-item'));
  tasks.forEach((t,rowIdx)=>{ const startOffset=daysBetween(minStart,t.start); const durDays=Math.max(daysBetween(t.start,t.end),1); const bar=document.createElement('div'); bar.className='timeline-bar'; const color=pickBarColor(t.status,t.priority); bar.style.background=color; const pxLeft=startOffset*dayWidth; const pxWidth=durDays*dayWidth; const pxTop=rowIdx*48; bar.style.left=pxLeft+'px'; bar.style.width=pxWidth+'px'; bar.style.top=pxTop+'px'; bar.title=`${t.task}\n${formatYMD(t.start)} → ${formatYMD(t.end)}`; bar.textContent=t.task; bar.dataset.row=rowIdx; bar.dataset.key=t.task.toLowerCase();
    // Hover interactions
    bar.addEventListener('mouseenter', ()=> highlightRow(rowIdx));
    bar.addEventListener('mouseleave', clearHighlight);
    bodyEl.appendChild(bar); });

  // Add hover listeners to task list items
  allTaskItems.forEach(item=>{
    item.addEventListener('mouseenter', ()=> highlightRow(Number(item.dataset.row)));
    item.addEventListener('mouseleave', clearHighlight);
  });

  function highlightRow(row){
    const bars = Array.from(document.querySelectorAll('.timeline-bar'));
    bars.forEach(b=>{ if(Number(b.dataset.row)===row){ b.classList.add('hovering'); b.classList.remove('dimmed'); } else { b.classList.add('dimmed'); b.classList.remove('hovering'); }});
    allTaskItems.forEach(i=>{ if(Number(i.dataset.row)===row){ i.classList.add('hover-match'); i.classList.remove('dimmed'); } else { i.classList.remove('hover-match'); i.classList.add('dimmed'); }});
  }
  function clearHighlight(){
    const bars = Array.from(document.querySelectorAll('.timeline-bar'));
    bars.forEach(b=> b.classList.remove('hovering','dimmed'));
    allTaskItems.forEach(i=> i.classList.remove('hover-match','dimmed'));
  }

  // Today line rendering
  const today=new Date(); today.setHours(0,0,0,0);
  if(today>=minStart && today<=maxEnd){
    const offset=daysBetween(minStart,today)*dayWidth;
    const line=document.createElement('div');
    line.className='today-line';
    line.style.left=offset+'px';
    bodyEl.appendChild(line);
  }

  setStatus(`Loaded ${tasks.length} tasks • ${formatYMD(minStart)} → ${formatYMD(maxEnd)} (${totalDays} days)`);
}

function pickBarColor(status,priority){ status=(status||'').toLowerCase(); priority=(priority||'').toLowerCase(); if(status.includes('blocked')) return 'var(--bar-blocked)'; if(status.includes('risk')||status.includes('at risk')) return 'var(--bar-atrisk)'; if(status.includes('track')) return 'var(--bar-ontrack)'; if(priority==='p0') return 'var(--bar-ontrack)'; if(priority==='p1') return 'var(--bar-atrisk)'; if(priority==='p2') return 'var(--bar-default)'; return 'var(--bar-default)'; }
function setStatus(msg){ document.getElementById('status').textContent=msg; }
function clearUI(){ document.getElementById('timelineHeader').innerHTML=''; document.getElementById('timelineBody').innerHTML=''; document.getElementById('taskList').innerHTML=''; }
function escapeHtml(str){ return String(str).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&#039;'); }

async function loadData(){ setStatus('Loading…'); try { const res=await fetch('/api/tasks'); if(!res.ok) throw new Error('Bad response from /api/tasks'); const tasks=await res.json(); render(tasks); } catch(err){ console.error(err); setStatus('Error loading data.'); clearUI(); }}

document.getElementById('refreshBtn').addEventListener('click', loadData);
const zoomInBtn = document.getElementById('zoomIn');
const zoomOutBtn = document.getElementById('zoomOut');
const zoomFitBtn = document.getElementById('zoomFit');
if(zoomInBtn) zoomInBtn.addEventListener('click', ()=> zoom(+6));
if(zoomOutBtn) zoomOutBtn.addEventListener('click', ()=> zoom(-6));
if(zoomFitBtn) zoomFitBtn.addEventListener('click', zoomFit);
updateZoomLabel();
loadData();