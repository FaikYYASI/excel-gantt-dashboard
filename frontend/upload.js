async function refreshStatus(){
  try {
    const r = await fetch('/api/status');
    const j = await r.json();
    const statusEl = document.getElementById('status');
    if (j.ready) {
      statusEl.textContent = `Loaded ${j.tasks} tasks from sheet ${j.sheet}`;
    } else {
      statusEl.textContent = 'No workbook uploaded yet.';
    }
  } catch(e){ console.error(e); }
}

async function handleUpload(e){
  e.preventDefault();
  const fileInput = document.getElementById('fileInput');
  if (!fileInput.files.length){ alert('Select a .xlsx file first'); return; }
  const formData = new FormData();
  formData.append('file', fileInput.files[0]);
  try {
    const res = await fetch('/api/upload',{ method:'POST', body: formData });
    const j = await res.json();
    if(!res.ok || !j.ok){ alert('Upload failed: '+(j.error||res.status)); return; }
    document.getElementById('status').textContent = `Uploaded. ${j.tasks} tasks parsed.`;
    // Auto refresh tasks view
    await loadData();
  } catch(err){
    alert('Upload error: '+err.message);
  }
}

// Wire
const form = document.getElementById('uploadForm');
if (form) form.addEventListener('submit', handleUpload);

refreshStatus();