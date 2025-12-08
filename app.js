// Config - replace API_BASE with your Apps Script web app URL
const API_BASE = "REPLACE_WITH_YOUR_WEBAPP_URL"; // e.g. https://script.google.com/macros/s/xxxx/exec

// simple helper
async function apiGet(params = {}) {
  const url = new URL(API_BASE);
  Object.keys(params).forEach(k => url.searchParams.append(k, params[k]));
  const res = await fetch(url.toString());
  return res.json();
}

async function apiPost(payload) {
  const res = await fetch(API_BASE, {
    method: 'POST',
    headers: {'Content-Type':'application/json'},
    body: JSON.stringify(payload)
  });
  return res.json();
}

// UI wiring
document.addEventListener('DOMContentLoaded', async () => {
  const navDashboard = document.getElementById('nav-dashboard');
  const navProject = document.getElementById('nav-project');
  const navUpload = document.getElementById('nav-upload');

  const pageDashboard = document.getElementById('page-dashboard');
  const pageProject = document.getElementById('page-project');
  const pageUpload = document.getElementById('page-upload');

  function setActive(btn, page, title) {
    document.querySelectorAll('.nav-btn').forEach(n=>n.classList.remove('active'));
    btn.classList.add('active');
    document.querySelectorAll('.page').forEach(p=>p.classList.add('hidden'));
    page.classList.remove('hidden');
    document.getElementById('page-title').textContent = title;
  }

  navDashboard.onclick = () => setActive(navDashboard, pageDashboard, 'Project Dashboard');
  navProject.onclick = () => setActive(navProject, pageProject, 'Project Details');
  navUpload.onclick = () => setActive(navUpload, pageUpload, 'Upload Weekly Excel Updates');

  // Load dashboard data
  await loadProjects();

  // Project select change
  document.getElementById('project-select').addEventListener('change', async (e) => {
    const id = e.target.value;
    if (id) await loadProjectDetail(id);
  });

  // Generate summary (placeholder)
  document.getElementById('gen-summary').addEventListener('click', () => {
    alert('This would call an AI summarizer. For now it is a placeholder.');
  });

  // Upload handlers
  document.getElementById('process-file').addEventListener('click', async () => {
    const fi = document.getElementById('file-input');
    const file = fi.files[0];
    if (!file) return alert('Choose an XLSX file first.');
    const results = await parseXlsx(file);
    // Expect results to be array of objects. We'll send as bulkupload
    const resp = await apiPost({ action: 'bulkupload', rows: results });
    document.getElementById('upload-result').innerText = JSON.stringify(resp, null, 2);
    // reload dashboard
    await loadProjects();
  });

});

// parse xlsx via SheetJS to array of objects
async function parseXlsx(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      const data = new Uint8Array(e.target.result);
      const wb = XLSX.read(data, {type:'array'});
      // assume first sheet
      const first = wb.SheetNames[0];
      const ws = wb.Sheets[first];
      const json = XLSX.utils.sheet_to_json(ws, {defval:''});
      // normalize keys to match our sheet headers if possible
      // json is array of {id:..., project_id:..., date:..., user:..., type:..., text:...}
      resolve(json);
    };
    reader.onerror = reject;
    reader.readAsArrayBuffer(file);
  });
}

async function loadProjects() {
  const data = await apiGet({ action: 'projects' });
  const rows = Array.isArray(data) ? data : (data.projects || []);
  const tbody = document.querySelector('#projects-table tbody');
  tbody.innerHTML = '';
  rows.forEach(r => {
    const tr = document.createElement('tr');
    tr.innerHTML = `<td>${r.id}</td><td>${r.name}</td><td>${r.owner}</td><td>${r.status}</td>`;
    tbody.appendChild(tr);
  });

  // status summary
  const summary = {};
  rows.forEach(r => {
    summary[r.status] = (summary[r.status] || 0) + 1;
  });
  const sumEl = document.getElementById('status-summary');
  sumEl.innerHTML = '';
  Object.keys(summary).forEach(k => {
    const li = document.createElement('li');
    li.textContent = `${k}: ${summary[k]}`;
    sumEl.appendChild(li);
  });

  // populate select in project tab
  const sel = document.getElementById('project-select');
  sel.innerHTML = '<option value="">-- select --</option>';
  rows.forEach(r => {
    const opt = document.createElement('option');
    opt.value = r.id;
    opt.textContent = `${r.id} - ${r.name}`;
    sel.appendChild(opt);
  });
}

async function loadProjectDetail(id) {
  const res = await apiGet({ action: 'project', id });
  const project = res.project || {};
  const updates = res.updates || [];
  document.getElementById('pd-title').textContent = `Project: ${project.name || ''}`;
  document.getElementById('pd-owner').textContent = project.owner || '';
  document.getElementById('pd-status').textContent = project.status || '';
  document.getElementById('pd-summary').textContent = project.summary || '';

  const tbody = document.querySelector('#updates-table tbody');
  tbody.innerHTML = '';
  updates.forEach(u => {
    const tr = document.createElement('tr');
    tr.innerHTML = `<td>${u.date}</td><td>${u.user}</td><td>${u.type}</td><td>${u.text}</td>`;
    tbody.appendChild(tr);
  });
}
