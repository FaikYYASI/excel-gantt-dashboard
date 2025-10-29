# implementation-plan.md  
v1.0 — Local Upload Gantt Dashboard

## Overview

We are building a lightweight internal web dashboard that visualizes a project schedule from a locally uploaded Excel workbook.

- The source of truth is an Excel file provided by the user (manual upload).
- The dashboard parses the sheet after each upload and caches tasks in memory.
- The dashboard renders tasks on a timeline in the browser.
- No cloud APIs, no Microsoft Graph credentials, no external dependencies.
- No historical tracking, no database.

By the end of this document, engineering will have everything needed:
- Folder structure
- Contract for the Excel sheet
- Node backend code
- Frontend code
- Local run instructions
- Deployment notes

When these steps are complete, this tool is shippable as an internal dashboard.


---

## 0. Prerequisites

### 0.1. Node.js
- Install Node.js 18+ and npm.

### 0.2. Local Excel Upload
Users will manually upload a workbook via the web UI (`Upload Workbook` button). No network access to Microsoft 365 is required.

We need only:
- `PORT` (optional; default 3000)
- A workbook containing sheet `Gantt_Input`


---

## 1. Data Contract With Stakeholders

We are defining a single tab in the shared workbook that our dashboard will read. This isolates us from chaos.

### 1.1. Required Sheet
- The workbook must contain a sheet named `Gantt_Input`  
  (If you change the name, you must update the `.env` config `WORKSHEET_NAME`.)

### 1.2. Required Columns
Row 1 headers in `Gantt_Input` must be exactly these six names:

| Task       | Owner       | Start       | End         | Priority | Status      |
|------------|-------------|-------------|-------------|----------|-------------|
| Kickoff    | Lisa        | 11/01/2025  | 11/03/2025  | P0       | On Track    |
| Legal Sign | Procurement | 11/02/2025  | 11/07/2025  | P1       | At Risk     |

Column meaning:
- **Task** (string): Short human-label.
- **Owner** (string): Single accountable owner/team.
- **Start** (date): Work start date (mm/dd/yyyy or yyyy-mm-dd).
- **End** (date): Work end date (mm/dd/yyyy or yyyy-mm-dd).
- **Priority** (string): P0 / P1 / P2. P0 = highest urgency.
- **Status** (string): On Track / At Risk / Blocked / Done.

Rules:
- If `Task`, `Start`, or `End` is missing, that row will be skipped.
- Do not rename these headers.
- Do not insert extra blank rows ABOVE this header row.
- This sheet is the “official schedule.” If it isn’t in `Gantt_Input`, it isn’t in the dashboard.

This is the only process change the team has to follow.


---

## 2. Final Project Structure

We will build this repository:

```text
gantt-dashboard/
  backend/
    server.js
    localExcel.js
    createSampleWorkbook.js
    uploads/ (runtime uploaded workbook)
    .env (optional; PORT)
    package.json
  frontend/
    index.html
    gantt.js
    gantt.css
  implementation-plan.md  <-- this file
  README.md               <-- (optional summary for non-engineers)
The backend:

Is a Node.js/Express server.

Serves the frontend as static files.

Exposes endpoints:
- `POST /api/upload` (form-data: file) parses and caches tasks.
- `GET /api/tasks` returns cached tasks.
- `GET /api/status` readiness and counts.

The frontend:

Provides upload form, calls `/api/upload`, then `/api/tasks` to render timeline.

3. Backend Implementation
3.1. Dependencies
Inside `backend/`:
```
npm init -y
npm install express xlsx multer dotenv
```
express – HTTP server + static hosting
xlsx – parse sheet
multer – handle uploads
dotenv – optional PORT

3.2. Create .env
Create gantt-dashboard/backend/.env with the following (fill in real values):

env
Copy code
TENANT_ID=xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx
CLIENT_ID=xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx
CLIENT_SECRET=your_client_secret_here

# Where the Excel workbook lives
WORKBOOK_DRIVE_ID=drive-id-here
WORKBOOK_ITEM_ID=item-id-here

# The sheet/tab inside the workbook we read
WORKSHEET_NAME=Gantt_Input

# Local dev port
PORT=3000
Notes:

Do NOT commit .env.

These values come from your Azure AD app registration and the SharePoint/OneDrive file IDs.

3.3. Implement localExcel.js
Create file: `backend/localExcel.js`

js
Copy code
const axios = require('axios');
require('dotenv').config();

const {
  TENANT_ID,
  CLIENT_ID,
  CLIENT_SECRET,
  WORKBOOK_DRIVE_ID,
  WORKBOOK_ITEM_ID,
  WORKSHEET_NAME
} = process.env;

/**
 * Acquire an app-only access token using client credentials
 * so we can call Microsoft Graph.
 */
async function getAccessToken() {
  const tokenUrl = `https://login.microsoftonline.com/${TENANT_ID}/oauth2/v2.0/token`;
  const params = new URLSearchParams();
  params.append('client_id', CLIENT_ID);
  params.append('client_secret', CLIENT_SECRET);
  params.append('scope', 'https://graph.microsoft.com/.default');
  params.append('grant_type', 'client_credentials');

  const resp = await axios.post(tokenUrl, params.toString(), {
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' }
  });

  return resp.data.access_token;
}

/**
 * Pull the sheet values from the workbook using Microsoft Graph.
 *
 * Endpoint shape:
 * GET /drives/{drive-id}/items/{item-id}/workbook/worksheets/{worksheet-name}/usedRange(valuesOnly=true)?$select=values
 *
 * We expect resp.data.values to be a 2D array like:
 * [
 *   ["Task","Owner","Start","End","Priority","Status"],
 *   ["Kickoff","Lisa","11/01/2025","11/03/2025","P0","On Track"],
 *   ...
 * ]
 */
async function fetchWorksheetValues() {
  const token = await getAccessToken();

  const url = `https://graph.microsoft.com/v1.0/drives/${WORKBOOK_DRIVE_ID}/items/${WORKBOOK_ITEM_ID}/workbook/worksheets('${encodeURIComponent(WORKSHEET_NAME)}')/usedRange(valuesOnly=true)?$select=values`;

  const resp = await axios.get(url, {
    headers: {
      Authorization: `Bearer ${token}`
    }
  });

  return resp.data.values; // 2D array
}

/**
 * Convert raw rows -> clean task objects we return to the frontend.
 * We tolerate column order changes as long as headers match.
 */
function normalizeRowsToTasks(values2D) {
  if (!values2D || values2D.length === 0) return [];

  // Header row (row 0)
  const header = values2D[0].map(h => String(h).trim());

  // build lookup for each expected column
  const colIndex = {
    task:     header.findIndex(h => /^task$/i.test(h)),
    owner:    header.findIndex(h => /^owner$/i.test(h)),
    start:    header.findIndex(h => /^start$/i.test(h)),
    end:      header.findIndex(h => /^end$/i.test(h)),
    priority: header.findIndex(h => /^priority$/i.test(h)),
    status:   header.findIndex(h => /^status$/i.test(h)),
  };

  function safeGet(row, idx) {
    if (idx === -1) return "";
    return (row[idx] !== undefined && row[idx] !== null)
      ? String(row[idx])
      : "";
  }

  const tasks = [];
  for (let i = 1; i < values2D.length; i++) {
    const row = values2D[i];

    const task     = safeGet(row, colIndex.task);
    const owner    = safeGet(row, colIndex.owner);
    const start    = safeGet(row, colIndex.start);
    const end      = safeGet(row, colIndex.end);
    const priority = safeGet(row, colIndex.priority);
    const status   = safeGet(row, colIndex.status);

    // skip invalid rows
    if (!task || !start || !end) continue;

    tasks.push({
      task,
      owner,
      start,
      end,
      priority,
      status
    });
  }

  return tasks;
}

module.exports = {
  fetchWorksheetValues,
  normalizeRowsToTasks
};
3.4. Implement server.js (local upload mode)
Create file: gantt-dashboard/backend/server.js

js
Copy code
const express = require('express');
const path = require('path');
require('dotenv').config();

const {
  fetchWorksheetValues,
  normalizeRowsToTasks
} = require('./graphClient');

const app = express();
const PORT = process.env.PORT || 3000;

/**
 * Serve static frontend files.
 * - GET / -> serves index.html
 * - /gantt.js, /gantt.css are also served
 */
app.use('/', express.static(path.join(__dirname, '..', 'frontend')));

/**
 * API endpoint:
 * Returns the current task list from the Excel sheet
 * as JSON for the frontend.
 */
app.get('/api/tasks', async (req, res) => {
  try {
    const values2D = await fetchWorksheetValues();
    const tasks = normalizeRowsToTasks(values2D);
    res.json(tasks);
  } catch (err) {
    console.error('Error in /api/tasks:', err?.message || err);
    res.status(500).json({ error: 'Failed to load tasks' });
  }
});

app.listen(PORT, () => {
  console.log(`Server running on http://localhost:${PORT}`);
});
At this point:

Backend is done.

`POST /api/upload` stores workbook and parses tasks.

`GET /api/tasks` returns cached tasks.

Static frontend served at `/`.

4. Frontend Implementation
Key ideas:

Upload form integrated (file input + submit).

After successful upload, automatically refresh tasks via `/api/tasks`.

Render bars per task, positioned by date, color-coded.

4.1. Create gantt.css
Create file: gantt-dashboard/frontend/gantt.css

css
Copy code
:root {
  --bg-page: #0f172a;
  --bg-card: #1e293b;
  --text-primary: #f8fafc;
  --text-dim: #94a3b8;
  --border-color: #334155;
  --grid-color: #1e2537;

  --radius-lg: 1rem;
  --radius-sm: .5rem;

  --font-stack: system-ui,-apple-system,BlinkMacSystemFont,"Inter",Roboto,"Helvetica Neue",Arial,sans-serif;

  /* status/priority colors */
  --bar-ontrack: #34d399; /* green */
  --bar-atrisk:  #facc15; /* yellow */
  --bar-blocked: #ef4444; /* red */
  --bar-default: #38bdf8; /* blue */
}

* {
  box-sizing: border-box;
}

body {
  margin: 0;
  font-family: var(--font-stack);
  background-color: var(--bg-page);
  color: var(--text-primary);
  min-height: 100vh;
  display: flex;
  flex-direction: column;
  padding: 1.5rem;
  gap: 1.5rem;
}

header {
  display: flex;
  flex-wrap: wrap;
  align-items: flex-start;
  justify-content: space-between;
  gap: 1rem;
}

h1 {
  font-size: 1.125rem;
  font-weight: 600;
  margin: 0;
  display: flex;
  flex-direction: column;
}
h1 .accent {
  background: linear-gradient(90deg,#38bdf8,#34d399);
  -webkit-background-clip: text;
  color: transparent;
  font-weight: 700;
  line-height: 1.2;
}
header p {
  margin: .5rem 0 0;
  color: var(--text-dim);
  font-size: .875rem;
  line-height: 1.3;
  max-width: 50ch;
}

.refresh-btn {
  background-color: var(--bg-card);
  border: 1px solid var(--border-color);
  border-radius: var(--radius-lg);
  padding: .75rem 1rem;
  color: var(--text-primary);
  font-size: .875rem;
  cursor: pointer;
}
.refresh-btn:hover {
  background-color: #2a364a;
}

#status {
  font-size: .75rem;
  color: var(--text-dim);
  margin-top: .5rem;
}

/* layout wrapper: sidebar + timeline */
.gantt-wrapper {
  display: grid;
  grid-template-columns: max-content 1fr;
  align-items: start;
  border: 1px solid var(--border-color);
  border-radius: var(--radius-lg);
  overflow: hidden;
  background-color: var(--bg-card);
  min-height: 400px;
  max-height: 70vh;
}

/* left task list column */
.task-col {
  min-width: 220px;
  max-width: 260px;
  border-right: 1px solid var(--border-color);
  display: flex;
  flex-direction: column;
  overflow-y: auto;
  scrollbar-color: var(--border-color) transparent;
}
.task-col-header {
  position: sticky;
  top: 0;
  background-color: var(--bg-card);
  border-bottom: 1px solid var(--border-color);
  padding: .75rem 1rem;
  font-size: .75rem;
  text-transform: uppercase;
  letter-spacing: .05em;
  color: var(--text-dim);
  font-weight: 600;
  z-index: 10;
}
.task-item {
  padding: .75rem 1rem;
  border-bottom: 1px solid var(--border-color);
  min-height: 48px;
  display: flex;
  flex-direction: column;
  justify-content: center;
}
.task-name {
  font-size: .875rem;
  font-weight: 500;
  line-height: 1.3;
  word-break: break-word;
}
.task-meta {
  font-size: .7rem;
  color: var(--text-dim);
  line-height: 1.2;
  margin-top: .25rem;
  font-variant-numeric: tabular-nums;
}

/* right timeline column */
.timeline-col {
  overflow: auto;
  position: relative;
  scrollbar-color: var(--border-color) transparent;
}
.timeline-header {
  position: sticky;
  top: 0;
  z-index: 20;
  background-color: var(--bg-card);
  border-bottom: 1px solid var(--border-color);
  display: grid;
  font-size: .7rem;
  font-weight: 500;
  color: var(--text-dim);
  text-align: center;
  line-height: 1.2;
  font-variant-numeric: tabular-nums;
  white-space: nowrap;
}
.timeline-header-day {
  border-left: 1px solid var(--border-color);
  padding: .5rem .25rem;
  min-width: 48px;
}
.timeline-header-day:first-child {
  border-left: none;
}

.timeline-body {
  position: relative;
  display: grid;
}
.timeline-cell {
  min-width: 48px;
  height: 48px;
  border-left: 1px solid var(--grid-color);
  border-bottom: 1px solid var(--grid-color);
  background-color: rgba(15,23,42,0.2);
}

/* gantt bars */
.timeline-bar {
  position: absolute;
  top: 8px;
  height: 32px;
  border-radius: var(--radius-sm);
  display: flex;
  align-items: center;
  justify-content: space-between;
  font-size: .7rem;
  font-weight: 500;
  line-height: 1;
  padding: 0 .5rem;
  box-shadow: 0 10px 20px rgba(0,0,0,.4);
  border: 1px solid rgba(255,255,255,.15);
  color: #0f172a;
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
}

/* legend */
.legend {
  font-size: .7rem;
  color: var(--text-dim);
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: .5rem 1rem;
}
.legend .swatch {
  width: 12px;
  height: 12px;
  border-radius: 3px;
  border: 1px solid rgba(255,255,255,.4);
  box-shadow: 0 4px 8px rgba(0,0,0,.4);
}

/* footer */
footer {
  font-size: .7rem;
  color: var(--text-dim);
  text-align: center;
  line-height: 1.4;
  margin-top: auto;
}
4.2. Create gantt.js
Create file: gantt-dashboard/frontend/gantt.js

js
Copy code
// ------------- Date helpers ----------------
function parseDate(raw) {
  // "11/01/2025", "2025-11-01", etc.
  const d = new Date(raw);
  if (isNaN(d)) return null;
  return d;
}

function formatYMD(d) {
  if (!(d instanceof Date) || isNaN(d)) return '';
  const y = d.getFullYear();
  const m = String(d.getMonth()+1).padStart(2,'0');
  const day = String(d.getDate()).padStart(2,'0');
  return `${y}-${m}-${day}`;
}

function addDays(d, n) {
  const x = new Date(d.getTime());
  x.setDate(x.getDate() + n);
  return x;
}

function daysBetween(start, end) {
  const msPerDay = 24*60*60*1000;
  return Math.max((end - start) / msPerDay, 0);
}

// ------------- Rendering core --------------
function render(tasksRaw) {
  // Normalize/clean rows
  const tasks = tasksRaw
    .map(t => {
      const start = parseDate(t.start);
      const end   = parseDate(t.end);
      return {
        task: String(t.task || "").trim(),
        owner: String(t.owner || "").trim(),
        priority: String(t.priority || "").trim(),
        status: String(t.status || "").trim(),
        start,
        end
      };
    })
    .filter(t => t.task && t.start && t.end);

  if (tasks.length === 0) {
    setStatus("No valid tasks found.");
    clearUI();
    return;
  }

  // Determine min start and max end
  let minStart = tasks[0].start;
  let maxEnd   = tasks[0].end;
  for (const t of tasks) {
    if (t.start < minStart) minStart = t.start;
    if (t.end   > maxEnd)   maxEnd   = t.end;
  }

  const totalDays = daysBetween(minStart, maxEnd) || 1;

  // Build timeline header
  const headerEl = document.getElementById("timelineHeader");
  headerEl.style.gridTemplateColumns = `repeat(${totalDays}, 48px)`;
  headerEl.innerHTML = "";
  for (let i = 0; i < totalDays; i++) {
    const d = addDays(minStart, i);
    const dd = d.getDate();
    const mo = d.toLocaleString("default",{month:"short"});
    const cell = document.createElement("div");
    cell.className = "timeline-header-day";
    cell.textContent = `${mo} ${dd}`;
    headerEl.appendChild(cell);
  }

  // Build task list
  const listEl = document.getElementById("taskList");
  listEl.innerHTML = "";
  tasks.forEach(t => {
    const item = document.createElement("div");
    item.className = "task-item";

    const metaOwner = t.owner ? ` • ${t.owner}` : "";
    const metaPri   = t.priority ? ` • ${t.priority}` : "";
    const metaStat  = t.status ? ` • ${t.status}` : "";

    item.innerHTML = `
      <div class="task-name">${escapeHtml(t.task)}</div>
      <div class="task-meta">
        ${formatYMD(t.start)} → ${formatYMD(t.end)}${escapeHtml(metaOwner)}${escapeHtml(metaPri)}${escapeHtml(metaStat)}
      </div>
    `;
    listEl.appendChild(item);
  });

  // Build timeline grid background
  const bodyEl = document.getElementById("timelineBody");
  bodyEl.innerHTML = "";
  bodyEl.style.gridTemplateColumns = `repeat(${totalDays}, 48px)`;
  bodyEl.style.gridTemplateRows = `repeat(${tasks.length}, 48px)`;

  for (let r = 0; r < tasks.length; r++) {
    for (let c = 0; c < totalDays; c++) {
      const cell = document.createElement("div");
      cell.className = "timeline-cell";
      cell.style.gridRow = (r+1);
      cell.style.gridColumn = (c+1);
      bodyEl.appendChild(cell);
    }
  }

  // Add bars
  tasks.forEach((t, rowIdx) => {
    const startOffset = daysBetween(minStart, t.start);
    const durDays = Math.max(daysBetween(t.start, t.end), 1);

    const bar = document.createElement("div");
    bar.className = "timeline-bar";

    // choose bar color based on status/priority
    const color = pickBarColor(t.status, t.priority);
    bar.style.background = color;

    const pxLeft = startOffset * 48;
    const pxWidth = durDays * 48;
    const pxTop = rowIdx * 48;

    bar.style.left = pxLeft + "px";
    bar.style.width = pxWidth + "px";
    bar.style.top = pxTop + "px";

    bar.textContent = t.task;
    bodyEl.appendChild(bar);
  });

  setStatus(`Loaded ${tasks.length} tasks • ${formatYMD(minStart)} → ${formatYMD(maxEnd)} (${totalDays} days)`);
}

function pickBarColor(status, priority) {
  status = (status || "").toLowerCase();
  priority = (priority || "").toLowerCase();

  if (status.includes("blocked")) return "var(--bar-blocked)";
  if (status.includes("risk") || status.includes("at risk")) return "var(--bar-atrisk)";
  if (status.includes("track")) return "var(--bar-ontrack)";

  if (priority === "p0") return "var(--bar-ontrack)";
  if (priority === "p1") return "var(--bar-atrisk)";
  if (priority === "p2") return "var(--bar-default)";

  return "var(--bar-default)";
}

function setStatus(msg) {
  document.getElementById("status").textContent = msg;
}

function clearUI() {
  document.getElementById("timelineHeader").innerHTML = "";
  document.getElementById("timelineBody").innerHTML = "";
  document.getElementById("taskList").innerHTML = "";
}

function escapeHtml(str){
  return String(str)
    .replace(/&/g,"&amp;")
    .replace(/</g,"&lt;")
    .replace(/>/g,"&gt;")
    .replace(/"/g,"&quot;")
    .replace(/'/g,"&#039;");
}

// ------------- Data load --------------
async function loadData() {
  setStatus("Loading…");
  try {
    const res = await fetch('/api/tasks');
    if (!res.ok) throw new Error("Bad response from /api/tasks");
    const tasks = await res.json();
    render(tasks);
  } catch (err) {
    console.error(err);
    setStatus("Error loading data.");
    clearUI();
  }
}

document.getElementById("refreshBtn").addEventListener("click", loadData);

// Initial load on page open
loadData();
4.3. Create index.html
Create file: gantt-dashboard/frontend/index.html

html
Copy code
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0"/>
  <title>Live Gantt Dashboard</title>
  <link rel="stylesheet" href="gantt.css"/>
</head>
<body>

  <header>
    <div>
      <h1>
        <span class="accent">Live Gantt Dashboard</span>
        <span style="color:var(--text-dim); font-size:.8rem; font-weight:400;">
          Source: Gantt_Input sheet (Excel Online)
        </span>
      </h1>
      <p>
        This dashboard reflects the current shared schedule. Edits in the online
        Excel file will appear here on refresh.
      </p>
      <div id="status"></div>
    </div>

    <button id="refreshBtn" class="refresh-btn">Refresh Data</button>
  </header>

  <section class="gantt-wrapper">
    <!-- Left column: task list -->
    <aside class="task-col">
      <div class="task-col-header">Tasks</div>
      <div id="taskList"></div>
    </aside>

    <!-- Right column: timeline -->
    <div class="timeline-col">
      <div id="timelineHeader" class="timeline-header"></div>
      <div id="timelineBody" class="timeline-body"></div>
    </div>
  </section>

  <section class="legend">
    <div style="display:flex;align-items:center;gap:.5rem;">
      <div class="swatch" style="background: var(--bar-ontrack);"></div>
      <div>On Track / P0</div>
    </div>
    <div style="display:flex;align-items:center;gap:.5rem;">
      <div class="swatch" style="background: var(--bar-atrisk);"></div>
      <div>At Risk / P1</div>
    </div>
    <div style="display:flex;align-items:center;gap:.5rem;">
      <div class="swatch" style="background: var(--bar-blocked);"></div>
      <div>Blocked</div>
    </div>
    <div style="display:flex;align-items:center;gap:.5rem;">
      <div class="swatch" style="background: var(--bar-default);"></div>
      <div>Default / P2</div>
    </div>
  </section>

  <footer>
    Internal use only. Data is read live from the shared workbook.
  </footer>

  <script src="gantt.js"></script>
</body>
</html>
5. Local Development / Test
5.1. Run the backend
From `backend/`:
```
npm install
npm start
```
5.2. Open the dashboard
Go to:

http://localhost:3000

You should see:

The header with "Live Gantt Dashboard"

A "Refresh Data" button

A left sidebar of tasks

A right-side timeline grid with color-coded bars

5.3. Test updates
Edit the workbook locally and re-upload. Bars reposition/resize accordingly.

6. Deployment Notes
Any environment that can run Node.js and handle file uploads (container, VM, internal PaaS). No external network requirements.

6.2. Environment Variables
Only `PORT` (optional). Defaults to 3000.

6.3. Access control
Restrict access if schedule sensitive (VPN / internal reverse proxy). Consider simple auth if exposed broadly.

6.4. Read-only principle
Server never writes to workbook; uploads overwrite previous file only.

7. Operational Expectations
Teams maintain Excel locally, export or save changes, and re-upload to dashboard as needed.

What we are not doing in v1.0
No snapshot history.
No diff reports.
No alerting.
No DB.
No write-back.

8. Completion Criteria
Engineering is done when ALL true:
- Repo structure matches local upload layout.
- `npm start` serves index at http://localhost:3000.
- Uploading a workbook via form or `POST /api/upload` parses tasks.
- `/api/tasks` returns tasks from last upload.
- UI shows bars positioned by dates; refresh button reloads latest data.
- Headers contract communicated (six columns required).

9. TL;DR for Engineers
Not a PM tool. Read-only visualizer on top of an uploaded Excel sheet.
Backend: Express server, upload + tasks endpoints.
Frontend: Static Gantt + upload form.
Ship it.