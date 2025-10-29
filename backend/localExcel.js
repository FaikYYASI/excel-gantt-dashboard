const fs = require('fs');
const xlsx = require('xlsx');

// Original sheet name kept for backward compatibility / documentation.
const DEFAULT_SHEET_NAME = 'Gantt_Input';

function normalizeRowsToTasks(values2D) {
  if (!values2D || values2D.length === 0) return [];
  const header = values2D[0].map(h => String(h).trim());
  const colIndex = {
    task:     header.findIndex(h => /^task$/i.test(h)),
    owner:    header.findIndex(h => /^owner$/i.test(h)),
    start:    header.findIndex(h => /^start$/i.test(h)),
    end:      header.findIndex(h => /^end$/i.test(h)),
    priority: header.findIndex(h => /^priority$/i.test(h)),
    status:   header.findIndex(h => /^status$/i.test(h)),
  };
  function safeGet(row, idx) {
    if (idx === -1) return '';
    return (row[idx] !== undefined && row[idx] !== null) ? String(row[idx]) : '';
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
    if (!task || !start || !end) continue;
    tasks.push({ task, owner, start, end, priority, status });
  }
  return tasks;
}

function detectSheetWithHeaders(workbook) {
  // Criteria: must contain Task, Start, End headers (case-insensitive) in first row.
  const candidates = [];
  for (const name of workbook.SheetNames) {
    const sheet = workbook.Sheets[name];
    const rows = xlsx.utils.sheet_to_json(sheet, { header: 1, blankrows: false });
    if (!rows.length) continue;
    const header = rows[0].map(h => String(h).trim().toLowerCase());
    const hasTask = header.includes('task');
    const hasStart = header.includes('start');
    const hasEnd = header.includes('end');
    if (hasTask && hasStart && hasEnd) {
      candidates.push({ name, rows });
    }
  }
  // Prefer explicit DEFAULT_SHEET_NAME if present among candidates; else first candidate.
  const preferred = candidates.find(c => c.name === DEFAULT_SHEET_NAME) || candidates[0];
  return preferred || null;
}

function readTasksFromWorkbook(filePath) {
  if (!fs.existsSync(filePath)) throw new Error('Workbook file not found');
  const wb = xlsx.readFile(filePath);
  const detected = detectSheetWithHeaders(wb);
  if (!detected) {
    throw new Error(`No sheet with required headers (Task, Start, End) found. Sheets: ${wb.SheetNames.join(', ')}`);
  }
  const tasks = normalizeRowsToTasks(detected.rows);
  return { tasks, sheetName: detected.name };
}

module.exports = { DEFAULT_SHEET_NAME, readTasksFromWorkbook, normalizeRowsToTasks };