const express = require('express');
const path = require('path');
const fs = require('fs');
const multer = require('multer');
require('dotenv').config();

const { DEFAULT_SHEET_NAME, readTasksFromWorkbook } = require('./localExcel');

const app = express();
const PORT = process.env.PORT || 3000;

// Upload directory
const uploadsDir = path.join(__dirname, 'uploads');
if (!fs.existsSync(uploadsDir)) fs.mkdirSync(uploadsDir);
let cachedTasks = [];
let lastWorkbook = { path: null, name: null, sheet: null };

function sanitizeFilename(original) {
  return original.replace(/[^a-zA-Z0-9._-]/g, '_');
}

function findMostRecentWorkbook() {
  const files = fs.readdirSync(uploadsDir)
    .filter(f => /\.xlsx$/i.test(f))
    .map(f => ({ name: f, full: path.join(uploadsDir, f), mtime: fs.statSync(path.join(uploadsDir, f)).mtimeMs }))
    .sort((a, b) => b.mtime - a.mtime);
  return files.length ? files[0] : null;
}

function loadWorkbook(fileObj) {
  if (!fileObj) return;
  try {
  const { tasks, sheetName } = readTasksFromWorkbook(fileObj.full);
  cachedTasks = tasks;
  lastWorkbook = { path: fileObj.full, name: fileObj.name, sheet: sheetName };
  console.log(`Loaded ${cachedTasks.length} tasks from '${fileObj.name}' (sheet '${sheetName}').`);
  } catch (e) {
    try {
      const xlsx = require('xlsx');
      const wb = xlsx.readFile(fileObj.full);
      const sheetNames = wb.SheetNames.join(', ');
      console.log(`Failed to parse workbook '${fileObj.name}': ${e.message}. Sheets present: [${sheetNames}]`);
    } catch (inner) {
      console.log(`Failed to parse workbook '${fileObj.name}': ${e.message}. (Could not enumerate sheets: ${inner.message})`);
    }
  }
}

// Multer setup for .xlsx uploads (retain original filename, sanitized + timestamp prefix for uniqueness)
const upload = multer({
  storage: multer.diskStorage({
    destination: (_req, _file, cb) => cb(null, uploadsDir),
    filename: (_req, file, cb) => {
      const safe = sanitizeFilename(file.originalname);
      const stamped = `${Date.now()}_${safe}`;
      cb(null, stamped);
    }
  }),
  fileFilter: (_req, file, cb) => {
    if (!/\.xlsx$/i.test(file.originalname)) return cb(new Error('Only .xlsx files allowed'));
    cb(null, true);
  },
  limits: { fileSize: 5 * 1024 * 1024 }
});

// Serve static frontend files
app.use('/', express.static(path.join(__dirname, '..', 'frontend')));

// Upload workbook (any filename)
app.post('/api/upload', upload.single('file'), (req, res) => {
  if (!req.file) return res.status(400).json({ ok: false, error: 'No file uploaded' });
  try {
  const { tasks, sheetName } = readTasksFromWorkbook(req.file.path);
  cachedTasks = tasks;
  lastWorkbook = { path: req.file.path, name: req.file.filename, sheet: sheetName };
  res.json({ ok: true, tasks: cachedTasks.length, sheet: sheetName, file: req.file.filename });
  } catch (err) {
    // Enhanced logging: list sheet names for debugging
    try {
      const xlsx = require('xlsx');
      const wb = xlsx.readFile(req.file.path);
      console.error(`Upload parse error: ${err.message}. Sheets found: ${wb.SheetNames.join(', ')}`);
    } catch (inner) {
      console.error(`Upload parse error: ${err.message}. Additionally failed enumerating sheets: ${inner.message}`);
    }
    res.status(400).json({ ok: false, error: err.message });
  }
});

// Get tasks
app.get('/api/tasks', (_req, res) => {
  res.json(cachedTasks);
});

// Status endpoint
app.get('/api/status', (_req, res) => {
  res.json({
    ready: cachedTasks.length > 0,
    tasks: cachedTasks.length,
    sheet: lastWorkbook.sheet,
    filePresent: !!lastWorkbook.path,
    fileName: lastWorkbook.name,
    defaultSheet: DEFAULT_SHEET_NAME
  });
});

app.listen(PORT, () => {
  console.log(`Local Gantt server running on http://localhost:${PORT}`);
  const recent = findMostRecentWorkbook();
  if (recent) {
    loadWorkbook(recent);
  } else {
    console.log('No workbook uploaded yet. POST an .xlsx to /api/upload (form-data: file)');
  }
});