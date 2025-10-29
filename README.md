# Local Gantt Dashboard (Offline Upload)

Lightweight internal dashboard that visualizes a project schedule from a locally uploaded Excel workbook (sheet `Gantt_Input`). No cloud APIs, no database, no Graph credentials required.

## Features
- Upload a `.xlsx` file; tasks parse instantly.
- Gantt timeline renders Task bars by Start→End.
- Color-coded by Status / Priority.
- Re-upload replaces previous data.

## Sheet Contract
The parser auto-detects the first sheet whose header row contains at least the required columns: `Task`, `Start`, `End` (case-insensitive). Preferred sheet name remains `Gantt_Input` if present, but you do NOT need to rename your tab.

Recommended header row (row 1):
`Task | Owner | Start | End | Priority | Status`

Rows missing Task, Start, or End are skipped.

## Quick Start
```powershell
cd backend
npm install
npm start
```
Open http://localhost:3000 and use the Upload form (top right) or curl:
```powershell
curl -F "file=@ProjectSchedule.xlsx" http://localhost:3000/api/upload
```

## Endpoints
- `POST /api/upload` (form-data: file=<xlsx>) – parses and caches tasks.
- `GET /api/tasks` – returns cached tasks array.
- `GET /api/status` – readiness + task count.

## Environment
Optional: set `PORT` in `backend/.env` (see `.env.example`).

## Data Storage
Uploaded workbook saved at `backend/uploads/latest.xlsx` (ignored by git). Tasks kept in memory; restart requires re-upload.

## Error Handling
- Missing sheet -> 400 with message.
- Wrong file type -> 400.
- Oversized file (>5MB) -> Multer rejection.

## Future Ideas
- Drag & drop upload with progress.
- Persist last tasks to JSON for restart continuity.
- Column mapping UI for flexible headers.
- Basic auth / token protecting upload.
- Export snapshot as PNG.

## License
Internal proprietary; not for public distribution.
# excel-gantt-dashboard
