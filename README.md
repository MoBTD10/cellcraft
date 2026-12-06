# CellCraft — Minimal AI Excel Helper

CellCraft is a minimal AI-powered spreadsheet studio for working with `.xlsx`, `.xlsm`, and `.csv` files. It pairs a zero-build static web frontend (for **GitHub Pages**) with a single-file Python FastAPI backend (for **Render, Railway, Fly.io, Koyeb**, or a VPS), powered by **Qwen 2.5 Coder 32B** (`qwen/qwen-2.5-coder-32b-instruct`) via OpenRouter.

## How It Works

1. **Connect & Verify Key (`POST /api/auth/verify`):**
   Enter your OpenRouter API key and backend URL on the startup screen. Your key is kept only in browser `sessionStorage` and verified against OpenRouter without being stored on the server.
2. **Upload & Auto-Profile (`POST /api/files/upload`):**
   Drop an `.xlsx`, `.xlsm`, or `.csv` file (up to 25 MB). The backend builds a compact multi-sheet preview (`GET /api/files/{session_id}/preview`) and automatically scans for Excel formula errors (`#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`, `#NULL!`, `#SPILL!`, `#CALC!`, `#GETTING_DATA`), unbalanced formula parentheses, mixed data types, and missing values.
3. **Ask, Inspect, or Fix (`POST /api/chat`):**
   - **Excel Q&A (`chat`):** Answer spreadsheet and formula questions directly in chat (strictly scoped to Excel/spreadsheet tasks).
   - **Read-Only Inspection (`inspect`):** Run AI-generated Python on a temporary copy of your workbook to analyze data without modifying the uploaded file.
   - **Automated Editing (`edit`):** Generate Python code to repair formulas, clean whitespace, deduplicate rows, or transform sheets, then preview the updated workbook and download it (`GET /api/files/{session_id}/download`).
4. **Safe Subprocess Execution:**
   All AI-generated Python scripts are parsed and checked with an `ast` module allowlist (`pandas`, `numpy`, `openpyxl`, and safe math/data standard-library modules), executed in an isolated subprocess with a 15-second timeout, automatically backed up/restored on error or file corruption, and retried up to 2 times if a script fails.

## Project Layout

- `backend/` — Upload this folder (or just `main.py` + `requirements.txt`) to your Python backend host:
  - `backend/main.py` — Single-file FastAPI server (CORS enabled, OpenRouter Qwen 2.5 Coder 32B client, workbook error profiler, AST-validated Python subprocess runner, file upload & download endpoints)
  - `backend/requirements.txt` — Python dependencies
- `frontend/` — Upload these 3 separate files to **GitHub Pages**:
  - `frontend/index.html` — Two-stage studio UI (OpenRouter key gate + workspace, preview drawer, and chat composer)
  - `frontend/styles.css` — Minimal spreadsheet-inspired styling and layout
  - `frontend/app.js` — Vanilla ES module handling session state, file uploads, sheet previews, and chat requests

## Libraries & Dependencies (Quick Look)

### Backend (`backend/requirements.txt`)

| Library | Purpose in CellCraft |
| --- | --- |
| **FastAPI** (`fastapi`) | Defines the REST API endpoints (`/api/health`, `/api/auth/verify`, `/api/files/upload`, `/api/files/{session_id}/preview`, `/api/files/{session_id}/download`, `/api/chat`) and CORS middleware. |
| **Uvicorn** (`uvicorn[standard]`) | ASGI web server that runs the FastAPI backend locally and in production. |
| **python-multipart** (`python-multipart`) | Parses `multipart/form-data` requests for spreadsheet file uploads. |
| **HTTPX** (`httpx`) | Async HTTP client used to verify OpenRouter API keys and send chat completion requests to Qwen 2.5 Coder 32B. |
| **pandas** (`pandas`) | Reads and profiles `.csv` files, detects missing values and mixed column types, and powers AI-generated data cleaning/transformation scripts. |
| **openpyxl** (`openpyxl`) | Loads, inspects, validates, and edits `.xlsx` and `.xlsm` workbooks, cell values, and Excel formulas. |
| **NumPy** (`numpy`) | Supports numeric operations and `NaN` handling inside AI-generated spreadsheet scripts. |
| **Pydantic** (`pydantic`) | Validates incoming JSON request bodies (`KeyVerifyRequest`, `ChatTurn`, `ChatRequest`) with strict types. |

> **Python Standard Library:** Uses `ast` for code allowlist validation and `subprocess`, `tempfile`, and `shutil` for isolated script execution with automatic workbook backup/rollback.

### Frontend (`frontend/`)

- **Vanilla HTML5, CSS3, and ES Modules:** No bundler, framework, or Node build step required—can be served directly from GitHub Pages.
- **Google Fonts (`Inter` & `JetBrains Mono`):** Loaded in `frontend/index.html` for UI text, formulas, and monospace table/code display.

## Deploy

### 1. Backend (Render / Railway / Fly.io / VPS)
Upload `backend/main.py` and `backend/requirements.txt`, install dependencies (`pip install -r requirements.txt`), and run:

```bash
uvicorn main:app --host 0.0.0.0 --port $PORT
```

Optional environment variables:
- `ALLOWED_ORIGINS`: Comma-separated allowed frontend origins (defaults to `*`)
- `APP_REFERER`: Referer header sent to OpenRouter (defaults to `https://github.com`)
- `EXCEL_HELPER_UPLOAD_DIR`: Custom directory for temporary uploaded session files (defaults to `backend/runtime_uploads`)

### 2. Frontend (GitHub Pages)
1. Optional: edit `DEFAULT_BACKEND_URL` at line 3 of `frontend/app.js` to your deployed backend URL (e.g. `https://your-api.onrender.com`).
2. Upload `frontend/index.html`, `frontend/styles.css`, and `frontend/app.js` to your GitHub Pages repository/branch.
3. Users can also enter or change the Backend Server URL directly on the startup screen (or pass `?backend=https://...` in the URL).

## Run Locally

Start the backend:
```powershell
cd backend
uvicorn main:app --host 127.0.0.1 --port 8000
```

Serve `frontend/` locally on another port (e.g. `python -m http.server 5500` inside `frontend/`) and open `http://127.0.0.1:5500`.
