# CellCraft — Minimal AI Excel Helper

Split frontend + single-file Python backend architecture designed for hosting the **frontend on GitHub Pages** and the **backend on any Python server host** (Render, Railway, Fly.io, Koyeb, etc.).

## Project Layout

- `backend/` — Upload this folder (or just `main.py` + `requirements.txt`) to your Python backend host:
  - `backend/main.py` — Single-file FastAPI server (CORS enabled, OpenRouter Qwen 2.5 Coder 32B client, workbook error profiler, AST-validated Python subprocess runner, file upload & download endpoints)
  - `backend/requirements.txt` — Python dependencies
- `frontend/` — Upload these 3 separate files to **GitHub Pages**:
  - `frontend/index.html`
  - `frontend/styles.css`
  - `frontend/app.js`

## Deploy

### 1. Backend (Render / Railway / Fly.io / VPS)
Upload `backend/main.py` and `backend/requirements.txt`, install dependencies (`pip install -r requirements.txt`), and run:

```bash
uvicorn main:app --host 0.0.0.0 --port $PORT
```

Optional environment variables:
- `ALLOWED_ORIGINS`: Comma-separated allowed frontend origins (defaults to `*`)
- `APP_REFERER`: Referer header sent to OpenRouter (defaults to `https://github.com`)

### 2. Frontend (GitHub Pages)
1. Optional: edit `DEFAULT_BACKEND_URL` at line 3 of `frontend/app.js` to your deployed backend URL (e.g. `https://your-api.onrender.com`).
2. Upload `frontend/index.html`, `frontend/styles.css`, and `frontend/app.js` to your GitHub Pages repository/branch.
3. Users can also enter or change the Backend Server URL directly on the startup screen.

## Run Locally

Start the backend:
```powershell
cd backend
..\.venv\Scripts\uvicorn.exe main:app --host 127.0.0.1 --port 8000
```

Serve `frontend/` locally on another port (e.g. `python -m http.server 5500` inside `frontend/`) and open `http://127.0.0.1:5500`.
