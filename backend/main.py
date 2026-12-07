"""CellCraft AI Excel Helper — Single-file FastAPI Backend.

Deploy this single file (with requirements.txt) to any Python hosting platform:
    uvicorn main:app --host 0.0.0.0 --port $PORT
or:
    python main.py
"""

from __future__ import annotations

import ast
import asyncio
from dataclasses import dataclass
from datetime import date, datetime, time
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import textwrap
from typing import Any, Literal
import uuid

from fastapi import FastAPI, File, Header, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
import httpx
import openpyxl
from openpyxl.utils import get_column_letter
import pandas as pd
from pydantic import BaseModel, Field

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

OPENROUTER_API_BASE = "https://openrouter.ai/api/v1"
QWEN_MODEL_ID = "qwen/qwen-2.5-coder-32b-instruct"

BASE_DIR = Path(__file__).resolve().parent
UPLOAD_ROOT = Path(os.environ.get("EXCEL_HELPER_UPLOAD_DIR", str(BASE_DIR / "runtime_uploads")))
UPLOAD_ROOT.mkdir(parents=True, exist_ok=True)

ALLOWED_EXTENSIONS = {".xlsx", ".xlsm", ".csv"}
MAX_UPLOAD_BYTES = 25 * 1024 * 1024  # 25 MB
MAX_CODE_RETRIES = 2
EXECUTION_TIMEOUT_SECONDS = 15
SESSION_ID_RE = re.compile(r"^[a-f0-9]{32}$")

MEDIA_TYPES = {
    ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    ".xlsm": "application/vnd.ms-excel.sheet.macroEnabled.12",
    ".csv": "text/csv",
}

MAX_PREVIEW_ROWS = 15
MAX_PREVIEW_COLS = 20
MAX_ISSUES_PER_SHEET = 50

EXCEL_ERROR_TOKENS = {
    "#REF!",
    "#DIV/0!",
    "#VALUE!",
    "#NAME?",
    "#N/A",
    "#NUM!",
    "#NULL!",
    "#SPILL!",
    "#CALC!",
    "#GETTING_DATA",
}

ALLOWED_MODULES = {
    "pandas",
    "numpy",
    "openpyxl",
    "math",
    "datetime",
    "re",
    "statistics",
    "collections",
    "itertools",
    "json",
    "decimal",
    "string",
}

FORBIDDEN_CALLS = {
    "eval",
    "exec",
    "compile",
    "__import__",
    "open",
    "input",
    "breakpoint",
    "globals",
    "locals",
    "vars",
    "dir",
    "getattr",
    "setattr",
    "delattr",
    "help",
    "exit",
    "quit",
    "memoryview",
}

SYSTEM_PROMPT = """You are CellCraft, an expert AI assistant dedicated EXCLUSIVELY to Excel, spreadsheets (.xlsx, .xlsm, .csv), Excel formulas, data cleaning, VBA/Power Query, and tabular spreadsheet analysis.

STRICT SCOPE RULE:
- You MUST ONLY answer questions and perform tasks related to Excel, spreadsheets, CSV files, formulas, data analysis/fixing in uploaded workbooks, or spreadsheet automation.
- If the user asks anything unrelated to spreadsheets/Excel (such as general software engineering, web dev, creative writing, history, politics, casual chat unrelated to spreadsheets), politely decline in 1-2 sentences and remind them you only assist with Excel and spreadsheet tasks. Set "action" to "chat" and "python_code" to "".

HOW TO RESPOND:
Always respond with a single valid JSON object (no extra prose outside JSON) matching this schema:
{
  "action": "chat" | "inspect" | "edit",
  "reply": "Markdown response shown to the user.",
  "python_code": "Python code string (empty string if action is 'chat')."
}

ACTION GUIDELINES:
1. "chat": Use when answering Excel/formula questions directly, declining off-topic prompts, or when no file is uploaded / the workbook profile already answers the question.
2. "inspect": Use when a file IS uploaded and you need to compute/search/inspect values beyond the sample preview without modifying the file. Print clear findings to stdout; do NOT modify FILE_PATH.
3. "edit": Use when a file IS uploaded and the user asks to fix errors, clean data, repair formulas, remove duplicates, add columns/sheets, or transform the file. Your code MUST modify and save directly back to FILE_PATH, and print a concise summary of changes to stdout.

PYTHON ENVIRONMENT RULES (when action is "inspect" or "edit"):
- Pre-imported variables already available in scope:
  FILE_PATH (str path to the uploaded file), pd (pandas), np (numpy), openpyxl, load_workbook, Workbook, get_column_letter, column_index_from_string, math, re, json, datetime, statistics, collections, itertools, decimal.
- Allowed imports ONLY if needed: pandas, numpy, openpyxl, math, datetime, re, statistics, collections, itertools, json, decimal, string.
- NEVER use open(), os, sys, subprocess, pathlib, eval, exec, or network/system modules.
- For .xlsx/.xlsm files: prefer openpyxl (load_workbook(FILE_PATH)) when fixing formulas, preserving cell styles, or editing specific cells/sheets, and save with wb.save(FILE_PATH). When doing bulk data cleaning with pandas, preserve other sheets if multi-sheet, and save back to FILE_PATH.
- For .csv files: use pd.read_csv(FILE_PATH) and df.to_csv(FILE_PATH, index=False).
- If there is NO uploaded file and the user asks to edit a file, set "action" to "chat" and ask them to upload an Excel or CSV file first.
"""


# ---------------------------------------------------------------------------
# Spreadsheet Profiler & Auto-Diagnostics
# ---------------------------------------------------------------------------


def _json_safe(value: Any) -> Any:
    """Convert cell values into JSON-serializable primitives."""
    if value is None:
        return None
    if isinstance(value, float) and pd.isna(value):
        return None
    if not isinstance(value, (list, dict, tuple, str, bytes)) and pd.isna(value):
        return None
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    if isinstance(value, (int, float, bool, str)):
        return value
    return str(value)


def _has_unbalanced_parens(formula: str) -> bool:
    """Return True if parentheses in an Excel formula outside string literals are unbalanced."""
    depth = 0
    in_quotes = False
    i = 0
    while i < len(formula):
        ch = formula[i]
        if ch == '"':
            if in_quotes and i + 1 < len(formula) and formula[i + 1] == '"':
                i += 2
                continue
            in_quotes = not in_quotes
        elif not in_quotes:
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
                if depth < 0:
                    return True
        i += 1
    return depth != 0


def _detect_dataframe_issues(df: pd.DataFrame, sheet_name: str) -> list[dict[str, Any]]:
    """Scan a DataFrame for duplicates, whitespace anomalies, and empty sheets."""
    issues: list[dict[str, Any]] = []
    if df.empty:
        issues.append(
            {
                "sheet": sheet_name,
                "cell": "A1",
                "type": "empty_sheet",
                "message": f"Sheet '{sheet_name}' contains no tabular rows.",
            }
        )
        return issues

    dup_count = int(df.duplicated().sum())
    if dup_count > 0:
        issues.append(
            {
                "sheet": sheet_name,
                "cell": "-",
                "type": "duplicates",
                "message": f"{dup_count} duplicate row(s) detected.",
            }
        )

    for col in df.columns:
        series = df[col]
        if pd.api.types.is_string_dtype(series) or series.dtype == object:
            str_vals = series.dropna().astype(str)
            ws_mask = str_vals != str_vals.str.strip()
            ws_count = int(ws_mask.sum())
            if ws_count > 0:
                issues.append(
                    {
                        "sheet": sheet_name,
                        "cell": str(col),
                        "type": "whitespace",
                        "message": f"Column '{col}' has {ws_count} value(s) with leading/trailing whitespace.",
                    }
                )
    return issues


def _build_llm_context(filename: str, sheets: list[dict[str, Any]], issues: list[dict[str, Any]]) -> str:
    """Format a compact, token-efficient workbook summary for the LLM prompt."""
    lines = [f"Uploaded file: {filename}"]
    for s in sheets:
        lines.append(
            f"- Sheet '{s['name']}': {s['row_count']} rows x {s['col_count']} cols, "
            f"{s['formula_count']} formula(s). Headers: {s['headers']}"
        )
        if s["dtypes"]:
            lines.append(f"  Column dtypes: {s['dtypes']}")
        sample = s["preview_rows"][:5]
        if sample:
            lines.append(f"  Sample rows (first {len(sample)}): {sample}")

    if issues:
        lines.append(f"Detected issues ({len(issues)}):")
        for issue in issues[:25]:
            lines.append(f"  * [{issue['sheet']}!{issue['cell']}] ({issue['type']}): {issue['message']}")
    else:
        lines.append("Detected issues: None found in initial automated scan.")

    return "\n".join(lines)


def _profile_csv(file_path: Path) -> dict[str, Any]:
    """Profile a CSV file using pandas."""
    df = pd.read_csv(file_path)
    issues: list[dict[str, Any]] = []

    for r_idx, row in df.iterrows():
        for c_idx, col_name in enumerate(df.columns):
            val = row[col_name]
            if isinstance(val, str) and val.strip().upper() in EXCEL_ERROR_TOKENS:
                issues.append(
                    {
                        "sheet": "CSV",
                        "cell": f"{get_column_letter(c_idx + 1)}{int(r_idx) + 2}",
                        "type": "excel_error",
                        "message": f"Error token '{val.strip()}' found.",
                    }
                )
                if len(issues) >= MAX_ISSUES_PER_SHEET:
                    break
        if len(issues) >= MAX_ISSUES_PER_SHEET:
            break

    issues.extend(_detect_dataframe_issues(df, "CSV"))

    preview_df = df.iloc[:MAX_PREVIEW_ROWS, :MAX_PREVIEW_COLS]
    headers = [str(c) for c in preview_df.columns]
    rows = [[_json_safe(v) for v in row] for row in preview_df.to_numpy().tolist()]
    dtypes = {str(col): str(dtype) for col, dtype in df.dtypes.items()}

    sheet_info = {
        "name": "CSV",
        "row_count": int(len(df)),
        "col_count": int(len(df.columns)),
        "headers": headers,
        "dtypes": dtypes,
        "preview_rows": rows,
        "formula_count": 0,
    }

    return {
        "filename": file_path.name,
        "extension": file_path.suffix.lower(),
        "sheets": [sheet_info],
        "issues": issues,
        "total_issues": len(issues),
        "llm_context": _build_llm_context(file_path.name, [sheet_info], issues),
    }


def _profile_excel(file_path: Path) -> dict[str, Any]:
    """Profile an .xlsx or .xlsm workbook using openpyxl and pandas."""
    wb_formulas = openpyxl.load_workbook(file_path, data_only=False, read_only=True)
    wb_values = openpyxl.load_workbook(file_path, data_only=True, read_only=True)

    sheets_info: list[dict[str, Any]] = []
    all_issues: list[dict[str, Any]] = []

    try:
        for sheet_name in wb_formulas.sheetnames:
            ws_f = wb_formulas[sheet_name]
            ws_v = wb_values[sheet_name]

            sheet_issues: list[dict[str, Any]] = []
            preview_rows: list[list[Any]] = []
            formula_count = 0
            max_cols_seen = 0
            row_count = 0

            for r_idx, (row_f, row_v) in enumerate(
                zip(ws_f.iter_rows(values_only=True), ws_v.iter_rows(values_only=True)),
                start=1,
            ):
                row_count = r_idx
                max_cols_seen = max(max_cols_seen, len(row_f))

                if r_idx <= MAX_PREVIEW_ROWS + 1:
                    preview_rows.append([_json_safe(val) for val in row_f[:MAX_PREVIEW_COLS]])

                for c_idx, (val_f, val_v) in enumerate(zip(row_f, row_v), start=1):
                    coord = f"{get_column_letter(c_idx)}{r_idx}"
                    if isinstance(val_f, str) and val_f.startswith("="):
                        formula_count += 1
                        if _has_unbalanced_parens(val_f) and len(sheet_issues) < MAX_ISSUES_PER_SHEET:
                            sheet_issues.append(
                                {
                                    "sheet": sheet_name,
                                    "cell": coord,
                                    "type": "syntax_error",
                                    "message": f"Unbalanced parentheses in formula: {val_f}",
                                }
                            )
                    for candidate in (val_f, val_v):
                        if (
                            isinstance(candidate, str)
                            and candidate.strip().upper() in EXCEL_ERROR_TOKENS
                            and len(sheet_issues) < MAX_ISSUES_PER_SHEET
                        ):
                            sheet_issues.append(
                                {
                                    "sheet": sheet_name,
                                    "cell": coord,
                                    "type": "excel_error",
                                    "message": f"Spreadsheet error {candidate.strip()} (formula: {val_f!r})",
                                }
                            )
                            break

            headers = (
                [str(h) if h is not None else f"Col_{i + 1}" for i, h in enumerate(preview_rows[0])]
                if preview_rows
                else []
            )
            data_preview = preview_rows[1 : MAX_PREVIEW_ROWS + 1] if len(preview_rows) > 1 else []

            dtypes: dict[str, str] = {}
            try:
                df = pd.read_excel(file_path, sheet_name=sheet_name, nrows=500)
                dtypes = {str(col): str(dtype) for col, dtype in df.dtypes.items()}
                sheet_issues.extend(_detect_dataframe_issues(df, sheet_name))
            except Exception:
                pass

            all_issues.extend(sheet_issues[:MAX_ISSUES_PER_SHEET])
            sheets_info.append(
                {
                    "name": sheet_name,
                    "row_count": row_count,
                    "col_count": max_cols_seen,
                    "headers": headers,
                    "dtypes": dtypes,
                    "preview_rows": data_preview,
                    "formula_count": formula_count,
                }
            )
    finally:
        wb_formulas.close()
        wb_values.close()

    return {
        "filename": file_path.name,
        "extension": file_path.suffix.lower(),
        "sheets": sheets_info,
        "issues": all_issues,
        "total_issues": len(all_issues),
        "llm_context": _build_llm_context(file_path.name, sheets_info, all_issues),
    }


def profile_workbook(file_path: Path) -> dict[str, Any]:
    """Profile an uploaded Excel (.xlsx/.xlsm) or CSV file and return metadata + issues."""
    ext = file_path.suffix.lower()
    if ext == ".csv":
        return _profile_csv(file_path)
    if ext in {".xlsx", ".xlsm"}:
        return _profile_excel(file_path)
    raise ValueError(f"Unsupported file type '{ext}'. Supported types: .xlsx, .xlsm, .csv.")


# ---------------------------------------------------------------------------
# AST-Validated Subprocess Python Executor
# ---------------------------------------------------------------------------


class CodeValidationError(ValueError):
    """Raised when generated Python code fails AST safety validation."""


@dataclass
class ExecutionResult:
    """Result from running generated Python code in the background."""

    success: bool
    stdout: str
    stderr: str
    error: str | None = None


def validate_python_code(code: str) -> None:
    """Parse and validate generated Python code using an AST allowlist."""
    if not code or not code.strip():
        raise CodeValidationError("No Python code was provided.")

    try:
        tree = ast.parse(code)
    except SyntaxError as exc:
        raise CodeValidationError(f"SyntaxError in generated code: {exc}") from exc

    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                root_mod = alias.name.split(".")[0]
                if root_mod not in ALLOWED_MODULES:
                    raise CodeValidationError(
                        f"Import '{alias.name}' is not allowed. Allowed modules: {sorted(ALLOWED_MODULES)}"
                    )
        elif isinstance(node, ast.ImportFrom):
            if node.module is None:
                raise CodeValidationError("Relative imports are not allowed.")
            root_mod = node.module.split(".")[0]
            if root_mod not in ALLOWED_MODULES:
                raise CodeValidationError(
                    f"Import from '{node.module}' is not allowed. Allowed modules: {sorted(ALLOWED_MODULES)}"
                )
            for alias in node.names:
                if alias.name == "*":
                    raise CodeValidationError("Wildcard imports ('*') are not allowed.")
        elif isinstance(node, ast.Attribute):
            if node.attr.startswith("__") or node.attr.endswith("__"):
                raise CodeValidationError(f"Dunder attribute access '{node.attr}' is not allowed.")
        elif isinstance(node, ast.Name):
            if node.id in FORBIDDEN_CALLS and isinstance(node.ctx, ast.Load):
                raise CodeValidationError(f"Identifier '{node.id}' is not allowed.")
        elif isinstance(node, ast.Call):
            if isinstance(node.func, ast.Name) and node.func.id in FORBIDDEN_CALLS:
                raise CodeValidationError(f"Calling '{node.func.id}()' is not allowed.")


def _verify_spreadsheet_integrity(file_path: Path) -> None:
    """Verify the modified spreadsheet can still be opened cleanly."""
    ext = file_path.suffix.lower()
    if ext == ".csv":
        pd.read_csv(file_path)
    elif ext in {".xlsx", ".xlsm"}:
        wb = openpyxl.load_workbook(file_path, read_only=True)
        wb.close()
    else:
        raise ValueError(f"Unsupported extension: {ext}")


def _build_runner_script(target_file: Path, user_code: str) -> str:
    """Wrap generated code with safe pre-imported Excel helpers and FILE_PATH binding."""
    indented = textwrap.indent(user_code.strip(), "    ")
    escaped_path = repr(str(target_file.resolve()))
    return (
        "import math, re, json, datetime, statistics, collections, itertools, decimal\n"
        "import numpy as np\n"
        "import pandas as pd\n"
        "import openpyxl\n"
        "from openpyxl import load_workbook, Workbook\n"
        "from openpyxl.utils import get_column_letter, column_index_from_string\n"
        f"FILE_PATH = {escaped_path}\n"
        "\n"
        "def _run():\n"
        f"{indented}\n"
        "\n"
        "if __name__ == '__main__':\n"
        "    _run()\n"
    )


def _minimal_subprocess_env() -> dict[str, str]:
    """Build a minimal cross-platform environment preserving Python venv resolution."""
    env: dict[str, str] = {"PYTHONUTF8": "1", "PYTHONIOENCODING": "utf-8"}
    for key in (
        "PATH",
        "SYSTEMROOT",
        "WINDIR",
        "TEMP",
        "TMP",
        "TMPDIR",
        "HOME",
        "VIRTUAL_ENV",
        "PYTHONPATH",
        "LD_LIBRARY_PATH",
        "LANG",
        "LC_ALL",
    ):
        val = os.environ.get(key)
        if val:
            env[key] = val
    return env


async def execute_excel_python(
    code: str,
    file_path: Path,
    *,
    read_only: bool = False,
) -> ExecutionResult:
    """Validate and execute Python code against the spreadsheet in an isolated subprocess."""
    try:
        validate_python_code(code)
    except CodeValidationError as exc:
        return ExecutionResult(success=False, stdout="", stderr="", error=str(exc))

    with tempfile.TemporaryDirectory(prefix="excel_runner_") as tmp_dir_str:
        tmp_dir = Path(tmp_dir_str)
        backup_path = tmp_dir / f"backup_{file_path.name}"
        shutil.copy2(file_path, backup_path)

        target_file = tmp_dir / file_path.name if read_only else file_path
        if read_only:
            shutil.copy2(file_path, target_file)

        runner_path = tmp_dir / "runner.py"
        runner_path.write_text(_build_runner_script(target_file, code), encoding="utf-8")

        try:
            try:
                completed = await asyncio.to_thread(
                    subprocess.run,
                    [sys.executable, str(runner_path)],
                    cwd=str(tmp_dir),
                    env=_minimal_subprocess_env(),
                    stdin=subprocess.DEVNULL,
                    capture_output=True,
                    timeout=EXECUTION_TIMEOUT_SECONDS,
                )
            except subprocess.TimeoutExpired:
                if not read_only:
                    shutil.copy2(backup_path, file_path)
                return ExecutionResult(
                    success=False,
                    stdout="",
                    stderr="",
                    error=f"Execution timed out after {EXECUTION_TIMEOUT_SECONDS} seconds.",
                )

            stdout = completed.stdout.decode("utf-8", errors="replace").strip()
            stderr = completed.stderr.decode("utf-8", errors="replace").strip()

            if completed.returncode != 0:
                if not read_only:
                    shutil.copy2(backup_path, file_path)
                return ExecutionResult(
                    success=False,
                    stdout=stdout,
                    stderr=stderr,
                    error=stderr or f"Python exited with status {completed.returncode}.",
                )

            if not read_only:
                if not file_path.exists():
                    shutil.copy2(backup_path, file_path)
                    return ExecutionResult(
                        success=False,
                        stdout=stdout,
                        stderr=stderr,
                        error="Script deleted the target file; restored backup.",
                    )
                try:
                    _verify_spreadsheet_integrity(file_path)
                except Exception as exc:
                    shutil.copy2(backup_path, file_path)
                    return ExecutionResult(
                        success=False,
                        stdout=stdout,
                        stderr=stderr,
                        error=f"Modified file failed validation ({exc}); restored backup.",
                    )

            return ExecutionResult(success=True, stdout=stdout, stderr=stderr)
        except Exception as exc:
            if not read_only and backup_path.exists():
                shutil.copy2(backup_path, file_path)
            return ExecutionResult(success=False, stdout="", stderr="", error=str(exc))


# ---------------------------------------------------------------------------
# OpenRouter Client (Qwen 2.5 Coder 32B Instruct)
# ---------------------------------------------------------------------------


class OpenRouterError(RuntimeError):
    """Raised when OpenRouter returns an API or authentication error."""


async def verify_openrouter_key(api_key: str) -> dict[str, Any]:
    """Verify an OpenRouter API key against OpenRouter's key endpoint."""
    key = api_key.strip()
    if not key:
        raise OpenRouterError("API key is empty.")

    async with httpx.AsyncClient(timeout=15.0) as client:
        resp = await client.get(
            f"{OPENROUTER_API_BASE}/key",
            headers={"Authorization": f"Bearer {key}"},
        )

    if resp.status_code in (401, 403):
        raise OpenRouterError("Invalid or unauthorized OpenRouter API key.")
    if resp.status_code >= 400:
        raise OpenRouterError(f"OpenRouter verification failed (HTTP {resp.status_code}).")

    payload = resp.json() if resp.content else {}
    return {"valid": True, "details": payload.get("data", payload)}


def _json_candidates(text: str) -> list[str]:
    """Generate candidate JSON strings from raw model text."""
    candidates = [text]
    fenced = re.search(r"```(?:json)?\s*(\{.*\})\s*```", text, flags=re.DOTALL | re.IGNORECASE)
    if fenced:
        candidates.append(fenced.group(1))
    first_brace = text.find("{")
    last_brace = text.rfind("}")
    if first_brace != -1 and last_brace > first_brace:
        candidates.append(text[first_brace : last_brace + 1])
    return candidates


def parse_model_response(raw_text: str) -> dict[str, Any]:
    """Parse structured JSON from Qwen 2.5 Coder 32B output with resilient fallbacks."""
    cleaned = raw_text.strip()

    for candidate in _json_candidates(cleaned):
        try:
            data = json.loads(candidate)
            if isinstance(data, dict) and ("action" in data or "reply" in data):
                action = str(data.get("action", "chat")).lower().strip()
                if action not in {"chat", "inspect", "edit"}:
                    action = "chat"
                return {
                    "action": action,
                    "reply": str(data.get("reply", "")).strip(),
                    "python_code": str(data.get("python_code") or "").strip(),
                }
        except json.JSONDecodeError:
            continue

    py_match = re.search(r"```python\s*(.*?)```", cleaned, flags=re.DOTALL | re.IGNORECASE)
    if py_match:
        code = py_match.group(1).strip()
        prose = re.sub(r"```python\s*.*?```", "", cleaned, flags=re.DOTALL | re.IGNORECASE).strip()
        action = "edit" if ("save(" in code or "to_excel(" in code or "to_csv(" in code) else "inspect"
        return {
            "action": action,
            "reply": prose or "Running Python analysis on your spreadsheet.",
            "python_code": code,
        }

    return {
        "action": "chat",
        "reply": cleaned,
        "python_code": "",
    }


async def call_qwen_coder(
    api_key: str,
    messages: list[dict[str, str]],
    *,
    temperature: float = 0.15,
) -> dict[str, Any]:
    """Send a chat completion request to Qwen 2.5 Coder 32B Instruct via OpenRouter."""
    headers = {
        "Authorization": f"Bearer {api_key.strip()}",
        "Content-Type": "application/json",
        "HTTP-Referer": os.environ.get("APP_REFERER", "https://github.com"),
        "X-Title": "CellCraft AI Excel Helper",
    }
    body = {
        "model": QWEN_MODEL_ID,
        "messages": messages,
        "temperature": temperature,
        "max_tokens": 2500,
    }

    async with httpx.AsyncClient(timeout=90.0) as client:
        resp = await client.post(
            f"{OPENROUTER_API_BASE}/chat/completions",
            headers=headers,
            json=body,
        )

    if resp.status_code in (401, 403):
        raise OpenRouterError("OpenRouter rejected the API key. Please check or re-enter your key.")
    if resp.status_code == 402:
        raise OpenRouterError("OpenRouter account has insufficient credits for this request.")
    if resp.status_code == 429:
        raise OpenRouterError("OpenRouter rate limit reached. Please wait a moment and try again.")
    if resp.status_code >= 400:
        detail = ""
        try:
            err_json = resp.json()
            detail = err_json.get("error", {}).get("message", "") or resp.text[:300]
        except Exception:
            detail = resp.text[:300]
        raise OpenRouterError(f"OpenRouter API error (HTTP {resp.status_code}): {detail}")

    data = resp.json()
    try:
        content = data["choices"][0]["message"]["content"]
    except (KeyError, IndexError, TypeError) as exc:
        raise OpenRouterError(f"Unexpected OpenRouter response format: {data}") from exc

    return parse_model_response(content)


# ---------------------------------------------------------------------------
# FastAPI App & Routes (with CORS for GitHub Pages Frontend)
# ---------------------------------------------------------------------------

raw_origins = os.environ.get("ALLOWED_ORIGINS", "*").strip()
allowed_origins = ["*"] if raw_origins == "*" else [o.strip() for o in raw_origins.split(",") if o.strip()]

app = FastAPI(title="CellCraft AI Excel Helper API", version="0.1.0")
app.add_middleware(
    CORSMiddleware,
    allow_origins=allowed_origins,
    allow_credentials=False,
    allow_methods=["*"],
    allow_headers=["*"],
    expose_headers=["Content-Disposition"],
)


class KeyVerifyRequest(BaseModel):
    api_key: str = Field(..., min_length=1)


class ChatTurn(BaseModel):
    role: Literal["user", "assistant"]
    content: str


class ChatRequest(BaseModel):
    session_id: str | None = None
    message: str = Field(..., min_length=1, max_length=8000)
    history: list[ChatTurn] = Field(default_factory=list)


def _validate_session_id(session_id: str) -> Path:
    """Validate session_id format and return its directory path."""
    if not SESSION_ID_RE.match(session_id):
        raise HTTPException(status_code=400, detail="Invalid session ID format.")
    session_dir = UPLOAD_ROOT / session_id
    if not session_dir.exists() or not session_dir.is_dir():
        raise HTTPException(status_code=404, detail="Upload session not found.")
    return session_dir


def _get_session_file(session_id: str) -> Path:
    """Locate the uploaded spreadsheet file inside a session directory."""
    session_dir = _validate_session_id(session_id)
    files = [p for p in session_dir.iterdir() if p.is_file() and p.suffix.lower() in ALLOWED_EXTENSIONS]
    if not files:
        raise HTTPException(status_code=404, detail="No spreadsheet file found in session.")
    return files[0]


def _safe_filename(raw_name: str | None) -> str:
    """Sanitize uploaded filename while preserving its extension."""
    name = Path(raw_name or "workbook.xlsx").name
    cleaned = re.sub(r"[^A-Za-z0-9._ -]", "_", name).strip()
    return cleaned or "workbook.xlsx"


@app.get("/api/health")
async def health_check() -> dict[str, str]:
    """Health check endpoint confirming the backend API is online."""
    return {
        "service": "CellCraft AI Excel Helper API",
        "status": "ok",
        "model": QWEN_MODEL_ID,
        "openrouter_base": OPENROUTER_API_BASE,
    }


@app.post("/api/auth/verify")
async def verify_key(
    payload: KeyVerifyRequest | None = None,
    x_openrouter_key: str | None = Header(default=None),
) -> dict[str, Any]:
    """Verify the user's OpenRouter API key without storing it on the server."""
    api_key = (x_openrouter_key or (payload.api_key if payload else "")).strip()
    if not api_key:
        raise HTTPException(status_code=400, detail="OpenRouter API key is required.")
    try:
        return await verify_openrouter_key(api_key)
    except OpenRouterError as exc:
        raise HTTPException(status_code=401, detail=str(exc)) from exc


@app.post("/api/files/upload")
async def upload_file(file: UploadFile = File(...)) -> dict[str, Any]:
    """Save an uploaded Excel/CSV file into an isolated session and profile it."""
    safe_name = _safe_filename(file.filename)
    ext = Path(safe_name).suffix.lower()

    if ext == ".xls":
        raise HTTPException(
            status_code=400,
            detail="Legacy .xls files are not supported directly. Please save as .xlsx or .csv and re-upload.",
        )
    if ext not in ALLOWED_EXTENSIONS:
        raise HTTPException(
            status_code=400,
            detail=f"Unsupported file format '{ext}'. Please upload an .xlsx, .xlsm, or .csv file.",
        )

    content = await file.read()
    if not content:
        raise HTTPException(status_code=400, detail="Uploaded file is empty.")
    if len(content) > MAX_UPLOAD_BYTES:
        raise HTTPException(status_code=413, detail="File exceeds the 25 MB limit.")

    session_id = uuid.uuid4().hex
    session_dir = UPLOAD_ROOT / session_id
    session_dir.mkdir(parents=True, exist_ok=True)
    dest_path = session_dir / safe_name
    dest_path.write_bytes(content)

    try:
        profile = profile_workbook(dest_path)
    except Exception as exc:
        dest_path.unlink(missing_ok=True)
        session_dir.rmdir()
        raise HTTPException(status_code=400, detail=f"Could not read spreadsheet: {exc}") from exc

    return {
        "session_id": session_id,
        "profile": profile,
        "download_url": f"/api/files/{session_id}/download",
    }


@app.get("/api/files/{session_id}/preview")
async def preview_file(session_id: str) -> dict[str, Any]:
    """Return the latest workbook profile and preview rows for a session."""
    file_path = _get_session_file(session_id)
    profile = profile_workbook(file_path)
    return {
        "session_id": session_id,
        "profile": profile,
        "download_url": f"/api/files/{session_id}/download",
    }


@app.get("/api/files/{session_id}/download")
async def download_file(session_id: str) -> FileResponse:
    """Download the current (edited) uploaded spreadsheet."""
    file_path = _get_session_file(session_id)
    media_type = MEDIA_TYPES.get(file_path.suffix.lower(), "application/octet-stream")
    return FileResponse(
        path=file_path,
        filename=file_path.name,
        media_type=media_type,
        headers={"Cache-Control": "no-store"},
    )


@app.post("/api/chat")
async def chat_endpoint(
    request: ChatRequest,
    x_openrouter_key: str | None = Header(default=None),
) -> dict[str, Any]:
    """Handle Excel-only Q&A or background Python inspection/editing via Qwen 2.5 Coder 32B."""
    api_key = (x_openrouter_key or "").strip()
    if not api_key:
        raise HTTPException(status_code=401, detail="OpenRouter API key is required in X-OpenRouter-Key header.")

    file_path: Path | None = None
    profile: dict[str, Any] | None = None
    if request.session_id:
        file_path = _get_session_file(request.session_id)
        profile = profile_workbook(file_path)

    system_content = SYSTEM_PROMPT
    if profile:
        system_content += f"\n\nCURRENT WORKBOOK CONTEXT:\n{profile['llm_context']}"
    else:
        system_content += "\n\nCURRENT WORKBOOK CONTEXT:\nNo file is currently uploaded."

    messages: list[dict[str, str]] = [{"role": "system", "content": system_content}]
    for turn in request.history[-10:]:
        messages.append({"role": turn.role, "content": turn.content})
    messages.append({"role": "user", "content": request.message})

    try:
        model_resp = await call_qwen_coder(api_key, messages)
    except OpenRouterError as exc:
        raise HTTPException(status_code=502, detail=str(exc)) from exc

    action = model_resp["action"]
    reply = model_resp["reply"]
    python_code = model_resp["python_code"]

    if action == "chat" or not python_code:
        return {
            "action": "chat",
            "reply": reply,
            "edited": False,
            "code_executed": None,
            "execution_output": None,
            "download_url": None,
            "profile": profile,
        }

    if file_path is None:
        return {
            "action": "chat",
            "reply": reply or "Please upload an `.xlsx`, `.xlsm`, or `.csv` file first so I can inspect or edit it.",
            "edited": False,
            "code_executed": None,
            "execution_output": None,
            "download_url": None,
            "profile": None,
        }

    is_read_only = action == "inspect"
    exec_result = await execute_excel_python(python_code, file_path, read_only=is_read_only)

    attempts = 0
    while not exec_result.success and attempts < MAX_CODE_RETRIES:
        attempts += 1
        messages.append(
            {
                "role": "assistant",
                "content": f'{{"action": "{action}", "reply": {reply!r}, "python_code": {python_code!r}}}',
            }
        )
        messages.append(
            {
                "role": "user",
                "content": (
                    f"The Python code failed with this error:\n{exec_result.error}\n\n"
                    "Fix the Python code and respond with the corrected JSON object only."
                ),
            }
        )
        try:
            retry_resp = await call_qwen_coder(api_key, messages)
        except OpenRouterError as exc:
            raise HTTPException(status_code=502, detail=str(exc)) from exc

        if not retry_resp["python_code"]:
            return {
                "action": "chat",
                "reply": retry_resp["reply"] or f"Could not complete the operation: {exec_result.error}",
                "edited": False,
                "code_executed": python_code,
                "execution_output": exec_result.error,
                "download_url": None,
                "profile": profile,
            }
        python_code = retry_resp["python_code"]
        reply = retry_resp["reply"] or reply
        action = retry_resp["action"] if retry_resp["action"] in {"inspect", "edit"} else action
        is_read_only = action == "inspect"
        exec_result = await execute_excel_python(python_code, file_path, read_only=is_read_only)

    if not exec_result.success:
        return {
            "action": "chat",
            "reply": (
                f"I ran into an error while executing the spreadsheet script and kept your original file intact:\n\n"
                f"```\n{exec_result.error}\n```"
            ),
            "edited": False,
            "code_executed": python_code,
            "execution_output": exec_result.error,
            "download_url": None,
            "profile": profile,
        }

    if is_read_only:
        if exec_result.stdout:
            summary_messages = messages + [
                {
                    "role": "assistant",
                    "content": f"Ran inspection script. Output:\n{exec_result.stdout[:4000]}",
                },
                {
                    "role": "user",
                    "content": (
                        "Using the exact script output above, write a clear, concise Markdown answer to my question. "
                        'Respond with JSON: {"action": "chat", "reply": "...", "python_code": ""}.'
                    ),
                },
            ]
            try:
                summary_resp = await call_qwen_coder(api_key, summary_messages)
                if summary_resp["reply"]:
                    reply = summary_resp["reply"]
            except OpenRouterError:
                reply = f"{reply}\n\n**Result:**\n```\n{exec_result.stdout}\n```"

        return {
            "action": "inspect",
            "reply": reply,
            "edited": False,
            "code_executed": python_code,
            "execution_output": exec_result.stdout,
            "download_url": None,
            "profile": profile,
        }

    updated_profile = profile_workbook(file_path)
    return {
        "action": "edit",
        "reply": reply,
        "edited": True,
        "code_executed": python_code,
        "execution_output": exec_result.stdout,
        "download_url": f"/api/files/{request.session_id}/download",
        "profile": updated_profile,
    }


FRONTEND_DIR = Path("frontend") if Path("frontend").is_dir() else BASE_DIR.parent / "frontend"
app.mount("/", StaticFiles(directory=str(FRONTEND_DIR), html=True), name="frontend")


if __name__ == "__main__":
    import uvicorn

    port = int(os.environ.get("PORT", "8000"))
    uvicorn.run(app, host="0.0.0.0", port=port)
