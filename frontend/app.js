// Leave empty to use relative same-origin API URLs (e.g. "/api/chat").
// Set to an explicit backend origin only when hosting the frontend separately.
const DEFAULT_BACKEND_URL = "";

const KEY_STORAGE = "cellcraft_openrouter_key";
const BACKEND_STORAGE = "cellcraft_backend_url";
const THEME_STORAGE = "cellcraft_theme";

const queryBackend = new URLSearchParams(window.location.search).get("backend");
const initialBackend = (
  queryBackend ||
  localStorage.getItem(BACKEND_STORAGE) ||
  DEFAULT_BACKEND_URL
).replace(/\/+$/, "");

const state = {
  apiKey: sessionStorage.getItem(KEY_STORAGE) || "",
  backendUrl: initialBackend,
  sessionId: null,
  profile: null,
  activeSheetIndex: 0,
  history: [],
  busy: false,
  edited: false,
  downloadUrl: null,
};

const els = {
  keyGate: document.getElementById("key-gate"),
  workspace: document.getElementById("workspace"),
  keyForm: document.getElementById("key-form"),
  apiKeyInput: document.getElementById("api-key-input"),
  backendUrlInput: document.getElementById("backend-url-input"),
  toggleKeyVis: document.getElementById("toggle-key-vis"),
  verifyBtn: document.getElementById("verify-btn"),
  keyError: document.getElementById("key-error"),
  gateThemeToggle: document.getElementById("gate-theme-toggle"),
  themeToggleBtn: document.getElementById("theme-toggle-btn"),
  changeKeyBtn: document.getElementById("change-key-btn"),

  dropzone: document.getElementById("dropzone"),
  fileInput: document.getElementById("file-input"),
  attachBtn: document.getElementById("attach-btn"),
  replaceFileBtn: document.getElementById("replace-file-btn"),
  workbookStrip: document.getElementById("workbook-strip"),
  stripFilename: document.getElementById("strip-filename"),
  stripStats: document.getElementById("strip-stats"),
  stripFixAllBtn: document.getElementById("strip-fix-all-btn"),

  filePill: document.getElementById("file-pill"),
  filePillName: document.getElementById("file-pill-name"),
  filePillIssues: document.getElementById("file-pill-issues"),
  togglePreviewBtn: document.getElementById("toggle-preview-btn"),
  headerDownloadBtn: document.getElementById("header-download-btn"),

  previewDrawer: document.getElementById("preview-drawer"),
  closePreviewBtn: document.getElementById("close-preview-btn"),
  sheetTabs: document.getElementById("sheet-tabs"),
  sheetMeta: document.getElementById("sheet-meta"),
  issuesStrip: document.getElementById("issues-strip"),
  tableScroll: document.getElementById("table-scroll"),

  chatThread: document.getElementById("chat-thread"),
  emptyState: document.getElementById("empty-state"),
  chatForm: document.getElementById("chat-form"),
  chatInput: document.getElementById("chat-input"),
  sendBtn: document.getElementById("send-btn"),
};

function apiUrl(path) {
  const normalized = path.startsWith("/") ? path : `/${path}`;
  const base = (state.backendUrl || "").trim().replace(/\/+$/, "");
  return base ? `${base}${normalized}` : normalized;
}

function escapeHtml(str) {
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function renderMarkdown(md) {
  const escaped = escapeHtml(md || "");
  const codeBlocks = [];

  let text = escaped.replace(/```([a-zA-Z0-9_-]*)\n([\s\S]*?)```/g, (_, _lang, code) => {
    const idx = codeBlocks.length;
    codeBlocks.push(`<pre><code>${code.trimEnd()}</code></pre>`);
    return `\u0000CODEBLOCK${idx}\u0000`;
  });

  const inlineFmt = (line) =>
    line
      .replace(/`([^`]+)`/g, "<code>$1</code>")
      .replace(/\*\*([^*]+)\*\*/g, "<strong>$1</strong>")
      .replace(/\*([^*]+)\*/g, "<em>$1</em>");

  const lines = text.split("\n");
  const out = [];
  let inList = false;
  let tableRows = [];

  const flushList = () => {
    if (inList) {
      out.push("</ul>");
      inList = false;
    }
  };

  const flushTable = () => {
    if (!tableRows.length) return;
    const parsed = tableRows.map((r) =>
      r
        .trim()
        .replace(/^\|/, "")
        .replace(/\|$/, "")
        .split("|")
        .map((c) => c.trim())
    );
    const isSeparator = (cells) => cells.every((c) => /^:?-{2,}:?$/.test(c));
    let html = "<table><thead><tr>";
    html += parsed[0].map((c) => `<th>${inlineFmt(c)}</th>`).join("");
    html += "</tr></thead><tbody>";
    const startIdx = parsed.length > 1 && isSeparator(parsed[1]) ? 2 : 1;
    for (let i = startIdx; i < parsed.length; i++) {
      html += "<tr>" + parsed[i].map((c) => `<td>${inlineFmt(c)}</td>`).join("") + "</tr>";
    }
    html += "</tbody></table>";
    out.push(html);
    tableRows = [];
  };

  for (const rawLine of lines) {
    const line = rawLine.trimEnd();
    if (line.trim().startsWith("|") && line.includes("|")) {
      flushList();
      tableRows.push(line);
      continue;
    }
    flushTable();

    if (/^\s*[-*]\s+/.test(line)) {
      if (!inList) {
        out.push("<ul>");
        inList = true;
      }
      out.push(`<li>${inlineFmt(line.replace(/^\s*[-*]\s+/, ""))}</li>`);
      continue;
    }
    flushList();

    if (/^#{1,3}\s+/.test(line)) {
      const level = line.match(/^(#{1,3})/)[1].length;
      const tag = `h${Math.min(level + 2, 5)}`;
      out.push(`<${tag}>${inlineFmt(line.replace(/^#{1,3}\s+/, ""))}</${tag}>`);
    } else if (line.trim() === "") {
      out.push("");
    } else {
      out.push(`<p>${inlineFmt(line)}</p>`);
    }
  }
  flushList();
  flushTable();

  let html = out.join("\n");
  codeBlocks.forEach((block, idx) => {
    html = html.replace(`<p>\u0000CODEBLOCK${idx}\u0000</p>`, block);
    html = html.replace(`\u0000CODEBLOCK${idx}\u0000`, block);
  });
  return html;
}

function showWorkspace() {
  els.keyGate.classList.add("hidden");
  els.workspace.classList.remove("hidden");
  els.chatInput.focus();
}

function showKeyGate() {
  els.workspace.classList.add("hidden");
  els.keyGate.classList.remove("hidden");
  els.apiKeyInput.value = state.apiKey;
  els.backendUrlInput.value = state.backendUrl;
  els.apiKeyInput.focus();
}

function updateWorkbookUI() {
  if (!state.profile) {
    els.dropzone.classList.remove("hidden");
    els.workbookStrip.classList.add("hidden");
    els.filePill.classList.add("hidden");
    els.previewDrawer.classList.add("hidden");
    return;
  }

  const p = state.profile;
  els.dropzone.classList.add("hidden");
  els.workbookStrip.classList.remove("hidden");
  els.filePill.classList.remove("hidden");

  els.filePillName.textContent = p.filename;
  els.stripFilename.textContent = p.filename;

  const sheetCount = p.sheets.length;
  const totalRows = p.sheets.reduce((acc, s) => acc + s.row_count, 0);
  els.stripStats.textContent = `${sheetCount} sheet${sheetCount === 1 ? "" : "s"} · ${totalRows} rows`;

  if (p.total_issues > 0) {
    els.filePillIssues.textContent = `${p.total_issues} issue${p.total_issues === 1 ? "" : "s"}`;
    els.filePillIssues.classList.remove("hidden");
    els.stripFixAllBtn.classList.remove("hidden");
  } else {
    els.filePillIssues.classList.add("hidden");
    els.stripFixAllBtn.classList.add("hidden");
  }

  if (state.edited && state.downloadUrl) {
    els.headerDownloadBtn.href = `${apiUrl(state.downloadUrl)}?t=${Date.now()}`;
    els.headerDownloadBtn.setAttribute("download", p.filename);
    els.headerDownloadBtn.classList.remove("hidden");
  } else {
    els.headerDownloadBtn.classList.add("hidden");
  }

  renderPreviewDrawer();
}

function renderPreviewDrawer() {
  if (!state.profile) return;
  const p = state.profile;
  if (state.activeSheetIndex >= p.sheets.length) state.activeSheetIndex = 0;

  els.sheetTabs.innerHTML = "";
  p.sheets.forEach((sheet, idx) => {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = `sheet-tab${idx === state.activeSheetIndex ? " active" : ""}`;
    btn.textContent = sheet.name;
    btn.addEventListener("click", () => {
      state.activeSheetIndex = idx;
      renderPreviewDrawer();
    });
    els.sheetTabs.appendChild(btn);
  });

  const active = p.sheets[state.activeSheetIndex];
  els.sheetMeta.textContent = `${active.row_count} rows × ${active.col_count} cols`;

  els.issuesStrip.innerHTML = "";
  if (p.issues && p.issues.length > 0) {
    els.issuesStrip.classList.remove("hidden");
    p.issues.slice(0, 8).forEach((issue) => {
      const chip = document.createElement("button");
      chip.type = "button";
      chip.className = "issue-chip";
      chip.textContent = `${issue.sheet}!${issue.cell} · ${issue.type}`;
      chip.title = issue.message;
      chip.addEventListener("click", () => {
        els.chatInput.value = `Inspect and fix the issue at ${issue.sheet}!${issue.cell}: ${issue.message}`;
        els.chatInput.focus();
      });
      els.issuesStrip.appendChild(chip);
    });
  } else {
    els.issuesStrip.classList.add("hidden");
  }

  if (!active.headers.length && !active.preview_rows.length) {
    els.tableScroll.innerHTML = `<p class="muted" style="padding:12px;margin:0;font-size:12.5px;">No tabular cells to preview in this sheet.</p>`;
    return;
  }

  let html = '<table class="preview-table"><thead><tr>';
  active.headers.forEach((h) => {
    html += `<th>${escapeHtml(h)}</th>`;
  });
  html += "</tr></thead><tbody>";
  active.preview_rows.forEach((row) => {
    html += "<tr>";
    for (let i = 0; i < active.headers.length; i++) {
      const val = row[i] === null || row[i] === undefined ? "" : row[i];
      html += `<td>${escapeHtml(val)}</td>`;
    }
    html += "</tr>";
  });
  html += "</tbody></table>";
  els.tableScroll.innerHTML = html;
}

function appendMessage(role, content, extra = {}) {
  els.emptyState.classList.add("hidden");
  const wrapper = document.createElement("article");
  wrapper.className = `msg ${role}`;

  const bubble = document.createElement("div");
  bubble.className = "bubble";

  if (role === "user") {
    bubble.textContent = content;
  } else {
    bubble.innerHTML = renderMarkdown(content);

    if (extra.code_executed) {
      const details = document.createElement("details");
      details.className = "code-details";
      const summary = document.createElement("summary");
      summary.textContent = "View executed Python (pandas / openpyxl)";
      const pre = document.createElement("pre");
      const code = document.createElement("code");
      code.textContent = extra.code_executed;
      pre.appendChild(code);
      details.appendChild(summary);
      details.appendChild(pre);

      if (extra.execution_output) {
        const outPre = document.createElement("pre");
        const outCode = document.createElement("code");
        outCode.textContent = `Output:\n${extra.execution_output}`;
        outPre.appendChild(outCode);
        details.appendChild(outPre);
      }
      bubble.appendChild(details);
    }

    if (extra.edited && extra.download_url) {
      const actions = document.createElement("div");
      actions.className = "msg-actions";
      const status = document.createElement("span");
      status.className = "muted";
      status.style.fontSize = "12.5px";
      status.textContent = "Changes saved to your workbook.";

      const dl = document.createElement("a");
      dl.className = "download-btn";
      dl.href = `${apiUrl(extra.download_url)}?t=${Date.now()}`;
      dl.setAttribute("download", state.profile ? state.profile.filename : "edited.xlsx");
      dl.textContent = `Download ${state.profile ? state.profile.filename : "Edited File"}`;

      actions.appendChild(status);
      actions.appendChild(dl);
      bubble.appendChild(actions);
    }
  }

  wrapper.appendChild(bubble);
  els.chatThread.appendChild(wrapper);
  els.chatThread.scrollTop = els.chatThread.scrollHeight;
  return wrapper;
}

function appendTypingIndicator() {
  els.emptyState.classList.add("hidden");
  const wrapper = document.createElement("article");
  wrapper.className = "msg assistant";
  wrapper.innerHTML = `<div class="bubble"><div class="typing-dots"><span></span><span></span><span></span></div></div>`;
  els.chatThread.appendChild(wrapper);
  els.chatThread.scrollTop = els.chatThread.scrollHeight;
  return wrapper;
}

async function handleFileUpload(file) {
  if (!file) return;
  const formData = new FormData();
  formData.append("file", file);

  const indicator = appendTypingIndicator();
  try {
    const resp = await fetch(apiUrl("/api/files/upload"), {
      method: "POST",
      body: formData,
    });
    const data = await resp.json();
    indicator.remove();

    if (!resp.ok) {
      appendMessage("assistant", `**Upload error:** ${data.detail || "Could not process file."}`);
      return;
    }

    state.sessionId = data.session_id;
    state.profile = data.profile;
    state.activeSheetIndex = 0;
    state.edited = false;
    state.downloadUrl = data.download_url;
    updateWorkbookUI();

    const issueNote =
      data.profile.total_issues > 0
        ? `I detected **${data.profile.total_issues} issue(s)** automatically (open **Preview** to inspect them, or ask me to fix them).`
        : "No obvious formula or structural errors were detected in the initial scan.";

    appendMessage(
      "assistant",
      `Loaded **${data.profile.filename}** (${data.profile.sheets.length} sheet${data.profile.sheets.length === 1 ? "" : "s"}). ${issueNote}`
    );
  } catch (err) {
    indicator.remove();
    appendMessage("assistant", `**Upload failed:** ${err.message}`);
  }
}

async function sendMessage(text) {
  const prompt = text.trim();
  if (!prompt || state.busy) return;

  state.busy = true;
  els.sendBtn.disabled = true;
  els.chatInput.value = "";
  autoResizeTextarea();

  appendMessage("user", prompt);
  const indicator = appendTypingIndicator();

  try {
    const resp = await fetch(apiUrl("/api/chat"), {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "X-OpenRouter-Key": state.apiKey,
      },
      body: JSON.stringify({
        session_id: state.sessionId,
        message: prompt,
        history: state.history.slice(-10),
      }),
    });

    const data = await resp.json();
    indicator.remove();

    if (!resp.ok) {
      appendMessage("assistant", `**Error:** ${data.detail || "Request failed."}`);
      return;
    }

    state.history.push({ role: "user", content: prompt });
    state.history.push({ role: "assistant", content: data.reply });

    if (data.profile) {
      state.profile = data.profile;
    }
    if (data.edited && data.download_url) {
      state.edited = true;
      state.downloadUrl = data.download_url;
    }
    updateWorkbookUI();

    appendMessage("assistant", data.reply, {
      edited: data.edited,
      download_url: data.download_url,
      code_executed: data.code_executed,
      execution_output: data.execution_output,
    });
  } catch (err) {
    indicator.remove();
    appendMessage("assistant", `**Network error:** ${err.message}`);
  } finally {
    state.busy = false;
    els.sendBtn.disabled = false;
    els.chatInput.focus();
  }
}

function autoResizeTextarea() {
  els.chatInput.style.height = "auto";
  els.chatInput.style.height = `${Math.min(els.chatInput.scrollHeight, 150)}px`;
}

// Event Listeners
els.toggleKeyVis.addEventListener("click", () => {
  const isPwd = els.apiKeyInput.type === "password";
  els.apiKeyInput.type = isPwd ? "text" : "password";
  els.toggleKeyVis.textContent = isPwd ? "Hide" : "Show";
});

els.keyForm.addEventListener("submit", async (e) => {
  e.preventDefault();
  const key = els.apiKeyInput.value.trim();
  const backend = els.backendUrlInput.value.trim().replace(/\/+$/, "");

  els.keyError.classList.add("hidden");
  if (!key) {
    els.keyError.textContent = "Please enter your OpenRouter API key.";
    els.keyError.classList.remove("hidden");
    return;
  }
  if (backend && !/^https?:\/\/.+/i.test(backend)) {
    els.keyError.textContent = "Please enter a valid Backend Server URL starting with http:// or https://, or leave it blank for same-origin.";
    els.keyError.classList.remove("hidden");
    return;
  }

  state.backendUrl = backend;
  els.verifyBtn.disabled = true;
  els.verifyBtn.querySelector(".btn-label").textContent = "Verifying...";

  try {
    const resp = await fetch(apiUrl("/api/auth/verify"), {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ api_key: key }),
    });
    const data = await resp.json();
    if (!resp.ok) {
      els.keyError.textContent = data.detail || "Invalid OpenRouter API key.";
      els.keyError.classList.remove("hidden");
      return;
    }
    state.apiKey = key;
    sessionStorage.setItem(KEY_STORAGE, key);
    if (backend) {
      localStorage.setItem(BACKEND_STORAGE, backend);
    } else {
      localStorage.removeItem(BACKEND_STORAGE);
    }
    showWorkspace();
  } catch (err) {
    const target = backend || window.location.origin;
    els.keyError.textContent = `Could not reach backend at ${target}: ${err.message}`;
    els.keyError.classList.remove("hidden");
  } finally {
    els.verifyBtn.disabled = false;
    els.verifyBtn.querySelector(".btn-label").textContent = "Connect & Start";
  }
});

els.changeKeyBtn.addEventListener("click", showKeyGate);

els.dropzone.addEventListener("click", () => els.fileInput.click());
els.attachBtn.addEventListener("click", () => els.fileInput.click());
els.replaceFileBtn.addEventListener("click", () => els.fileInput.click());

els.dropzone.addEventListener("dragover", (e) => {
  e.preventDefault();
  els.dropzone.classList.add("dragover");
});
els.dropzone.addEventListener("dragleave", () => {
  els.dropzone.classList.remove("dragover");
});
els.dropzone.addEventListener("drop", (e) => {
  e.preventDefault();
  els.dropzone.classList.remove("dragover");
  const file = e.dataTransfer.files[0];
  if (file) handleFileUpload(file);
});

els.fileInput.addEventListener("change", (e) => {
  const file = e.target.files[0];
  if (file) handleFileUpload(file);
  els.fileInput.value = "";
});

els.togglePreviewBtn.addEventListener("click", () => {
  els.previewDrawer.classList.toggle("hidden");
});
els.closePreviewBtn.addEventListener("click", () => {
  els.previewDrawer.classList.add("hidden");
});

els.stripFixAllBtn.addEventListener("click", () => {
  sendMessage(
    "Fix all detected formula and data errors in the uploaded workbook, preserve structure, and save the updated file."
  );
});

document.querySelectorAll(".prompt-chip").forEach((chip) => {
  chip.addEventListener("click", () => {
    const prompt = chip.getAttribute("data-prompt");
    if (prompt) sendMessage(prompt);
  });
});

els.chatInput.addEventListener("input", autoResizeTextarea);
els.chatInput.addEventListener("keydown", (e) => {
  if (e.key === "Enter" && !e.shiftKey) {
    e.preventDefault();
    sendMessage(els.chatInput.value);
  }
});

els.chatForm.addEventListener("submit", (e) => {
  e.preventDefault();
  sendMessage(els.chatInput.value);
});

function applyTheme(theme) {
  const isDark = theme === "dark";
  document.documentElement.setAttribute("data-theme", isDark ? "dark" : "light");
  const label = isDark ? "Light mode" : "Dark mode";
  [els.gateThemeToggle, els.themeToggleBtn].forEach((btn) => {
    if (!btn) return;
    btn.textContent = label;
    btn.setAttribute("aria-pressed", String(isDark));
  });
}

function toggleTheme() {
  const current = document.documentElement.getAttribute("data-theme") === "dark" ? "dark" : "light";
  const next = current === "dark" ? "light" : "dark";
  localStorage.setItem(THEME_STORAGE, next);
  applyTheme(next);
}

const savedTheme = localStorage.getItem(THEME_STORAGE);
const preferredTheme = window.matchMedia && window.matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light";
applyTheme(savedTheme || preferredTheme);

if (els.gateThemeToggle) els.gateThemeToggle.addEventListener("click", toggleTheme);
if (els.themeToggleBtn) els.themeToggleBtn.addEventListener("click", toggleTheme);

// Initialize view based on existing sessionStorage key
els.backendUrlInput.value = state.backendUrl;
if (state.apiKey) {
  showWorkspace();
} else {
  showKeyGate();
}
