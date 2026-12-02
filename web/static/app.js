"use strict";

const $ = (id) => document.getElementById(id);

const state = {
  folder: "",
  rows: [],
  files: [],
  warnings: [],
};

const HEADERS = [
  "名前", "性別", "年齢", "既往歴", "自覚症状", "内科診察", "内科診察評価",
  "身長", "体重", "BMI", "腹囲", "身長体重評価",
  "視力_裸眼_右", "視力_裸眼_左", "視力_矯正_右", "視力_矯正_左", "視力評価",
  "聴力_1000Hz_右", "聴力_1000Hz_左", "聴力_4000Hz_右", "聴力_4000Hz_左", "聴力評価",
  "血圧_最高", "血圧_最低", "血圧評価",
  "血色素量", "血色素量評価", "赤血球数",
  "GOT", "GPT", "γ-GTP", "肝機能評価",
  "HDLコレステロール", "LDLコレステロール", "中性脂肪", "脂質評価",
  "血糖", "尿糖", "HbA1c", "血糖評価",
  "尿検査", "尿検査評価",
  "胸部X線評価", "心電図評価",
  "カルテＮo＊受診Ｎo", "保険記号＊番号＊枝番",
  "心電図", "担当医師", "総合判定", "胸部Ｘ線",
];

const EVAL_COLS = new Set(HEADERS.filter((h) => h.endsWith("評価")));

// ---------- API ----------
async function api(path, body) {
  const res = await fetch(path, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(body || {}),
  });
  const data = await res.json().catch(() => ({}));
  if (!res.ok) throw new Error(data.error || `HTTP ${res.status}`);
  return data;
}

// ---------- UI ----------
function setStatus(html, kind) {
  const el = $("status");
  el.className = "status" + (kind ? " " + kind : "");
  el.innerHTML = html;
  el.classList.remove("hidden");
}

function clearStatus() {
  const el = $("status");
  el.classList.remove("busy", "error");
  el.classList.add("hidden");
  el.innerHTML = "";
}

function busy(label) {
  setStatus(`<div class="spinner"></div><span>${label}</span>`, "busy");
}

function escapeHtml(s) {
  return String(s).replace(/[&<>"']/g, (c) =>
    ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}

function badge(v) {
  const t = v.trim();
  if (EVAL_COLS.has(v) || /^[ABCD][12]?$/.test(t)) {
    return `<span class="badge ${escapeHtml(t)}">${escapeHtml(t)}</span>`;
  }
  return escapeHtml(v);
}

function renderTable() {
  const q = $("filter").value.trim().toLowerCase();
  const rows = q
    ? state.rows.filter((r) => HEADERS.some((h) => (r[h] || "").toLowerCase().includes(q)))
    : state.rows;

  const thead = `<tr><th class="idx">#</th>${HEADERS.map((h) => `<th>${escapeHtml(h)}</th>`).join("")}</tr>`;
  const tbody = rows
    .map(
      (r, i) =>
        `<tr><td class="idx">${i + 1}</td>${HEADERS.map((h) => {
          const v = r[h] || "";
          if (EVAL_COLS.has(h)) return `<td>${badge(v)}</td>`;
          return `<td title="${escapeHtml(v)}">${escapeHtml(v)}</td>`;
        }).join("")}</tr>`
    )
    .join("");

  $("grid").querySelector("thead").innerHTML = thead;
  $("grid").querySelector("tbody").innerHTML =
    tbody || `<tr><td colspan="${HEADERS.length + 1}">該当なし</td></tr>`;
}

function renderResults(data) {
  state.rows = data.rows;
  state.files = data.files;
  state.warnings = data.files.flatMap((f) => f.warnings);

  $("stat-rows").textContent = data.rows.length;
  $("stat-files").textContent = data.files.filter((f) => f.people > 0).length;
  $("stat-pages").textContent = data.files.reduce((a, f) => a + f.pages, 0);
  $("stat-warn").textContent = state.warnings.length;

  const box = $("warnbox");
  if (state.warnings.length) {
    box.classList.remove("hidden");
    $("warn-count").textContent = `(${state.warnings.length})`;
    $("warn-list").innerHTML = state.warnings.map((w) => `<li>${escapeHtml(w)}</li>`).join("");
  } else {
    box.classList.add("hidden");
  }

  $("exported").classList.add("hidden");
  $("results").classList.remove("hidden");
  renderTable();
}

// ---------- ハンドラ ----------
async function onPick() {
  busy("フォルダ選択ダイアログを開いています…");
  try {
    const { folder } = await api("/api/pick", { folder: $("folder").value });
    if (folder) {
      $("folder").value = folder;
      await onScan();
      return;
    }
    clearStatus();
  } catch (e) {
    setStatus(`⚠ ${escapeHtml(e.message)}`, "error");
  }
}

async function onScan() {
  const folder = $("folder").value.trim();
  if (!folder) {
    setStatus("⚠ フォルダパスを入力してください", "error");
    return;
  }
  busy("PDF を解析しています…");
  try {
    const data = await api("/api/scan", { folder });
    state.folder = folder;
    clearStatus();
    renderResults(data);
  } catch (e) {
    setStatus(`⚠ ${escapeHtml(e.message)}`, "error");
  }
}

async function onExport() {
  busy("Excel に書き出しています…");
  try {
    const data = await api("/api/export", { folder: state.folder });
    clearStatus();
    const el = $("exported");
    el.innerHTML = `✅ ${data.rows} 行を書き出しました<br><code>${escapeHtml(data.path)}</code>`;
    el.classList.remove("hidden");
    el.scrollIntoView({ behavior: "smooth", block: "nearest" });
  } catch (e) {
    setStatus(`⚠ ${escapeHtml(e.message)}`, "error");
  }
}

// ---------- 初期化 ----------
$("pick").addEventListener("click", onPick);
$("scan").addEventListener("click", onScan);
$("export").addEventListener("click", onExport);
$("filter").addEventListener("input", renderTable);
$("folder").addEventListener("keydown", (e) => {
  if (e.key === "Enter") onScan();
});
