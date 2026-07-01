"use strict";

const $ = (sel) => document.querySelector(sel);
const state = { templates: [], lastCode: "", lastName: "Macro" };

async function api(path, options) {
  const res = await fetch(path, {
    headers: { "Content-Type": "application/json" },
    ...options,
  });
  const data = await res.json().catch(() => ({}));
  if (!res.ok) throw new Error(data.error || `Request failed (${res.status})`);
  return data;
}

function toast(msg) {
  const el = $("#toast");
  el.textContent = msg;
  el.classList.remove("is-hidden");
  clearTimeout(toast._t);
  toast._t = setTimeout(() => el.classList.add("is-hidden"), 2200);
}

/* ---------- Tabs ---------- */
document.querySelectorAll(".tab").forEach((tab) => {
  tab.addEventListener("click", () => {
    document.querySelectorAll(".tab").forEach((t) => t.classList.remove("is-active"));
    tab.classList.add("is-active");
    $("#tab-nl").classList.toggle("is-hidden", tab.dataset.tab !== "nl");
    $("#tab-tpl").classList.toggle("is-hidden", tab.dataset.tab !== "tpl");
  });
});

/* ---------- Health / mode badge ---------- */
async function loadHealth() {
  try {
    const h = await api("/api/health");
    const badge = $("#mode-badge");
    if (h.llm_available) {
      badge.textContent = "AI mode · " + h.model;
      badge.className = "badge badge-ai";
      $("#nl-hint").textContent = "Natural-language generation is powered by Claude and validated automatically.";
    } else {
      badge.textContent = "Template mode";
      badge.className = "badge badge-tpl";
      $("#nl-hint").textContent =
        "No API key configured — requests fall back to the closest validated template. Set ANTHROPIC_API_KEY for full natural-language generation.";
    }
  } catch (e) {
    $("#mode-badge").textContent = "offline";
  }
}

/* ---------- Templates ---------- */
async function loadTemplates() {
  const data = await api("/api/templates");
  state.templates = data.templates;
  const sel = $("#tpl-select");
  sel.innerHTML = "";
  data.templates.forEach((t) => {
    const opt = document.createElement("option");
    opt.value = t.key;
    opt.textContent = `${t.title}  (${t.application})`;
    sel.appendChild(opt);
  });
  sel.addEventListener("change", renderTemplateForm);
  renderTemplateForm();
}

function currentTemplate() {
  const key = $("#tpl-select").value;
  return state.templates.find((t) => t.key === key);
}

function renderTemplateForm() {
  const t = currentTemplate();
  if (!t) return;
  $("#tpl-desc").textContent = t.description;
  const wrap = $("#tpl-params");
  wrap.innerHTML = "";
  t.params.forEach((p) => {
    const label = document.createElement("label");
    label.className = "field";
    const span = document.createElement("span");
    span.textContent = p.label;
    const input = document.createElement("input");
    input.type = "text";
    input.value = p.default;
    input.dataset.param = p.name;
    if (p.help) input.title = p.help;
    label.appendChild(span);
    label.appendChild(input);
    wrap.appendChild(label);
  });
}

/* ---------- Output rendering ---------- */
function renderValidation(v) {
  const box = $("#validation");
  if (!v) {
    box.classList.add("is-hidden");
    return;
  }
  box.classList.remove("is-hidden");
  const issues = v.issues || [];
  if (v.ok) {
    box.className = "validation ok";
    const warns = issues.filter((i) => i.severity === "warning");
    box.innerHTML = warns.length
      ? `✓ Syntax valid — ${warns.length} advisory note(s)` + issueList(warns)
      : "✓ Syntax valid — no issues found";
  } else {
    box.className = "validation err";
    const errs = issues.filter((i) => i.severity === "error");
    box.innerHTML = `✗ ${errs.length} syntax error(s) detected` + issueList(issues);
  }
}

function issueList(issues) {
  if (!issues.length) return "";
  const items = issues
    .map(
      (i) =>
        `<li class="sev-${i.severity}">Line ${i.line}: ${escapeHtml(i.message)}</li>`
    )
    .join("");
  return `<ul>${items}</ul>`;
}

function renderResult(data, defaultName) {
  state.lastCode = data.code || "";
  state.lastName = defaultName || "Macro";
  $("#code-out").textContent = data.code || "";
  renderValidation(data.validation);

  const tag = $("#source-tag");
  tag.classList.remove("is-hidden");
  if (data.source === "llm") {
    tag.className = "badge badge-ai";
    tag.textContent = "AI · " + (data.model || "");
  } else {
    tag.className = "badge badge-tpl";
    tag.textContent = "Template" + (data.template ? " · " + data.template : "");
  }

  const exp = $("#explanation");
  const parts = [];
  if (data.explanation) parts.push(`<p>${escapeHtml(data.explanation)}</p>`);
  if (data.assumptions && data.assumptions.length) {
    parts.push(
      "<ul>" + data.assumptions.map((a) => `<li>${escapeHtml(a)}</li>`).join("") + "</ul>"
    );
  }
  if (data.note) parts.push(`<p class="hint">${escapeHtml(data.note)}</p>`);
  if (parts.length) {
    exp.innerHTML = "<h3>Notes</h3>" + parts.join("");
    exp.classList.remove("is-hidden");
  } else {
    exp.classList.add("is-hidden");
  }

  $("#copy-btn").disabled = !data.code;
  $("#download-btn").disabled = !data.code;
}

function escapeHtml(s) {
  return String(s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

/* ---------- Actions ---------- */
$("#nl-generate").addEventListener("click", async () => {
  const description = $("#nl-desc").value.trim();
  const application = $("#nl-app").value;
  if (!description) {
    toast("Describe what the macro should do first.");
    return;
  }
  const btn = $("#nl-generate");
  btn.disabled = true;
  btn.textContent = "Generating…";
  try {
    const data = await api("/api/generate", {
      method: "POST",
      body: JSON.stringify({ description, application }),
    });
    renderResult(data, "Macro");
  } catch (e) {
    toast(e.message);
  } finally {
    btn.disabled = false;
    btn.textContent = "Generate VBA";
  }
});

$("#tpl-generate").addEventListener("click", async () => {
  const t = currentTemplate();
  if (!t) return;
  const params = {};
  document
    .querySelectorAll("#tpl-params input[data-param]")
    .forEach((inp) => (params[inp.dataset.param] = inp.value));
  const btn = $("#tpl-generate");
  btn.disabled = true;
  btn.textContent = "Generating…";
  try {
    const data = await api("/api/generate/template", {
      method: "POST",
      body: JSON.stringify({ key: t.key, params }),
    });
    renderResult(data, params.sub_name || params.fn_name || t.key);
  } catch (e) {
    toast(e.message);
  } finally {
    btn.disabled = false;
    btn.textContent = "Generate VBA";
  }
});

$("#copy-btn").addEventListener("click", async () => {
  if (!state.lastCode) return;
  try {
    await navigator.clipboard.writeText(state.lastCode);
    toast("Copied to clipboard");
  } catch {
    toast("Copy failed — select and copy manually.");
  }
});

$("#download-btn").addEventListener("click", () => {
  if (!state.lastCode) return;
  const blob = new Blob([state.lastCode], { type: "text/plain" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = `${state.lastName || "Macro"}.bas`;
  a.click();
  URL.revokeObjectURL(url);
});

/* ---------- Init ---------- */
loadHealth();
loadTemplates().catch((e) => toast(e.message));
