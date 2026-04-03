const defaultForm = {
  title: "",
  desc: "",
  category: "",
  owner: "",
  likelihood: 3,
  impact: 3,
  mitigation: "",
  status: "Open",
  dueDate: "",
  progress: 0,
  reg: "",
};

const state = {
  risks: [],
  filters: {
    search: "",
    category: "",
    status: "",
    severity: "",
  },
  sortKey: "score",
  sortDir: "desc",
  modalOpen: false,
  editingId: null,
  form: { ...defaultForm },
  toasts: [],
};

const app = document.querySelector("#app");

function severityFor(likelihood, impact) {
  const score = Number(likelihood) * Number(impact);
  if (score >= 15) return { label: "Critical", cls: "crit", pill: "pill-crit", score };
  if (score >= 8) return { label: "High", cls: "high", pill: "pill-high", score };
  if (score >= 4) return { label: "Medium", cls: "med", pill: "pill-med", score };
  return { label: "Low", cls: "low", pill: "pill-low", score };
}

function statusClass(status) {
  return {
    Open: "pill-open",
    "In Progress": "pill-progress",
    Closed: "pill-closed",
    Overdue: "pill-overdue",
  }[status] || "pill-open";
}

function formatDate(dateString) {
  if (!dateString) return "—";
  return new Date(`${dateString}T00:00:00`).toLocaleDateString("en-US", {
    month: "short",
    day: "2-digit",
    year: "numeric",
  });
}

function daysUntil(dateString) {
  if (!dateString) return null;
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const due = new Date(`${dateString}T00:00:00`);
  return Math.round((due.getTime() - today.getTime()) / 86400000);
}

function showToast(message, type = "success") {
  const id = `${Date.now()}-${Math.random().toString(16).slice(2)}`;
  state.toasts.push({ id, message, type });
  render();
  window.setTimeout(() => {
    state.toasts = state.toasts.filter((toast) => toast.id !== id);
    render();
  }, 3000);
}

async function loadRisks() {
  try {
    const response = await fetch("/api/risks");
    state.risks = await response.json();
    render();
  } catch (error) {
    showToast(`Failed to load risks: ${error}`, "error");
  }
}

function sortValue(risk, sortKey) {
  if (sortKey === "score") return risk.likelihood * risk.impact;
  if (sortKey === "severity") {
    return { Critical: 4, High: 3, Medium: 2, Low: 1 }[severityFor(risk.likelihood, risk.impact).label];
  }
  if (sortKey === "progress") return Number(risk.progress) || 0;
  if (sortKey === "dueDate") return risk.dueDate || "9999-12-31";
  return String(risk[sortKey] || "").toLowerCase();
}

function filteredRisks() {
  const search = state.filters.search.trim().toLowerCase();
  return [...state.risks]
    .filter((risk) => {
      const severity = severityFor(risk.likelihood, risk.impact).label;
      const matchesSearch =
        !search ||
        risk.title.toLowerCase().includes(search) ||
        risk.owner.toLowerCase().includes(search);
      return (
        matchesSearch &&
        (!state.filters.category || risk.category === state.filters.category) &&
        (!state.filters.status || risk.status === state.filters.status) &&
        (!state.filters.severity || severity === state.filters.severity)
      );
    })
    .sort((a, b) => {
      const left = sortValue(a, state.sortKey);
      const right = sortValue(b, state.sortKey);
      if (left < right) return state.sortDir === "asc" ? -1 : 1;
      if (left > right) return state.sortDir === "asc" ? 1 : -1;
      return 0;
    });
}

function categories() {
  return [...new Set(state.risks.map((risk) => risk.category).filter(Boolean))].sort();
}

function metrics() {
  const critical = state.risks.filter((risk) => risk.likelihood * risk.impact >= 15).length;
  const high = state.risks.filter((risk) => {
    const score = risk.likelihood * risk.impact;
    return score >= 8 && score < 15;
  }).length;
  const dueSoon = state.risks.filter((risk) => {
    const days = daysUntil(risk.dueDate);
    return days !== null && days <= 14 && risk.status !== "Closed";
  }).length;

  return { total: state.risks.length, critical, high, dueSoon };
}

function dueSoonList() {
  return state.risks
    .map((risk) => ({ ...risk, days: daysUntil(risk.dueDate) }))
    .filter((risk) => risk.days !== null && risk.days <= 30 && risk.status !== "Closed")
    .sort((a, b) => a.days - b.days)
    .slice(0, 6);
}

function topRisks() {
  return [...state.risks]
    .map((risk) => ({ ...risk, score: risk.likelihood * risk.impact }))
    .sort((a, b) => b.score - a.score)
    .slice(0, 5);
}

function heatmapCounts() {
  const counts = {};
  state.risks.forEach((risk) => {
    const key = `${risk.likelihood}-${risk.impact}`;
    counts[key] = (counts[key] || 0) + 1;
  });
  return counts;
}

function exportExcel() {
  const headers = [
    "ID",
    "Title",
    "Description",
    "Category",
    "Owner",
    "Likelihood",
    "Impact",
    "Score",
    "Severity",
    "Status",
    "Due Date",
    "Mitigation",
    "Progress (%)",
    "Regulatory Ref",
    "Created",
    "Updated",
  ];

  const escape = (value) =>
    String(value ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");

  const headerRow = `<Row>${headers
    .map((header) => `<Cell><Data ss:Type="String">${escape(header)}</Data></Cell>`)
    .join("")}</Row>`;

  const rows = state.risks
    .map((risk) => {
      const severity = severityFor(risk.likelihood, risk.impact);
      const values = [
        risk.id,
        risk.title,
        risk.desc,
        risk.category,
        risk.owner,
        risk.likelihood,
        risk.impact,
        severity.score,
        severity.label,
        risk.status,
        risk.dueDate,
        risk.mitigation,
        risk.progress,
        risk.reg,
        risk.createdAt,
        risk.updatedAt,
      ];
      return `<Row>${values
        .map((value) => `<Cell><Data ss:Type="String">${escape(value)}</Data></Cell>`)
        .join("")}</Row>`;
    })
    .join("");

  const xml =
    `<?xml version="1.0"?>` +
    `<?mso-application progid="Excel.Sheet"?>` +
    `<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">` +
    `<Worksheet ss:Name="PV Risk Register"><Table>${headerRow}${rows}</Table></Worksheet></Workbook>`;

  const blob = new Blob([xml], { type: "application/vnd.ms-excel" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = `PV-Risk-Register-${new Date().toISOString().slice(0, 10)}.xls`;
  link.click();
  URL.revokeObjectURL(url);
  showToast("Export ready. Check your downloads.");
}

function openModal(riskId = null) {
  state.modalOpen = true;
  state.editingId = riskId;
  if (!riskId) {
    state.form = { ...defaultForm };
    render();
    return;
  }

  const risk = state.risks.find((item) => item.id === riskId);
  if (!risk) return;
  state.form = {
    title: risk.title,
    desc: risk.desc,
    category: risk.category,
    owner: risk.owner,
    likelihood: risk.likelihood,
    impact: risk.impact,
    mitigation: risk.mitigation,
    status: risk.status,
    dueDate: risk.dueDate,
    progress: risk.progress,
    reg: risk.reg,
  };
  render();
}

function closeModal() {
  state.modalOpen = false;
  state.editingId = null;
  state.form = { ...defaultForm };
  render();
}

async function saveRisk() {
  if (!state.form.title.trim()) {
    showToast("Title is required.", "error");
    return;
  }

  const endpoint = state.editingId ? `/api/risks/${state.editingId}` : "/api/risks";
  const method = state.editingId ? "PUT" : "POST";

  try {
    const response = await fetch(endpoint, {
      method,
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(state.form),
    });
    const result = await response.json();
    if (!response.ok) throw new Error(result.error || "Save failed");
    await loadRisks();
    closeModal();
    showToast(state.editingId ? "Risk updated." : "Risk added.");
  } catch (error) {
    showToast(String(error), "error");
  }
}

async function deleteRisk(riskId) {
  const risk = state.risks.find((item) => item.id === riskId);
  if (!risk) return;
  if (!window.confirm(`Delete "${risk.title}"? This cannot be undone.`)) return;

  try {
    const response = await fetch(`/api/risks/${riskId}`, { method: "DELETE" });
    if (!response.ok) throw new Error("Delete failed");
    await loadRisks();
    showToast("Risk deleted.");
  } catch (error) {
    showToast(String(error), "error");
  }
}

function onSort(key) {
  if (state.sortKey === key) {
    state.sortDir = state.sortDir === "asc" ? "desc" : "asc";
  } else {
    state.sortKey = key;
    state.sortDir = key === "score" || key === "severity" ? "desc" : "asc";
  }
  render();
}

function sortIndicator(key) {
  if (state.sortKey !== key) return "";
  return state.sortDir === "asc" ? " ↑" : " ↓";
}

function renderHeatmap() {
  const counts = heatmapCounts();
  const cells = [];
  [5, 4, 3, 2, 1].forEach((impact) => {
    cells.push(`<div class="heatmap-label">${impact}</div>`);
    [1, 2, 3, 4, 5].forEach((likelihood) => {
      const severity = severityFor(likelihood, impact);
      const count = counts[`${likelihood}-${impact}`] || "";
      cells.push(
        `<div class="heatmap-cell score-${severity.cls}" title="L${likelihood} × I${impact}">${count}</div>`
      );
    });
  });
  cells.push('<div class="heatmap-label"></div>');
  [1, 2, 3, 4, 5].forEach((likelihood) => {
    cells.push(`<div class="heatmap-label">${likelihood}</div>`);
  });
  return cells.join("");
}

function renderDueSoon() {
  const items = dueSoonList();
  if (!items.length) return '<div class="empty">No risks due in the next 30 days.</div>';
  return items
    .map((risk) => {
      const sev = severityFor(risk.likelihood, risk.impact);
      const badge =
        risk.days < 0
          ? `<span class="badge badge-overdue">${Math.abs(risk.days)}d overdue</span>`
          : `<span class="badge badge-soon">${risk.days === 0 ? "Today" : `${risk.days}d`}</span>`;
      return `
        <div class="list-item">
          ${badge}
          <div>
            <div class="list-item-title">${risk.title}</div>
            <div class="list-item-meta">${risk.owner || "—"} · <span class="pill ${sev.pill}">${sev.label}</span></div>
          </div>
        </div>
      `;
    })
    .join("");
}

function renderTopRisks() {
  const items = topRisks();
  if (!items.length) return '<div class="empty">No risks yet.</div>';
  return items
    .map((risk, index) => {
      const sev = severityFor(risk.likelihood, risk.impact);
      return `
        <div class="list-item">
          <div class="top-rank">${index + 1}</div>
          <div>
            <div class="list-item-title">${risk.title}</div>
            <div class="list-item-meta">${risk.category || "—"} · ${risk.owner || "—"}</div>
          </div>
          <div class="top-score score-${sev.cls}">${sev.score}</div>
        </div>
      `;
    })
    .join("");
}

function renderTable() {
  const rows = filteredRisks();
  if (!rows.length) return '<div class="empty">No risks match your filters.</div>';

  return `
    <div class="table-wrap">
      <table>
        <thead>
          <tr>
            <th data-sort="id">Risk ID${sortIndicator("id")}</th>
            <th data-sort="severity">Severity${sortIndicator("severity")}</th>
            <th data-sort="title">Risk / Description${sortIndicator("title")}</th>
            <th data-sort="category">Category${sortIndicator("category")}</th>
            <th data-sort="owner">Owner${sortIndicator("owner")}</th>
            <th data-sort="score">Score${sortIndicator("score")}</th>
            <th data-sort="status">Status${sortIndicator("status")}</th>
            <th data-sort="dueDate">Due Date${sortIndicator("dueDate")}</th>
            <th data-sort="progress">Progress${sortIndicator("progress")}</th>
            <th>Regulatory Ref</th>
            <th>Actions</th>
          </tr>
        </thead>
        <tbody>
          ${rows
            .map((risk) => {
              const sev = severityFor(risk.likelihood, risk.impact);
              const days = daysUntil(risk.dueDate);
              const dueStyle = days !== null && days <= 7 && risk.status !== "Closed" ? 'style="color: var(--crit); font-weight: 800;"' : "";
              return `
                <tr>
                  <td><span class="risk-id">${risk.id}</span></td>
                  <td><span class="pill ${sev.pill}">${sev.label}</span></td>
                  <td>
                    <div class="risk-title">${risk.title}</div>
                    <div class="risk-desc">${risk.desc || "—"}</div>
                  </td>
                  <td>${risk.category || "—"}</td>
                  <td>${risk.owner || "—"}</td>
                  <td>
                    <div class="score-bubble score-${sev.cls}">${sev.score}</div>
                    <div class="score-note">L${risk.likelihood} × I${risk.impact}</div>
                  </td>
                  <td><span class="pill ${statusClass(risk.status)}">${risk.status || "Open"}</span></td>
                  <td ${dueStyle}>${formatDate(risk.dueDate)}</td>
                  <td>
                    <div class="progress-track"><div class="progress-fill" style="width: ${Number(risk.progress) || 0}%"></div></div>
                    <div class="cell-note">${Number(risk.progress) || 0}%</div>
                  </td>
                  <td><div class="cell-note">${risk.reg || "—"}</div></td>
                  <td>
                    <div class="actions">
                      <button class="btn btn-plain" data-action="edit" data-id="${risk.id}">Edit</button>
                      <button class="btn btn-danger" data-action="delete" data-id="${risk.id}">Delete</button>
                    </div>
                  </td>
                </tr>
              `;
            })
            .join("")}
        </tbody>
      </table>
    </div>
  `;
}

function modalPreview() {
  const sev = severityFor(state.form.likelihood, state.form.impact);
  const colorMap = {
    crit: "var(--crit-bg)",
    high: "var(--high-bg)",
    med: "var(--med-bg)",
    low: "var(--low-bg)",
  };
  return {
    sev,
    style: `background: ${colorMap[sev.cls]};`,
  };
}

function render() {
  const filtered = filteredRisks();
  const metric = metrics();
  const preview = modalPreview();
  const categoryOptions = categories()
    .map((category) => `<option value="${category}">${category}</option>`)
    .join("");

  app.innerHTML = `
    <div class="shell">
      <section class="hero">
        <div>
          <div class="hero-title-wrap">
            <div class="hero-logo">PV</div>
            <div>
              <div class="hero-kicker">Pharmacovigilance Risk Register</div>
              <h1>PV Risk Tracker</h1>
              <p>Monitor risk severity, due dates, ownership, and mitigation progress in one place.</p>
            </div>
          </div>
        </div>
        <div class="hero-actions">
          <button class="btn btn-secondary" id="exportBtn">Export Excel</button>
          <button class="btn btn-primary" id="addBtn">Add Risk</button>
        </div>
      </section>

      <section class="stats">
        <article class="stat-card">
          <div class="stat-label">Total Risks</div>
          <div class="stat-value">${metric.total}</div>
          <div class="stat-sub">active and tracked</div>
        </article>
        <article class="stat-card">
          <div class="stat-label">Critical</div>
          <div class="stat-value" style="color: var(--crit);">${metric.critical}</div>
          <div class="stat-sub">score 15 or higher</div>
        </article>
        <article class="stat-card">
          <div class="stat-label">High</div>
          <div class="stat-value" style="color: var(--high);">${metric.high}</div>
          <div class="stat-sub">score between 8 and 14</div>
        </article>
        <article class="stat-card">
          <div class="stat-label">Due Soon</div>
          <div class="stat-value" style="color: var(--blue);">${metric.dueSoon}</div>
          <div class="stat-sub">within the next 14 days</div>
        </article>
      </section>

      <section class="toolbar">
        <input class="search" id="searchInput" type="text" placeholder="Search title or owner..." value="${state.filters.search}" />
        <select class="filter" id="categoryFilter">
          <option value="">All Categories</option>
          ${categoryOptions}
        </select>
        <select class="filter" id="statusFilter">
          <option value="">All Statuses</option>
          <option value="Open">Open</option>
          <option value="In Progress">In Progress</option>
          <option value="Closed">Closed</option>
          <option value="Overdue">Overdue</option>
        </select>
        <select class="filter" id="severityFilter">
          <option value="">All Severities</option>
          <option value="Critical">Critical</option>
          <option value="High">High</option>
          <option value="Medium">Medium</option>
          <option value="Low">Low</option>
        </select>
        <div class="toolbar-count">${filtered.length < state.risks.length ? `${filtered.length} of ${state.risks.length} risks` : `${state.risks.length} risks`}</div>
      </section>

      <section class="panel-grid">
        <article class="panel">
          <div class="panel-head">
            <div class="panel-title">Risk Heat Map</div>
          </div>
          <div class="heatmap">
            <div class="heatmap-grid">${renderHeatmap()}</div>
            <div class="heatmap-caption">Likelihood 1-5 across impact 1-5</div>
          </div>
        </article>
        <article class="panel">
          <div class="panel-head">
            <div class="panel-title">Due Soon</div>
            <div class="panel-sub">next 30 days</div>
          </div>
          <div class="list">${renderDueSoon()}</div>
        </article>
        <article class="panel">
          <div class="panel-head">
            <div class="panel-title">Top Risks</div>
            <div class="panel-sub">by severity score</div>
          </div>
          <div class="list">${renderTopRisks()}</div>
        </article>
      </section>

      <section class="table-panel">
        <div class="table-head">
          <div class="table-title">Risk Register</div>
          <div class="panel-sub">${filtered.length} risk${filtered.length === 1 ? "" : "s"}</div>
        </div>
        ${renderTable()}
      </section>
    </div>

    <div class="modal-backdrop ${state.modalOpen ? "open" : ""}" id="modalBackdrop">
      <div class="modal" role="dialog" aria-modal="true" aria-labelledby="modalTitle">
        <div class="modal-head">
          <div>
            <div class="modal-title" id="modalTitle">${state.editingId ? "Edit Risk" : "Add Risk"}</div>
            ${state.editingId ? `<div class="cell-note">${state.editingId}</div>` : ""}
          </div>
          <button class="btn btn-plain" id="closeModalBtn">Close</button>
        </div>
        <div class="modal-body">
          <div class="modal-grid">
            <div class="field full">
              <label for="titleInput">Risk Title</label>
              <input id="titleInput" name="title" type="text" value="${state.form.title}" />
            </div>
            <div class="field full">
              <label for="descInput">Description</label>
              <textarea id="descInput" name="desc">${state.form.desc}</textarea>
            </div>
            <div class="field">
              <label for="categoryInput">Category</label>
              <input id="categoryInput" name="category" type="text" value="${state.form.category}" />
            </div>
            <div class="field">
              <label for="ownerInput">Risk Owner</label>
              <input id="ownerInput" name="owner" type="text" value="${state.form.owner}" />
            </div>
            <div class="field full">
              <label>Likelihood & Impact</label>
              <div class="range-row">
                <span>Likelihood</span>
                <input id="likelihoodInput" name="likelihood" type="range" min="1" max="5" value="${state.form.likelihood}" />
                <span class="range-value">${state.form.likelihood}</span>
              </div>
              <div class="range-row" style="margin-top: 10px;">
                <span>Impact</span>
                <input id="impactInput" name="impact" type="range" min="1" max="5" value="${state.form.impact}" />
                <span class="range-value">${state.form.impact}</span>
              </div>
              <div class="severity-preview" style="${preview.style}">
                <span>Severity Score</span>
                <strong>${preview.sev.score}</strong>
                <span class="pill ${preview.sev.pill}">${preview.sev.label}</span>
              </div>
            </div>
            <div class="field full">
              <label for="mitigationInput">Mitigation Plan</label>
              <textarea id="mitigationInput" name="mitigation">${state.form.mitigation}</textarea>
            </div>
            <div class="field">
              <label for="statusInput">Status</label>
              <select id="statusInput" name="status">
                <option value="Open">Open</option>
                <option value="In Progress">In Progress</option>
                <option value="Closed">Closed</option>
                <option value="Overdue">Overdue</option>
              </select>
            </div>
            <div class="field">
              <label for="dueDateInput">Due Date</label>
              <input id="dueDateInput" name="dueDate" type="date" value="${state.form.dueDate}" />
            </div>
            <div class="field full">
              <label for="progressInput">Mitigation Progress (${state.form.progress}%)</label>
              <div class="range-row">
                <input id="progressInput" name="progress" type="range" min="0" max="100" value="${state.form.progress}" />
                <span class="range-value">${state.form.progress}</span>
              </div>
            </div>
            <div class="field full">
              <label for="regInput">Regulatory Reference</label>
              <input id="regInput" name="reg" type="text" value="${state.form.reg}" />
            </div>
          </div>
        </div>
        <div class="modal-foot">
          <button class="btn btn-plain" id="cancelModalBtn">Cancel</button>
          <button class="btn btn-primary" id="saveBtn">Save Risk</button>
        </div>
      </div>
    </div>

    <div class="toast-stack">
      ${state.toasts
        .map((toast) => `<div class="toast ${toast.type}">${toast.message}</div>`)
        .join("")}
    </div>
  `;

  document.querySelector("#categoryFilter").value = state.filters.category;
  document.querySelector("#statusFilter").value = state.filters.status;
  document.querySelector("#severityFilter").value = state.filters.severity;
  const statusInput = document.querySelector("#statusInput");
  if (statusInput) statusInput.value = state.form.status;

  bindEvents();
}

function bindEvents() {
  document.querySelector("#exportBtn")?.addEventListener("click", exportExcel);
  document.querySelector("#addBtn")?.addEventListener("click", () => openModal());
  document.querySelector("#closeModalBtn")?.addEventListener("click", closeModal);
  document.querySelector("#cancelModalBtn")?.addEventListener("click", closeModal);
  document.querySelector("#saveBtn")?.addEventListener("click", saveRisk);

  document.querySelector("#modalBackdrop")?.addEventListener("click", (event) => {
    if (event.target.id === "modalBackdrop") closeModal();
  });

  document.querySelector("#searchInput")?.addEventListener("input", (event) => {
    state.filters.search = event.target.value;
    render();
  });

  document.querySelector("#categoryFilter")?.addEventListener("change", (event) => {
    state.filters.category = event.target.value;
    render();
  });

  document.querySelector("#statusFilter")?.addEventListener("change", (event) => {
    state.filters.status = event.target.value;
    render();
  });

  document.querySelector("#severityFilter")?.addEventListener("change", (event) => {
    state.filters.severity = event.target.value;
    render();
  });

  document.querySelectorAll("th[data-sort]").forEach((header) => {
    header.addEventListener("click", () => onSort(header.dataset.sort));
  });

  document.querySelectorAll("[data-action='edit']").forEach((button) => {
    button.addEventListener("click", () => openModal(button.dataset.id));
  });

  document.querySelectorAll("[data-action='delete']").forEach((button) => {
    button.addEventListener("click", () => deleteRisk(button.dataset.id));
  });

  document.querySelectorAll(".modal [name]").forEach((field) => {
    field.addEventListener("input", (event) => {
      const { name, value, type } = event.target;
      state.form[name] = type === "range" ? Number(value) : value;
      render();
    });
    field.addEventListener("change", (event) => {
      const { name, value, type } = event.target;
      state.form[name] = type === "range" ? Number(value) : value;
    });
  });
}

document.addEventListener("keydown", (event) => {
  if (event.key === "Escape" && state.modalOpen) closeModal();
});

loadRisks();
