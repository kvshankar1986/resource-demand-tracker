"use strict";

const state = {
  page: "home",
  summary: null,
  profiles: [],
  selectedIds: new Set(),
  filters: {
    q: "",
    skill: "",
    status: "",
  },
  homeSkillQuery: "",
  importPreview: null,
};

const STATUS_CLASS = {
  "Profiles on Hand": "st-onhand",
  "Customer Evaluation": "st-eval",
  "Rejected": "st-rejected",
  "Onboarding": "st-onboarding",
};

const STATUS_OPTIONS = [
  "Profiles on Hand",
  "Customer Evaluation",
  "Rejected",
  "Onboarding",
];

// -------------------- Helpers --------------------
function escapeHtml(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

async function apiFetch(url, options = {}) {
  const res = await fetch(url, {
    headers: { "Content-Type": "application/json", ...(options.headers || {}) },
    ...options,
  });
  const data = await res.json().catch(() => ({}));
  if (!res.ok) {
    throw new Error(data.error || `Request failed (${res.status})`);
  }
  return data;
}

function showToast(message, type = "info") {
  const container = document.getElementById("toastContainer");
  const el = document.createElement("div");
  el.className = `toast ${type}`;
  el.textContent = message;
  container.appendChild(el);
  setTimeout(() => {
    el.style.opacity = "0";
    el.style.transition = "opacity 0.25s";
    setTimeout(() => el.remove(), 260);
  }, 3200);
}

function openModal(id) {
  document.getElementById(id).classList.remove("hidden");
}

function closeModal(id) {
  document.getElementById(id).classList.add("hidden");
}

// -------------------- Navigation --------------------
function switchPage(pageName, presetFilter = null) {
  state.page = pageName;
  document.querySelectorAll(".nav-item").forEach((btn) => {
    btn.classList.toggle("active", btn.dataset.page === pageName);
  });
  document.getElementById("pageHome").classList.toggle("active", pageName === "home");
  document.getElementById("pageProfiles").classList.toggle("active", pageName === "profiles");

  if (pageName === "profiles") {
    if (presetFilter) {
      state.filters.q = "";
      state.filters.skill = presetFilter.skill || "";
      state.filters.status = presetFilter.status || "";
      document.getElementById("profileSearchInput").value = "";
      document.getElementById("profileSkillFilter").value = state.filters.skill;
      document.getElementById("profileStatusFilter").value = state.filters.status;
    }
    loadProfiles();
  } else {
    loadSummary();
  }
}

// -------------------- Load & Render Home Summary --------------------
async function loadSummary() {
  try {
    const data = await apiFetch("/api/summary");
    state.summary = data;
    renderSummary();
    populateSkillSelects();
  } catch (err) {
    showToast(err.message, "error");
  }
}

function renderSummary() {
  const s = state.summary;
  if (!s) return;

  // Client name
  document.getElementById("clientNameInput").value = s.client_name || "Client Engagement";
  document.getElementById("homeClientEyebrow").textContent = (s.client_name || "Client Engagement").toUpperCase();

  // KPIs
  const t = s.totals;
  document.getElementById("kpiRequirements").textContent = t.requirements;
  document.getElementById("kpiSkillsCount").textContent = `${t.skills_count} ${t.skills_count === 1 ? "skill" : "skills"}`;
  document.getElementById("kpiOpenGap").textContent =
    t.open_gap === 0 && t.requirements > 0
      ? "All requirements fulfilled"
      : `${t.open_gap} open ${t.open_gap === 1 ? "position" : "positions"} remaining`;

  document.getElementById("kpiOnHand").textContent = t.profiles_on_hand;
  document.getElementById("kpiEval").textContent = t.customer_evaluation;
  document.getElementById("kpiRejected").textContent = t.rejected;
  document.getElementById("kpiOnboarding").textContent = t.onboarding;
  document.getElementById("kpiFulfillmentPct").textContent = `${t.fulfillment_pct}%`;
  document.getElementById("navProfilesCount").textContent = t.total_profiles;

  // Stacked pipeline bar
  document.getElementById("pipelineSubtitle").textContent =
    `${t.onboarding} of ${t.requirements} requirements onboarding (${t.fulfillment_pct}%) • ${t.total_profiles} total profiles tracked`;

  const bar = document.getElementById("pipelineStackedBar");
  const totalP = t.total_profiles || 0;
  if (totalP === 0) {
    bar.innerHTML = "";
  } else {
    const segs = [
      { count: t.onboarding, color: "var(--onboarding)", label: "Onboarding" },
      { count: t.customer_evaluation, color: "var(--eval)", label: "Customer Evaluation" },
      { count: t.profiles_on_hand, color: "var(--onhand)", label: "Profiles on Hand" },
      { count: t.rejected, color: "var(--rejected)", label: "Rejected" },
    ];
    bar.innerHTML = segs
      .filter((seg) => seg.count > 0)
      .map((seg) => {
        const pct = ((seg.count / totalP) * 100).toFixed(2);
        return `<div class="stacked-segment" style="width:${pct}%;background:${seg.color}" title="${seg.label}: ${seg.count} (${Math.round(pct)}%)"></div>`;
      })
      .join("");
  }

  // Skills-wise table
  const q = state.homeSkillQuery.trim().toLowerCase();
  const rows = s.skills.filter((r) => !q || r.skill.toLowerCase().includes(q));
  const tbody = document.getElementById("summaryTableBody");
  const tfoot = document.getElementById("summaryTableFoot");

  if (!rows.length) {
    tbody.innerHTML = `
      <tr>
        <td colspan="8" class="empty-state">
          <strong>No skills match your view</strong>
          Add a skill requirement or upload candidate profiles via the Excel template to populate this summary.
        </td>
      </tr>`;
    tfoot.innerHTML = "";
    return;
  }

  tbody.innerHTML = rows
    .map((r) => {
      const pct = r.requirements > 0 ? Math.min(100, Math.round((r.onboarding / r.requirements) * 100)) : 0;
      const gap = Math.max(0, r.requirements - r.onboarding);
      const encodedSkill = encodeURIComponent(r.skill);
      const unmappedBadge = !r.has_requirement_record
        ? `<span class="unmapped-tag" title="Auto-discovered from uploaded profiles; set requirements count inline">From Profiles</span>`
        : "";

      return `
        <tr>
          <td>
            <div class="skill-cell">
              <span>${escapeHtml(r.skill)}</span>
              ${unmappedBadge}
            </div>
          </td>
          <td class="num-col">
            <input
              type="number"
              min="0"
              step="1"
              class="req-inline-input"
              value="${r.requirements}"
              data-skill="${escapeHtml(r.skill)}"
              data-req-id="${r.id ?? ""}"
              aria-label="Requirements for ${escapeHtml(r.skill)}"
            />
          </td>
          <td class="num-col">
            <button class="count-chip ${r.profiles_on_hand ? "chip-onhand" : "zero"}"
              data-drill-skill="${encodedSkill}" data-drill-status="Profiles on Hand"
              title="View Profiles on Hand for ${escapeHtml(r.skill)}">
              ${r.profiles_on_hand}
            </button>
          </td>
          <td class="num-col">
            <button class="count-chip ${r.customer_evaluation ? "chip-eval" : "zero"}"
              data-drill-skill="${encodedSkill}" data-drill-status="Customer Evaluation"
              title="View Customer Evaluation profiles for ${escapeHtml(r.skill)}">
              ${r.customer_evaluation}
            </button>
          </td>
          <td class="num-col">
            <button class="count-chip ${r.rejected ? "chip-rejected" : "zero"}"
              data-drill-skill="${encodedSkill}" data-drill-status="Rejected"
              title="View Rejected profiles for ${escapeHtml(r.skill)}">
              ${r.rejected}
            </button>
          </td>
          <td class="num-col">
            <button class="count-chip ${r.onboarding ? "chip-onboarding" : "zero"}"
              data-drill-skill="${encodedSkill}" data-drill-status="Onboarding"
              title="View Onboarding profiles for ${escapeHtml(r.skill)}">
              ${r.onboarding}
            </button>
          </td>
          <td class="progress-col">
            <div class="fulfillment-cell">
              <div class="mini-progress-track">
                <div class="mini-progress-fill" style="width:${pct}%"></div>
              </div>
              <div class="fulfillment-meta">
                <span>${r.requirements > 0 ? `${pct}% filled` : "No target set"}</span>
                <span>${r.requirements > 0 ? `Gap: ${gap}` : `${r.total_profiles} profiles`}</span>
              </div>
            </div>
          </td>
          <td class="actions-col">
            <div class="row-actions">
              <button class="action-icon-btn" data-edit-skill="${encodedSkill}" data-edit-id="${r.id ?? ""}" data-edit-req="${r.requirements}" title="Edit skill requirement" aria-label="Edit skill requirement">
                <svg viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                  <path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"/>
                  <path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"/>
                </svg>
              </button>
              ${
                r.id
                  ? `<button class="action-icon-btn delete" data-delete-req="${r.id}" data-delete-skill="${escapeHtml(r.skill)}" title="Remove skill requirement" aria-label="Delete skill requirement">
                      <svg viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                        <polyline points="3 6 5 6 21 6"/>
                        <path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/>
                        <path d="M10 11v6"/><path d="M14 11v6"/>
                      </svg>
                    </button>`
                  : ""
              }
            </div>
          </td>
        </tr>`;
    })
    .join("");

  const fReq = rows.reduce((a, r) => a + r.requirements, 0);
  const fOnHand = rows.reduce((a, r) => a + r.profiles_on_hand, 0);
  const fEval = rows.reduce((a, r) => a + r.customer_evaluation, 0);
  const fRej = rows.reduce((a, r) => a + r.rejected, 0);
  const fOnb = rows.reduce((a, r) => a + r.onboarding, 0);
  const fPct = fReq > 0 ? Math.round((fOnb / fReq) * 100) : 0;
  const fGap = Math.max(0, fReq - fOnb);

  tfoot.innerHTML = `
    <tr>
      <td>Total (${rows.length} ${rows.length === 1 ? "Skill" : "Skills"})</td>
      <td class="num-col">${fReq}</td>
      <td class="num-col">${fOnHand}</td>
      <td class="num-col">${fEval}</td>
      <td class="num-col">${fRej}</td>
      <td class="num-col">${fOnb}</td>
      <td class="progress-col">${fPct}% filled &bull; Gap: ${fGap}</td>
      <td></td>
    </tr>`;
}

function populateSkillSelects() {
  if (!state.summary) return;
  const skills = state.summary.skills.map((s) => s.skill);
  const filterSelect = document.getElementById("profileSkillFilter");
  const currentVal = state.filters.skill;
  filterSelect.innerHTML =
    `<option value="">All Skills</option>` +
    skills.map((sk) => `<option value="${escapeHtml(sk)}">${escapeHtml(sk)}</option>`).join("");
  filterSelect.value = currentVal;

  const datalist = document.getElementById("skillsDatalist");
  datalist.innerHTML = skills.map((sk) => `<option value="${escapeHtml(sk)}"></option>`).join("");
}

// -------------------- Load & Render Profiles --------------------
async function loadProfiles() {
  try {
    const params = new URLSearchParams();
    if (state.filters.q) params.set("q", state.filters.q);
    if (state.filters.skill) params.set("skill", state.filters.skill);
    if (state.filters.status) params.set("status", state.filters.status);

    const data = await apiFetch(`/api/profiles?${params.toString()}`);
    state.profiles = data.profiles || [];
    state.selectedIds.clear();
    renderProfiles();
    updateBulkBar();
  } catch (err) {
    showToast(err.message, "error");
  }
}

function renderProfiles() {
  const tbody = document.getElementById("profilesTableBody");
  const selectAll = document.getElementById("selectAllProfiles");
  selectAll.checked = false;

  if (!state.profiles.length) {
    tbody.innerHTML = `
      <tr>
        <td colspan="9" class="empty-state">
          <strong>No profiles found</strong>
          Upload an Excel template or click "Add Profile" to add candidates to your tracker.
        </td>
      </tr>`;
    document.getElementById("profilesShowingText").textContent = "Showing 0 profiles";
    return;
  }

  tbody.innerHTML = state.profiles
    .map((p) => {
      const stClass = STATUS_CLASS[p.status] || "st-onhand";
      const optionsHtml = STATUS_OPTIONS.map(
        (st) => `<option value="${st}" ${p.status === st ? "selected" : ""}>${st}</option>`
      ).join("");
      const emailCell = p.email
        ? `<a class="email-link" href="mailto:${escapeHtml(p.email)}">${escapeHtml(p.email)}</a>`
        : `<span style="color:var(--text-muted)">—</span>`;

      return `
        <tr>
          <td class="check-col">
            <input type="checkbox" class="row-check" data-id="${p.id}" ${state.selectedIds.has(p.id) ? "checked" : ""} aria-label="Select ${escapeHtml(p.name)}" />
          </td>
          <td class="candidate-name">${escapeHtml(p.name)}</td>
          <td>${escapeHtml(p.contact_no || "—")}</td>
          <td>${emailCell}</td>
          <td><span class="skill-badge">${escapeHtml(p.skills)}</span></td>
          <td>${escapeHtml(p.exp || "—")}</td>
          <td>${escapeHtml(p.requirement_mapped_to || "—")}</td>
          <td>
            <select class="status-select ${stClass}" data-status-id="${p.id}" aria-label="Status for ${escapeHtml(p.name)}">
              ${optionsHtml}
            </select>
          </td>
          <td class="actions-col">
            <div class="row-actions">
              <button class="action-icon-btn" data-edit-profile="${p.id}" title="Edit profile" aria-label="Edit profile">
                <svg viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                  <path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"/>
                  <path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"/>
                </svg>
              </button>
              <button class="action-icon-btn delete" data-delete-profile="${p.id}" title="Delete profile" aria-label="Delete profile">
                <svg viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                  <polyline points="3 6 5 6 21 6"/>
                  <path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/>
                  <path d="M10 11v6"/><path d="M14 11v6"/>
                </svg>
              </button>
            </div>
          </td>
        </tr>`;
    })
    .join("");

  const n = state.profiles.length;
  document.getElementById("profilesShowingText").textContent = `Showing ${n} ${n === 1 ? "profile" : "profiles"}`;
}

function updateBulkBar() {
  const count = state.selectedIds.size;
  const bar = document.getElementById("bulkActionBar");
  bar.classList.toggle("hidden", count === 0);
  document.getElementById("bulkSelectedCount").textContent = `${count} selected`;
}

// -------------------- Excel Import Workflow --------------------
function resetImportModal() {
  state.importPreview = null;
  document.getElementById("excelFileInput").value = "";
  document.getElementById("selectedFileName").textContent = "Accepts .xlsx or .csv";
  document.getElementById("importErrorBox").classList.add("hidden");
  document.getElementById("importPreviewSection").classList.add("hidden");
  document.getElementById("importWarningsBox").classList.add("hidden");
  document.getElementById("commitImportBtn").disabled = true;
}

function fileToBase64(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      const result = String(reader.result || "");
      const idx = result.indexOf(",");
      resolve(idx >= 0 ? result.slice(idx + 1) : result);
    };
    reader.onerror = () => reject(new Error("Could not read selected file."));
    reader.readAsDataURL(file);
  });
}

async function handleExcelFile(file) {
  if (!file) return;
  document.getElementById("selectedFileName").textContent = `Parsing "${file.name}"...`;
  document.getElementById("importErrorBox").classList.add("hidden");
  document.getElementById("importPreviewSection").classList.add("hidden");
  document.getElementById("commitImportBtn").disabled = true;

  try {
    const content_base64 = await fileToBase64(file);
    const preview = await apiFetch("/api/import/preview", {
      method: "POST",
      body: JSON.stringify({ filename: file.name, content_base64 }),
    });
    state.importPreview = preview;
    document.getElementById("selectedFileName").textContent = `Loaded: ${file.name} (${preview.total_rows} rows)`;
    document.getElementById("previewCountLabel").textContent =
      `${preview.total_rows} ${preview.total_rows === 1 ? "profile" : "profiles"} ready to import`;

    const warnBox = document.getElementById("importWarningsBox");
    if (preview.warnings && preview.warnings.length) {
      warnBox.innerHTML =
        `<strong>Notes (${preview.warnings.length}):</strong> ` +
        preview.warnings.slice(0, 5).map(escapeHtml).join(" &bull; ") +
        (preview.warnings.length > 5 ? ` (+${preview.warnings.length - 5} more)` : "");
      warnBox.classList.remove("hidden");
    } else {
      warnBox.classList.add("hidden");
    }

    const previewBody = document.getElementById("importPreviewBody");
    previewBody.innerHTML = preview.profiles
      .slice(0, 100)
      .map(
        (p) => `
        <tr>
          <td>${escapeHtml(p.name || "—")}</td>
          <td>${escapeHtml(p.contact_no || "—")}</td>
          <td>${escapeHtml(p.email || "—")}</td>
          <td>${escapeHtml(p.skills || "—")}</td>
          <td>${escapeHtml(p.exp || "—")}</td>
          <td>${escapeHtml(p.requirement_mapped_to || "—")}</td>
          <td><span class="skill-badge">${escapeHtml(p.status)}</span></td>
        </tr>`
      )
      .join("");

    document.getElementById("importPreviewSection").classList.remove("hidden");
    document.getElementById("commitImportBtn").disabled = false;
  } catch (err) {
    const errBox = document.getElementById("importErrorBox");
    errBox.textContent = err.message;
    errBox.classList.remove("hidden");
    document.getElementById("selectedFileName").textContent = "Please try another .xlsx or .csv file";
  }
}

// -------------------- Event Wiring --------------------
function bindEvents() {
  // Navigation
  document.querySelectorAll(".nav-item").forEach((btn) => {
    btn.addEventListener("click", () => switchPage(btn.dataset.page));
  });

  // Client name save
  const saveClient = async () => {
    const val = document.getElementById("clientNameInput").value.trim();
    try {
      const res = await apiFetch("/api/settings", {
        method: "PUT",
        body: JSON.stringify({ client_name: val }),
      });
      document.getElementById("homeClientEyebrow").textContent = res.client_name.toUpperCase();
      showToast("Client name updated", "success");
    } catch (err) {
      showToast(err.message, "error");
    }
  };
  document.getElementById("saveClientBtn").addEventListener("click", saveClient);
  document.getElementById("clientNameInput").addEventListener("keydown", (e) => {
    if (e.key === "Enter") saveClient();
  });

  // KPI quick-filter drilldown
  document.querySelectorAll(".kpi-card[data-quick-status]").forEach((card) => {
    card.addEventListener("click", () => {
      switchPage("profiles", { status: card.dataset.quickStatus });
    });
  });

  // Home skill search
  document.getElementById("homeSkillSearch").addEventListener("input", (e) => {
    state.homeSkillQuery = e.target.value;
    renderSummary();
  });

  // Home summary table delegation (inline requirement edit, drilldown chips, edit/delete)
  const summaryBody = document.getElementById("summaryTableBody");
  summaryBody.addEventListener("change", async (e) => {
    const input = e.target.closest(".req-inline-input");
    if (!input) return;
    const skill = input.dataset.skill;
    const reqVal = Math.max(0, parseInt(input.value, 10) || 0);
    input.value = reqVal;
    try {
      const res = await apiFetch("/api/requirements", {
        method: "POST",
        body: JSON.stringify({ skill, requirements: reqVal }),
      });
      state.summary = res.summary;
      renderSummary();
      showToast(`Updated "${skill}" requirements to ${reqVal}`, "success");
    } catch (err) {
      showToast(err.message, "error");
    }
  });

  summaryBody.addEventListener("click", async (e) => {
    const chip = e.target.closest("[data-drill-skill]");
    if (chip) {
      switchPage("profiles", {
        skill: decodeURIComponent(chip.dataset.drillSkill),
        status: chip.dataset.drillStatus,
      });
      return;
    }

    const editBtn = e.target.closest("[data-edit-skill]");
    if (editBtn) {
      document.getElementById("skillModalTitle").textContent = "Edit Skill Requirement";
      document.getElementById("skillEditId").value = editBtn.dataset.editId || "";
      document.getElementById("skillNameInput").value = decodeURIComponent(editBtn.dataset.editSkill);
      document.getElementById("skillReqCountInput").value = editBtn.dataset.editReq || "0";
      openModal("skillModalBackdrop");
      return;
    }

    const delBtn = e.target.closest("[data-delete-req]");
    if (delBtn) {
      const reqId = delBtn.dataset.deleteReq;
      const skillName = delBtn.dataset.deleteSkill;
      if (!confirm(`Remove "${skillName}" from the demand requirements list? (Uploaded profiles will not be deleted.)`)) {
        return;
      }
      try {
        const res = await apiFetch(`/api/requirements/${reqId}`, { method: "DELETE" });
        state.summary = res.summary;
        renderSummary();
        populateSkillSelects();
        showToast(`Removed requirement for "${skillName}"`, "success");
      } catch (err) {
        showToast(err.message, "error");
      }
    }
  });

  // Add Skill Requirement Modal
  document.getElementById("openAddSkillBtn").addEventListener("click", () => {
    document.getElementById("skillModalTitle").textContent = "Add Skill Requirement";
    document.getElementById("skillEditId").value = "";
    document.getElementById("skillNameInput").value = "";
    document.getElementById("skillReqCountInput").value = "1";
    openModal("skillModalBackdrop");
    document.getElementById("skillNameInput").focus();
  });

  document.getElementById("skillForm").addEventListener("submit", async (e) => {
    e.preventDefault();
    const editId = document.getElementById("skillEditId").value;
    const skill = document.getElementById("skillNameInput").value.trim();
    const requirements = Math.max(0, parseInt(document.getElementById("skillReqCountInput").value, 10) || 0);
    try {
      let res;
      if (editId) {
        res = await apiFetch(`/api/requirements/${editId}`, {
          method: "PUT",
          body: JSON.stringify({ skill, requirements }),
        });
      } else {
        res = await apiFetch("/api/requirements", {
          method: "POST",
          body: JSON.stringify({ skill, requirements }),
        });
      }
      state.summary = res.summary;
      renderSummary();
      populateSkillSelects();
      closeModal("skillModalBackdrop");
      showToast(`Saved requirement for "${skill}"`, "success");
    } catch (err) {
      showToast(err.message, "error");
    }
  });

  // Profiles Filter Controls
  let searchTimer = null;
  document.getElementById("profileSearchInput").addEventListener("input", (e) => {
    state.filters.q = e.target.value;
    clearTimeout(searchTimer);
    searchTimer = setTimeout(loadProfiles, 180);
  });

  document.getElementById("profileSkillFilter").addEventListener("change", (e) => {
    state.filters.skill = e.target.value;
    loadProfiles();
  });

  document.getElementById("profileStatusFilter").addEventListener("change", (e) => {
    state.filters.status = e.target.value;
    loadProfiles();
  });

  document.getElementById("clearFiltersBtn").addEventListener("click", () => {
    state.filters = { q: "", skill: "", status: "" };
    document.getElementById("profileSearchInput").value = "";
    document.getElementById("profileSkillFilter").value = "";
    document.getElementById("profileStatusFilter").value = "";
    loadProfiles();
  });

  // Select All Checkbox
  document.getElementById("selectAllProfiles").addEventListener("change", (e) => {
    const checked = e.target.checked;
    state.selectedIds.clear();
    if (checked) {
      state.profiles.forEach((p) => state.selectedIds.add(p.id));
    }
    document.querySelectorAll(".row-check").forEach((cb) => {
      cb.checked = checked;
    });
    updateBulkBar();
  });

  // Profiles Table Delegation (checkbox, inline status change, edit, delete)
  const profBody = document.getElementById("profilesTableBody");
  profBody.addEventListener("change", async (e) => {
    const cb = e.target.closest(".row-check");
    if (cb) {
      const id = Number(cb.dataset.id);
      if (cb.checked) state.selectedIds.add(id);
      else state.selectedIds.delete(id);
      updateBulkBar();
      return;
    }

    const sel = e.target.closest("[data-status-id]");
    if (sel) {
      const id = Number(sel.dataset.statusId);
      const newStatus = sel.value;
      sel.className = `status-select ${STATUS_CLASS[newStatus] || "st-onhand"}`;
      try {
        await apiFetch(`/api/profiles/${id}`, {
          method: "PUT",
          body: JSON.stringify({ status: newStatus }),
        });
        const local = state.profiles.find((p) => p.id === id);
        if (local) local.status = newStatus;
        loadSummary();
        showToast(`Status updated to "${newStatus}"`, "success");
      } catch (err) {
        showToast(err.message, "error");
        loadProfiles();
      }
    }
  });

  profBody.addEventListener("click", async (e) => {
    const editBtn = e.target.closest("[data-edit-profile]");
    if (editBtn) {
      const id = Number(editBtn.dataset.editProfile);
      const prof = state.profiles.find((p) => p.id === id);
      if (!prof) return;
      document.getElementById("profileModalTitle").textContent = "Edit Candidate Profile";
      document.getElementById("profileEditId").value = String(prof.id);
      document.getElementById("profName").value = prof.name || "";
      document.getElementById("profContact").value = prof.contact_no || "";
      document.getElementById("profEmail").value = prof.email || "";
      document.getElementById("profSkills").value = prof.skills || "";
      document.getElementById("profExp").value = prof.exp || "";
      document.getElementById("profReqMapped").value = prof.requirement_mapped_to || "";
      document.getElementById("profStatus").value = prof.status || "Profiles on Hand";
      openModal("profileModalBackdrop");
      return;
    }

    const delBtn = e.target.closest("[data-delete-profile]");
    if (delBtn) {
      const id = Number(delBtn.dataset.deleteProfile);
      const prof = state.profiles.find((p) => p.id === id);
      if (!confirm(`Delete profile for "${prof ? prof.name : "this candidate"}"?`)) return;
      try {
        await apiFetch(`/api/profiles/${id}`, { method: "DELETE" });
        await Promise.all([loadProfiles(), loadSummary()]);
        showToast("Profile deleted", "success");
      } catch (err) {
        showToast(err.message, "error");
      }
    }
  });

  // Bulk Actions
  document.getElementById("applyBulkStatusBtn").addEventListener("click", async () => {
    const status = document.getElementById("bulkStatusSelect").value;
    if (!status) {
      showToast("Choose a status to apply.", "error");
      return;
    }
    const ids = Array.from(state.selectedIds);
    try {
      const res = await apiFetch("/api/profiles/bulk-status", {
        method: "POST",
        body: JSON.stringify({ ids, status }),
      });
      document.getElementById("bulkStatusSelect").value = "";
      await Promise.all([loadProfiles(), loadSummary()]);
      showToast(`Updated ${res.updated} profiles to "${status}"`, "success");
    } catch (err) {
      showToast(err.message, "error");
    }
  });

  document.getElementById("applyBulkDeleteBtn").addEventListener("click", async () => {
    const ids = Array.from(state.selectedIds);
    if (!confirm(`Delete ${ids.length} selected profiles?`)) return;
    try {
      const res = await apiFetch("/api/profiles/bulk-delete", {
        method: "POST",
        body: JSON.stringify({ ids }),
      });
      await Promise.all([loadProfiles(), loadSummary()]);
      showToast(`Deleted ${res.deleted} profiles`, "success");
    } catch (err) {
      showToast(err.message, "error");
    }
  });

  // Add / Edit Profile Modal
  document.getElementById("openAddProfileBtn").addEventListener("click", () => {
    document.getElementById("profileModalTitle").textContent = "Add Candidate Profile";
    document.getElementById("profileEditId").value = "";
    document.getElementById("profileForm").reset();
    document.getElementById("profStatus").value = "Profiles on Hand";
    openModal("profileModalBackdrop");
    document.getElementById("profName").focus();
  });

  document.getElementById("profileForm").addEventListener("submit", async (e) => {
    e.preventDefault();
    const editId = document.getElementById("profileEditId").value;
    const payload = {
      name: document.getElementById("profName").value.trim(),
      contact_no: document.getElementById("profContact").value.trim(),
      email: document.getElementById("profEmail").value.trim(),
      skills: document.getElementById("profSkills").value.trim(),
      exp: document.getElementById("profExp").value.trim(),
      requirement_mapped_to: document.getElementById("profReqMapped").value.trim(),
      status: document.getElementById("profStatus").value,
    };
    try {
      if (editId) {
        await apiFetch(`/api/profiles/${editId}`, {
          method: "PUT",
          body: JSON.stringify(payload),
        });
        showToast("Profile updated", "success");
      } else {
        await apiFetch("/api/profiles", {
          method: "POST",
          body: JSON.stringify(payload),
        });
        showToast("Profile added", "success");
      }
      closeModal("profileModalBackdrop");
      await Promise.all([loadProfiles(), loadSummary()]);
    } catch (err) {
      showToast(err.message, "error");
    }
  });

  // Excel Upload Modal Triggers
  const openImport = () => {
    resetImportModal();
    openModal("importModalBackdrop");
  };
  document.getElementById("openImportModalBtn").addEventListener("click", openImport);
  document.getElementById("sidebarUploadBtn").addEventListener("click", openImport);

  const dropzone = document.getElementById("excelDropzone");
  const fileInput = document.getElementById("excelFileInput");

  document.getElementById("browseFileBtn").addEventListener("click", (e) => {
    e.stopPropagation();
    fileInput.click();
  });
  dropzone.addEventListener("click", () => fileInput.click());
  fileInput.addEventListener("change", () => {
    if (fileInput.files && fileInput.files[0]) {
      handleExcelFile(fileInput.files[0]);
    }
  });

  dropzone.addEventListener("dragover", (e) => {
    e.preventDefault();
    dropzone.classList.add("dragover");
  });
  dropzone.addEventListener("dragleave", () => dropzone.classList.remove("dragover"));
  dropzone.addEventListener("drop", (e) => {
    e.preventDefault();
    dropzone.classList.remove("dragover");
    if (e.dataTransfer.files && e.dataTransfer.files[0]) {
      handleExcelFile(e.dataTransfer.files[0]);
    }
  });

  document.getElementById("commitImportBtn").addEventListener("click", async () => {
    if (!state.importPreview || !state.importPreview.profiles.length) return;
    const mode = document.querySelector('input[name="importMode"]:checked')?.value || "append";
    try {
      const res = await apiFetch("/api/import/commit", {
        method: "POST",
        body: JSON.stringify({
          profiles: state.importPreview.profiles,
          mode,
        }),
      });
      state.summary = res.summary;
      renderSummary();
      populateSkillSelects();
      closeModal("importModalBackdrop");
      switchPage("profiles");
      showToast(`Imported ${res.inserted} profiles (${mode})`, "success");
    } catch (err) {
      showToast(err.message, "error");
    }
  });

  // Sample Data / Clear All
  document.getElementById("resetSampleBtn").addEventListener("click", async () => {
    if (!confirm("Replace current data with sample client demand & profiles?")) return;
    try {
      const res = await apiFetch("/api/reset-sample", { method: "POST" });
      state.summary = res.summary;
      renderSummary();
      populateSkillSelects();
      if (state.page === "profiles") loadProfiles();
      showToast("Sample data loaded", "success");
    } catch (err) {
      showToast(err.message, "error");
    }
  });

  document.getElementById("clearAllBtn").addEventListener("click", async () => {
    if (!confirm("Clear ALL skill requirements and uploaded profiles? This cannot be undone.")) return;
    try {
      const res = await apiFetch("/api/clear-all", { method: "POST" });
      state.summary = res.summary;
      renderSummary();
      populateSkillSelects();
      if (state.page === "profiles") loadProfiles();
      showToast("All data cleared", "success");
    } catch (err) {
      showToast(err.message, "error");
    }
  });

  // Modal close handlers
  document.querySelectorAll("[data-close-modal]").forEach((btn) => {
    btn.addEventListener("click", () => closeModal(btn.dataset.closeModal));
  });
  document.querySelectorAll(".modal-backdrop").forEach((backdrop) => {
    backdrop.addEventListener("click", (e) => {
      if (e.target === backdrop) backdrop.classList.add("hidden");
    });
  });
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape") {
      document.querySelectorAll(".modal-backdrop").forEach((m) => m.classList.add("hidden"));
    }
  });
}

// -------------------- Bootstrap --------------------
document.addEventListener("DOMContentLoaded", () => {
  bindEvents();
  loadSummary();
});
