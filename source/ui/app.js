/* ==========================================================================
   HomeQueue — Frontend Controller
   XSS-safe rendering, Wix CSV importer,
   Pyramid Tenant Reconciliation, and Scanned PDF / Wix Document viewer.
   ========================================================================== */

const state = {
  statuses: [],
  bedrooms: [],
  areas: [],
  properties: [],
  sync: {},
  applicants: [],
  summary: {},
  today: "",
  activeView: "register",
  statusTab: "active",
  search: "",
  filterBedroom: "",
  filterHousehold: "",
  filterArea: "",
  filterGender: "",
  filterCheck: "",
  filterNotes: "",
  filterNeed: "",
  filterSource: "",
  filterFrom: "",
  filterTo: "",
  sort: "oldest",
  renderLimit: 200,
  actLimit: 300,
  selectedAppId: null,
  themePref: "system",
};

const $ = (sel) => document.querySelector(sel);
const $$ = (sel) => Array.from(document.querySelectorAll(sel));

function esc(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function showToast(msg, isError = false) {
  const el = $("#toast");
  el.textContent = msg;
  el.style.background = isError ? "#ff453a" : "#0071e3";
  el.classList.remove("hidden");
  clearTimeout(showToast._timer);
  showToast._timer = setTimeout(() => el.classList.add("hidden"), 3400);
}

/* ---------- Import report popup ---------- */
function reportPill(st) {
  return st ? `<span class="sla-pill ${statusPillClass(st)}">${esc(st)}</span>` : "";
}

function reportSection(title, note, rows, cols) {
  const head = cols.map((c) => `<th>${esc(c.label)}</th>`).join("");
  const body = rows.map((r) => {
    const cells = cols.map((c) => `<td>${c.html ? c.html(r) : esc(r[c.key] || "")}</td>`).join("");
    return r.app_id
      ? `<tr class="clickable" data-app="${esc(r.app_id)}">${cells}</tr>`
      : `<tr>${cells}</tr>`;
  }).join("");
  return `<section class="report-section">
      <h3>${esc(title)} (${rows.length})</h3>
      ${note ? `<div class="sec-note">${esc(note)}</div>` : ""}
      ${rows.length
        ? `<table class="report-table"><thead><tr>${head}</tr></thead><tbody>${body}</tbody></table>`
        : `<div class="none">None.</div>`}
    </section>`;
}

function reportStat(num, label, tone = "") {
  return `<div class="report-stat ${tone}"><div class="num">${esc(String(num))}</div><div class="lbl">${esc(label)}</div></div>`;
}

function showImportReport(kind, res) {
  const st = res.stats || {};
  const when = new Date().toLocaleString("en-GB", { dateStyle: "short", timeStyle: "short" });
  let title = "", stats = "", body = "";
  const idCol = { label: "App ID", key: "app_id" };
  const nameCol = { label: "Name", key: "name" };

  if (kind === "wix") {
    title = "Wix applications imported";
    stats = reportStat(st.added || 0, "New applicants added", st.added ? "good" : "")
      + reportStat(st.updated || 0, "Repeat submissions", st.updated ? "info" : "")
      + reportStat(st.rows_in_file || 0, "Rows in the file")
      + reportStat(st.total || 0, "Applicants in the app now");
    body = reportSection("New applicants", "Added to the waiting list as Active - Under Assessment.", st.new || [], [
      idCol, nameCol,
      { label: "Submitted", key: "submitted" },
      { label: "Bedroom need", key: "bedroom_need" },
      { label: "Preferred area", key: "preferred_area" },
      { label: "Phone", key: "phone" },
    ]) + reportSection("Repeat submissions", "Already on the list. Latest submission date updated and blank fields filled in. Status and staff edits unchanged.", st.repeats || [], [
      idCol, nameCol,
      { label: "Submitted", key: "submitted" },
      { label: "Status", html: (r) => reportPill(r.status) },
      { label: "Fields filled in", html: (r) => esc(r.filled || "None") },
    ]);
  } else if (kind === "tenants") {
    const moved = st.moved || [];
    title = "Pyramid tenant sync";
    stats = reportStat(st.newly_matched || 0, "Applicants found as HomeQueue tenants", st.newly_matched ? "good" : "")
      + reportStat(moved.length, "Tenants now at a different property", moved.length ? "warn" : "")
      + reportStat((st.new_tenancies || []).length, "New tenancies since last import", (st.new_tenancies || []).length ? "info" : "")
      + reportStat((st.ended_tenancies || []).length, "Tenancies ended since last import", (st.ended_tenancies || []).length ? "warn" : "")
      + reportStat(st.tenants_in_file || 0, "Tenancies in the file");
    const tenancyCols = [
      { label: "Prop key", html: (r) => `<b>${esc(r.prop_key)}</b>` },
      { label: "Address", key: "address" },
      { label: "Tenant", key: "tenant" },
      { label: "Moved in", key: "moved_in" },
      { label: "Waiting list", html: (r) => r.app_id ? esc(r.app_id) : `<span style="color:var(--text-tertiary)">Not on waiting list</span>` },
    ];
    const cmp = st.compared_with ? `Compared with the previous tenant import (${st.compared_with}).` : "No earlier tenant import to compare with.";
    body = reportSection("Status changed", "Matched to a tenancy in Pyramid. Their status was changed and a line added to their History & Contact Log.", st.housed || [], [
      idCol, nameCol,
      { label: "Status change", html: (r) => `${reportPill(r.old_status)}<span class="arrow">→</span>${reportPill(r.new_status)}` },
      { label: "Property", html: (r) => `<b>${esc(r.prop_key)}</b> ${esc(r.address || "")}` },
      { label: "Moved in", key: "moved_in" },
      { label: "Matched on", key: "match" },
    ]) + reportSection("Now at a different property", "Already linked to a tenancy; Pyramid now shows a different property. Status unchanged.", moved, [
      idCol, nameCol,
      { label: "Status", html: (r) => reportPill(r.status) },
      { label: "Was", key: "old_prop" },
      { label: "Now", key: "new_prop" },
      { label: "Moved in", key: "moved_in" },
    ]) + reportSection("New tenancies", `Everyone who moved in, whether or not they were on the waiting list. ${cmp}`, st.new_tenancies || [], tenancyCols)
      + reportSection("Tenancies ended", `Current at the previous import, not current now. ${cmp}`, st.ended_tenancies || [], tenancyCols);
  } else if (kind === "properties") {
    title = "Pyramid properties imported";
    const voidDiff = (st.void || 0) - (st.old_void || 0);
    stats = reportStat(st.void || 0, `Void now (${voidDiff >= 0 ? "+" : ""}${voidDiff} since last import)`, "warn")
      + reportStat((st.now_void || []).length, "Newly void", "warn")
      + reportStat((st.now_let || []).length, "Newly let", "good")
      + reportStat(st.total || 0, "Properties in total");
    const propCols = [
      { label: "Prop key", key: "prop_key" },
      { label: "Address", key: "address" },
      { label: "Postcode", key: "postcode" },
      { label: "Scheme", key: "scheme" },
    ];
    body = reportSection("Newly void", "Let at the last import, empty now.", st.now_void || [],
        [...propCols, { label: "Previous tenant", key: "old_tenant" }])
      + reportSection("Newly let", "Void at the last import, let now.", st.now_let || [],
        [...propCols, { label: "Tenant", key: "tenant" }])
      + reportSection("Different tenant", "Let at both imports, to a different tenant.", st.new_tenant || [],
        [...propCols, { label: "Was", key: "old_tenant" }, { label: "Now", key: "tenant" }])
      + reportSection("New properties", "", st.added || [],
        [...propCols, { label: "Status", key: "status" }, { label: "Tenant", key: "tenant" }])
      + reportSection("No longer in Pyramid", "", st.removed || [],
        [...propCols, { label: "Was", key: "status" }]);
  }

  $("#report-title").textContent = title;
  const by = st.imported_by ? ` by ${st.imported_by}` : "";
  $("#report-sub").innerHTML = `File: <b>${esc(st.source_file || res.file || "")}</b>`
    + (st.saved_as ? ` · copy kept as data\\imports\\${esc(st.saved_as)}` : "")
    + ` · ${esc(when)}${esc(by)}`;
  $("#report-backdrop").dataset.report = st.report_path || "";
  $("#btn-report-excel").disabled = !st.report_path;
  $("#report-stats").innerHTML = stats;
  $("#report-body").innerHTML = body;
  $("#report-body").scrollTop = 0;
  $(".report-hint").style.display = kind === "properties" ? "none" : "";
  $("#report-backdrop").classList.remove("hidden");
}

function closeImportReport() {
  $("#report-backdrop").classList.add("hidden");
}

/* ---------- Clean up old applicants (6-year retention) ---------- */
const cleanup = { data: null, tab: "delete", selected: { delete: new Set(), archive: new Set(), archived: new Set() } };

function cleanupLoad(data) {
  cleanup.data = data;
  cleanup.selected.delete = new Set((data.delete || []).map((r) => r.app_id));
  cleanup.selected.archive = new Set((data.archive || []).map((r) => r.app_id));
  cleanup.selected.archived = new Set();
  $("#cleanup-sub").textContent =
    `Applicants whose latest application is before ${data.cutoff} (over ${data.years} years). `
    + `Current and former HomeQueue tenants are kept (${data.kept_tenants || 0} left on the list).`;
  $("#ct-delete").textContent = `(${(data.delete || []).length})`;
  $("#ct-archive").textContent = `(${(data.archive || []).length})`;
  $("#ct-archived").textContent = `(${(data.archived || []).length})`;
  cleanupRender();
}

function cleanupRender() {
  const d = cleanup.data || {};
  const tab = cleanup.tab;
  const rows = d[tab] || [];
  const sel = cleanup.selected[tab];
  document.querySelectorAll(".cleanup-tab").forEach((b) => b.classList.toggle("active", b.dataset.tab === tab));
  const notes = {
    delete: "Deleted permanently from the waiting list. Untick anyone who should stay.",
    archive: "Old paper records with no application date. Moved to the archive (off the list, can be restored).",
    archived: "Archived records. Tick and press Restore to put them back on the waiting list.",
  };
  $("#cleanup-note").textContent = notes[tab];
  const cols = tab === "archived"
    ? [["App ID", "app_id"], ["Name", "name"], ["Status", "status"], ["Source", "source"], ["Archived", "archived_at"], ["By", "archived_by"]]
    : [["App ID", "app_id"], ["Name", "name"], ["Status", "status"], ["First applied", "first_applied"], ["Last applied", "last_applied"], ["Source", "source"]];
  const allOn = rows.length && rows.every((r) => sel.has(r.app_id));
  $("#cleanup-body").innerHTML = rows.length
    ? `<table class="report-table"><thead><tr>
        <th class="chk"><input type="checkbox" id="cleanup-all" ${allOn ? "checked" : ""} title="Select all"></th>
        ${cols.map((c) => `<th>${esc(c[0])}</th>`).join("")}</tr></thead><tbody>
        ${rows.map((r) => `<tr>
          <td class="chk"><input type="checkbox" data-id="${esc(r.app_id)}" ${sel.has(r.app_id) ? "checked" : ""}></td>
          ${cols.map((c) => `<td>${c[1] === "status" ? reportPill(r.status) : esc(r[c[1]] || "")}</td>`).join("")}
        </tr>`).join("")}</tbody></table>`
    : `<div class="none">Nobody.</div>`;
  cleanupFooter();
}

function cleanupFooter() {
  const btn = $("#btn-cleanup-run");
  btn.classList.remove("confirming");
  clearTimeout(cleanupFooter._t);
  if (cleanup.tab === "archived") {
    const n = cleanup.selected.archived.size;
    $("#cleanup-count").textContent = `${n} selected to restore`;
    btn.textContent = "Restore selected";
    btn.disabled = n === 0;
    btn.dataset.mode = "restore";
  } else {
    const nd = cleanup.selected.delete.size, na = cleanup.selected.archive.size;
    $("#cleanup-count").textContent = `${nd} to delete permanently · ${na} to archive`;
    btn.textContent = "Delete & archive selected";
    btn.disabled = nd + na === 0;
    btn.dataset.mode = "cleanup";
  }
  btn.dataset.armed = "";
}

async function openCleanup() {
  const res = await window.pywebview.api.find_old_applicants();
  if (!res.ok) return showToast(res.error || "Could not check old applicants", true);
  cleanup.tab = "delete";
  cleanupLoad(res);
  $("#cleanup-backdrop").classList.remove("hidden");
}

function closeCleanup() {
  $("#cleanup-backdrop").classList.add("hidden");
}

function bindCleanup() {
  $("#btn-cleanup").addEventListener("click", openCleanup);
  $("#btn-close-cleanup").addEventListener("click", closeCleanup);
  $("#btn-cleanup-cancel").addEventListener("click", closeCleanup);
  document.querySelectorAll(".cleanup-tab").forEach((b) =>
    b.addEventListener("click", () => { cleanup.tab = b.dataset.tab; cleanupRender(); }));
  $("#cleanup-body").addEventListener("change", (e) => {
    const sel = cleanup.selected[cleanup.tab];
    if (e.target.id === "cleanup-all") {
      (cleanup.data[cleanup.tab] || []).forEach((r) => (e.target.checked ? sel.add(r.app_id) : sel.delete(r.app_id)));
      return cleanupRender();
    }
    const id = e.target.dataset.id;
    if (!id) return;
    e.target.checked ? sel.add(id) : sel.delete(id);
    const all = $("#cleanup-all");
    if (all) all.checked = (cleanup.data[cleanup.tab] || []).every((r) => sel.has(r.app_id));
    cleanupFooter();
  });
  $("#btn-cleanup-run").addEventListener("click", async () => {
    const btn = $("#btn-cleanup-run");
    const restore = btn.dataset.mode === "restore";
    if (!btn.dataset.armed) {
      // Two clicks needed: the first asks for confirmation (no browser pop-ups in this app)
      const nd = cleanup.selected.delete.size, na = cleanup.selected.archive.size;
      btn.textContent = restore
        ? `Click again to restore ${cleanup.selected.archived.size}`
        : `Click again: delete ${nd} permanently${na ? `, archive ${na}` : ""}`;
      btn.dataset.armed = "1";
      btn.classList.add("confirming");
      cleanupFooter._t = setTimeout(cleanupFooter, 8000);
      return;
    }
    btn.disabled = true;
    const res = restore
      ? await window.pywebview.api.restore_archived([...cleanup.selected.archived])
      : await window.pywebview.api.cleanup_old_applicants([...cleanup.selected.delete], [...cleanup.selected.archive]);
    if (!res.ok) { cleanupFooter(); return showToast(res.error || "Clean-up failed", true); }
    state.applicants = res.applicants;
    state.summary = res.summary;
    renderAll();
    cleanupLoad(res.old);
    const s = res.stats || {};
    showToast(restore
      ? `Restored ${s.restored} from the archive`
      : `Deleted ${s.deleted}, archived ${s.archived}${s.master_updated === false ? " (close the master Excel and export again)" : ""}`);
  });
}

/* ---------- Text size (saved per Windows user) ---------- */
const TEXT_SIZES = [1, 1.1, 1.15, 1.25, 1.35, 1.5];
const TEXT_SIZE_DEFAULT = 1.15;
let textSize = TEXT_SIZE_DEFAULT;

function applyTextSize(z, persist = false) {
  z = Number(z);
  if (!TEXT_SIZES.includes(z)) z = TEXT_SIZE_DEFAULT;
  textSize = z;
  document.documentElement.style.setProperty("--ui-zoom", String(z));
  const val = $("#text-size-val");
  if (val) val.textContent = `${Math.round((z / TEXT_SIZE_DEFAULT) * 100)}%`;
  const i = TEXT_SIZES.indexOf(z);
  if ($("#btn-text-smaller")) $("#btn-text-smaller").disabled = i <= 0;
  if ($("#btn-text-bigger")) $("#btn-text-bigger").disabled = i >= TEXT_SIZES.length - 1;
  if (persist && window.pywebview?.api?.save_text_size) window.pywebview.api.save_text_size(z);
}

function stepTextSize(dir) {
  const i = TEXT_SIZES.indexOf(textSize);
  const next = dir === 0 ? TEXT_SIZE_DEFAULT : TEXT_SIZES[Math.min(TEXT_SIZES.length - 1, Math.max(0, i + dir))];
  if (next !== textSize) applyTextSize(next, true);
}

/* ---------- Theme ---------- */
const systemDarkQuery = window.matchMedia("(prefers-color-scheme: dark)");

function applyTheme(pref, persist = false) {
  state.themePref = pref || "system";
  const effective =
    state.themePref === "light" || state.themePref === "dark"
      ? state.themePref
      : systemDarkQuery.matches
      ? "dark"
      : "light";
  document.documentElement.setAttribute("data-theme", effective);

  const logo = $("#brand-logo");
  if (logo) logo.src = "logo.png"; // sidebar is dark in both themes

  $$(".theme-btn[data-theme-pref]").forEach((b) =>
    b.classList.toggle("active", b.dataset.themePref === state.themePref)
  );

  if (persist && window.pywebview?.api?.save_settings) {
    window.pywebview.api.save_settings({ theme: state.themePref });
  }
}

systemDarkQuery.addEventListener("change", () => {
  if (state.themePref === "system") applyTheme("system", false);
});

function fillSelect(el, items, placeholder = null) {
  if (!el) return;
  const html = [];
  if (placeholder !== null) html.push(`<option value="">${esc(placeholder)}</option>`);
  for (const item of items) html.push(`<option value="${esc(item)}">${esc(item)}</option>`);
  el.innerHTML = html.join("");
}

function statusPillClass(st) {
  if (st === "Already Housed") return "st-housed";
  if (st === "Current Tenant - Transfer / Move-On" || st === "Former Tenant (Re-Applying)") return "st-transfer";
  if (st === "Shortlisted / Viewing" || st === "Offered Accommodation") return "st-viewing";
  if (st === "Active - Approved on Waiting List") return "st-approved";
  if (st === "Active - Under Assessment") return "st-active";
  return "st-closed";
}

function areasInUse() {
  // Areas that actually appear in the data, most common first (falls back to the configured list)
  const counts = {};
  for (const a of state.applicants) {
    const v = (a.preferred_area || "").trim();
    if (v) counts[v] = (counts[v] || 0) + 1;
  }
  const used = Object.keys(counts).sort((x, y) => counts[y] - counts[x]);
  return used.length ? used : state.areas;
}

function populateControls() {
  const areas = areasInUse();
  const areaSel = $("#filter-area");
  fillSelect(areaSel, areas, "Any area");
  areaSel.insertAdjacentHTML("beforeend", `<option value="__none">Not stated</option>`);

  const dlKeys = $("#datalist-prop-keys");
  if (dlKeys) {
    dlKeys.innerHTML = state.properties
      .map((p) => `<option value="${esc(p.prop_key)}">${esc(p.address)} (${esc(p.postcode)})</option>`)
      .join("");
  }
}

/* ---------- Filtering ---------- */
function getFilteredApplicants() {
  const q = state.search.trim().toLowerCase();
  const list = state.applicants.filter((a) => {
    const st = a.status;
    if (state.statusTab === "active" && !a.is_active) return false;
    if (state.statusTab === "approved" && st !== "Active - Approved on Waiting List") return false;
    if (state.statusTab === "viewing" && !["Shortlisted / Viewing", "Offered Accommodation"].includes(st)) return false;
    if (state.statusTab === "housed" && st !== "Already Housed") return false;
    if (state.statusTab === "transfers" && !["Current Tenant - Transfer / Move-On", "Former Tenant (Re-Applying)"].includes(st)) return false;
    if (state.statusTab === "closed" && !["Housed Elsewhere / No Longer Looking", "Rejected / Closed"].includes(st)) return false;

    if (state.filterBedroom && !(a.bedroom_need || "Unspecified").includes(state.filterBedroom)) return false;
    if (state.filterHousehold) {
      const n = parseInt(a.household_size, 10) || 0;
      if (state.filterHousehold === "__none" ? n : state.filterHousehold === "5+" ? n < 5 : n !== Number(state.filterHousehold)) return false;
    }
    if (state.filterArea === "__none") {
      if ((a.preferred_area || "").trim()) return false;
    } else if (state.filterArea && (a.preferred_area || "").toLowerCase() !== state.filterArea.toLowerCase()) return false;
    if (state.filterGender === "__none") {
      if (a.gender) return false;
    } else if (state.filterGender && a.gender !== state.filterGender) return false;
    if (state.filterSource && !(a.source || "").includes(state.filterSource)) return false;
    if (state.filterCheck === "dup" && !a.possible_duplicate) return false;
    if (state.filterCheck === "pinned" && !a.is_pinned) return false;
    if (state.filterNotes) {
      const last = (a.last_note_ts || "").slice(0, 10);
      if (state.filterNotes === "has" && !last) return false;
      if (state.filterNotes === "none" && last) return false;
      if (/^\d+$/.test(state.filterNotes) && (!last || last < daysAgoIso(Number(state.filterNotes)))) return false;
    }
    if (state.filterNeed) {
      const hl = isHomeless(a);
      const md = hasMedical(a);
      if (state.filterNeed === "homeless" && !hl) return false;
      if (state.filterNeed === "medical" && !md) return false;
      if (state.filterNeed === "either" && !hl && !md) return false;
      if (state.filterNeed === "council" && !/^yes/i.test(a.council_register || "") && !a.council_ref) return false;
    }
    const applied = (a.first_applied_date || "").slice(0, 10);
    if (state.filterFrom && (!applied || applied < state.filterFrom)) return false;
    if (state.filterTo && (!applied || applied > state.filterTo)) return false;

    if (q) {
      const hay = [
        a.app_id,
        a.previous_app_id,
        a.full_name,
        a.gender,
        a.phone,
        a.email,
        a.ni_number,
        a.present_address,
        a.postcode,
        a.bedroom_need,
        a.preferred_area,
        a.hq_prop_key,
        a.hq_property_address,
        a.staff_notes,
        a.officer_notes,
        a.offer_1,
        a.combine_sheet_decision,
      ]
        .join(" ")
        .toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });
  return sortApplicants(list);
}

function daysAgoIso(n) {
  const d = new Date();
  d.setDate(d.getDate() - n);
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
}

function byApplied(a, b, dir) {
  const da = a.first_applied_date || "", db = b.first_applied_date || "";
  if (!da !== !db) return da ? -1 : 1;
  return dir * da.localeCompare(db) || dir * a.app_id.localeCompare(b.app_id);
}

function sortApplicants(list) {
  const cmp = {
    // By application date; records with no date go to the end either way
    newest: (a, b) => byApplied(a, b, -1),
    oldest: (a, b) => byApplied(a, b, 1),
    name: (a, b) => (a.full_name || "").localeCompare(b.full_name || ""),
    // Newest staff note first; people with no notes go to the end (longest waiting first)
    note: (a, b) => (b.last_note_ts || "").localeCompare(a.last_note_ts || "") || byApplied(a, b, 1),
  }[state.sort];
  const sorted = cmp ? list.slice().sort(cmp) : list.slice();
  // Pinned applicants always stay at the top (most recently pinned first)
  return sorted.sort((a, b) => (b.is_pinned ? 1 : 0) - (a.is_pinned ? 1 : 0) || (a.is_pinned ? (b.pinned_at || "").localeCompare(a.pinned_at || "") : 0));
}

function isHomeless(a) {
  const s = (a.homeless_status || "").trim().toLowerCase();
  return !!s && !["no", "none", "n/a"].includes(s);
}

function hasMedical(a) {
  const s = (a.medical_disability || "").trim().toLowerCase();
  return !!s && !["no", "none", "n/a", "prefer not to say"].includes(s);
}

function homelessLabel(a) {
  const s = (a.homeless_status || "").toLowerCase();
  if (!isHomeless(a)) return "";
  if (s.includes("currently homeless")) return "Homeless now";
  if (s.includes("28 days")) return "Homeless ≤28 days";
  if (s.includes("court order")) return "Court order";
  if (s.includes("letter from your landlord")) return "Landlord notice";
  if (s.includes("squatting")) return "Squatting";
  return "Homeless / at risk";
}

function activeFilterCount() {
  return ["filterGender", "filterBedroom", "filterHousehold", "filterArea", "filterNeed", "filterCheck", "filterNotes", "filterSource", "filterFrom", "filterTo"]
    .filter((k) => state[k]).length;
}

/* ---------- Rendering ---------- */
function renderSummaryAndKPIs() {
  const s = state.summary || {};
  $("#nav-badge-active").textContent = s.active_waiting ?? 0;
  $("#nav-badge-housed").textContent = (s.housed_hq ?? 0) + (s.transfer_count ?? 0);
  $("#sidebar-total-sub").textContent = `${s.total_unique ?? 0} applicants • ${s.duplicates_merged ?? 0} duplicates merged`;
  renderSyncStatus();

  $("#tab-cnt-active").textContent = s.active_waiting ?? 0;
  $("#tab-cnt-approved").textContent = s.approved_waiting ?? 0;
  $("#tab-cnt-viewing").textContent = s.shortlisted_viewing ?? 0;
  $("#tab-cnt-housed").textContent = s.housed_hq ?? 0;
  $("#tab-cnt-transfers").textContent = (s.transfer_count ?? 0) + (s.former_count ?? 0);
  $("#tab-cnt-closed").textContent = s.closed_elsewhere ?? 0;
  $("#tab-cnt-all").textContent = s.total_unique ?? 0;

  const kpiHtml = `
    <div class="kpi-card">
      <div class="kpi-label">Active Waiting List</div>
      <div class="kpi-value" style="color:var(--blue)">${s.active_waiting ?? 0}</div>
      <div class="kpi-sub">${s.approved_waiting ?? 0} approved • ${s.under_assessment ?? 0} assessing</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-label">Already Housed</div>
      <div class="kpi-value" style="color:var(--green)">${s.housed_hq ?? 0}</div>
      <div class="kpi-sub">Matched to Pyramid / Move-in</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-label">Current Transfers</div>
      <div class="kpi-value" style="color:var(--accent-text)">${s.transfer_count ?? 0}</div>
      <div class="kpi-sub">${s.former_count ?? 0} former tenants re-applying</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-label">Viewing / Offered</div>
      <div class="kpi-value" style="color:var(--amber)">${s.shortlisted_viewing ?? 0}</div>
      <div class="kpi-sub">Active viewings in progress</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-label">Housed Elsewhere / Closed</div>
      <div class="kpi-value">${s.closed_elsewhere ?? 0}</div>
      <div class="kpi-sub">No longer seeking housing</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-label">Total Unique Combined</div>
      <div class="kpi-value">${s.total_unique ?? 0}</div>
      <div class="kpi-sub">${s.duplicates_merged ?? 0} duplicates merged</div>
    </div>
  `;
  if ($("#kpi-strip")) $("#kpi-strip").innerHTML = kpiHtml;
  if ($("#analytics-kpis")) $("#analytics-kpis").innerHTML = kpiHtml;
}

function renderRegisterTable() {
  const rows = getFilteredApplicants();
  const tbody = $("#applicants-tbody");
  const empty = $("#empty-state");
  const more = $("#show-more-wrap");

  const nFilters = activeFilterCount();
  $("#result-count").textContent =
    `${rows.length} applicant${rows.length === 1 ? "" : "s"}` +
    (nFilters ? ` • ${nFilters} filter${nFilters === 1 ? "" : "s"} applied` : "") +
    (rows.length > state.renderLimit ? ` • showing first ${state.renderLimit}` : "");
  $$("#filter-bar .select-pill").forEach((el) => el.classList.toggle("is-set", !!el.value && el.id !== "filter-sort"));

  if (!rows.length) {
    tbody.innerHTML = "";
    empty.classList.remove("hidden");
    more.classList.add("hidden");
    return;
  }
  empty.classList.add("hidden");
  more.classList.toggle("hidden", rows.length <= state.renderLimit);

  tbody.innerHTML = rows
    .slice(0, state.renderLimit)
    .map((a) => {
      const subBadge =
        Number(a.submission_count) > 1
          ? `<span class="prop-key-pill" style="margin-left:5px" title="Applied ${esc(a.submission_count)} times: ${esc(submissionList(a).map((x) => x.date || "date not recorded").join(", "))}">×${esc(a.submission_count)}</span>`
          : "";
      const propLine = a.hq_prop_key
        ? `<div style="margin-top:4px"><span class="prop-key-pill">${esc(a.hq_prop_key)}</span> <span style="font-size:12px;color:var(--text-secondary)">${esc(a.hq_moved_in_uk)}</span></div>`
        : "";
      const needs = [homelessLabel(a), hasMedical(a) ? "Medical" : ""].filter(Boolean).join(" • ");

      return `
        <tr data-id="${esc(a.app_id)}" class="${a.is_pinned ? "is-pinned" : ""}">
          <td class="pin-cell"><button type="button" class="pin-btn ${a.is_pinned ? "on" : ""}" data-pin="${esc(a.app_id)}" title="${a.is_pinned ? `Pinned by ${esc(a.pinned_by || "staff")} on ${esc(fmtTs(a.pinned_at))}. Click to unpin.` : "Pin to the top of the list"}">📌</button></td>
          <td><div class="row-id">${esc(a.app_id)}</div></td>
          <td>
            <div style="font-weight:600">${esc(a.full_name)}${subBadge}${a.possible_duplicate ? ` <span class="dup-pill" title="Possible duplicate of ${esc(a.possible_duplicate)}">Possible duplicate</span>` : ""}</div>
            <div style="font-size:12px;color:var(--text-secondary)">${esc(a.phone || "No phone")}</div>
          </td>
          <td><span class="gender-tag ${a.gender ? "" : "none"}">${esc(a.gender || "—")}</span></td>
          <td style="font-weight:600" title="${esc(a.household_details || "")}">${a.household_size ? esc(a.household_size) : `<span style="color:var(--text-tertiary);font-weight:400">—</span>`}</td>
          <td>
            <div style="font-weight:600;font-size:12.5px">${esc(a.bedroom_need || "Unspecified")}</div>
            <div style="font-size:12px;color:var(--text-secondary)">${esc(a.preferred_area || "Any area")}</div>
          </td>
          <td>
            <span style="font-size:12px;color:${needs ? "var(--text-primary)" : "var(--text-tertiary)"}">${esc(needs || "—")}</span>
          </td>
          <td>
            <span class="sla-pill ${statusPillClass(a.status)}">${esc(a.status)}</span>
            ${propLine}
          </td>
          <td style="font-size:12px;color:var(--text-secondary)">${esc(a.first_applied_uk || "—")}${a.last_note_ts ? `<div class="note-date" title="Latest note (${a.note_count} in total)">Note ${esc(fmtTs(a.last_note_ts).slice(0, 10))}</div>` : ""}</td>
        </tr>
      `;
    })
    .join("");
}

function renderHousedView() {
  const matched = state.applicants.filter((a) =>
    [
      "Already Housed",
      "Current Tenant - Transfer / Move-On",
      "Former Tenant (Re-Applying)",
    ].includes(a.status)
  );
  const tbody = $("#housed-tbody");
  tbody.innerHTML = matched
    .map(
      (a) => `
      <tr data-id="${esc(a.app_id)}">
        <td class="row-id">${esc(a.app_id)}</td>
        <td>
          <div style="font-weight:600">${esc(a.full_name)}</div>
          <div style="font-size:12px;color:var(--text-secondary)">${esc(a.ni_number || a.phone || "")}</div>
        </td>
        <td><span class="sla-pill ${statusPillClass(a.status)}">${esc(a.status)}</span></td>
        <td><span class="prop-key-pill">${esc(a.hq_prop_key || "Staff Note")}</span></td>
        <td style="font-weight:500">${esc(a.hq_property_address || "—")}</td>
        <td style="font-size:12px;color:var(--text-secondary)">${esc(a.first_applied_uk || "—")}</td>
        <td style="font-size:12px;font-weight:600">${esc(a.hq_moved_in_uk || "—")}</td>
        <td style="font-size:12px;color:var(--text-secondary)">
          <strong>${esc(a.tenant_match_type || "")}</strong>
          ${a.staff_notes || a.officer_notes || a.offer_1 ? " — " + esc([a.offer_1, a.staff_notes, a.officer_notes].filter(Boolean).join(" | ").slice(0, 90)) : ""}
        </td>
      </tr>
    `
    )
    .join("");
}

function renderSyncStatus() {
  const items = [
    ["wix", "Wix applications"],
    ["tenants", "Pyramid tenants"],
  ];
  const now = new Date();
  $("#sync-list").innerHTML = items
    .map(([key, label]) => {
      const e = (state.sync || {})[key];
      if (!e || !e.at) {
        return `<div class="sync-row"><div class="sync-name">${esc(label)}<span class="sync-when never">Never</span></div></div>`;
      }
      const d = new Date(e.at.replace(" ", "T"));
      const days = Math.floor((now - d) / 86400000);
      const when =
        days <= 0 ? "Today" : days === 1 ? "Yesterday" : `${d.toLocaleDateString("en-GB", { day: "2-digit", month: "short" })}`;
      const time = d.toLocaleTimeString("en-GB", { hour: "2-digit", minute: "2-digit" });
      return `<div class="sync-row" title="${esc(e.file || "")} — ${esc(e.at)}">
        <div class="sync-name">${esc(label)}<span class="sync-when ${days > 7 ? "stale" : ""}">${esc(when)} ${esc(time)}</span></div>
        <div class="sync-detail">${esc(e.summary || "")}</div>
      </div>`;
    })
    .join("");
}

function renderBarChart(selector, dictData) {
  const el = $(selector);
  if (!el) return;
  const entries = Object.entries(dictData || {});
  const maxVal = Math.max(...entries.map(([, v]) => v), 1);
  el.innerHTML = entries
    .map(([label, val]) => {
      const pct = Math.round((val / maxVal) * 100);
      return `
        <div class="bar-row">
          <div class="bar-meta"><span>${esc(label)}</span><strong>${val}</strong></div>
          <div class="bar-track"><div class="bar-fill" style="width:${pct}%"></div></div>
        </div>
      `;
    })
    .join("");
}

function renderAnalyticsView() {
  const s = state.summary || {};
  renderBarChart("#chart-bedroom", s.by_bedroom_active || {});
  renderBarChart("#chart-area", s.by_area_active || {});
  renderBarChart("#chart-gender", s.by_gender_active || {});
  renderBarChart("#chart-status", s.by_status || {});
  renderBarChart("#chart-source", s.by_source || {});
}

/* ---------- Activity log (all applicants) ---------- */
const ACT_TYPES = { status: "Status change", edit: "Details edited", note: "Note", added: "Added", other: "Other" };

function actType(e) {
  if (e.type === "note") return "note";
  const t = e.note || "";
  if (t.includes("Status changed:")) return "status";
  if (/^A note from .* was deleted/.test(t)) return "note";
  if (/^Applicant .* added|^Imported from Wix/.test(t)) return "added";
  if (t.includes("Updated:") || t.includes("Assigned Property")) return "edit";
  return "other";
}

function allActivity() {
  const out = [];
  state.applicants.forEach((a) => {
    (a.activity || []).forEach((e) => {
      if (!e || !e.ts) return;
      const base = { app_id: a.app_id, name: a.full_name, ts: e.ts, by: e.by || "", kind: actType(e), text: e.note || "" };
      if (e.type === "note") {
        out.push({ ...base, text: "Note added: " + (e.note || "") });
        if (e.edited) out.push({ ...base, ts: e.edited, by: e.edited_by || "", text: "Note edited: " + (e.note || "") });
      } else {
        out.push(base);
      }
    });
  });
  return out.sort((x, y) => (x.ts < y.ts ? 1 : x.ts > y.ts ? -1 : 0));
}

function actText(r) {
  // Status changes get their old and new status as pills; everything else is plain text
  return r.text
    .split(" | ")
    .map((part) => {
      const m = /^Status changed: (.*) -> (.*)$/.exec(part);
      if (m) return `${reportPill(m[1]) || "<em>none</em>"} <span class="act-arrow">→</span> ${reportPill(m[2])}`;
      return esc(part);
    })
    .join("<br>");
}

function renderActivityView() {
  const all = allActivity();
  const userSel = $("#act-user");
  const chosen = userSel.value;
  const users = [...new Set(all.map((r) => r.by).filter(Boolean))].sort((a, b) => a.localeCompare(b));
  userSel.innerHTML = `<option value="">Anyone</option>` + users.map((u) => `<option value="${esc(u)}">${esc(u)}</option>`).join("");
  userSel.value = users.includes(chosen) ? chosen : "";

  const q = $("#act-search").value.trim().toLowerCase();
  const type = $("#act-type").value;
  const days = $("#act-period").value;
  let from = "";
  if (days) {
    const d = new Date();
    d.setDate(d.getDate() - Number(days));
    from = d.toISOString().slice(0, 10);
  }
  const rows = all.filter(
    (r) =>
      (!type || r.kind === type) &&
      (!userSel.value || r.by === userSel.value) &&
      (!from || r.ts.slice(0, 10) >= from) &&
      (!q || `${r.name} ${r.app_id} ${r.text}`.toLowerCase().includes(q))
  );
  ["#act-type", "#act-user", "#act-period"].forEach((s) => $(s).classList.toggle("is-set", !!$(s).value && s !== "#act-period"));

  $("#act-count").textContent =
    `${rows.length.toLocaleString("en-GB")} ${rows.length === 1 ? "entry" : "entries"}` +
    (rows.length > state.actLimit ? ` • showing the latest ${state.actLimit}` : "");
  $("#act-more").classList.toggle("hidden", rows.length <= state.actLimit);
  $("#activity-tbody").innerHTML = rows.length
    ? rows
        .slice(0, state.actLimit)
        .map(
          (r) => `<tr data-id="${esc(r.app_id)}">
        <td class="act-when">${esc(fmtTs(r.ts))}</td>
        <td>${r.by ? esc(r.by) : `<span class="act-nobody" title="Recorded before the app logged who made changes, or added by an import">—</span>`}</td>
        <td><div style="font-weight:600">${esc(r.name || "—")}</div><div class="row-id">${esc(r.app_id)}</div></td>
        <td><span class="act-kind act-kind-${r.kind}">${ACT_TYPES[r.kind]}</span></td>
        <td class="act-what">${actText(r)}</td>
      </tr>`
        )
        .join("")
    : `<tr><td colspan="5"><div class="empty-state"><div class="empty-title">No activity found</div><div class="empty-sub">Try a longer period or clear the filters.</div></div></td></tr>`;
}

function renderAll() {
  renderSummaryAndKPIs();
  renderRegisterTable();
  renderHousedView();
  renderAnalyticsView();
  if (state.activeView === "activity") renderActivityView();
}

/* ---------- Detail Drawer ---------- */
/* ---------- Drawer edit mode ---------- */
// The applicant opens read-only; "Edit" unlocks the fields, Save / Cancel locks them again.
const DRAWER_FIELDS = ["d-status", "d-first-name", "d-last-name", "d-gender", "d-ni", "d-phone", "d-email",
  "d-bedroom", "d-household-size", "d-present-address", "d-preferred-area", "d-hq-prop-key", "d-hq-address", "d-hq-moved-in",
  "d-offer-1", "d-offer-2", "d-offer-3", "d-cs-decision", "d-sea", "d-staff-notes", "d-officer-notes"];
const drawerEdit = { on: false, snapshot: null, pending: null };

function readDrawerForm() {
  const o = {};
  DRAWER_FIELDS.forEach((id) => (o[id] = document.getElementById(id).value));
  return o;
}

function writeDrawerForm(o) {
  DRAWER_FIELDS.forEach((id) => (document.getElementById(id).value = o[id]));
}

function drawerDirty() {
  return drawerEdit.on && JSON.stringify(readDrawerForm()) !== JSON.stringify(drawerEdit.snapshot);
}

function setDrawerEditing(on) {
  drawerEdit.on = on;
  drawerEdit.snapshot = on ? readDrawerForm() : null;
  $("#drawer-form").classList.toggle("editing", on);
  $("#detail-drawer").classList.toggle("is-editing", on);
  $$("#drawer-form input, #drawer-form select, #drawer-form textarea").forEach((el) => {
    const always = el.id === "d-difficulties" || el.id === "d-household"; // built from the application, not editable
    if (el.tagName === "SELECT") el.disabled = !on || always;
    else el.readOnly = !on || always;
  });
  $("#btn-edit-applicant").classList.toggle("hidden", on);
  $("#btn-save-applicant").classList.toggle("hidden", !on);
  $("#btn-cancel-edit").classList.toggle("hidden", !on);
  $("#d-unsaved-bar").classList.add("hidden");
  if (on) $("#d-status").focus();
}

// Runs next() now, or first asks about unsaved changes
function leaveDrawerEdit(next) {
  if (drawerDirty()) {
    drawerEdit.pending = next;
    const bar = $("#d-unsaved-bar");
    bar.classList.remove("hidden");
    bar.scrollIntoView({ block: "nearest" });
    return;
  }
  if (drawerEdit.on) setDrawerEditing(false);
  next();
}

/* ---------- Application dates (for the ×2, ×3 badges) ---------- */
const SUBMISSION_SOURCES = { Paper: "Combine Sheet", Wix: "Wix online form", Transfer: "Internal transfer list",
  SEA: "SEA database", "Added in app": "Added in app" };

function submissionList(a) {
  const list = (a.submission_dates || "").split("; ").filter(Boolean).map((x) => {
    const [d, s] = x.split("|");
    return { date: d ? fmtDateUk(d) : "", source: SUBMISSION_SOURCES[s] || s || "" };
  });
  if (!list.length && a.first_applied_uk) list.push({ date: a.first_applied_uk, source: "" });
  return list;
}

function fmtDateUk(iso) {
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(iso || "");
  return m ? `${m[3]}/${m[2]}/${m[1]}` : iso || "";
}

function renderApplications(a) {
  const box = $("#d-applications");
  const list = submissionList(a);
  const n = Math.max(Number(a.submission_count) || 1, list.length);
  if (n < 2) return box.classList.add("hidden");
  box.innerHTML = `<div class="applications-title">Applied ${n} times</div><ol>${list
    .map((x) => `<li><strong>${esc(x.date || "Date not recorded")}</strong>${x.source ? ` <span>${esc(x.source)}</span>` : ""}</li>`)
    .join("")}${n > list.length ? `<li><span>${n - list.length} more, date not recorded</span></li>` : ""}</ol>`;
  box.classList.remove("hidden");
}

function openDrawer(appId) {
  const a = state.applicants.find((x) => x.app_id === appId);
  if (!a) return;
  if (drawerEdit.on && appId !== state.selectedAppId) return leaveDrawerEdit(() => openDrawer(appId));
  // Same applicant refreshed while editing (e.g. a note added): keep what has been typed
  const keep = drawerEdit.on ? readDrawerForm() : null;
  state.selectedAppId = appId;

  $("#d-id").textContent = a.app_id;
  const stBadge = $("#d-status-badge");
  stBadge.textContent = a.status;
  stBadge.className = `sla-pill ${statusPillClass(a.status)}`;

  const housedBanner = $("#d-housed-banner");
  if (a.hq_prop_key || a.status === "Already Housed") {
    housedBanner.textContent = `✓ HomeQueue Pyramid Tenant Match (${a.tenant_match_type || "Confirmed"}): ${a.housed_flag} — ${a.hq_property_address || ""} ${a.hq_moved_in_uk ? "| Moved In: " + a.hq_moved_in_uk : ""}`;
    housedBanner.classList.remove("hidden");
  } else {
    housedBanner.classList.add("hidden");
  }

  const sharedWarn = $("#d-shared-warning");
  if (a.shared_contact_warning) {
    sharedWarn.textContent = `⚠ Contact Check: ${a.shared_contact_warning}`;
    sharedWarn.classList.remove("hidden");
  } else {
    sharedWarn.classList.add("hidden");
  }

  renderIdPhotos(a);
  renderApplications(a);

  const dupWarn = $("#d-dup-warning");
  if (a.possible_duplicate) {
    const links = a.possible_duplicate
      .split("; ")
      .map((part) => {
        const id = part.split(" ")[0];
        return `<button type="button" class="link-btn dup-link" data-open-id="${esc(id)}">${esc(id)}</button> ${esc(part.slice(id.length + 1))}`;
      })
      .join("<br>");
    dupWarn.innerHTML = `⚠ Possible duplicate of: ${links}<div style="font-weight:500;margin-top:4px">Check whether this is the same person. If it is, close one record (e.g. Rejected / Closed) and add a note.</div>`;
    dupWarn.classList.remove("hidden");
  } else {
    dupWarn.classList.add("hidden");
  }

  const pinBtn = $("#btn-pin-applicant");
  pinBtn.textContent = a.is_pinned ? "📌 Unpin" : "📌 Pin";
  pinBtn.classList.toggle("is-on", !!a.is_pinned);
  pinBtn.title = a.is_pinned
    ? `Pinned by ${a.pinned_by || "staff"} on ${fmtTs(a.pinned_at)}. Click to unpin.`
    : "Pin to the top of the list for everyone";

  const emailBtn = $("#btn-email-applicant");
  const hasEmail = /@.+\./.test(a.email || "");
  emailBtn.disabled = !hasEmail || !a.is_active;
  emailBtn.title = !hasEmail
    ? "No email address recorded for this applicant"
    : !a.is_active
    ? "Only applicants on the waiting list can be sent the reference number email"
    : `Open an email to ${a.email} with their reference number, for you to check and send`;

  const pdfBtn = $("#btn-open-pdf");
  if (a.scanned_pdf_file) {
    pdfBtn.textContent = "Open PDF";
    pdfBtn.title = a.scanned_pdf_file;
    pdfBtn.classList.remove("hidden");
  } else {
    pdfBtn.classList.add("hidden");
  }

  fillSelect($("#d-status"), state.statuses);
  $("#d-status").value = a.status;


  $("#d-first-name").value = a.first_name || "";
  $("#d-last-name").value = a.last_name || "";
  $("#d-gender").value = a.gender || "";
  $("#d-ni").value = a.ni_number || "";
  $("#d-phone").value = a.phone || "";
  $("#d-email").value = a.email || "";
  $("#d-bedroom").value = a.bedroom_need || "";
  $("#d-household-size").value = a.household_size || "";
  $("#d-present-address").value = a.present_address || "";
  $("#d-preferred-area").value = a.preferred_area || a.postcode || "";

  $("#d-hq-prop-key").value = a.hq_prop_key || "";
  $("#d-hq-address").value = a.hq_property_address || "";
  $("#d-hq-moved-in").value = (a.hq_moved_in_date || "").slice(0, 10);

  $("#d-offer-1").value = a.offer_1 || "";
  $("#d-offer-2").value = a.offer_2 || "";
  $("#d-offer-3").value = a.offer_3 || "";
  $("#d-cs-decision").value = a.combine_sheet_decision || "";
  $("#d-sea").value = a.referred_to_sea || "";
  $("#d-staff-notes").value = a.staff_notes || "";
  $("#d-officer-notes").value = a.officer_notes || "";

  const diffParts = [
    a.homeless_status ? `Homelessness: ${a.homeless_status}` : "",
    a.medical_disability ? `Medical/Disability: ${a.medical_disability}` : "",
    a.poor_condition_details ? `Property Condition: ${a.poor_condition_details}` : "",
    a.difficulties_description || "",
  ].filter(Boolean);
  $("#d-difficulties").value = diffParts.join("\n");
  if (keep) writeDrawerForm(keep);
  else setDrawerEditing(false);

  const hhParts = [
    a.household_details || "",
    a.council_name || a.council_ref ? `Council Register: ${a.council_name} (Ref: ${a.council_ref})` : "",
  ].filter(Boolean);
  $("#d-household").value = hhParts.join("\n");

  // Document links
  const docsBox = $("#d-docs-box");
  const docsLinks = $("#d-docs-links");
  const docButtons = [];
  const addUrlBtns = (label, rawUrls) => {
    if (!rawUrls) return;
    rawUrls
      .split(";")
      .map((u) => u.trim())
      .filter((u) => u.startsWith("http"))
      .forEach((u, i) => {
        docButtons.push(
          `<button type="button" class="btn-secondary btn-sm doc-url-btn" data-url="${esc(u)}">🔗 ${esc(label)} ${i + 1}</button>`
        );
      });
  };
  addUrlBtns("Proof of ID", a.wix_id_urls);
  addUrlBtns("UC / Benefit Proof", a.wix_benefit_urls);
  addUrlBtns("Bank Statement / Address", a.wix_address_urls);
  addUrlBtns("Supporting Doc", a.wix_extra_urls);

  if (docButtons.length) {
    docsLinks.innerHTML = docButtons.join("");
    docsBox.classList.remove("hidden");
  } else {
    docsBox.classList.add("hidden");
  }

  const logs = (a.activity || []).slice().reverse();
  $("#d-activity-list").innerHTML = logs
    .map((e) => {
      if (e.type === "note") {
        const meta = [fmtTs(e.ts), e.by, e.edited ? `edited ${fmtTs(e.edited)}` : ""].filter(Boolean).join(" • ");
        return `<li class="act-note" data-note-id="${esc(e.id)}">
          <div class="act-head">
            <span class="act-time">${esc(meta)}</span>
            <span class="act-actions">
              <button type="button" class="link-btn" data-act="edit">Edit</button>
              <button type="button" class="link-btn danger" data-act="delete">Delete</button>
            </span>
          </div>
          <div class="act-text">${esc(e.note)}</div>
        </li>`;
      }
      return `<li class="act-system"><span class="act-time">${esc([fmtTs(e.ts), e.by].filter(Boolean).join(" • "))}</span>${esc(e.note)}</li>`;
    })
    .join("");

  $("#detail-drawer").classList.remove("hidden");
}

function renderIdPhotos(a) {
  const box = $("#d-photo-box");
  const urls = (a.wix_id_urls || "")
    .split(";")
    .map((u) => u.trim())
    .filter((u) => /^https:\/\//.test(u));
  const isImage = (u) => /\.(jpe?g|png|gif|webp|heic)(\?|$)/i.test(u);
  const images = urls.filter(isImage);
  const others = urls.filter((u) => !isImage(u));
  if (!urls.length) {
    box.classList.add("hidden");
    $("#d-photo-strip").innerHTML = "";
    $("#d-photo-other").innerHTML = "";
    return;
  }
  $("#d-photo-name").textContent = `${a.full_name || ""}`;
  $("#d-photo-strip").innerHTML = images.length
    ? images
        .map(
          (u, i) => `<button type="button" class="photo-thumb" data-url="${esc(u)}" title="Open ID photo ${i + 1} full size">
            <img src="${esc(u)}" alt="ID photo ${i + 1}" referrerpolicy="no-referrer" loading="lazy" />
          </button>`
        )
        .join("")
    : `<div class="photo-none">No photo</div>`;
  $$("#d-photo-strip img").forEach((img) =>
    img.addEventListener("error", () => {
      img.parentElement.innerHTML = `<span class="photo-fail">Couldn't load<br>(offline?)</span>`;
    })
  );
  $("#d-photo-other").innerHTML = others
    .map((u) => {
      const ext = ((u.match(/\.([a-z0-9]{2,5})(\?|$)/i) || [])[1] || "file").toUpperCase();
      return `<button type="button" class="btn-secondary btn-sm photo-open" data-url="${esc(u)}">Open ID (${esc(ext)})</button>`;
    })
    .join(" ");
  box.classList.remove("hidden");
}

function fmtTs(ts) {
  const m = String(ts || "").match(/^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2}))?/);
  if (!m) return ts || "";
  return `${m[3]}/${m[2]}/${m[1]}${m[4] ? ` ${m[4]}:${m[5]}` : ""}`;
}

async function applyNoteResult(res, okMsg) {
  if (!res.ok) return showToast(res.error || "Something went wrong", true);
  state.applicants = res.applicants;
  state.summary = res.summary;
  renderAll();
  openDrawer(state.selectedAppId);
  showToast(okMsg);
}

async function togglePin(appId, pinned) {
  const res = await window.pywebview.api.set_pinned(appId, pinned);
  if (!res.ok) return showToast(res.error || "Could not change the pin", true);
  state.applicants = res.applicants;
  state.summary = res.summary;
  renderAll();
  if (state.selectedAppId) openDrawer(state.selectedAppId);
  showToast(pinned ? `${appId} pinned to the top of the list for everyone.` : `${appId} unpinned.`);
}

function closeDrawer() {
  if (drawerEdit.on) return leaveDrawerEdit(closeDrawer);
  state.selectedAppId = null;
  $("#detail-drawer").classList.add("hidden");
}

/* ---------- Events ---------- */
function bindEvents() {
  $$(".nav-item").forEach((btn) => {
    btn.addEventListener("click", () => {
      $$(".nav-item").forEach((b) => b.classList.remove("active"));
      btn.classList.add("active");
      const view = btn.dataset.view;
      state.activeView = view;
      $$(".view-section").forEach((s) => s.classList.add("hidden"));
      $(`#view-${view}`).classList.remove("hidden");

      const titles = {
        register: ["Master Waiting List", "Unified register combining Combine Sheet.xlsx, Scanned Paper Forms, Wix Online Applications, and Pyramid Tenant checks"],
        housed: ["Already Housed & Transfers", "Applicants matched to HomeQueue's Pyramid tenant database or staff move-in records"],
        analytics: ["Demand & Board Analytics", "Waiting list breakdown by bedroom need, area preference, gender, and source"],
        activity: ["Activity Log", "Every change to an applicant: status changes, edits and notes, with who made them and when. Click a row to open the applicant."],
      };
      if (view === "activity") {
        state.actLimit = 300;
        renderActivityView();
      }
      $("#view-title").textContent = titles[view][0];
      $("#view-subtitle").textContent = titles[view][1];
      $("#register-controls").style.display = view === "register" ? "flex" : "none";
    });
  });

  $$(".theme-btn[data-theme-pref]").forEach((btn) => {
    btn.addEventListener("click", () => applyTheme(btn.dataset.themePref, true));
  });
  $("#btn-text-smaller").addEventListener("click", () => stepTextSize(-1));
  $("#btn-text-bigger").addEventListener("click", () => stepTextSize(1));
  document.addEventListener("keydown", (e) => {
    if (!e.ctrlKey || e.altKey) return;
    const dir = { "=": 1, "+": 1, "-": -1, "_": -1, "0": 0 }[e.key];
    if (dir === undefined) return;
    e.preventDefault();
    stepTextSize(dir);
  });

  $$("#status-tabs .seg-tab").forEach((tab) => {
    tab.addEventListener("click", () => {
      $$("#status-tabs .seg-tab").forEach((t) => t.classList.remove("active"));
      tab.classList.add("active");
      state.statusTab = tab.dataset.tab;
      state.renderLimit = 200;
      renderRegisterTable();
    });
  });

  $("#search-input").addEventListener("input", (e) => {
    state.search = e.target.value;
    state.renderLimit = 200;
    renderRegisterTable();
  });
  const filterMap = {
    "#filter-gender": "filterGender",
    "#filter-bedroom": "filterBedroom",
    "#filter-household": "filterHousehold",
    "#filter-area": "filterArea",
    "#filter-need": "filterNeed",
    "#filter-source": "filterSource",
    "#filter-check": "filterCheck",
    "#filter-notes": "filterNotes",
    "#filter-from": "filterFrom",
    "#filter-to": "filterTo",
    "#filter-sort": "sort",
  };
  Object.entries(filterMap).forEach(([sel, key]) => {
    $(sel).addEventListener("change", (e) => {
      state[key] = e.target.value;
      state.renderLimit = 200;
      renderRegisterTable();
    });
  });
  $("#btn-clear-filters").addEventListener("click", () => {
    Object.entries(filterMap).forEach(([sel, key]) => {
      if (key === "sort") return;
      state[key] = "";
      $(sel).value = "";
    });
    state.search = "";
    $("#search-input").value = "";
    state.renderLimit = 200;
    renderRegisterTable();
  });
  $("#btn-show-more").addEventListener("click", () => {
    state.renderLimit += 200;
    renderRegisterTable();
  });

  // Activity log filters
  ["#act-type", "#act-user", "#act-period"].forEach((sel) =>
    $(sel).addEventListener("change", () => {
      state.actLimit = 300;
      renderActivityView();
    })
  );
  $("#act-search").addEventListener("input", () => {
    state.actLimit = 300;
    renderActivityView();
  });
  $("#btn-act-clear").addEventListener("click", () => {
    $("#act-search").value = "";
    $("#act-type").value = "";
    $("#act-user").value = "";
    $("#act-period").value = "30";
    state.actLimit = 300;
    renderActivityView();
  });
  $("#btn-act-more").addEventListener("click", () => {
    state.actLimit += 300;
    renderActivityView();
  });

  // Table row clicks
  ["#applicants-tbody", "#housed-tbody", "#activity-tbody"].forEach((sel) => {
    $(sel).addEventListener("click", async (e) => {
      const pin = e.target.closest("[data-pin]");
      if (pin) {
        const a = state.applicants.find((x) => x.app_id === pin.dataset.pin);
        if (a) await togglePin(a.app_id, !a.is_pinned);
        return;
      }
      const tr = e.target.closest("tr[data-id]");
      if (tr) openDrawer(tr.dataset.id);
    });
  });

  // Drawer actions
  $("#btn-close-drawer").addEventListener("click", closeDrawer);
  $("#d-photo-box").addEventListener("click", (e) => {
    const b = e.target.closest("[data-url]");
    if (b) window.pywebview.api.open_external_url(b.dataset.url);
  });
  $("#d-dup-warning").addEventListener("click", (e) => {
    const b = e.target.closest("[data-open-id]");
    if (b) openDrawer(b.dataset.openId);
  });

  $("#d-hq-prop-key").addEventListener("change", (e) => {
    const pk = e.target.value.trim().toUpperCase();
    const match = state.properties.find((p) => p.prop_key.toUpperCase() === pk);
    if (match) {
      $("#d-hq-address").value = `${match.address}, ${match.postcode}`;
      if ($("#d-status").value.startsWith("Active")) {
        $("#d-status").value = "Already Housed";
      }
    }
  });

  $("#btn-edit-applicant").addEventListener("click", () => setDrawerEditing(true));
  $("#btn-save-applicant").addEventListener("click", () => $("#drawer-form").requestSubmit());
  const cancelEdit = () => {
    if (drawerEdit.snapshot) writeDrawerForm(drawerEdit.snapshot);
    setDrawerEditing(false);
  };
  $("#btn-cancel-edit").addEventListener("click", cancelEdit);
  $("#btn-cancel-edit-2").addEventListener("click", cancelEdit);
  $("#btn-unsaved-keep").addEventListener("click", () => {
    drawerEdit.pending = null;
    $("#d-unsaved-bar").classList.add("hidden");
  });
  $("#btn-unsaved-discard").addEventListener("click", () => {
    const next = drawerEdit.pending;
    drawerEdit.pending = null;
    cancelEdit();
    if (next) next();
  });
  $("#btn-unsaved-save").addEventListener("click", () => $("#drawer-form").requestSubmit());

  $("#drawer-form").addEventListener("submit", async (e) => {
    e.preventDefault();
    if (!state.selectedAppId || !drawerEdit.on) return;
    const patch = {
      status: $("#d-status").value,
      first_name: $("#d-first-name").value.trim(),
      last_name: $("#d-last-name").value.trim(),
      gender: $("#d-gender").value,
      ni_number: $("#d-ni").value.trim().toUpperCase(),
      phone: $("#d-phone").value.trim(),
      email: $("#d-email").value.trim(),
      bedroom_need: $("#d-bedroom").value.trim(),
      household_size: $("#d-household-size").value.trim(),
      present_address: $("#d-present-address").value.trim(),
      preferred_area: $("#d-preferred-area").value.trim(),
      hq_prop_key: $("#d-hq-prop-key").value.trim().toUpperCase(),
      hq_property_address: $("#d-hq-address").value.trim(),
      hq_moved_in_date: $("#d-hq-moved-in").value,
      offer_1: $("#d-offer-1").value.trim(),
      offer_2: $("#d-offer-2").value.trim(),
      offer_3: $("#d-offer-3").value.trim(),
      combine_sheet_decision: $("#d-cs-decision").value.trim(),
      referred_to_sea: $("#d-sea").value.trim(),
      staff_notes: $("#d-staff-notes").value.trim(),
      officer_notes: $("#d-officer-notes").value.trim(),
    };
    const res = await window.pywebview.api.update_applicant(state.selectedAppId, patch, null);
    if (!res.ok) return showToast(res.error || "Save failed", true);
    state.applicants = res.applicants;
    state.summary = res.summary;
    renderAll();
    const saved = state.selectedAppId;
    setDrawerEditing(false);
    openDrawer(saved);
    showToast(`Saved ${saved}`);
    const next = drawerEdit.pending;
    drawerEdit.pending = null;
    if (next) next();
  });

  $("#note-input").addEventListener("keydown", (e) => {
    if (e.key === "Enter") {
      e.preventDefault();
      $("#btn-add-note").click();
    }
  });

  // Edit / delete staff notes (inline, no pop-up dialogs)
  $("#d-activity-list").addEventListener("click", async (e) => {
    const btn = e.target.closest("button[data-act]");
    if (!btn) return;
    const li = btn.closest("li[data-note-id]");
    if (!li || !state.selectedAppId) return;
    const noteId = li.dataset.noteId;
    const act = btn.dataset.act;
    const textEl = li.querySelector(".act-text");

    if (act === "edit") {
      const current = textEl.textContent;
      textEl.innerHTML = `<div class="note-edit">
          <input type="text" class="note-edit-input" value="${esc(current)}" />
          <button type="button" class="btn-primary btn-sm" data-act="save">Save</button>
          <button type="button" class="btn-ghost btn-sm" data-act="cancel">Cancel</button>
        </div>`;
      li.querySelector(".act-actions").classList.add("hidden");
      const input = textEl.querySelector("input");
      input.focus();
      input.setSelectionRange(input.value.length, input.value.length);
      input.addEventListener("keydown", (ev) => {
        if (ev.key === "Enter") li.querySelector('[data-act="save"]').click();
        if (ev.key === "Escape") li.querySelector('[data-act="cancel"]').click();
      });
    } else if (act === "cancel") {
      openDrawer(state.selectedAppId);
    } else if (act === "save") {
      const text = textEl.querySelector("input").value.trim();
      if (!text) return showToast("Note is empty. Use Delete to remove it.", true);
      await applyNoteResult(await window.pywebview.api.edit_note(state.selectedAppId, noteId, text), "Note updated");
    } else if (act === "delete") {
      li.querySelector(".act-actions").innerHTML = `<span class="confirm-text">Delete this note?</span>
        <button type="button" class="link-btn danger" data-act="confirm-delete">Yes, delete</button>
        <button type="button" class="link-btn" data-act="cancel">No</button>`;
    } else if (act === "confirm-delete") {
      await applyNoteResult(await window.pywebview.api.delete_note(state.selectedAppId, noteId), "Note deleted");
    }
  });

  $("#btn-add-note").addEventListener("click", async () => {
    const note = $("#note-input").value.trim();
    if (!note || !state.selectedAppId) return;
    const res = await window.pywebview.api.add_note(state.selectedAppId, note);
    if (!res.ok) return showToast(res.error || "Could not add note", true);
    $("#note-input").value = "";
    state.applicants = res.applicants;
    state.summary = res.summary;
    renderAll();
    openDrawer(state.selectedAppId);
    showToast("Note added");
  });

  $("#btn-pin-applicant").addEventListener("click", async () => {
    const a = state.applicants.find((x) => x.app_id === state.selectedAppId);
    if (a) await togglePin(a.app_id, !a.is_pinned);
  });

  $("#btn-email-applicant").addEventListener("click", async () => {
    if (!state.selectedAppId) return;
    const btn = $("#btn-email-applicant");
    btn.disabled = true;
    const res = await window.pywebview.api.email_applicant(state.selectedAppId);
    btn.disabled = false;
    if (!res.ok) return showToast(res.error || "Could not open the email", true);
    state.applicants = res.applicants;
    state.summary = res.summary;
    renderAll();
    openDrawer(state.selectedAppId);
    const msg = {
      shared: "Email opened in Outlook from housingapplications@. Check it and press Send.",
      own: "Housing Applications isn't in your Outlook, so the email is from your own mailbox with Housing Applications copied in. Check it and press Send.",
      mailto: "Email opened in your mail app with Housing Applications copied in. Change the From address if you can, then press Send.",
    }[res.mode];
    showToast(msg || "Email opened. Check it and press Send.");
  });

  $("#btn-open-pdf").addEventListener("click", async () => {
    const a = state.applicants.find((x) => x.app_id === state.selectedAppId);
    if (!a || !a.scanned_pdf_file) return;
    const res = await window.pywebview.api.open_scanned_pdf(a.scanned_pdf_file);
    if (!res.ok) showToast(res.error || "Could not open PDF", true);
  });

  $("#d-docs-links").addEventListener("click", (e) => {
    const btn = e.target.closest(".doc-url-btn");
    if (btn && btn.dataset.url) {
      window.pywebview.api.open_external_url(btn.dataset.url);
    }
  });

  // New Applicant Modal
  $("#btn-new-app").addEventListener("click", () => {
    fillSelect($("#n-bedroom"), state.bedrooms);
    fillSelect($("#n-area"), state.areas);
    fillSelect($("#n-status"), state.statuses);
    $("#n-date").value = state.today;
    $("#n-first-name").value = "";
    $("#n-last-name").value = "";
    $("#n-gender").value = "";
    $("#n-phone").value = "";
    $("#n-email").value = "";
    $("#n-ni").value = "";
    $("#n-address").value = "";
    $("#n-postcode").value = "";
    $("#n-homeless").value = "";
    $("#n-medical").value = "";
    $("#n-notes").value = "";
    $("#modal-backdrop").classList.remove("hidden");
  });

  const closeModal = () => $("#modal-backdrop").classList.add("hidden");
  $("#btn-close-modal").addEventListener("click", closeModal);
  $("#btn-cancel-modal").addEventListener("click", closeModal);

  $("#new-app-form").addEventListener("submit", async (e) => {
    e.preventDefault();
    const payload = {
      first_name: $("#n-first-name").value.trim(),
      last_name: $("#n-last-name").value.trim(),
      gender: $("#n-gender").value,
      first_applied_date: $("#n-date").value,
      phone: $("#n-phone").value.trim(),
      email: $("#n-email").value.trim(),
      ni_number: $("#n-ni").value.trim().toUpperCase(),
      bedroom_need: $("#n-bedroom").value,
      preferred_area: $("#n-area").value,
      status: $("#n-status").value,
      present_address: $("#n-address").value.trim(),
      postcode: $("#n-postcode").value.trim().toUpperCase(),
      homeless_status: $("#n-homeless").value.trim(),
      medical_disability: $("#n-medical").value.trim(),
      staff_notes: $("#n-notes").value.trim(),
    };
    const res = await window.pywebview.api.create_applicant(payload);
    if (!res.ok) return showToast(res.error || "Could not add applicant", true);
    state.applicants = res.applicants;
    state.summary = res.summary;
    closeModal();
    renderAll();
    openDrawer(res.applicant.app_id);
    showToast(`Added ${res.applicant.app_id}`);
  });

  bindCleanup();

  // Import report popup
  $("#btn-close-report").addEventListener("click", closeImportReport);
  $("#btn-ok-report").addEventListener("click", closeImportReport);
  $("#btn-report-excel").addEventListener("click", async () => {
    const res = await window.pywebview.api.open_import_report($("#report-backdrop").dataset.report || "");
    if (!res.ok) showToast(res.error || "Could not open the report", true);
  });
  $("#btn-report-folder").addEventListener("click", () => window.pywebview.api.open_reports_folder());
  $("#report-backdrop").addEventListener("click", (e) => {
    if (e.target.id === "report-backdrop") return closeImportReport();
    const row = e.target.closest("tr[data-app]");
    if (row) {
      closeImportReport();
      openDrawer(row.dataset.app);
    }
  });
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && !$("#report-backdrop").classList.contains("hidden")) closeImportReport();
  });

  // Sidebar Importers & Export
  $("#btn-import-wix").addEventListener("click", async () => {
    const res = await window.pywebview.api.import_wix_dialog();
    if (res.cancelled) return;
    if (!res.ok) return showToast(res.error || "Wix import failed", true);
    state.applicants = res.applicants;
    state.summary = res.summary;
    renderAll();
    state.sync = res.sync || state.sync;
    renderSyncStatus();
    showImportReport("wix", res);
  });

  $("#btn-resync-omni").addEventListener("click", async () => {
    const res = await window.pywebview.api.resync_omniprint_dialog();
    if (res.cancelled) return;
    if (!res.ok) return showToast(res.error || "Pyramid sync failed", true);
    state.applicants = res.applicants;
    state.summary = res.summary;
    renderAll();
    state.sync = res.sync || state.sync;
    renderSyncStatus();
    showImportReport("tenants", res);
  });

  $("#btn-export").addEventListener("click", async () => {
    const res = await window.pywebview.api.export_excel_dialog();
    if (res.cancelled) return;
    if (!res.ok) return showToast(res.error || "Export failed", true);
    showToast(`Saved Master Excel to ${res.path}`);
  });

  $("#btn-open-folder").addEventListener("click", () => {
    window.pywebview.api.open_data_folder();
  });
}

async function initApp() {
  applyTextSize(TEXT_SIZE_DEFAULT, false);
  bindEvents();
  const waitApi = () =>
    new Promise((resolve) => {
      if (window.pywebview?.api) return resolve();
      window.addEventListener("pywebviewready", () => resolve(), { once: true });
    });
  await waitApi();
  const data = await window.pywebview.api.bootstrap();
  state.statuses = data.statuses || [];
  state.bedrooms = data.bedrooms || [];
  state.areas = data.areas || [];
  state.properties = data.properties || [];
  state.sync = data.sync || {};
  state.applicants = data.applicants || [];
  state.summary = data.summary || {};
  state.today = data.today || "";

  if (data.is_test) {
    const tb = $("#test-banner");
    tb.classList.remove("hidden");
    tb.title = data.app_root || "";
    document.title = "HomeQueue (TEST COPY)";
  }
  applyTheme(data.settings?.theme || "system", false);
  applyTextSize((data.settings?.text_sizes || {})[data.user] ?? TEXT_SIZE_DEFAULT, false);
  populateControls();
  renderAll();
  startUpdateCheck();
}

/* ---------- "App updated" notice ---------- */
// publish_to_live.bat writes app_version.txt next to the exe. Every minute the app compares it
// with its own build stamp and, if newer, asks the user to close and reopen.
function startUpdateCheck() {
  let snoozedUntil = 0;
  const check = async () => {
    if (Date.now() < snoozedUntil) return;
    try {
      const res = await window.pywebview.api.check_for_update();
      $("#update-bar").classList.toggle("hidden", !res?.update);
    } catch (_) {
      /* ignore - try again next time */
    }
  };
  $("#btn-update-later").addEventListener("click", () => {
    $("#update-bar").classList.add("hidden");
    snoozedUntil = Date.now() + 30 * 60 * 1000; // remind again in 30 minutes
  });
  $("#btn-update-close").addEventListener("click", () => {
    const dirty = (($("#note-input") || {}).value || "").trim();
    if (dirty) return showToast("You have an unsaved note. Add it (or clear it) first, then close.", true);
    window.pywebview.api.close_app();
  });
  check();
  setInterval(check, 60 * 1000);
}

document.addEventListener("DOMContentLoaded", initApp);
