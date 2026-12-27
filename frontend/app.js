const API_BASE = "http://127.0.0.1:8000";

const formatCurrency = (value) =>
  value === null || value === undefined || value === ""
    ? "n.d."
    : new Intl.NumberFormat("it-IT", { style: "currency", currency: "EUR" }).format(Number(value));

const localDate = new Date();
const today = `${localDate.getFullYear()}-${String(localDate.getMonth() + 1).padStart(2, "0")}-${String(localDate.getDate()).padStart(2, "0")}`;
let token = sessionStorage.getItem("palace_token") || "";
let loginResolver = null;
let loginPromise = null;
let currentDayId = 0;
let currentDayDate = "";
let currentDayStatus = "";
let cashVersion = 0;
let cashPreviewTimer = null;
let vltPreviewTimer = null;
let sportPreviewTimer = null;
let fastbetPreviewTimer = null;
let barPosPreviewTimer = null;
let esattorePreviewTimer = null;
let refillPreviewTimer = null;
let awpMachines = [];
let reportRecords = [];
let reportRenderSequence = 0;
let currentUserRole = "";
let cashSettingPreview = null;
let fullExcelImportPreview = null;
let excelHistorySheets = [];
let excelHistoryOffset = 0;
let operationOffset = 0;
let operationLoadSequence = 0;
let auditLoadSequence = 0;
let tbopsRevisionVersion = null;
let tbopsRevisionOffset = 0;
let tbopsRevisionLoadSequence = 0;
const OPERATION_PAGE_SIZE = 50;
const TBOPS_REVISION_PAGE_SIZE = 100;
const EXCEL_HISTORY_PAGE_SIZE = 40;
const EXCEL_HISTORY_CELL_PAGE_SIZE = 100;
const fieldInitialValues = new WeakMap();

const CASH_FIELD_MAP = {
  sealed_coin_001: "D10", sealed_coin_002: "D11", sealed_coin_005: "D12", sealed_coin_010: "D13",
  sealed_coin_020: "D14", sealed_coin_2: "D15", sealed_coin_1: "D16", sealed_coin_050: "D17",
  loose_coin_2: "D18", loose_coin_1: "D19", loose_coin_050: "D20", loose_coin_020: "D21",
  loose_coin_010: "D22", loose_coin_005: "D23", loose_coin_002: "D24", loose_coin_001: "D25",
  note_500: "I10", note_200: "I11", note_100: "I12", note_50: "I13", note_20: "I14", note_10: "I15", note_5: "I16",
  drawer_novocash: "M10", drawer_ticket_vlt_pos: "M11",
  adj_schedine_da_refill: "P9", adj_ticket_pagati: "P10", adj_scasso_vlt_self: "P11", adj_differenza_vlt: "P12",
  adj_refill_bet1: "P20", adj_refill_bet2: "P21", adj_refill_bet3: "P22", adj_refill_vlt: "P23", adj_novo_bloccata: "P24",
};

const CASH_LINE_OUTPUTS = {
  E10: "sealed_coin_001", E11: "sealed_coin_002", E12: "sealed_coin_005", E13: "sealed_coin_010",
  E14: "sealed_coin_020", E15: "sealed_coin_2", E16: "sealed_coin_1", E17: "sealed_coin_050",
  E18: "loose_coin_2", E19: "loose_coin_1", E20: "loose_coin_050", E21: "loose_coin_020",
  E22: "loose_coin_010", E23: "loose_coin_005", E24: "loose_coin_002", E25: "loose_coin_001",
  J10: "note_500", J11: "note_200", J12: "note_100", J13: "note_50", J14: "note_20", J15: "note_10", J16: "note_5",
};

const CASH_PREREQUISITES = {
  M13: "VLT da Esattore", M14: "Sigarette", M15: "Bar", M16: "Fastbet", M17: "Sport/VR/Ippica",
  M19: "Fondo cassa", M21: "Fiches", M22: "Conta spese", M23: "Conta refill", M24: "Stefano",
  M25: "Problemi tecnici", M26: "Sovvenzione da sede", AJ12: "Bill-ticket dopo le 2",
  P14: "Acconto BET1", P15: "Acconto BET2", P16: "Acconto BET3", P17: "Acconto VLT", P18: "Acconto Bar",
};

const navItems = [
  ["dashboard", "CC", "Conta Cassa"],
  ["vlt", "VL", "VLT"],
  ["refill", "RF", "Refill"],
  ["esattore", "ES", "Esattore"],
  ["bar-pos", "BP", "Bar/POS/Sigarette"],
  ["siga", "DS", "Distributore sigarette"],
  ["sport", "SP", "Sport/VR/Ippica"],
  ["fastbet", "FB", "Fastbet"],
  ["gv", "GV", "Gratta & Vinci"],
  ["spese", "SF", "Spese/Fiches"],
  ["report", "RP", "Report"],
  ["admin", "AD", "Admin"],
  ["master-log", "ML", "Registri / Master Log"],
];

const tables = {
  vltRows: [["VLT-01", 8240, 6910, 0, 1330, "OK"], ["VLT-02", 5900, 6125, 250, -475, "Verifica"], ["VLT-03", 7340, 5120, 0, 2220, "OK"]],
  sportRows: [["Sport", 4280, 3195, 1085], ["Virtual Race", 1480, 990, 490], ["Ippica", 870, 610, 260]],
  fastbetRows: [["FB-01", "EUR 1.200,00", "EUR 1.040,00", "EUR 160,00", "OK"], ["FB-02", "EUR 980,00", "EUR 1.120,00", "-EUR 140,00", "Ticket sospeso"]],
  refillRows: [["Banco bar", "EUR 500,00", "EUR 500,00", "Marco", "Completato"], ["VLT", "EUR 2.000,00", "EUR 1.500,00", "Giulia", "Parziale"]],
  fichesRows: [["Entrata", "140", "EUR 700,00", "Giulia"], ["Uscita", "80", "EUR 400,00", "Marco"]],
  userRows: [["Giulia Rossi", "Admin", "Oggi", "Attivo"], ["Marco Bianchi", "Cassiere", "Oggi", "Attivo"], ["Nadia Conti", "Esattore", "Ieri", "Attivo"]],
};

const qs = (selector) => document.querySelector(selector);
const qsa = (selector) => [...document.querySelectorAll(selector)];
const escapeHtml = (value) => String(value ?? "").replace(/[&<>'"]/g, (character) => ({
  "&": "&amp;", "<": "&lt;", ">": "&gt;", "'": "&#39;", '"': "&quot;",
}[character]));
const jsonHeaders = () => ({ "Content-Type": "application/json", ...(token ? { Authorization: "Bearer " + token } : {}) });

async function api(path, options = {}, retryOnUnauthorized = true) {
  const res = await fetch(`${API_BASE}${path}`, { ...options, headers: { ...jsonHeaders(), ...(options.headers || {}) } });
  if (res.status === 401 && retryOnUnauthorized && path !== "/auth/login") {
    token = "";
    sessionStorage.removeItem("palace_token");
    await ensureLogin();
    return api(path, options, false);
  }
  if (!res.ok) throw new Error(`${res.status} ${res.statusText}: ${await res.text()}`);
  const type = res.headers.get("content-type") || "";
  return type.includes("application/json") ? res.json() : res.text();
}

function friendlyApiError(error) {
  const message = String(error?.message || error || "Errore sconosciuto");
  if (message.includes("Failed to fetch")) return "Server non raggiungibile. Avvia Palace e usa http://127.0.0.1:5173.";
  if (message.includes("401")) return "Sessione scaduta. Accedi di nuovo e ripeti l'operazione.";
  if (message.includes("403") || message.includes("Insufficient role")) return "Il profilo attuale non è autorizzato a completare questa operazione.";
  if (message.includes("Operational day is closed")) return "La giornata operativa è chiusa: gli inserimenti sono bloccati.";
  if (message.includes("Unknown operational_day_id")) return "La giornata operativa non è disponibile. Ricarica la pagina e riprova.";
  if (message.includes("422")) return "Controlla i campi obbligatori e i valori inseriti.";
  return message;
}

function setFormSubmissionStatus(form, message = "", warning = false) {
  if (!form) return;
  let status = form.querySelector(".form-submit-status");
  if (!status) {
    status = document.createElement("p");
    status.className = "source-status form-submit-status";
    status.setAttribute("role", "status");
    form.appendChild(status);
  }
  status.hidden = !message;
  status.textContent = message;
  status.classList.toggle("is-warning", warning);
}

function submitWithFeedback(handler) {
  return async (event) => {
    const form = event.currentTarget;
    setFormSubmissionStatus(form);
    try {
      await handler(event);
    } catch (error) {
      console.error(error);
      setFormSubmissionStatus(form, friendlyApiError(error), true);
    }
  };
}

async function ensureLogin() {
  if (token) return;
  if (loginPromise) return loginPromise;
  qs("#loginGate").hidden = false;
  qs(".app-shell").inert = true;
  qs("#loginForm [name='email']").focus();
  loginPromise = new Promise((resolve) => { loginResolver = resolve; });
  return loginPromise;
}

async function submitLogin(event) {
  event.preventDefault();
  const form = event.currentTarget;
  const error = qs("#loginError");
  error.textContent = "";
  try {
    const result = await api("/auth/login", {
      method: "POST",
      body: JSON.stringify({ email: form.elements.email.value.trim(), password: form.elements.password.value }),
    }, false);
    token = result.access_token;
    sessionStorage.setItem("palace_token", token);
    currentUserRole = result.user.role;
    ++auditLoadSequence;
    clearTbopsRevisionView();
    qs("#logRows").replaceChildren();
    qs("#importNovitaHistory").hidden = !["admin", "manager"].includes(currentUserRole);
    form.elements.password.value = "";
    qs("#loginGate").hidden = true;
    qs(".app-shell").inert = false;
    qs("#sessionRole").textContent = `${result.user.name} · ${result.user.role}`;
    loginResolver?.();
    loginResolver = null;
    loginPromise = null;
    qsa(".module-iframe[src]").forEach((frame) => { frame.src = frame.src; });
    qs("#sectionTitle").focus();
    loadSettings();
    if (qs("#master-log")?.classList.contains("active")) {
      loadAuditLog();
      loadOperations();
    }
  } catch (loginError) {
    error.textContent = String(loginError?.message || "").includes("429")
      ? "Troppi tentativi di accesso. Riprova tra cinque minuti."
      : "Credenziali non valide o utente non attivo.";
  }
}

async function logout() {
  if (token) await api("/auth/logout", { method: "POST" }, false).catch(() => null);
  token = "";
  sessionStorage.removeItem("palace_token");
  currentUserRole = "";
  ++auditLoadSequence;
  clearTbopsRevisionView();
  qs("#logRows").replaceChildren();
  qs("#sessionRole").textContent = "Sessione non autenticata";
  ensureLogin();
}

function updateDayFormAvailability(requestedDate, status) {
  const formIds = ["cashForm", "vltForm", "sportForm", "fastbetForm", "barPosForm", "esattoreForm", "refillForm", "speseForm"];
  formIds.forEach((id) => {
    const form = qs(`#${id}`);
    if (!form || (form.elements.gg?.value || today) !== requestedDate) return;
    const submit = form.querySelector('button[type="submit"]');
    if (submit) submit.disabled = status !== "open";
    if (status !== "open") {
      setFormSubmissionStatus(form, "Giornata operativa chiusa: inserimenti disabilitati.", true);
    } else if (form.querySelector(".form-submit-status")?.textContent.includes("Giornata operativa chiusa")) {
      setFormSubmissionStatus(form);
    }
  });
}

async function ensureOperationalDay(requestedDate = qs("#cashForm [name='gg']")?.value || today) {
  requestedDate = requestedDate || today;
  if (currentDayId && currentDayDate === requestedDate) {
    updateDayFormAvailability(requestedDate, currentDayStatus);
    if (currentDayStatus !== "open") throw new Error("Operational day is closed");
    return currentDayId;
  }
  const existing = await api("/operational-days");
  const match = existing.find((row) => row.day === requestedDate);
  if (match) {
    currentDayId = match.id;
    currentDayStatus = match.status;
  } else {
    const created = await api("/operational-days", { method: "POST", body: JSON.stringify({ day: requestedDate, status: "open", notes: "Creato dalla console operativa" }) });
    currentDayId = created.id;
    currentDayStatus = created.status;
  }
  currentDayDate = requestedDate;
  updateDayFormAvailability(requestedDate, currentDayStatus);
  if (currentDayStatus !== "open") throw new Error("Operational day is closed");
  return currentDayId;
}

function activate(route) {
  const target = route || "dashboard";
  qsa(".view").forEach((view) => view.classList.toggle("active", view.id === target));
  qsa(".nav-button").forEach((button) => button.classList.toggle("active", button.dataset.route === target));
  const view = qs(`#${target}`);
  const moduleFrame = view?.querySelector(".module-iframe");
  if (moduleFrame && !moduleFrame.getAttribute("src")) {
    moduleFrame.src = `./tbops.html?m=${encodeURIComponent(moduleFrame.dataset.module)}`;
  }
  if (target === "dashboard" && token) {
    renderDashboard();
    updateCashPreview();
  }
  if (target === "master-log" && token) {
    loadAuditLog();
    loadOperations();
  }
  qs("#sectionTitle").textContent = view?.dataset.title || "Dashboard";
  qs("#sectionKicker").textContent = view?.dataset.kicker || "Operativita giornaliera";
  if (qs(".sidebar")?.classList.contains("open")) {
    setMobileMenu(false);
    qs("#sectionTitle").focus();
  }
}

const mobileMenuQuery = window.matchMedia("(max-width: 820px)");

function setMobileMenu(open) {
  const sidebar = qs(".sidebar");
  const toggle = qs("#menuToggle");
  const isOpen = mobileMenuQuery.matches && open;
  sidebar.classList.toggle("open", isOpen);
  sidebar.inert = mobileMenuQuery.matches && !isOpen;
  toggle.setAttribute("aria-expanded", String(isOpen));
  toggle.setAttribute("aria-label", isOpen ? "Chiudi menu" : "Apri menu");
  if (isOpen) sidebar.querySelector(".nav-button")?.focus();
}

function renderNav() {
  qs("#mainNav").innerHTML = navItems.map(([route, icon, label]) => `<button class="nav-button" data-route="${route}" type="button"><span class="nav-icon" aria-hidden="true">${icon}</span><span>${label}</span></button>`).join("");
  qsa(".nav-button, [data-route]").forEach((button) => button.addEventListener("click", () => activate(button.dataset.route)));
}

function renderStaticTables() {
  Object.entries(tables).forEach(([id, rows]) => {
    const el = qs(`#${id}`);
    if (!el) return;
    el.innerHTML = rows.map((row) => `<tr>${row.map((cell) => `<td>${typeof cell === "number" ? formatCurrency(cell) : cell}</td>`).join("")}</tr>`).join("");
  });
}


function downloadText(filename, text) {
  const blob = new Blob([text], { type: "text/csv;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  link.remove();
  URL.revokeObjectURL(url);
}

function reportDateRange() {
  const selected = qs("#reportDate")?.value || today;
  const period = qs("#reportPeriod")?.value || "Giornaliero";
  const date = new Date(`${selected}T00:00:00`);
  if (Number.isNaN(date.getTime())) return { day_from: selected, day_to: selected };
  let from = new Date(date);
  let to = new Date(date);
  if (period === "Settimanale") {
    const mondayOffset = (date.getDay() + 6) % 7;
    from.setDate(date.getDate() - mondayOffset);
    to = new Date(from);
    to.setDate(from.getDate() + 6);
  } else if (period === "Mensile") {
    from = new Date(date.getFullYear(), date.getMonth(), 1);
    to = new Date(date.getFullYear(), date.getMonth() + 1, 0);
  }
  const iso = (value) => {
    const year = value.getFullYear();
    const month = String(value.getMonth() + 1).padStart(2, "0");
    const day = String(value.getDate()).padStart(2, "0");
    return `${year}-${month}-${day}`;
  };
  return { day_from: iso(from), day_to: iso(to) };
}

async function exportReportCsv() {
  await ensureLogin();
  const moduleName = qs("#reportModule")?.value || "all";
  const params = new URLSearchParams(reportDateRange());
  if (moduleName !== "all") params.set("module_name", moduleName);
  const endpoint = `/reports/summary/csv?${params.toString()}`;
  const csv = await api(endpoint);
  downloadText(`palace-${moduleName}-report.csv`, csv);
}


function applyAuditFilters() {
  const area = qs("#logArea")?.value || "";
  const action = qs("#logAction")?.value || "";
  const search = (qs("#logSearch")?.value || "").trim().toLocaleLowerCase("it-IT");
  qsa("#logRows tr").forEach((row) => {
    const rowArea = row.dataset.module || "";
    const rowAction = row.dataset.action || "";
    const actionMatches = !action || (action === "tbops_save" ? rowAction.startsWith("tbops_salva") : rowAction === action);
    row.style.display = (!area || rowArea === area) && actionMatches
      && (!search || row.textContent.toLocaleLowerCase("it-IT").includes(search)) ? "" : "none";
  });
}

function renderAuditRows(audit = []) {
  const labels = { cash: "Conta Cassa", cassa: "Conta Cassa modulo", vlt: "VLT", refill: "Refill", esattore: "Esattore", bar: "Bar/POS/Sigarette", siga: "Distributore sigarette", sport: "Sport/VR/Ippica", fastbet: "Fastbet", gv: "Gratta & Vinci", spese: "Spese/Fiches" };
  const rows = audit.map((row) => {
    const table = row.entity_table || row.table_name || "-";
    const action = row.action || "-";
    const user = row.user_name || row.user_email || row.user_id || "system";
    const reference = row.module
      ? `${labels[row.module] || row.module}${row.operation_day ? ` · ${row.operation_day}` : ""} · ${row.record_id || table}`
      : row.record_id || table;
    const oldValue = row.old_value?.value ?? row.old_value?.payload ?? row.old_value ?? "-";
    const newValue = row.new_value?.value ?? row.new_value?.payload ?? row.new_value ?? "-";
    const printable = (value) => {
      const text = typeof value === "object" ? JSON.stringify(value) : String(value);
      return text.length > 140 ? `${text.slice(0, 137)}…` : text;
    };
    const revision = Number(row.new_value?.version);
    const canInspect = ["admin", "manager"].includes(currentUserRole)
      && table === "tbops_state" && typeof row.new_value?.state_sha256 === "string"
      && Number.isSafeInteger(revision) && revision > 0;
    const details = canInspect
      ? `<button class="ghost-button tbops-revision-button" type="button" data-version="${revision}" aria-label="Vedi modifiche revisione ${revision}">Vedi modifiche</button>`
      : "";
    return `<tr data-module="${escapeHtml(row.module || "")}" data-action="${escapeHtml(action)}"><td>${escapeHtml(new Date(row.created_at).toLocaleString("it-IT"))}</td><td>${escapeHtml(user)}</td><td>${escapeHtml(reference)}</td><td>${escapeHtml(action)}</td><td>${escapeHtml(printable(oldValue))}</td><td>${escapeHtml(printable(newValue))}</td><td>${details}</td></tr>`;
  }).join("") || `<tr><td colspan="7">Nessun evento nel Master Log.</td></tr>`;
  qs("#logRows").innerHTML = rows;
  applyAuditFilters();
}

function clearTbopsRevisionView() {
  ++tbopsRevisionLoadSequence;
  tbopsRevisionVersion = null;
  tbopsRevisionOffset = 0;
  qs("#tbopsRevisionDetails").hidden = true;
  qs("#tbopsRevisionStatus").textContent = "";
  qs("#tbopsRevisionRows").replaceChildren();
  qs("#tbopsRevisionPrevious").disabled = true;
  qs("#tbopsRevisionNext").disabled = true;
}

async function loadTbopsRevision() {
  if (!Number.isSafeInteger(tbopsRevisionVersion) || !["admin", "manager"].includes(currentUserRole)) return;
  const sequence = ++tbopsRevisionLoadSequence;
  const details = qs("#tbopsRevisionDetails");
  const status = qs("#tbopsRevisionStatus");
  details.hidden = false;
  status.textContent = "Caricamento modifiche…";
  try {
    const result = await api(`/tbops/revisions/${tbopsRevisionVersion}?limit=${TBOPS_REVISION_PAGE_SIZE}&offset=${tbopsRevisionOffset}`);
    if (sequence !== tbopsRevisionLoadSequence) return;
    qs("#tbopsRevisionHeading").textContent = `Modifiche della revisione ${result.version}`;
    const start = result.total_changes ? result.offset + 1 : 0;
    const end = result.offset + result.items.length;
    status.textContent = `${result.action} · ${start}–${end} di ${result.total_changes} righe modificate`;
    qs("#tbopsRevisionRows").innerHTML = result.items.map((item) => {
      const before = item.old_values == null ? "—" : JSON.stringify(item.old_values);
      const after = item.new_values == null ? "—" : JSON.stringify(item.new_values);
      return `<tr><td>${escapeHtml(item.sheet)}</td><td>${escapeHtml(item.row_number)}</td><td><pre>${escapeHtml(before)}</pre></td><td><pre>${escapeHtml(after)}</pre></td></tr>`;
    }).join("") || `<tr><td colspan="4">Nessuna riga modificata.</td></tr>`;
    qs("#tbopsRevisionPrevious").disabled = result.offset === 0;
    qs("#tbopsRevisionNext").disabled = end >= result.total_changes;
    details.focus();
  } catch (error) {
    if (sequence !== tbopsRevisionLoadSequence) return;
    status.textContent = `Modifiche non disponibili: ${friendlyApiError(error)}`;
    qs("#tbopsRevisionRows").innerHTML = "";
    qs("#tbopsRevisionPrevious").disabled = true;
    qs("#tbopsRevisionNext").disabled = true;
  }
}

async function loadAuditLog() {
  const sequence = ++auditLoadSequence;
  const sessionToken = token;
  const status = qs("#logStatus");
  try {
    const audit = await api("/audit-log");
    if (sequence !== auditLoadSequence || sessionToken !== token) return;
    renderAuditRows(audit);
    if (status) status.textContent = `${audit.length} eventi recenti · gli eventi originali restano nel database.`;
    const recentActivity = qs("#recentActivity");
    if (recentActivity) recentActivity.innerHTML = audit.slice(0, 6).map((row) => `<li><strong>${escapeHtml(row.action)}</strong><span>${escapeHtml(row.module || row.entity_table || row.table_name)} #${escapeHtml(row.record_id || "-")}</span></li>`).join("");
  } catch (error) {
    if (sequence !== auditLoadSequence || sessionToken !== token) return;
    if (status) status.textContent = `Log non disponibile: ${friendlyApiError(error)}`;
  }
}

async function loadOperations() {
  const sequence = ++operationLoadSequence;
  const status = qs("#operationStatus");
  const params = new URLSearchParams({ limit: OPERATION_PAGE_SIZE, offset: operationOffset });
  const module = qs("#operationModule")?.value;
  const day = qs("#operationDay")?.value;
  if (module) params.set("module", module);
  if (day) params.set("day", day);
  if (status) status.textContent = "Caricamento operazioni…";
  try {
    const data = await api(`/tbops/operations?${params}`);
    if (sequence !== operationLoadSequence) return;
    qs("#operationRows").innerHTML = data.items.map((row) => {
      const values = row.values.map((entry) => `<span><strong>${escapeHtml(entry.cell)}</strong> ${escapeHtml(entry.value)}</span>`).join("");
      return `<tr><td>${escapeHtml(row.day)}</td><td>${escapeHtml(row.module_label)}</td><td>${escapeHtml(row.record_id)}</td><td><details class="operation-values"><summary>${row.values.length} celle registrate</summary><div>${values}</div></details></td></tr>`;
    }).join("") || `<tr><td colspan="4">Nessuna operazione per i filtri selezionati.</td></tr>`;
    const from = data.total ? operationOffset + 1 : 0;
    const to = Math.min(operationOffset + data.items.length, data.total);
    if (status) status.textContent = `${from}–${to} di ${data.total} righe · archivio moduli versione ${data.version}.`;
    qs("#operationPrevious").disabled = operationOffset === 0;
    qs("#operationNext").disabled = operationOffset + OPERATION_PAGE_SIZE >= data.total;
  } catch (error) {
    if (sequence !== operationLoadSequence) return;
    qs("#operationRows").innerHTML = `<tr><td colspan="4">Operazioni non disponibili.</td></tr>`;
    if (status) status.textContent = friendlyApiError(error);
  }
}

function renderReportDetail(records = []) {
  const el = qs("#reportRows");
  if (!el) return;
  el.innerHTML = records.slice().reverse().slice(0, 50).map((row) => {
    return `<tr><td>${escapeHtml(row.module_label || row.module || "")}</td><td>${escapeHtml(row.day || "n.d.")}</td><td>${escapeHtml(row.indicator)}</td><td>${row.value == null ? "n.d." : formatCurrency(row.value)}</td><td>${escapeHtml(row.scope)}</td><td>${escapeHtml(String(row.record_id ?? ""))}</td></tr>`;
  }).join("") || `<tr><td colspan="6">Nessun movimento nel periodo selezionato.</td></tr>`;
}

async function fetchReportSummary(range = reportDateRange(), moduleName = qs("#reportModule")?.value || "") {
  const params = new URLSearchParams(range);
  if (moduleName) params.set("module_name", moduleName);
  return api(`/reports/summary?${params.toString()}`);
}

async function fetchExcelVltReport() {
  const selected = qs("#reportDate")?.value || today;
  return api(`/reports/excel/vlt?day=${encodeURIComponent(selected)}`);
}

async function fetchExcelSportReport() {
  const selected = qs("#reportDate")?.value || today;
  return api(`/reports/excel/sport?day=${encodeURIComponent(selected)}`);
}

async function fetchExcelBarTabacchiReport() {
  const selected = qs("#reportDate")?.value || today;
  return api(`/reports/excel/bar-tabacchi?day=${encodeURIComponent(selected)}`);
}

async function fetchExcelTrendsReport() {
  return api("/reports/excel/trends");
}

function renderExcelVltReport(report) {
  const rows = qs("#excelVltReportRows");
  const status = qs("#excelVltReportStatus");
  if (!rows || !status) return;
  const products = report?.products || [];
  const totals = report?.totals || {};
  rows.innerHTML = products.map((row) => `<tr><td>${escapeHtml(row.product)}</td><td>${formatCurrency(row.bill_in)}</td><td>${formatCurrency(row.ticket)}</td><td>${formatCurrency(row.bet)}</td></tr>`).join("")
    + `<tr><td><strong>TOT</strong></td><td><strong>${formatCurrency(totals.bill_in)}</strong></td><td><strong>${formatCurrency(totals.ticket)}</strong></td><td><strong>${formatCurrency(totals.bet)}</strong></td></tr>`
    + `<tr><td><strong>TOT. NETTO</strong></td><td><strong>${formatCurrency(totals.net)}</strong></td><td colspan="2">Bill In − Ticket</td></tr>`;
  status.textContent = report.status === "COMPLETE"
    ? `${report.day} · ${report.formula_version} · ultimo snapshot VLT`
    : `${report.day} · n.d.: manca uno snapshot VLT completo e versionato per la giornata selezionata`;
}

function renderExcelSportReport(report) {
  const rows = qs("#excelSportReportRows");
  const status = qs("#excelSportReportStatus");
  if (!rows || !status) return;
  const products = report?.products || [];
  const totals = report?.totals || {};
  rows.innerHTML = products.map((row) => `<tr><td>${escapeHtml(row.product)}</td><td>${formatCurrency(row.played)}</td><td>${formatCurrency(row.paid)}</td><td>${formatCurrency(row.net)}</td></tr>`).join("")
    + `<tr><td><strong>TOT</strong></td><td><strong>${formatCurrency(totals.played)}</strong></td><td><strong>${formatCurrency(totals.paid)}</strong></td><td><strong>${formatCurrency(totals.net)}</strong></td></tr>`;
  status.textContent = report.status === "COMPLETE"
    ? `${report.day} · ${report.formula_version} · ultimo snapshot Sport/VR/Ippica`
    : `${report.day} · n.d.: manca uno snapshot Sport/VR/Ippica completo e versionato per la giornata selezionata`;
}

function renderExcelBarTabacchiReport(report) {
  const rows = qs("#excelBarTabacchiReportRows");
  const status = qs("#excelBarTabacchiReportStatus");
  if (!rows || !status) return;
  const products = report?.products || [];
  const totals = report?.totals || {};
  rows.innerHTML = products.map((row) => `<tr><td>${escapeHtml(row.product)}</td><td>${formatCurrency(row.sold)}</td></tr>`).join("")
    + `<tr><td><strong>TOT. NETTO</strong></td><td><strong>${formatCurrency(totals.sold)}</strong></td></tr>`;
  status.textContent = report.status === "COMPLETE"
    ? `${report.day} · ${report.formula_version} · ultimo snapshot Bar/POS/Sigarette`
    : `${report.day} · n.d.: manca uno snapshot Bar/POS/Sigarette completo e versionato per la giornata selezionata`;
}

function renderExcelTrendsReport(report) {
  const container = qs("#excelTrendsReportGroups");
  const status = qs("#excelTrendsReportStatus");
  if (!container || !status) return;
  const groups = report?.groups || [];
  container.innerHTML = groups.map((group) => `
    <section class="report-trend-card">
      <h3>${escapeHtml(group.title)}</h3>
      <p class="form-note">${escapeHtml(group.source_range)}</p>
      <div class="table-wrap">
        <table>
          <thead><tr><th>Periodo</th><th>${escapeHtml(group.primary_label)}</th><th>${escapeHtml(group.secondary_label)}</th></tr></thead>
          <tbody>${(group.points || []).map((point) => `<tr><td>${escapeHtml(point.label)}</td><td>${formatCurrency(point.primary)}</td><td>${formatCurrency(point.secondary)}</td></tr>`).join("")}</tbody>
        </table>
      </div>
    </section>
  `).join("") || `<p class="form-note">Nessun andamento disponibile nello storico Excel.</p>`;
  const checksum = report?.source_import?.sha256 ? ` · checksum ${report.source_import.sha256.slice(0, 12)}…` : "";
  status.textContent = report?.status === "COMPLETE"
    ? `Storico Excel al ${String(report.as_of || "n.d.").slice(0, 10)} · ${report.formula_version}${checksum}`
    : `Andamenti incompleti: ${(report?.missing_sources || []).join(", ") || "archivio Excel non importato"}`;
}

async function renderReport() {
  const sequence = ++reportRenderSequence;
  try {
    const [summary, excelVlt, excelSport, excelBarTabacchi, excelTrends] = await Promise.all([
      fetchReportSummary(),
      fetchExcelVltReport(),
      fetchExcelSportReport(),
      fetchExcelBarTabacchiReport(),
      fetchExcelTrendsReport(),
    ]);
    if (sequence !== reportRenderSequence) return;
    renderReportMetrics(summary);
    renderReportDetail(summary.records || []);
    renderCoverageChart(summary.coverage || []);
    renderExcelVltReport(excelVlt);
    renderExcelSportReport(excelSport);
    renderExcelBarTabacchiReport(excelBarTabacchi);
    renderExcelTrendsReport(excelTrends);
  } catch (error) {
    if (sequence !== reportRenderSequence) return;
    const message = friendlyApiError(error);
    const metrics = qs("#reportMetrics");
    if (metrics) metrics.innerHTML = `<article class="metric-card"><span>Riepilogo non disponibile</span><strong>Errore</strong><em>${escapeHtml(message)}</em></article>`;
    renderReportDetail([]);
    renderCoverageChart([]);
    renderExcelVltReport({ day: qs("#reportDate")?.value || today, status: "INCOMPLETE", products: [], totals: {} });
    renderExcelSportReport({ day: qs("#reportDate")?.value || today, status: "INCOMPLETE", products: [], totals: {} });
    renderExcelBarTabacchiReport({ day: qs("#reportDate")?.value || today, status: "INCOMPLETE", products: [], totals: {} });
    renderExcelTrendsReport({ status: "INCOMPLETE", groups: [], missing_sources: [message] });
  }
}

function renderCoverageChart(coverage = []) {
  const chartRows = coverage.map((item) => [item.module_label, Number(item.records || 0)]);
  const max = Math.max(1, ...chartRows.map(([, value]) => value));
  const chartMarkup = chartRows.map(([label, value]) => `<div class="bar-row"><strong>${escapeHtml(label)}</strong><div class="bar-track"><div class="bar-fill" style="width:${value ? Math.max(8, value / max * 100) : 0}%"></div></div><span>${value} record</span></div>`).join("");
  const barChart = qs("#barChart");
  if (barChart) barChart.innerHTML = chartMarkup || `<p class="source-status">Nessun comparto disponibile.</p>`;
}

function renderReportMetrics(summary) {
  const data = summary.metrics || {};
  const vlt = data.vlt_netwin || {};
  const cash = data.cash_balanced || {};
  const esattore = data.esattore_difference || {};
  const metrics = [
    ["VLT Netwin", vlt.value == null ? "n.d." : formatCurrency(vlt.value), "Somma Decimal · ultimo snapshot per giornata"],
    ["Quadrature a zero convalidate", `${cash.count || 0}/${cash.snapshot_count || 0}`, "Solo stato esplicito BALANCED · J25 = J19 − J22"],
    ["Diff. esattore", esattore.value == null ? "n.d." : formatCurrency(esattore.value), "Somma Decimal · snapshot giornalieri"],
    ["Movimenti Spese/Fiches", data.expense_movements?.count || 0, "Registro movimenti · non sommato agli snapshot"],
    ["Moduli coperti", data.covered_modules?.count || 0, `Su ${data.covered_modules?.available || 8} comparti canonici`],
    ["Perimetro", `${summary.from} → ${summary.to}`, `${summary.formula_version} · backend`],
  ];
  qs("#reportMetrics").innerHTML = metrics.map(([label, value, hint]) => `<article class="metric-card"><span>${escapeHtml(label)}</span><strong>${escapeHtml(value)}</strong><em>${escapeHtml(hint)}</em></article>`).join("");
}

async function renderDashboard() {
  const statusList = qs("#statusList");
  if (statusList) statusList.innerHTML = [["Backend API", "Connesso", "success"], ["Sessione utente", token ? "Autenticata" : "Non attiva", token ? "success" : "warning"], ["Master Log", "Audit backend append-only", "success"], ["Excel", "Formula Conta Cassa versionata", "success"]].map(([a,b,s]) => `<li><span class="pill ${s}"></span><div><strong>${a}</strong><small>${b}</small></div></li>`).join("");
  try {
    const selectedDay = qs("#cashForm [name='gg']")?.value || today;
    const { result } = await api(`/tbops/cash-sources?day=${encodeURIComponent(selectedDay)}`);
    const available = result.available || {};
    const ready = Object.values(available).filter(Boolean).length;
    const missing = result.missing_reasons || {};
    const metrics = [
      ["Sorgenti Conta Cassa", `${ready}/${Object.keys(available).length}`, ready === Object.keys(available).length ? "Sorgenti della giornata complete" : "Verifica i prerequisiti mancanti nella Conta Cassa"],
      ["VLT da Esattore", available.M13 ? formatCurrency(result.cells.M13) : "n.d.", available.M13 ? "Saldo del nuovo modulo Esattore" : (missing.M13 || "Sorgente incompleta")],
      ["Sport/VR/Ippica", available.M17 ? formatCurrency(result.cells.M17) : "n.d.", available.M17 ? "Saldo del nuovo modulo Sport" : (missing.M17 || "Sorgente incompleta")],
      ["Giornata", result.day || selectedDay, currentDayId && currentDayDate === selectedDay ? `ID ${currentDayId}` : "da aprire"],
    ];
    const metricGrid = qs("#metricGrid");
    if (metricGrid) metricGrid.innerHTML = metrics.map(([label, value, hint]) => `<article class="metric-card"><span>${escapeHtml(label)}</span><strong>${escapeHtml(value)}</strong><em>${escapeHtml(hint)}</em></article>`).join("");
  } catch (error) {
    const metricGrid = qs("#metricGrid");
    if (metricGrid) metricGrid.innerHTML = `<article class="metric-card"><span>KPI backend</span><strong>Non disponibili</strong><em>${escapeHtml(friendlyApiError(error))}</em></article>`;
  }
}

function readNumber(form, name) {
  return Number(new FormData(form).get(name) || 0);
}

function controlValue(control) {
  return control.type === "checkbox" ? control.checked : control.value;
}

async function appendUiAudit(action, section, field, oldValue, newValue, metadata = {}) {
  try {
    await ensureLogin();
    await api("/audit-events", {
      method: "POST",
      body: JSON.stringify({ action, section, field, old_value: oldValue, new_value: newValue, metadata }),
    });
  } catch (error) {
    console.warn("Audit UI non registrato", error);
  }
}

function registerApplicationAudit() {
  document.addEventListener("focusin", (event) => {
    const control = event.target.closest?.(".editable-cell");
    if (control) fieldInitialValues.set(control, controlValue(control));
  });
  document.addEventListener("change", (event) => {
    if (!token || event.target.closest("#loginGate")) return;
    const control = event.target.closest(".editable-cell");
    if (!control) return;
    const oldValue = fieldInitialValues.has(control) ? fieldInitialValues.get(control) : null;
    const newValue = controlValue(control);
    const field = control.name || control.id || control.dataset.cashSetting || control.dataset.setting || control.dataset.label || "campo";
    appendUiAudit("cell_change", control.closest(".view")?.id || "app", field, oldValue, newValue, { label: control.dataset.label || "" });
    fieldInitialValues.set(control, newValue);
  });
  document.addEventListener("click", (event) => {
    if (!token || event.target.closest("#loginGate")) return;
    const control = event.target.closest(".editable-cell");
    if (control) {
      const field = control.name || control.id || control.dataset.cashSetting || control.dataset.setting || control.dataset.label || "campo";
      appendUiAudit("cell_click", control.closest(".view")?.id || "app", field, controlValue(control), controlValue(control), { label: control.dataset.label || "" });
      return;
    }
    const action = event.target.closest("[data-route], button[type='submit']");
    if (action) appendUiAudit("section_click", action.closest(".view")?.id || "navigation", action.dataset.route || action.textContent.trim(), null, action.textContent.trim());
  });
}

function cashFields(form = qs("#cashForm")) {
  const fd = new FormData(form);
  return Object.fromEntries(Object.entries(CASH_FIELD_MAP).map(([name, coordinate]) => [coordinate, fd.get(name) || "0"]));
}

function applyCashCalculation(result) {
  const cells = result.cells || {};
  const computed = result.computed || {};
  qs("#cashTotal").textContent = formatCurrency(computed.cash_total);
  qs("#cashExpected").textContent = formatCurrency(computed.expected_total);
  qs("#cashDiff").textContent = formatCurrency(computed.difference);
  qs("#coinTotal").textContent = formatCurrency(computed.total_coins);
  qs("#banknoteTotal").textContent = formatCurrency(computed.total_banknotes);
  Object.entries(CASH_LINE_OUTPUTS).forEach(([coordinate, name]) => {
    const output = qs(`[data-line="${name}"]`);
    if (output) output.textContent = formatCurrency(cells[coordinate]);
  });
  const readonlyMap = {
    drawer_verifica_sigarette: "L12", drawer_vlt: "M13", drawer_sigarette: "M14", drawer_bar: "M15",
    drawer_fastbet: "M16", drawer_sport_vr_ippica: "M17", drawer_fondo_cassa: "M19", drawer_da_versare: "M20",
    drawer_fiches: "M21", drawer_conta_spese: "M22", drawer_conta_refill: "M23", drawer_stefano: "M24",
    drawer_problemi_tecnici: "M25", drawer_sovvenzione_sede: "M26", formula_u17: "U17",
  };
  Object.entries(readonlyMap).forEach(([name, coordinate]) => {
    const output = qs(`[data-readonly="${name}"]`);
    if (output) output.textContent = formatCurrency(cells[coordinate]);
  });
  qsa("[data-cell]").forEach((output) => { output.textContent = formatCurrency(cells[output.dataset.cell]); });
  const quadrature = qs(".cash-totals .quadrature");
  quadrature?.classList.toggle("is-balanced", result.status === "BALANCED");
  quadrature?.classList.toggle("is-unbalanced", result.status === "UNBALANCED");
  quadrature?.classList.toggle("is-incomplete", result.status === "INCOMPLETE");
  const warning = qs("#cashSourceWarning");
  if (warning) {
    warning.hidden = !result.missing_sources?.length;
    warning.textContent = result.missing_sources?.length ? `Calcolo incompleto. Sorgenti mancanti: ${result.missing_sources.join("; ")}` : "";
  }
  renderCashPrerequisites(result);
}

function renderCashPrerequisites(result) {
  const rows = qs("#cashPrerequisitesRows");
  const summary = qs("#cashPrerequisitesSummary");
  const details = qs("#cashPrerequisites");
  if (!rows || !summary || !details) return;
  const missing = new Map((result.missing_sources || []).map((item) => {
    const separator = item.indexOf(":");
    return separator < 0 ? [item, item] : [item.slice(0, separator), item.slice(separator + 1).trim()];
  }));
  rows.innerHTML = Object.entries(CASH_PREREQUISITES).map(([coordinate, label]) => {
    const reason = missing.get(coordinate);
    const value = result.cells?.[coordinate];
    const provenance = result.source_provenance?.[coordinate];
    const origin = reason
      ? (reason.includes("impostazione") ? `Admin · ${reason}` : `Modulo · ${reason}`)
      : provenance || "Sorgente convalidata";
    return `<tr><td>${coordinate}</td><td>${escapeHtml(label)}</td><td>${value == null ? "n.d." : formatCurrency(value)}</td><td>${escapeHtml(origin)}</td><td><span class="pill ${reason ? "warning" : "success"}">${reason ? "MANCANTE" : "PRONTO"}</span></td></tr>`;
  }).join("");
  const missingCount = missing.size;
  summary.textContent = missingCount
    ? `Prerequisiti quadratura · ${missingCount} mancanti · stato INCOMPLETE`
    : `Prerequisiti quadratura completi · stato ${result.status}`;
  details.classList.toggle("is-complete", missingCount === 0);
}

async function updateCashPreview() {
  const form = qs("#cashForm");
  if (!form || !token) return;
  clearTimeout(cashPreviewTimer);
  cashPreviewTimer = setTimeout(async () => {
    try {
      const dayId = await ensureOperationalDay(form.elements.gg.value || today);
      const result = await api("/cash/preview", { method: "POST", body: JSON.stringify({ operational_day_id: dayId, fields: cashFields(form) }) });
      applyCashCalculation(result);
      qs("#cashSaveStatus").textContent = "Modifiche non salvate";
    } catch (error) {
      qs("#cashSaveStatus").textContent = "Calcolo rifiutato";
      const warning = qs("#cashSourceWarning");
      if (warning) { warning.hidden = false; warning.textContent = error.message; }
    }
  }, 180);
}

async function saveCash(event) {
  event.preventDefault();
  await ensureLogin();
  const form = event.currentTarget;
  const dayId = await ensureOperationalDay(form.elements.gg.value || today);
  qs("#cashSaveStatus").textContent = "Salvataggio…";
  const saved = await api("/cash", { method: "POST", body: JSON.stringify({ operational_day_id: dayId, payload: { expected_version: cashVersion, shift: "giorno", fields: cashFields(form) } }) });
  const payload = payloadOf(saved);
  cashVersion = Number(payload.version || cashVersion + 1);
  applyCashCalculation(payload);
  qs("#cashSaveStatus").textContent = `Salvato · versione ${cashVersion}`;
  await refreshApiData();
  activate("dashboard");
}

function vltInputPayload(form) {
  const fd = new FormData(form);
  const value = (name) => fd.get(name) || "0";
  return {
    providers: {
      novomatic: {
        before: { bill_in: value("novomatic_before_bill_in"), total_payout: value("novomatic_before_total_payout"), bet: value("novomatic_before_bet") },
        after: { bill_in: value("novomatic_after_bill_in"), total_payout: value("novomatic_after_total_payout"), bet: value("novomatic_after_bet") },
      },
      spielo: {
        before: { incasso_den: value("spielo_before_incasso_den"), paga: value("spielo_before_paga") },
        after: { incasso_den: value("spielo_after_incasso_den"), paga: value("spielo_after_paga") },
      },
      inspired: {
        before: { banconote_in: value("inspired_before_banconote_in"), biglietti_riscossi: value("inspired_before_biglietti_riscossi"), bet: value("inspired_before_bet") },
        after: { banconote_in: value("inspired_after_banconote_in"), biglietti_riscossi: value("inspired_after_biglietti_riscossi"), bet: value("inspired_after_bet") },
      },
      wmg: {
        before: { note_in: value("wmg_before_note_in"), total_paid: value("wmg_before_total_paid"), total_bet: value("wmg_before_total_bet") },
        after: { note_in: value("wmg_after_note_in"), total_paid: value("wmg_after_total_paid"), total_bet: value("wmg_after_total_bet") },
      },
      ares: {
        before: { bill_in: value("ares_before_bill_in"), redeemed_tickets: value("ares_before_redeemed_tickets"), total_bet: value("ares_before_total_bet") },
        after: { bill_in: value("ares_after_bill_in"), redeemed_tickets: value("ares_after_redeemed_tickets"), total_bet: value("ares_after_total_bet") },
      },
    },
    notes: fd.get("notes") || "",
  };
}

function applyVltCalculation(result) {
  const computed = result.computed || {};
  const netwin = computed.netwin === null || computed.netwin === undefined ? "n.d." : formatCurrency(computed.netwin);
  qs("#vltNetPreview").textContent = `Esattore ${formatCurrency(computed.total_for_esattore)} · Netwin ${netwin}`;
  const source = qs("#vltSourceStatus");
  if (source) {
    const previousDay = result.previous_day_after?.operational_day;
    source.textContent = result.status === "COMPLETE"
      ? `Dopo cut-off precedente acquisito automaticamente dal ${previousDay}.`
      : `Netwin incompleto: ${result.missing_sources?.join("; ") || "manca la lettura VLT precedente"}.`;
    source.classList.toggle("is-warning", result.status !== "COMPLETE");
  }
}

function updateVltPreview() {
  const form = qs("#vltForm");
  if (!form || !token) return;
  clearTimeout(vltPreviewTimer);
  vltPreviewTimer = setTimeout(async () => {
    try {
      const dayId = await ensureOperationalDay(form.elements.gg.value || today);
      const result = await api("/vlt/preview", {
        method: "POST",
        body: JSON.stringify({ operational_day_id: dayId, payload: vltInputPayload(form) }),
      });
      applyVltCalculation(result);
    } catch (error) {
      const source = qs("#vltSourceStatus");
      if (source) { source.textContent = `Calcolo VLT rifiutato: ${error.message}`; source.classList.add("is-warning"); }
    }
  }, 180);
}

async function saveVlt(event) {
  event.preventDefault();
  await ensureLogin();
  const form = event.currentTarget;
  const dayId = await ensureOperationalDay(form.elements.gg.value || today);
  const saved = await api("/vlt", { method: "POST", body: JSON.stringify({ operational_day_id: dayId, payload: vltInputPayload(form) }) });
  applyVltCalculation(payloadOf(saved));
  await refreshApiData();
  activate("vlt");
}

function payloadOf(row) {
  if (typeof row.payload !== "string") return row.payload || {};
  try {
    return JSON.parse(row.payload || "{}");
  } catch (_error) {
    return {};
  }
}

function renderCashRows(rows) {
  const el = qs("#cashRows");
  if (!el) return;
  el.innerHTML = [...rows].reverse().slice(0, 8).map((row) => {
    const p = payloadOf(row);
    const computed = p.computed || {};
    return `<tr><td>${escapeHtml(p.date || row.day || today)}</td><td>${formatCurrency(computed.cash_total ?? p.totale_contato)}</td><td>${formatCurrency(computed.expected_total ?? p.totale_atteso)}</td><td>${formatCurrency(computed.difference ?? p.differenza)}</td><td>${escapeHtml(p.status || "Storico non versionato")}</td></tr>`;
  }).join("") || `<tr><td colspan="5">Nessuna conta cassa registrata.</td></tr>`;
}

function renderVltRows(rows) {
  const el = qs("#vltRows");
  if (!el) return;
  el.innerHTML = [...rows].reverse().slice(0, 12).map((row) => {
    const p = payloadOf(row);
    const c = p.computed || {};
    return `<tr><td>${escapeHtml(p.provider || "multi-provider")}</td><td>${formatCurrency(p.bill_in ?? c.total_inserted)}</td><td>${formatCurrency(p.total_payout ?? c.total_paid)}</td><td>${formatCurrency(p.bet ?? c.total_bet)}</td><td>${formatCurrency(c.total_for_esattore ?? p.incasso ?? row.amount)}</td><td>Netwin ${formatCurrency(c.netwin)}</td></tr>`;
  }).join("") || `<tr><td colspan="6">Nessuna lettura VLT registrata.</td></tr>`;
}


function sportInputPayload(form) {
  const fd = new FormData(form);
  const value = (name) => fd.get(name) || "0";
  return {
    operator_previous: value("operator_previous"),
    operator_current: value("operator_current"),
    sport_net: value("sport_net"),
    sport_paid: value("sport_paid"),
    virtual_net: value("virtual_net"),
    virtual_paid: value("virtual_paid"),
    ippica_net: value("ippica_net"),
    ippica_paid: value("ippica_paid"),
    reference: fd.get("reference") || "",
    notes: fd.get("notes") || "",
  };
}

function applySportCalculation(result) {
  const computed = result.computed || {};
  qs("#sportCalculatedPreview").textContent = formatCurrency(computed.calculated_balance);
  qs("#sportReportedPreview").textContent = formatCurrency(computed.sport_balance);
  qs("#sportDeltaPreview").textContent = formatCurrency(computed.virtual_ippica_balance);
  qs("#sportOperatorPreview").textContent = formatCurrency(computed.operator_balance);
  const check = qs("#sportCheckPreview");
  if (check) {
    check.textContent = result.status === "COMPLETE" ? "DISPONIBILE PER ESATTORE" : "INCOMPLETO";
    check.dataset.state = result.status || "INCOMPLETE";
  }
  const version = qs("#sportFormulaVersion");
  if (version) version.textContent = result.sport_formula_version || "Formula non versionata";
  const source = qs("#sportSourceStatus");
  if (source) {
    source.textContent = result.status === "COMPLETE"
      ? `Giornaliero F ${formatCurrency(computed.balance_for_esattore)} pronto per Esattore J. I dati I:W restano informativi.`
      : `Calcolo F incompleto: ${(result.missing_sources || []).join("; ") || "manca la giornata precedente"}.`;
    source.classList.toggle("is-warning", result.status !== "COMPLETE");
  }
}

function updateSportPreview() {
  const form = qs("#sportForm");
  if (!form || !token) return;
  clearTimeout(sportPreviewTimer);
  sportPreviewTimer = setTimeout(async () => {
    try {
      const dayId = await ensureOperationalDay(form.elements.gg.value || today);
      const result = await api("/sport/preview", {
        method: "POST",
        body: JSON.stringify({ operational_day_id: dayId, payload: sportInputPayload(form) }),
      });
      applySportCalculation(result);
    } catch (error) {
      const source = qs("#sportSourceStatus");
      if (source) { source.textContent = `Calcolo Sport rifiutato: ${error.message}`; source.classList.add("is-warning"); }
    }
  }, 180);
}

async function saveSport(event) {
  event.preventDefault();
  await ensureLogin();
  const form = event.currentTarget;
  const dayId = await ensureOperationalDay(form.elements.gg.value || today);
  const saved = await api("/sport", { method: "POST", body: JSON.stringify({ operational_day_id: dayId, payload: sportInputPayload(form) }) });
  applySportCalculation(payloadOf(saved));
  await refreshApiData();
  activate("sport");
}

function fastbetInputPayload(form) {
  const fd = new FormData(form);
  return {
    ricarica: fd.get("ricarica") || "0",
    prelievo: fd.get("prelievo") || "0",
    versamento: fd.get("versamento") || "0",
    ticket_vlt_stampati: fd.get("ticket_vlt_stampati") || "0",
    reference: fd.get("reference") || "",
    notes: fd.get("notes") || "",
  };
}

function applyFastbetCalculation(payload) {
  const computed = payload.computed || {};
  const totals = payload.excel_totals || {};
  qs("#fastbetFormulaVersion").textContent = payload.fastbet_formula_version || "Formula non disponibile";
  qs("#fastbetDifferencePreview").textContent = formatCurrency(computed.daily_difference);
  qs("#fastbetDailyPreview").textContent = formatCurrency(computed.daily_balance);
  qs("#fastbetBalancePreview").textContent = formatCurrency(computed.drawer_balance ?? totals.H384);
  qs("#fastbetTicketsPreview").textContent = formatCurrency(computed.tickets_printed_total ?? totals.J384);
  const source = qs("#fastbetSourceStatus");
  source.textContent = payload.status || "INCOMPLETE";
  source.classList.toggle("is-warning", payload.status !== "COMPLETE");
}

function updateFastbetPreview() {
  const form = qs("#fastbetForm");
  if (!form) return;
  clearTimeout(fastbetPreviewTimer);
  fastbetPreviewTimer = setTimeout(async () => {
    try {
      if (!token) return;
      const dayId = await ensureOperationalDay(form.elements.gg.value || today);
      const preview = await api("/fastbet/preview", {
        method: "POST",
        body: JSON.stringify({ operational_day_id: dayId, payload: fastbetInputPayload(form) }),
      });
      applyFastbetCalculation(preview);
    } catch (error) {
      const source = qs("#fastbetSourceStatus");
      source.textContent = `Calcolo Fastbet rifiutato: ${error.message}`;
      source.classList.add("is-warning");
    }
  }, 180);
}

async function saveFastbet(event) {
  event.preventDefault();
  await ensureLogin();
  const form = event.currentTarget;
  const dayId = await ensureOperationalDay(form.elements.gg.value || today);
  const saved = await api("/fastbet", {
    method: "POST",
    body: JSON.stringify({ operational_day_id: dayId, payload: fastbetInputPayload(form) }),
  });
  applyFastbetCalculation(payloadOf(saved));
  await refreshApiData();
  activate("fastbet");
}

function renderSportRows(rows) {
  const el = qs("#sportRows");
  if (!el) return;
  el.innerHTML = [...rows].reverse().slice(0, 12).map((row) => {
    const p = payloadOf(row);
    const computed = p.computed || {};
    return `<tr><td>${escapeHtml(p.gg || today)}</td><td>${formatCurrency(computed.operator_balance ?? row.amount)}</td><td>${formatCurrency(computed.calculated_balance)}</td><td>${formatCurrency(p.previous_operator_current)}</td><td>${escapeHtml(p.status || "-")}</td></tr>`;
  }).join("") || `<tr><td colspan="5">Nessun record Sport/VR/Ippica registrato.</td></tr>`;
}

function renderFastbetRows(rows) {
  const el = qs("#fastbetRows");
  if (!el) return;
  el.innerHTML = [...rows].reverse().slice(0, 12).map((row) => {
    const p = payloadOf(row);
    const raw = p.raw_inputs || {};
    return `<tr><td>${escapeHtml(p.gg || p.date || today)}</td><td>${formatCurrency(raw.ricarica)}</td><td>${formatCurrency(raw.prelievo)}</td><td>${formatCurrency(raw.versamento)}</td><td>${formatCurrency(p.excel_totals?.H384)}</td><td>${escapeHtml(p.status || "-")}</td></tr>`;
  }).join("") || `<tr><td colspan="6">Nessuno snapshot Fastbet registrato.</td></tr>`;
}


function esattoreInputPayload(form) {
  const fd = new FormData(form);
  const value = (name) => fd.get(name) || "0";
  return {
    versa_bar: value("versa_bar"),
    refill_slot: value("refill_slot"),
    versa_online: value("versa_online"),
    versato_vlt: value("versato_vlt"),
    versato_sport: value("versato_sport"),
    varie: value("varie"),
    bonifico_sport_1: value("bonifico_sport_1"),
    bonifico_sport_2: value("bonifico_sport_2"),
    bonifico_vlt_1: value("bonifico_vlt_1"),
    bonifico_vlt_2: value("bonifico_vlt_2"),
    esattore: fd.get("esattore") || "",
    ora: fd.get("ora") || "",
    sigillo: fd.get("sigillo") || "",
    firma: fd.get("firma") || "richiesta",
    notes: fd.get("notes") || "",
  };
}

function applyEsattoreCalculation(result) {
  const cells = result.excel_cells || {};
  const totals = result.excel_totals || {};
  const outputMap = { C: "#esattoreC", H: "#esattoreH", I: "#esattoreI", J: "#esattoreJ", K: "#esattoreK", L: "#esattoreL", M: "#esattoreM", N: "#esattoreN" };
  Object.entries(outputMap).forEach(([coordinate, selector]) => {
    const output = qs(selector);
    if (output) output.textContent = formatCurrency(cells[coordinate]);
  });
  const vltResidual = qs("#esattoreResiduoVlt");
  const sportResidual = qs("#esattoreResiduoSport");
  if (vltResidual) vltResidual.textContent = formatCurrency(totals.W384);
  if (sportResidual) sportResidual.textContent = formatCurrency(totals.V384);
  const version = qs("#esattoreFormulaVersion");
  if (version) version.textContent = result.esattore_formula_version || "Formula non versionata";
  const source = qs("#esattoreSourceStatus");
  if (source) {
    const missing = result.missing_sources || [];
    source.textContent = result.status === "COMPLETE"
      ? "Sorgenti e cumulativi convalidati. I residui alimentano automaticamente la Conta Cassa."
      : `Riconciliazione incompleta: ${missing.slice(0, 4).join("; ") || "storico non convalidato"}.`;
    source.classList.toggle("is-warning", result.status !== "COMPLETE");
  }
}

function updateEsattorePreview() {
  const form = qs("#esattoreForm");
  if (!form || !token) return;
  clearTimeout(esattorePreviewTimer);
  esattorePreviewTimer = setTimeout(async () => {
    try {
      const dayId = await ensureOperationalDay(form.elements.gg.value || today);
      const result = await api("/esattore/preview", {
        method: "POST",
        body: JSON.stringify({ operational_day_id: dayId, payload: esattoreInputPayload(form) }),
      });
      applyEsattoreCalculation(result);
    } catch (error) {
      const source = qs("#esattoreSourceStatus");
      if (source) { source.textContent = `Calcolo Esattore rifiutato: ${error.message}`; source.classList.add("is-warning"); }
    }
  }, 180);
}

async function saveEsattore(event) {
  event.preventDefault();
  await ensureLogin();
  const form = event.currentTarget;
  const dayId = await ensureOperationalDay(form.elements.gg.value || today);
  const saved = await api("/esattore", { method: "POST", body: JSON.stringify({ operational_day_id: dayId, payload: esattoreInputPayload(form) }) });
  applyEsattoreCalculation(payloadOf(saved));
  await refreshApiData();
  activate("esattore");
}

function addRefillOperation(values = {}) {
  const body = qs("#refillOperationRows");
  if (!body) return;
  const defaultOperator = qs("#refillForm [name='default_operator']")?.value || "";
  const row = document.createElement("tr");
  row.dataset.refillRow = "true";
  row.innerHTML = `
    <td><select data-field="type"><option value="ISSUED">Fatto</option><option value="RECEIVED">Ricevuto</option></select></td>
    <td><input class="editable-cell" data-field="machine_code" list="awpMachineOptions" required /></td>
    <td><input class="editable-cell" data-field="operator" required /></td>
    <td><input class="editable-cell refill-amount" data-field="amount" type="number" min="0.01" step="0.01" required /></td>
    <td><button class="icon-button refill-remove" type="button" aria-label="Rimuovi movimento">×</button></td>`;
  row.querySelector('[data-field="type"]').value = values.type || "ISSUED";
  row.querySelector('[data-field="machine_code"]').value = values.machine_code || "";
  row.querySelector('[data-field="operator"]').value = values.operator || defaultOperator;
  row.querySelector('[data-field="amount"]').value = values.amount || "";
  row.querySelector(".refill-remove").addEventListener("click", () => {
    row.remove();
    if (!body.children.length) addRefillOperation();
    updateRefillPreview();
  });
  body.appendChild(row);
}

function refillInputPayload(form = qs("#refillForm")) {
  const operations = qsa("#refillOperationRows [data-refill-row]").map((row) => ({
    type: row.querySelector('[data-field="type"]').value,
    machine_code: row.querySelector('[data-field="machine_code"]').value.trim(),
    operator: row.querySelector('[data-field="operator"]').value.trim(),
    amount: row.querySelector('[data-field="amount"]').value,
  }));
  return { operations, notes: form?.elements.notes?.value || "" };
}

function localRefillTotals(payload) {
  return payload.operations.reduce((totals, operation) => {
    const amount = Number(operation.amount || 0);
    if (operation.type === "RECEIVED") totals.received += amount;
    else totals.issued += amount;
    return totals;
  }, { issued: 0, received: 0 });
}

function applyRefillCalculation(result) {
  const issued = result.excel_cells?.D ?? result.raw_totals?.issued;
  const received = result.excel_cells?.E ?? result.raw_totals?.received;
  const balance = result.excel_cells?.F ?? result.computed?.daily_balance;
  qs("#refillIssuedPreview").textContent = formatCurrency(issued);
  qs("#refillReceivedPreview").textContent = formatCurrency(received);
  qs("#refillBalancePreview").textContent = formatCurrency(balance);
  qs("#refillDiffPreview").textContent = formatCurrency(balance);
  qs("#refillM23Preview").textContent = result.cash_cells?.M23 === undefined ? "n.d." : formatCurrency(result.cash_cells.M23);
  const source = qs("#refillSourceStatus");
  if (source) {
    source.textContent = result.status === "COMPLETE"
      ? "Fonte convalidata · F = FATTI − RICEVUTI · M23 pubblicato dal server"
      : `Riconciliazione incompleta: ${(result.missing_sources || []).join("; ")}`;
    source.classList.toggle("is-warning", result.status !== "COMPLETE");
  }
}

function updateRefillPreview() {
  const form = qs("#refillForm");
  if (!form) return;
  const payload = refillInputPayload(form);
  const totals = localRefillTotals(payload);
  const balance = totals.issued - totals.received;
  qs("#refillIssuedPreview").textContent = formatCurrency(totals.issued);
  qs("#refillReceivedPreview").textContent = formatCurrency(totals.received);
  qs("#refillBalancePreview").textContent = formatCurrency(balance);
  qs("#refillDiffPreview").textContent = formatCurrency(balance);
  const complete = payload.operations.length > 0 && payload.operations.every((operation) =>
    operation.machine_code && operation.operator && Number(operation.amount) > 0
  );
  if (!complete || !token) return;
  clearTimeout(refillPreviewTimer);
  refillPreviewTimer = setTimeout(async () => {
    try {
      const dayId = await ensureOperationalDay(form.elements.gg.value || today);
      const result = await api("/refill/preview", {
        method: "POST",
        body: JSON.stringify({ operational_day_id: dayId, payload }),
      });
      applyRefillCalculation(result);
    } catch (error) {
      const source = qs("#refillSourceStatus");
      if (source) { source.textContent = `Calcolo Refill rifiutato: ${error.message}`; source.classList.add("is-warning"); }
    }
  }, 180);
}

async function saveRefill(event) {
  event.preventDefault();
  await ensureLogin();
  const form = event.currentTarget;
  try {
    const dayId = await ensureOperationalDay(form.elements.gg.value || today);
    const payload = refillInputPayload(form);
    const saved = await api("/awp/refills", {
      method: "POST",
      body: JSON.stringify({ operational_day_id: dayId, payload }),
    });
    applyRefillCalculation(payloadOf(saved));
    await refreshApiData();
    activate("refill");
  } catch (error) {
    const source = qs("#refillSourceStatus");
    if (source) { source.textContent = `Salvataggio Refill rifiutato: ${error.message}`; source.classList.add("is-warning"); }
  }
}

function renderAwpMachines(machines) {
  awpMachines = machines;
  const options = qs("#awpMachineOptions");
  if (options) options.innerHTML = machines.map((machine) =>
    `<option value="${escapeHtml(machine.machine_code)}">${escapeHtml(machine.location || "")}</option>`
  ).join("");
  const status = qs("#awpMachineStatus");
  if (status) {
    status.textContent = machines.length
      ? `${machines.length} macchine attive: ${machines.slice(0, 8).map((machine) => machine.machine_code).join(", ")}`
      : "Nessuna macchina attiva. Registrane una prima del movimento.";
    status.classList.remove("is-warning");
  }
}

async function loadAwpMachines() {
  const machines = await api("/awp/machines").catch(() => []);
  renderAwpMachines(machines);
}

async function saveAwpMachine(event) {
  event.preventDefault();
  await ensureLogin();
  const form = event.currentTarget;
  const status = qs("#awpMachineStatus");
  try {
    await api("/awp/machines", {
      method: "POST",
      body: JSON.stringify({
        machine_code: form.elements.machine_code.value.trim(),
        location: form.elements.location.value.trim(),
        active: true,
      }),
    });
    form.reset();
    await loadAwpMachines();
  } catch (error) {
    if (status) { status.textContent = `Registrazione macchina rifiutata: ${error.message}`; status.classList.add("is-warning"); }
  }
}

function computeSpese(form) {
  const fd = new FormData(form);
  const tipo = fd.get("tipo") || "expense_outflow";
  const amount = Number(fd.get("amount") || 0);
  const isChips = tipo.startsWith("fiches_");
  const payload = isChips
    ? { movement_type: tipo === "fiches_balance" ? "BALANCE" : "REIMBURSEMENT", amount, description: fd.get("description") || "", source_ref: fd.get("document") || "", operator: fd.get("operator") || "" }
    : { direction: tipo === "expense_inflow" ? "INFLOW" : "OUTFLOW", category: fd.get("categoria") || "REAL_EXPENSE", amount, description: fd.get("description") || "", cash_account: fd.get("cash_account") || "cassa_principale", document: fd.get("document") || "", operator: fd.get("operator") || "" };
  return { gg: fd.get("gg") || today, tipo, amount, recordKind: isChips ? "CHIPS_MOVEMENT" : "EXPENSE_ENTRY", payload };
}

function updateSpesePreview() {
  const form = qs("#speseForm");
  if (!form) return;
  const data = computeSpese(form);
  const sign = data.tipo === "expense_outflow" || data.tipo === "fiches_reimbursement" ? "−" : "+";
  qs("#speseAmountPreview").textContent = `${sign} ${formatCurrency(data.amount)}`;
  const isChips = data.recordKind === "CHIPS_MOVEMENT";
  form.elements.categoria.disabled = isChips;
  form.elements.cash_account.disabled = isChips;
}

async function saveSpese(event) {
  event.preventDefault();
  await ensureLogin();
  const form = event.currentTarget;
  const status = qs("#expensesStatus");
  try {
    const dayId = await ensureOperationalDay(form.elements.gg.value || today);
    const data = computeSpese(form);
    const endpoint = data.recordKind === "CHIPS_MOVEMENT" ? "/chips/movements" : "/expenses/entries";
    await api(endpoint, { method: "POST", body: JSON.stringify({ operational_day_id: dayId, payload: data.payload }) });
    if (status) { status.textContent = "Movimento registrato e tracciato nel Master Log."; status.classList.remove("is-warning"); }
    await refreshApiData();
    activate("spese");
  } catch (error) {
    if (status) { status.textContent = `Registrazione rifiutata: ${error.message}`; status.classList.add("is-warning"); }
  }
}

async function loadExpensesSummary() {
  const status = qs("#expensesStatus");
  const through = currentDayDate || today;
  const from = `${through.slice(0, 4)}-01-01`;
  try {
    const summary = await api(`/expenses/summary?from=${encodeURIComponent(from)}&to=${encodeURIComponent(through)}`);
    const totals = summary.totals || {};
    const cells = summary.cash_cells || {};
    qs("#expensesOutflowPreview").textContent = totals.outflows == null ? "n.d." : formatCurrency(totals.outflows);
    qs("#expensesInflowPreview").textContent = totals.inflows == null ? "n.d." : formatCurrency(totals.inflows);
    qs("#expensesM21Preview").textContent = cells.M21 == null ? "n.d." : formatCurrency(cells.M21);
    qs("#expensesM22Preview").textContent = cells.M22 == null ? "n.d." : formatCurrency(cells.M22);
    if (status) {
      const details = (summary.missing_sources || []).join(" · ");
      const dispositions = summary.dispositions || {};
      const quarantineNote = dispositions.quarantined_legacy_records
        ? ` · ${dispositions.quarantined_legacy_records} legacy in quarantena e fuori dai calcoli`
        : "";
      status.textContent = `${summary.status} · ${summary.record_count} movimenti${quarantineNote}${details ? ` · ${details}` : ""}`;
      status.classList.toggle("is-warning", summary.status !== "COMPLETE");
    }
  } catch (error) {
    if (status) { status.textContent = `Riepilogo non disponibile: ${error.message}`; status.classList.add("is-warning"); }
  }
}

function renderEsattoreRows(rows) {
  const el = qs("#esattoreRows");
  if (!el) return;
  const ordered = [...rows].reverse();
  el.innerHTML = ordered.slice(0, 12).map((row) => {
    const p = payloadOf(row);
    const amount = Number(row.amount ?? p.computed?.versato_corrente ?? 0);
    return `<tr><td>${escapeHtml(p.gg || today)}</td><td>${escapeHtml(p.esattore || "-")}</td><td>${escapeHtml(p.ora || "-")}</td><td>${formatCurrency(amount)}</td><td>${escapeHtml(p.firma || "-")}</td></tr>`;
  }).join("") || `<tr><td colspan="5">Nessuno snapshot Esattore registrato.</td></tr>`;
  const totalEl = qs("#esattoreTotal");
  if (totalEl) totalEl.textContent = ordered[0] ? (payloadOf(ordered[0]).status || "Storico") : "Nessun dato";
}

function renderRefillRows(rows) {
  const el = qs("#refillRows");
  if (!el) return;
  el.innerHTML = [...rows].reverse().slice(0, 12).map((row) => {
    const p = payloadOf(row);
    if (p.refill_formula_version !== "refill-excel-2026-v1") {
      return `<tr><td>${escapeHtml(p.gg || p.date || today)}</td><td colspan="3">Storico prototipale non convalidato</td><td>n.d.</td></tr>`;
    }
    const operations = p.raw_inputs?.operations || p.operations || [];
    const issued = p.excel_cells?.D ?? p.raw_totals?.issued;
    const received = p.excel_cells?.E ?? p.raw_totals?.received;
    const balance = p.excel_cells?.F ?? p.computed?.daily_balance;
    return `<tr><td>${escapeHtml(p.gg || p.date || today)}</td><td>${escapeHtml(operations.length || "-")}</td><td>${formatCurrency(issued)}</td><td>${formatCurrency(received)}</td><td>${formatCurrency(balance)}</td></tr>`;
  }).join("") || `<tr><td colspan="5">Nessuno snapshot Refill registrato.</td></tr>`;
}

function renderSpeseRows(rows) {
  const el = qs("#fichesRows");
  if (!el) return;
  el.innerHTML = [...rows].reverse().slice(0, 12).map((row) => {
    const p = payloadOf(row);
    if (p.expenses_formula_version !== "expenses-fiches-excel-2026-v1") {
      return `<tr><td>${escapeHtml(row.day || p.gg || today)}</td><td colspan="5">Storico prototipale non convalidato</td><td>n.d.</td></tr>`;
    }
    const raw = p.raw_input || p;
    const computed = p.computed || {};
    const kind = p.record_kind;
    const label = kind === "CHIPS_MOVEMENT" ? `FICHES · ${raw.movement_type}` : `${raw.direction} · ${raw.category}`;
    const description = raw.description || raw.source_ref || "-";
    const inflow = kind === "EXPENSE_ENTRY" ? computed.inflow : (raw.movement_type === "BALANCE" ? raw.amount : null);
    const outflow = kind === "EXPENSE_ENTRY" ? computed.outflow : (raw.movement_type === "REIMBURSEMENT" ? raw.amount : null);
    const impact = kind === "EXPENSE_ENTRY" ? computed.signed_amount : (raw.movement_type === "BALANCE" ? `B2 = ${formatCurrency(raw.amount)}` : `C2 + ${formatCurrency(raw.amount)}`);
    const operator = raw.operator || p.operator || p.operatore || "-";
    return `<tr><td>${escapeHtml(row.day || p.gg || today)}</td><td>${escapeHtml(label)}</td><td>${escapeHtml(description)}</td><td>${inflow == null ? "—" : formatCurrency(inflow)}</td><td>${outflow == null ? "—" : formatCurrency(outflow)}</td><td>${kind === "EXPENSE_ENTRY" ? formatCurrency(impact) : escapeHtml(impact)}</td><td>${escapeHtml(operator)}</td></tr>`;
  }).join("") || `<tr><td colspan="7">Nessun movimento spese/fiches registrato.</td></tr>`;
}

function barPosPayload(form = qs("#barPosForm")) {
  const values = Object.fromEntries(new FormData(form));
  delete values.gg;
  return values;
}

function applyBarPosCalculation(result) {
  const computed = result.computed || {};
  qs("#barTurnoTotale").textContent = formatCurrency(computed.total_per_shift);
  qs("#barEsattoreTotale").textContent = formatCurrency(computed.total_for_esattore);
  qs("#barVersamentiTotale").textContent = formatCurrency(computed.total_versamenti);
  qs("#barSaldoTotale").textContent = formatCurrency(computed.bar_balance);
  qs("#sigaretteSaldoTotale").textContent = formatCurrency(computed.cigarette_balance);
  const previous = result.previous_day_after || {};
  const status = qs("#barPosStatus");
  if (status) {
    const source = previous.operational_day && previous.pos4_dopo_00 !== null && previous.pos4_dopo_00 !== undefined
      ? `POS4 dopo 00:00 precedente: ${formatCurrency(previous.pos4_dopo_00)} · ${previous.operational_day}`
      : previous.operational_day
        ? `Manca lo snapshot Bar/POS della giornata operativa precedente · ${previous.operational_day}`
      : "Primo giorno: manca il POS4 dopo 00:00 del giorno operativo precedente";
    status.textContent = `${result.status || "INCOMPLETE"} · ${source}`;
    status.className = `pill ${result.status === "COMPLETE" ? "success" : "warning"}`;
  }
}

function resetBarPosPreview(message) {
  ["#barTurnoTotale", "#barEsattoreTotale", "#barVersamentiTotale", "#barSaldoTotale", "#sigaretteSaldoTotale"]
    .forEach((selector) => { const output = qs(selector); if (output) output.textContent = "n.d."; });
  const status = qs("#barPosStatus");
  if (status) {
    status.textContent = message;
    status.className = "pill warning";
  }
}

async function requestBarPosPreview() {
  const form = qs("#barPosForm");
  if (!form) return;
  if (!currentDayId || currentDayDate !== form.elements.gg.value) {
    resetBarPosPreview("Seleziona o salva la giornata prima di calcolare");
    return;
  }
  if (currentDayStatus !== "open") {
    resetBarPosPreview("Giornata chiusa · anteprima non modificabile");
    return;
  }
  try {
    const result = await api("/bar-pos/preview", {
      method: "POST",
      body: JSON.stringify({ operational_day_id: currentDayId, payload: barPosPayload(form) }),
    });
    applyBarPosCalculation(result);
  } catch (error) {
    const status = qs("#barPosStatus");
    if (status) {
      status.textContent = `Anteprima non disponibile · ${error.message}`;
      status.className = "pill warning";
    }
  }
}

function updateBarPreview() {
  clearTimeout(barPosPreviewTimer);
  barPosPreviewTimer = setTimeout(requestBarPosPreview, 180);
}

async function saveBarPos(event) {
  event.preventDefault();
  await ensureLogin();
  const form = event.currentTarget;
  const dayId = await ensureOperationalDay(form.elements.gg.value || today);
  const saved = await api("/bar-pos", {
    method: "POST",
    body: JSON.stringify({ operational_day_id: dayId, payload: barPosPayload(form) }),
  });
  applyBarPosCalculation(payloadOf(saved));
  await refreshApiData();
  activate("bar-pos");
}

function renderBarRows(rows) {
  const el = qs("#barPosRows");
  if (!el) return;
  el.innerHTML = rows.slice(0, 8).map((row) => {
    const p = payloadOf(row);
    const raw = p.raw_inputs || p;
    const computed = p.computed || {};
    return `<tr><td>${escapeHtml(p.gg || row.day || today)}</td><td>${formatCurrency(raw.bar_venduto)}</td><td>${formatCurrency(computed.total_per_shift)}</td><td>${formatCurrency(raw.sigarette_venduto)}</td><td>${escapeHtml(p.status || "Storico")}</td></tr>`;
  }).join("") || `<tr><td colspan="5">Nessun record ancora. Usa il form a sinistra.</td></tr>`;
}

function hydrateBarPosSession(rows) {
  const form = qs("#barPosForm");
  if (!form) return;
  const latest = rows.filter((row) => row.day === currentDayDate).at(-1);
  if (!latest) return;
  const payload = payloadOf(latest);
  Object.entries(payload.raw_inputs || {}).forEach(([name, value]) => {
    if (form.elements[name]) form.elements[name].value = value;
  });
  applyBarPosCalculation(payload);
}

function hydrateCashSession(records) {
  const cashRows = records.filter((item) => item.module === "cash" && (item.day || payloadOf(item).date) === currentDayDate);
  const latest = cashRows.at(-1);
  if (!latest) {
    cashVersion = 0;
    updateCashPreview();
    return;
  }
  const payload = payloadOf(latest);
  if (!payload.version || !payload.fields) {
    cashVersion = 0;
    qs("#cashSaveStatus").textContent = currentDayStatus === "closed" ? "Giornata chiusa · storico precedente non modificabile" : "Non salvato";
    updateCashPreview();
    return;
  }
  cashVersion = Number(payload.version || 0);
  const reverseMap = Object.fromEntries(Object.entries(CASH_FIELD_MAP).map(([name, coordinate]) => [coordinate, name]));
  Object.entries(payload.fields || {}).forEach(([coordinate, value]) => {
    const input = qs(`#cashForm [name="${reverseMap[coordinate]}"]`);
    if (input) input.value = value;
  });
  applyCashCalculation(payload);
  qs("#cashSaveStatus").textContent = `Salvato · versione ${cashVersion}`;
}

async function refreshApiData() {
  const records = (await api("/cash").catch(() => [])).map((row) => ({ ...row, module: "cash" }));
  hydrateCashSession(records);
  renderCashRows(records);
  await renderDashboard();
  await loadAuditLog();
  if (qs("#master-log")?.classList.contains("active")) await loadOperations();
}

function parseStoredSetting(value) {
  if (typeof value !== "string") return value;
  try {
    return JSON.parse(value);
  } catch (_error) {
    return value;
  }
}

async function loadSettings() {
  const status = qs("#settingsStatus");
  const canRead = ["admin", "manager"].includes(currentUserRole);
  const canWrite = currentUserRole === "admin";
  const booleanControls = qsa("[data-setting]");
  const cashControls = qsa("[data-cash-setting]");
  const saveButton = qs("#cashSourceSettingsForm button[type='submit']");
  const importButton = qs("#cashSourceImportButton");

  [...booleanControls, ...cashControls].forEach((control) => { control.disabled = !canWrite; });
  if (saveButton) saveButton.disabled = !canWrite;
  if (importButton) importButton.disabled = !canWrite || !cashSettingPreview?.ready_to_apply;
  if (!canRead) {
    if (status) status.textContent = "Parametri disponibili soltanto per Admin e Manager; solo Admin può modificarli.";
    return;
  }

  try {
    const settings = await api("/settings/all");
    booleanControls.forEach((control) => {
      control.checked = Boolean(parseStoredSetting(settings[control.dataset.setting]));
    });
    cashControls.forEach((control) => {
      const key = control.dataset.cashSetting;
      control.value = Object.hasOwn(settings, key) ? parseStoredSetting(settings[key]) : "";
    });
    if (status) {
      status.textContent = canWrite
        ? "I campi non configurati restano n.d. e bloccano la quadratura. Ogni salvataggio entra nel Master Log."
        : "Visualizzazione sola lettura: solo un Admin può modificare questi parametri.";
    }
  } catch (error) {
    if (status) status.textContent = `Impossibile caricare i parametri: ${error.message}`;
  }
}

async function saveBooleanSetting(event) {
  const control = event.currentTarget;
  if (currentUserRole !== "admin") return;
  const status = qs("#settingsStatus");
  try {
    await api(`/settings/${encodeURIComponent(control.dataset.setting)}`, {
      method: "PUT",
      body: JSON.stringify({ value: control.checked }),
    });
    if (status) status.textContent = `Parametro ${control.dataset.setting} salvato e tracciato nel Master Log.`;
  } catch (error) {
    control.checked = !control.checked;
    if (status) status.textContent = `Salvataggio non riuscito: ${error.message}`;
  }
}

async function saveCashSourceSettings(event) {
  event.preventDefault();
  const status = qs("#settingsStatus");
  if (currentUserRole !== "admin") {
    if (status) status.textContent = "Solo un Admin può modificare i valori Conta Cassa.";
    return;
  }
  if (!cashSettingPreview?.source?.sha256) {
    if (status) status.textContent = "Prima di salvare, usa “Leggi valori dall’Excel” per verificare il file sorgente e il suo checksum.";
    return;
  }

  const entries = qsa("[data-cash-setting]")
    .filter((control) => control.value.trim() !== "")
    .map((control) => ({ key: control.dataset.cashSetting, value: control.value.trim() }));
  if (!entries.length) {
    if (status) status.textContent = "Nessun valore da salvare: i campi vuoti restano volutamente non configurati.";
    return;
  }
  if (entries.some(({ value }) => !Number.isFinite(Number(value.replace(",", "."))))) {
    if (status) status.textContent = "Inserisci soltanto valori numerici validi.";
    return;
  }

  const missingCount = qsa("[data-cash-setting]").length - entries.length;
  const confirmed = window.confirm(
    `Confermi il salvataggio atomico di ${entries.length} valori Conta Cassa?` +
    (missingCount ? ` ${missingCount} campi vuoti resteranno non configurati e continueranno a bloccare la quadratura.` : "")
  );
  if (!confirmed) {
    if (status) status.textContent = "Salvataggio annullato: nessun valore è stato modificato.";
    return;
  }

  try {
    const result = await api("/admin/cash-settings", {
      method: "PUT",
      body: JSON.stringify({
        values: Object.fromEntries(entries.map(({ key, value }) => [key, value])),
        confirm: true,
        source_sha256: cashSettingPreview.source.sha256,
      }),
    });
    const missingMessage = result.missing_keys.length
      ? ` Restano ${result.missing_keys.length} parametri non configurati.`
      : " Tutti i parametri sono configurati.";
    if (status) status.textContent = `${result.updated} valori Conta Cassa salvati insieme e tracciati nel Master Log.${missingMessage}`;
    await loadSettings();
    await refreshApiData();
  } catch (error) {
    if (status) status.textContent = `Nessun valore salvato: ${friendlyApiError(error)}`;
  }
}

async function loadCashSettingPreview() {
  const status = qs("#cashSourcePreviewStatus");
  const table = qs("#cashSourcePreviewTable");
  const rows = qs("#cashSourcePreviewRows");
  const useButton = qs("#cashSourceUseSuggestionsButton");
  const importButton = qs("#cashSourceImportButton");
  if (!status || !table || !rows || !useButton || !importButton) return;
  status.textContent = "Lettura dei valori osservati nel file Excel…";
  try {
    cashSettingPreview = await api("/admin/cash-settings/preview");
    const settingRows = cashSettingPreview.entries.map((entry) => {
      const state = entry.state === "OBSERVED_LITERAL"
        ? "Valore letterale osservato"
        : entry.state === "BLANK_FORMULA_ZERO"
          ? "Cella vuota: zero secondo la formula Excel"
          : "Decisione manuale richiesta";
      return `<tr><td>${escapeHtml(entry.coordinate)}</td><td>${escapeHtml(entry.label)}</td><td>${entry.suggested_value == null ? "—" : formatCurrency(entry.suggested_value)}</td><td>${state}</td></tr>`;
    });
    const automaticRows = (cashSettingPreview.automatic_entries || []).map((entry) => `<tr><td>${escapeHtml(entry.coordinate)}</td><td>${escapeHtml(entry.label)}</td><td>${entry.value == null ? "—" : formatCurrency(entry.value)}</td><td>${entry.state === "OBSERVED_CACHED_RESULT" ? `Baseline verificata · ${escapeHtml(entry.module)}` : "Valore Excel non disponibile"}</td></tr>`);
    rows.innerHTML = [...settingRows, ...automaticRows].join("");
    table.hidden = false;
    useButton.disabled = currentUserRole !== "admin" || !cashSettingPreview.observed_literals;
    importButton.disabled = currentUserRole !== "admin" || !cashSettingPreview.ready_to_apply;
    const manual = cashSettingPreview.requires_manual_decision.join(", ");
    status.textContent = `${cashSettingPreview.entries.length} parametri e ${cashSettingPreview.automatic_values} saldi automatici leggibili · checksum ${cashSettingPreview.source.sha256.slice(0, 12)}…${manual ? ` · ${manual} resta da decidere manualmente` : ""}. Nessuna modifica è stata salvata.`;
  } catch (error) {
    cashSettingPreview = null;
    useButton.disabled = true;
    importButton.disabled = true;
    status.textContent = `Lettura non riuscita: ${friendlyApiError(error)}`;
  }
}

async function importCashSourcesFromExcel() {
  const status = qs("#cashSourcePreviewStatus");
  const button = qs("#cashSourceImportButton");
  if (currentUserRole !== "admin" || !cashSettingPreview?.ready_to_apply) return;
  const confirmed = window.confirm(
    "Importare le sorgenti mancanti della Conta Cassa dall’Excel? I parametri già configurati non saranno sovrascritti; i saldi dei moduli futuri avranno precedenza sulla baseline."
  );
  if (!confirmed) return;
  button.disabled = true;
  if (status) status.textContent = "Importazione atomica e registrazione nel Master Log…";
  try {
    const result = await api("/admin/cash-sources/apply", {
      method: "POST",
      body: JSON.stringify({ source_sha256: cashSettingPreview.source.sha256, confirm: true }),
    });
    if (status) status.textContent = result.idempotent
      ? "Le sorgenti risultavano già importate: nessun dato duplicato."
      : `${result.settings_created} parametri e ${result.baselines_created} saldi automatici importati e tracciati nel Master Log.`;
    await loadSettings();
    await refreshApiData();
  } catch (error) {
    if (status) status.textContent = `Importazione non riuscita: ${friendlyApiError(error)}`;
  } finally {
    button.disabled = currentUserRole !== "admin" || !cashSettingPreview?.ready_to_apply;
  }
}

function useCashSettingSuggestions() {
  const status = qs("#cashSourcePreviewStatus");
  if (currentUserRole !== "admin" || !cashSettingPreview) return;
  let populated = 0;
  cashSettingPreview.entries.forEach((entry) => {
    if (entry.suggested_value == null) return;
    const control = qs(`[data-cash-setting="${entry.key}"]`);
    if (!control || control.value.trim() !== "") return;
    control.value = entry.suggested_value;
    populated += 1;
  });
  if (status) status.textContent = `${populated} campi vuoti precompilati. Controllali e premi “Salva valori Conta Cassa” per registrarli nel Master Log.`;
}

async function loadExcelImportPreview() {
  const button = qs("#excelImportPreviewButton");
  const status = qs("#excelImportPreviewStatus");
  const metrics = qs("#excelImportPreviewMetrics");
  const rows = qs("#excelImportPreviewRows");
  if (!button || !status || !metrics || !rows) return;
  if (!["admin", "manager"].includes(currentUserRole)) {
    status.textContent = "Anteprima disponibile soltanto per Admin e Manager.";
    return;
  }

  button.disabled = true;
  status.textContent = "Analisi del file Excel in corso…";
  try {
    const result = await api("/admin/excel-import/preview");
    const totals = result.totals || {};
    const source = result.source || {};
    const cards = [
      ["Fogli censiti", totals.sheets ?? 0, "Mappature candidate"],
      ["Righe datate", totals.dated_rows ?? 0, "Periodo Excel rilevato"],
      ["Righe con attività", totals.activity_rows ?? 0, "Da convalidare"],
      ["Scritture database", result.database_writes ?? 0, "Anteprima non distruttiva"],
    ];
    metrics.innerHTML = cards.map(([label, value, hint]) => `<article class="metric-card"><span>${escapeHtml(label)}</span><strong>${escapeHtml(value)}</strong><em>${escapeHtml(hint)}</em></article>`).join("");
    rows.innerHTML = (result.sheets || []).map((item) => {
      const period = item.first_day && item.last_day ? `${item.first_day} → ${item.last_day}` : "n.d.";
      const issues = (item.issues || []).join("; ");
      return `<tr><td>${escapeHtml(item.module)}</td><td>${escapeHtml(item.sheet)}</td><td>${escapeHtml(period)}</td><td>${escapeHtml(item.dated_rows)}</td><td>${escapeHtml(item.activity_rows)}</td><td title="${escapeHtml(issues)}">${escapeHtml(item.status)}</td></tr>`;
    }).join("") || `<tr><td colspan="6">Nessun foglio riconosciuto.</td></tr>`;
    status.textContent = `${source.file_name || "File sorgente"} · SHA-256 ${String(source.sha256 || "").slice(0, 12)}… · sola lettura, 0 scritture database.`;
    await Promise.all([loadFullExcelImportPreview(), loadSpeseImportPreview()]);
  } catch (error) {
    status.textContent = `Analisi non riuscita: ${error.message}`;
  } finally {
    button.disabled = false;
  }
}

function excelColumnNumber(column) {
  return String(column).toUpperCase().split("").reduce((value, character) => value * 26 + character.charCodeAt(0) - 64, 0);
}

async function loadFullExcelImportPreview() {
  const button = qs("#excelFullImportButton");
  const status = qs("#excelFullImportStatus");
  const metrics = qs("#excelFullImportMetrics");
  if (!button || !status || !metrics) return;
  button.disabled = true;
  fullExcelImportPreview = null;
  status.textContent = "Inventario completo di valori e formule in corso…";
  try {
    const result = await api("/admin/excel-import/full/preview");
    fullExcelImportPreview = result;
    const totals = result.totals || {};
    metrics.innerHTML = [
      ["Fogli archiviabili", totals.sheets ?? 0, `${totals.excluded_sheets ?? 0} escluso per sicurezza`],
      ["Righe valorizzate", totals.rows ?? 0, "Vuoti non convertiti in zero"],
      ["Celle conservate", totals.cells ?? 0, "Valori calcolati e letterali"],
      ["Formule conservate", totals.formulas ?? 0, "Separate dai valori calcolati"],
    ].map(([label, value, hint]) => `<article class="metric-card"><span>${escapeHtml(label)}</span><strong>${escapeHtml(value)}</strong><em>${escapeHtml(hint)}</em></article>`).join("");
    if (result.ledger?.already_imported) {
      status.textContent = `Archivio già importato il ${new Date(result.ledger.imported_at).toLocaleString("it-IT")} · checksum ${result.source.sha256.slice(0, 12)}…`;
      button.textContent = "Archivio già importato";
      await loadExcelHistorySheets();
    } else {
      status.textContent = `${totals.rows ?? 0} righe pronte. Il foglio PWD è escluso; nessuna formula alimenterà automaticamente i moduli operativi.`;
      button.textContent = `Importa ${totals.rows ?? 0} righe`;
      button.disabled = currentUserRole !== "admin";
    }
  } catch (error) {
    status.textContent = `Inventario non riuscito: ${friendlyApiError(error)}`;
  }
}

async function applyFullExcelImport() {
  const button = qs("#excelFullImportButton");
  const status = qs("#excelFullImportStatus");
  if (!button || !status || !fullExcelImportPreview?.can_apply || currentUserRole !== "admin") return;
  const total = fullExcelImportPreview.totals?.rows ?? 0;
  if (!window.confirm(`Importare ${total} righe Excel nello storico immutabile? Il foglio PWD non verrà copiato.`)) return;
  button.disabled = true;
  status.textContent = "Importazione completa in corso…";
  try {
    const result = await api("/admin/excel-import/full/apply", {
      method: "POST",
      body: JSON.stringify({ source_sha256: fullExcelImportPreview.source.sha256, confirm: true }),
    });
    status.textContent = `Archivio importato: ${result.totals.rows} righe e ${result.totals.cells} celle, senza modificare i calcoli operativi.`;
    await loadFullExcelImportPreview();
  } catch (error) {
    status.textContent = `Importazione interrotta: ${friendlyApiError(error)}`;
    button.disabled = false;
  }
}

async function loadExcelHistorySheets() {
  const select = qs("#excelHistorySheet");
  const viewMode = qs("#excelHistoryViewMode");
  const status = qs("#excelHistoryStatus");
  if (!select || !viewMode || !status) return;
  try {
    const result = await api("/admin/excel-history/sheets");
    excelHistorySheets = result.sheets || [];
    select.innerHTML = excelHistorySheets.map((sheet) => `<option value="${escapeHtml(sheet.sheet_name)}">${escapeHtml(sheet.sheet_name)} · ${escapeHtml(sheet.rows)} righe</option>`).join("");
    select.disabled = !excelHistorySheets.length;
    viewMode.disabled = !excelHistorySheets.length;
    status.textContent = `${result.import.source_file} · ${result.import.row_count} righe archiviate · importazione ${new Date(result.import.created_at).toLocaleString("it-IT")}.`;
    excelHistoryOffset = 0;
    if (excelHistorySheets.length) await loadExcelHistoryRows();
  } catch (error) {
    select.disabled = true;
    viewMode.disabled = true;
    status.textContent = error.message.includes("404") ? "Nessuno storico Excel importato." : `Storico non disponibile: ${friendlyApiError(error)}`;
  }
}

function formatExcelArchiveValue(value) {
  if (value === null || value === undefined) return "n.d.";
  if (typeof value === "number") return new Intl.NumberFormat("it-IT", { maximumFractionDigits: 10 }).format(value);
  if (typeof value === "boolean") return value ? "VERO" : "FALSO";
  return String(value);
}

async function loadExcelHistoryRows() {
  const select = qs("#excelHistorySheet");
  const viewMode = qs("#excelHistoryViewMode");
  const head = qs("#excelHistoryHead");
  const body = qs("#excelHistoryRows");
  const status = qs("#excelHistoryStatus");
  const previous = qs("#excelHistoryPrevious");
  const next = qs("#excelHistoryNext");
  if (!select?.value || !viewMode || !head || !body || !status || !previous || !next) return;
  try {
    if (viewMode.value === "significant") {
      const result = await api(`/admin/excel-history/significant-cells?sheet=${encodeURIComponent(select.value)}&offset=${excelHistoryOffset}&limit=${EXCEL_HISTORY_CELL_PAGE_SIZE}`);
      head.innerHTML = "<tr><th>Coordinata</th><th>Valore</th><th>Formula originale</th><th>Tipo</th></tr>";
      body.innerHTML = result.cells.map((cell) => `<tr><td><strong>${escapeHtml(cell.coordinate)}</strong></td><td>${escapeHtml(formatExcelArchiveValue(cell.value))}</td><td class="excel-history-formula">${escapeHtml(cell.formula || "—")}</td><td>${escapeHtml(cell.kind)}</td></tr>`).join("") || '<tr><td colspan="4">Nessun valore significativo in questa pagina.</td></tr>';
      previous.disabled = excelHistoryOffset === 0;
      next.disabled = excelHistoryOffset + result.cells.length >= result.total;
      const first = result.total ? excelHistoryOffset + 1 : 0;
      const counts = result.counts || {};
      status.textContent = `${result.sheet}: valori significativi ${first}–${excelHistoryOffset + result.cells.length} di ${result.total} · ${counts.numeric_nonzero ?? 0} numeri non-zero · ${counts.numeric_zero_hidden ?? 0} zeri nascosti.`;
      return;
    }
    const result = await api(`/admin/excel-history/rows?sheet=${encodeURIComponent(select.value)}&offset=${excelHistoryOffset}&limit=${EXCEL_HISTORY_PAGE_SIZE}`);
    const columns = [...new Set(result.rows.flatMap((row) => [...Object.keys(row.values || {}), ...Object.keys(row.formulas || {})]))]
      .sort((left, right) => excelColumnNumber(left) - excelColumnNumber(right));
    head.innerHTML = `<tr><th>Riga</th>${columns.map((column) => `<th>${escapeHtml(column)}</th>`).join("")}</tr>`;
    body.innerHTML = result.rows.map((row) => `<tr><td>${row.row_number}</td>${columns.map((column) => {
      const value = row.values?.[column];
      const formula = row.formulas?.[column];
      const shown = value === null || value === undefined ? formula ?? "" : value;
      const title = formula ? ` title="${escapeHtml(formula)}"` : "";
      return `<td${title}>${escapeHtml(shown)}</td>`;
    }).join("")}</tr>`).join("") || `<tr><td colspan="${columns.length + 1}">Nessuna riga in questa pagina.</td></tr>`;
    previous.disabled = excelHistoryOffset === 0;
    next.disabled = excelHistoryOffset + result.rows.length >= result.total;
    const first = result.total ? excelHistoryOffset + 1 : 0;
    status.textContent = `${result.sheet}: righe ${first}–${excelHistoryOffset + result.rows.length} di ${result.total}. Passa il mouse su una cella calcolata per vedere la formula originale.`;
  } catch (error) {
    status.textContent = `Lettura storico non riuscita: ${friendlyApiError(error)}`;
  }
}

let speseImportPreview = null;

async function loadSpeseImportPreview() {
  const button = qs("#excelSpeseImportButton");
  const status = qs("#excelSpeseImportStatus");
  const metrics = qs("#excelSpeseImportMetrics");
  const rows = qs("#excelSpeseReconciliationRows");
  if (!button || !status || !metrics || !rows) return;
  button.disabled = true;
  speseImportPreview = null;
  status.textContent = "Riconciliazione Spese/Fiches in corso…";
  try {
    const result = await api("/admin/excel-import/spese-fiches/preview");
    speseImportPreview = result;
    const totals = result.totals || {};
    const ledger = result.ledger || {};
    const cards = [
      ["Movimenti mappati", totals.records ?? 0, `${totals.outflows ?? 0} uscite · ${totals.inflows ?? 0} entrate`],
      ["Movimenti fiches", totals.chips_movements ?? 0, "Baseline e rimborsi"],
      ["Nuovi record", ledger.new_records ?? 0, `${ledger.already_imported ?? 0} già importati`],
      ["Conflitti", ledger.conflicts ?? 0, result.can_apply ? "Riconciliazione valida" : "Importazione bloccata"],
    ];
    metrics.innerHTML = cards.map(([label, value, hint]) => `<article class="metric-card"><span>${escapeHtml(label)}</span><strong>${escapeHtml(value)}</strong><em>${escapeHtml(hint)}</em></article>`).join("");
    rows.innerHTML = (result.reconciliation || []).map((item) => `<tr><td>${escapeHtml(item.coordinate)}</td><td>${escapeHtml(item.expected)}</td><td>${escapeHtml(item.mapped)}</td><td>${escapeHtml(item.delta)}</td><td>${escapeHtml(item.status)}</td></tr>`).join("") || `<tr><td colspan="5">Nessun controllo disponibile.</td></tr>`;
    const issues = (result.issues || []).join("; ");
    status.textContent = result.can_apply
      ? `Tutti i controlli coincidono al centesimo. ${ledger.new_records ?? 0} record pronti, ${ledger.already_imported ?? 0} già presenti.`
      : `Importazione bloccata: ${issues || "riconciliazione incompleta"}.`;
    button.disabled = currentUserRole !== "admin" || !result.can_apply || !(ledger.new_records > 0);
    button.textContent = ledger.new_records > 0 ? `Importa ${ledger.new_records} record verificati` : "Storico già importato";
  } catch (error) {
    status.textContent = `Riconciliazione non riuscita: ${error.message}`;
  }
}

async function applySpeseImport() {
  const button = qs("#excelSpeseImportButton");
  const status = qs("#excelSpeseImportStatus");
  if (!button || !status || !speseImportPreview?.can_apply || currentUserRole !== "admin") return;
  const count = speseImportPreview.ledger?.new_records ?? 0;
  if (!window.confirm(`Importare ${count} record Spese/Fiches nel database? L'operazione è tracciata e idempotente.`)) return;
  button.disabled = true;
  status.textContent = "Importazione Spese/Fiches in corso…";
  try {
    const result = await api("/admin/excel-import/spese-fiches/apply", {
      method: "POST",
      body: JSON.stringify({ source_sha256: speseImportPreview.source.sha256, confirm: true }),
    });
    status.textContent = `Importazione completata: ${result.imported} nuovi record, ${result.skipped} già presenti, ${result.conflicts} conflitti.`;
    await loadSpeseImportPreview();
    await refreshApiData();
  } catch (error) {
    status.textContent = `Importazione interrotta: ${error.message}`;
    button.disabled = false;
  }
}

async function loadLegacyExpenseRecords() {
  const status = qs("#legacyExpensesStatus");
  const metrics = qs("#legacyExpensesMetrics");
  const rows = qs("#legacyExpensesRows");
  if (!status || !metrics || !rows) return;
  if (!["admin", "manager"].includes(currentUserRole)) {
    status.textContent = "Elenco disponibile soltanto per Admin e Manager.";
    return;
  }
  status.textContent = "Verifica dei record legacy in corso…";
  try {
    const result = await api("/admin/expenses/legacy-records");
    metrics.innerHTML = [
      ["Record legacy", result.records?.length ?? 0, "Originali immutati"],
      ["Attivi", result.active ?? 0, "Bloccano i totali attendibili"],
      ["In quarantena", result.quarantined ?? 0, "Esclusi ma ripristinabili"],
    ].map(([label, value, hint]) => `<article class="metric-card"><span>${escapeHtml(label)}</span><strong>${escapeHtml(value)}</strong><em>${escapeHtml(hint)}</em></article>`).join("");
    rows.innerHTML = (result.records || []).map((record) => {
      const payload = record.payload || {};
      const origin = payload.documento || payload.document || payload.description || payload.tipo || "Record prototipale";
      const disposition = record.latest_disposition || {};
      const action = record.current_status === "QUARANTINED" ? "RESTORE" : "QUARANTINE";
      const label = action === "RESTORE" ? "Ripristina" : "Metti in quarantena";
      const disabled = currentUserRole !== "admin" ? "disabled" : "";
      return `<tr><td>#${escapeHtml(record.id)}</td><td>${escapeHtml(record.day)}</td><td>${escapeHtml(origin)}</td><td>${formatCurrency(record.amount)}</td><td><span class="pill ${record.current_status === "QUARANTINED" ? "neutral" : "warning"}">${escapeHtml(record.current_status)}</span></td><td>${escapeHtml(disposition.reason || "—")}</td><td><button class="secondary-button legacy-expense-action" type="button" data-record-id="${escapeHtml(record.id)}" data-current-status="${escapeHtml(record.current_status)}" data-action="${action}" ${disabled}>${label}</button></td></tr>`;
    }).join("") || `<tr><td colspan="7">Nessun record legacy rilevato.</td></tr>`;
    status.textContent = currentUserRole === "admin"
      ? "Ogni variazione richiede motivazione, conferma e viene registrata nel Master Log."
      : "Visualizzazione sola lettura: soltanto un Admin può cambiare lo stato.";
  } catch (error) {
    status.textContent = `Verifica non riuscita: ${error.message}`;
  }
}

async function changeLegacyExpenseDisposition(button) {
  if (currentUserRole !== "admin") return;
  const recordId = Number(button.dataset.recordId);
  const action = button.dataset.action;
  const currentStatus = button.dataset.currentStatus;
  const verb = action === "QUARANTINE" ? "mettere in quarantena" : "ripristinare";
  const reason = window.prompt(`Motivazione obbligatoria per ${verb} il record #${recordId}:`, "Record prototipale estraneo allo storico Excel verificato");
  if (reason == null) return;
  if (!reason.trim()) {
    qs("#legacyExpensesStatus").textContent = "Operazione annullata: la motivazione è obbligatoria.";
    return;
  }
  if (!window.confirm(`Confermi di ${verb} il record legacy #${recordId}? Il record originale non verrà cancellato.`)) return;
  button.disabled = true;
  const status = qs("#legacyExpensesStatus");
  status.textContent = "Registrazione della disposizione in corso…";
  try {
    const result = await api(`/admin/expenses/legacy-records/${recordId}/disposition`, {
      method: "POST",
      body: JSON.stringify({ action, expected_status: currentStatus, reason: reason.trim(), confirm: true }),
    });
    status.textContent = `Record #${recordId}: stato ${result.current_status}. Operazione registrata nel Master Log.`;
    await loadLegacyExpenseRecords();
    await refreshApiData();
  } catch (error) {
    status.textContent = `Operazione rifiutata: ${error.message}`;
    button.disabled = false;
  }
}

async function init() {
  qsa('input[type="date"]').forEach((input) => { if (!input.value || input.value === "2026-10-10") input.value = today; });
  const sportDayInput = qs("#sportForm [name='gg']");
  if (sportDayInput) {
    const previousDate = new Date(localDate);
    previousDate.setDate(previousDate.getDate() - 1);
    const yesterday = `${previousDate.getFullYear()}-${String(previousDate.getMonth() + 1).padStart(2, "0")}-${String(previousDate.getDate()).padStart(2, "0")}`;
    sportDayInput.min = yesterday;
    const tomorrowDate = new Date(localDate);
    tomorrowDate.setDate(tomorrowDate.getDate() + 1);
    sportDayInput.max = `${tomorrowDate.getFullYear()}-${String(tomorrowDate.getMonth() + 1).padStart(2, "0")}-${String(tomorrowDate.getDate()).padStart(2, "0")}`;
  }
  renderNav();
  setMobileMenu(false);
  mobileMenuQuery.addEventListener("change", () => setMobileMenu(false));
  document.addEventListener("keydown", (event) => {
    if (!mobileMenuQuery.matches || !qs(".sidebar").classList.contains("open")) return;
    if (event.key === "Escape") {
      setMobileMenu(false);
      qs("#menuToggle").focus();
    } else if (event.key === "Tab") {
      const buttons = qsa(".sidebar .nav-button");
      const first = buttons[0];
      const last = buttons[buttons.length - 1];
      if (event.shiftKey && document.activeElement === first) {
        event.preventDefault();
        last?.focus();
      } else if (!event.shiftKey && document.activeElement === last) {
        event.preventDefault();
        first?.focus();
      }
    }
  });
  renderStaticTables();
  registerApplicationAudit();
  activate("dashboard");
  qs("#menuToggle")?.addEventListener("click", () => {
    const opening = !qs(".sidebar").classList.contains("open");
    setMobileMenu(opening);
    if (!opening) qs("#menuToggle").focus();
  });
  qs("#loginForm")?.addEventListener("submit", submitLogin);
  qs("#logoutButton")?.addEventListener("click", logout);
  qs("#cashForm")?.addEventListener("input", updateCashPreview);
  qs("#cashForm")?.addEventListener("submit", submitWithFeedback(saveCash));
  qs("#vltForm")?.addEventListener("input", updateVltPreview);
  qs("#vltForm")?.addEventListener("submit", submitWithFeedback(saveVlt));
  qs("#sportForm")?.addEventListener("input", updateSportPreview);
  qs("#sportForm")?.addEventListener("submit", submitWithFeedback(saveSport));
  qs("#fastbetForm")?.addEventListener("input", updateFastbetPreview);
  qs("#fastbetForm")?.addEventListener("submit", submitWithFeedback(saveFastbet));
  qs("#esattoreForm")?.addEventListener("input", updateEsattorePreview);
  qs("#esattoreForm")?.addEventListener("submit", submitWithFeedback(saveEsattore));
  qs("#refillForm")?.addEventListener("input", updateRefillPreview);
  qs("#refillForm")?.addEventListener("submit", submitWithFeedback(saveRefill));
  qs("#addRefillOperation")?.addEventListener("click", () => addRefillOperation());
  qs("#awpMachineForm")?.addEventListener("submit", saveAwpMachine);
  qs("#speseForm")?.addEventListener("input", updateSpesePreview);
  qs("#speseForm")?.addEventListener("submit", submitWithFeedback(saveSpese));
  qs("#exportCsvButton")?.addEventListener("click", exportReportCsv);
  ["#reportModule", "#reportPeriod", "#reportDate"].forEach((selector) => qs(selector)?.addEventListener("change", () => renderReport()));
  qs("#printReportButton")?.addEventListener("click", () => window.print());
  const reportDate = qs("#reportDate");
  if (reportDate) reportDate.value = today;
  qs("#logArea")?.addEventListener("change", applyAuditFilters);
  qs("#logAction")?.addEventListener("change", applyAuditFilters);
  qs("#logSearch")?.addEventListener("input", applyAuditFilters);
  qs("#logRows")?.addEventListener("click", (event) => {
    const button = event.target.closest(".tbops-revision-button");
    if (!button || !["admin", "manager"].includes(currentUserRole)) return;
    tbopsRevisionVersion = Number(button.dataset.version);
    tbopsRevisionOffset = 0;
    loadTbopsRevision();
  });
  qs("#tbopsRevisionPrevious")?.addEventListener("click", () => {
    tbopsRevisionOffset = Math.max(0, tbopsRevisionOffset - TBOPS_REVISION_PAGE_SIZE);
    loadTbopsRevision();
  });
  qs("#tbopsRevisionNext")?.addEventListener("click", () => {
    tbopsRevisionOffset += TBOPS_REVISION_PAGE_SIZE;
    loadTbopsRevision();
  });
  ["#operationModule", "#operationDay"].forEach((selector) => qs(selector)?.addEventListener("change", () => {
    operationOffset = 0;
    loadOperations();
  }));
  qs("#operationRefresh")?.addEventListener("click", () => { loadOperations(); loadAuditLog(); });
  qs("#operationPrevious")?.addEventListener("click", () => {
    operationOffset = Math.max(0, operationOffset - OPERATION_PAGE_SIZE);
    loadOperations();
  });
  qs("#operationNext")?.addEventListener("click", () => {
    operationOffset += OPERATION_PAGE_SIZE;
    loadOperations();
  });
  window.addEventListener("message", (event) => {
    if (event.origin !== location.origin || event.data?.type !== "palace:tbops-updated") return;
    loadAuditLog();
    if (qs("#master-log")?.classList.contains("active")) loadOperations();
    if (qs("#dashboard")?.classList.contains("active")) updateCashPreview();
  });
  qs("#barPosForm")?.addEventListener("input", updateBarPreview);
  qs("#barPosForm")?.addEventListener("submit", submitWithFeedback(saveBarPos));
  qsa("[data-setting]").forEach((control) => control.addEventListener("change", saveBooleanSetting));
  qs("#cashSourceSettingsForm")?.addEventListener("submit", saveCashSourceSettings);
  qs("#cashSourcePreviewButton")?.addEventListener("click", loadCashSettingPreview);
  qs("#cashSourceUseSuggestionsButton")?.addEventListener("click", useCashSettingSuggestions);
  qs("#cashSourceImportButton")?.addEventListener("click", importCashSourcesFromExcel);
  qs("#excelImportPreviewButton")?.addEventListener("click", loadExcelImportPreview);
  qs("#excelFullImportButton")?.addEventListener("click", applyFullExcelImport);
  qs("#excelHistorySheet")?.addEventListener("change", () => {
    excelHistoryOffset = 0;
    loadExcelHistoryRows();
  });
  qs("#excelHistoryViewMode")?.addEventListener("change", () => {
    excelHistoryOffset = 0;
    loadExcelHistoryRows();
  });
  qs("#excelHistoryPrevious")?.addEventListener("click", () => {
    const pageSize = qs("#excelHistoryViewMode")?.value === "significant" ? EXCEL_HISTORY_CELL_PAGE_SIZE : EXCEL_HISTORY_PAGE_SIZE;
    excelHistoryOffset = Math.max(0, excelHistoryOffset - pageSize);
    loadExcelHistoryRows();
  });
  qs("#excelHistoryNext")?.addEventListener("click", () => {
    const pageSize = qs("#excelHistoryViewMode")?.value === "significant" ? EXCEL_HISTORY_CELL_PAGE_SIZE : EXCEL_HISTORY_PAGE_SIZE;
    excelHistoryOffset += pageSize;
    loadExcelHistoryRows();
  });
  qs("#excelSpeseImportButton")?.addEventListener("click", applySpeseImport);
  qs("#importNovitaHistory")?.addEventListener("click", async () => {
    if (!confirm("Importare lo storico Novità nei nuovi moduli? I moduli devono essere vuoti.")) return;
    const button = qs("#importNovitaHistory");
    const status = qs("#importNovitaStatus");
    button.disabled = true;
    status.textContent = "Importazione in corso…";
    try {
      const response = await api("/tbops/import-history", { method: "POST" });
      status.textContent = `Importate ${Object.values(response.result.imported).reduce((sum, count) => sum + count, 0)} righe. Aggiorna i moduli per vedere i dati.`;
      await updateCashPreview();
      await loadAuditLog();
    } catch (error) {
      status.textContent = `Importazione non eseguita: ${friendlyApiError(error)}`;
    } finally {
      button.disabled = false;
    }
  });
  qs("#legacyExpensesRefreshButton")?.addEventListener("click", loadLegacyExpenseRecords);
  qs("#legacyExpensesRows")?.addEventListener("click", (event) => {
    const button = event.target.closest(".legacy-expense-action");
    if (button) changeLegacyExpenseDisposition(button);
  });
  updateCashPreview();
  try {
    await ensureLogin();
    const currentUser = await api("/users/me");
    currentUserRole = currentUser.role;
    qs("#sessionRole").textContent = `${currentUser.name} · ${currentUser.role}`;
    qs("#importNovitaHistory").hidden = !["admin", "manager"].includes(currentUserRole);
    const requestedModule = new URLSearchParams(location.search).get("module");
    activate(navItems.some(([route]) => route === requestedModule) ? requestedModule : "dashboard");
    await loadSettings();
    await loadLegacyExpenseRecords();
    if (["admin", "manager"].includes(currentUserRole)) await loadFullExcelImportPreview();
    await ensureOperationalDay();
    await refreshApiData();
  } catch (error) {
    console.error(error);
    const recentActivity = qs("#recentActivity");
    if (recentActivity) recentActivity.innerHTML = `<li><strong>Backend non raggiungibile</strong><span>Avvia con Avvia Palace.command. Dettaglio: ${escapeHtml(error.message)}</span></li>`;
    renderDashboard([]);
  }
}

init();
