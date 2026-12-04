/* One date-keyed entry surface, backed by existing accounting engines. */
let dailySchema = null;
let dailyState = null;
let dailyDirty = false;
let dailyBusy = false;
let dailySequence = 0;
let dailyMounted = null;

function dailyLeave() {
  if (dailyMounted) {
    const { section, nodes } = dailyMounted;
    nodes.forEach((node) => section.appendChild(node));
    dailyMounted = null;
  }
}

async function dailyOpen() {
  if (dailySchema) {
    if (["refill", "spese"].includes(qs("#dailyModule")?.value)) await dailyLoad();
    return;
  }
  try {
    await ensureLogin();
    dailySchema = await api("/daily-entry/schema");
    qs("#dailyEntryRoot").innerHTML = `
      <article class="panel daily-toolbar">
        <p class="eyebrow">Prima nota · giornata di competenza</p>
        <h2>Inserimento giornaliero</h2>
        <p>La data identifica la giornata a cui appartengono i dati. L'ora di registrazione viene conservata separatamente, anche dopo mezzanotte.</p>
        <div class="daily-controls">
          <label>Giornata <input id="dailyDate" type="date" value="${dailySchema.default_day}" /></label>
          <div class="daily-shortcuts">${dailySchema.allowed_days.map((day, i) => `<button type="button" class="secondary-button" data-daily-day="${day}">${["Ieri", "Oggi", "Domani"][i]}</button>`).join("")}</div>
          <label>Modulo <select id="dailyModule">${["sport", "vlt", "fastbet", "bar-pos", "esattore"].map((key) => `<option value="${key}">${escapeHtml(dailySchema.modules[key].label)}</option>`).join("")}<option value="refill">Refill · movimenti</option><option value="spese">Spese / Fiches · movimenti</option></select></label>
        </div>
        <p id="dailyStatus" role="status"></p>
      </article>
      <div id="dailyFormArea"></div>
      <article class="panel daily-history"><h2>Storico precedente alla giornata</h2>
        <p id="dailyArchiveStatus"></p>
        <div id="dailyHistory"></div>
        <p>Report e riepiloghi restano calcolati. Profitto Fastbet e Fastbet Race mantengono la struttura originale, consultabile nell'archivio completo.</p>
        <button type="button" id="dailyArchive" class="secondary-button">Apri archivio Excel completo</button>
      </article>`;
    qs("#dailyDate").addEventListener("change", dailyChange);
    qs("#dailyModule").addEventListener("change", dailyChange);
    qsa("[data-daily-day]").forEach((button) => button.addEventListener("click", () => {
      if (dailyBusy) return;
      if (dailyDirty && !confirm("Cambiare giornata senza salvare la bozza?")) return;
      dailyDirty = false;
      qs("#dailyDate").value = button.dataset.dailyDay;
      dailyLoad();
    }));
    qs("#dailyArchive").addEventListener("click", () => activate("admin"));
    await dailyLoad();
  } catch (error) {
    dailySchema = null;
    qs("#dailyEntryRoot").textContent = friendlyApiError(error);
  }
}

function dailyChange() {
  if (dailyBusy || (dailyDirty && !confirm("Cambiare selezione senza salvare la bozza?"))) {
    if (dailyState) {
      qs("#dailyDate").value = dailyState.day;
      qs("#dailyModule").value = dailyState.module;
    }
    return;
  }
  dailyDirty = false;
  dailyLoad();
}

async function dailyLoad() {
  const seq = ++dailySequence;
  const day = qs("#dailyDate").value;
  const module = qs("#dailyModule").value;
  dailyLeave();
  qs("#dailyFormArea").replaceChildren();
  qs("#dailyHistory").replaceChildren();
  qs("#dailyStatus").textContent = "Caricamento della giornata…";
  if (!day) { qs("#dailyStatus").textContent = "Seleziona una data."; return; }
  if (["refill", "spese"].includes(module)) {
    const section = qs(`#${module}`);
    const nodes = [...section.children];
    dailyMounted = { section, nodes };
    nodes.forEach((node) => qs("#dailyFormArea").appendChild(node));
    const form = qs(module === "refill" ? "#refillForm" : "#speseForm");
    form.elements.gg.value = day;
    const allowed = dailySchema.allowed_days.includes(day);
    form.querySelector('button[type="submit"]').disabled = !allowed;
    dailyState = { module, day };
    qs("#dailyStatus").textContent = allowed ? "Movimenti con data di competenza selezionata. Ogni registrazione conserva operatore e orario." : "Data storica: sola consultazione.";
    qs("#dailyArchiveStatus").textContent = "I movimenti registrati sono visibili nel modulo; le righe originali sono nell'archivio Excel completo.";
    return;
  }
  try {
    const state = await api(`/daily-entry/${module}/${day}`);
    if (seq !== dailySequence) return;
    dailyState = state;
    dailyDirty = false;
    dailyRender();
  } catch (error) {
    if (seq === dailySequence) qs("#dailyStatus").textContent = friendlyApiError(error);
  }
}

function dailyRender() {
  const state = dailyState;
  const schema = dailySchema.modules[state.module];
  const groups = [...new Set(schema.fields.map((field) => field.group))];
  qs("#dailyFormArea").innerHTML = `<form id="dailyForm" class="panel" autocomplete="off">
    <div class="panel-header"><h2>${escapeHtml(schema.label)}</h2><span class="pill neutral">${escapeHtml(state.day)}</span></div>
    <p>${state.module === "sport" ? "Salva D ed E durante la chiusura notturna. Completa I:W la mattina successiva sulla stessa giornata. Il giornaliero è D − E precedente + E." : "Compila i dati della giornata selezionata. I totali storici vengono calcolati dal server."}</p>
    <p>Vuoto = dato ancora da inserire. Scrivi 0 quando il valore è realmente zero.</p>
    ${groups.map((group) => `<fieldset class="daily-group"><legend>${escapeHtml(group)}</legend><div class="daily-fields">${schema.fields.filter((f) => f.group === group).map((f) => `<label>${escapeHtml(f.label)} <small>(${f.column})</small>
      <input class="editable-cell" type="number" step="0.01" data-entry-key="${f.key}" value="${escapeHtml(state.values[f.key] ?? "")}" ${state.editable ? "" : "disabled"} />
      <small>${escapeHtml(state.origins[f.key] || "Da inserire")}</small></label>`).join("")}</div></fieldset>`).join("")}
    <label>Note <textarea id="dailyNotes" maxlength="4000" ${state.editable ? "" : "disabled"}>${escapeHtml(state.values.notes || "")}</textarea></label>
    <div class="form-actions"><button type="submit" class="secondary-button" ${state.editable ? "" : "disabled"}>Salva bozza</button>
      <button id="dailyPublish" type="button" class="primary-button" ${state.editable ? "" : "disabled"}>Registra in contabilità</button></div>
    <p id="dailyResult" role="status"></p></form>`;
  qs("#dailyStatus").textContent = `${state.editable ? "Compilazione abilitata" : "Storico in sola lettura"} · ${state.missing.length} campi da completare${state.recorded_at ? ` · ultima registrazione ${new Date(state.recorded_at).toLocaleString("it-IT", { timeZone: "Europe/Rome" })}` : ""}`;
  qs("#dailyForm").addEventListener("input", () => { dailyDirty = true; qs("#dailyResult").textContent = "Modifiche non salvate"; });
  qs("#dailyForm").addEventListener("submit", (event) => { event.preventDefault(); dailySave(false); });
  qs("#dailyPublish").addEventListener("click", () => dailySave(true));
  qs("#dailyArchiveStatus").textContent = state.archive
    ? `${state.history.length} giornate precedenti · archivio ${state.archive.source_file}. La webapp prevale sulle righe Excel della stessa data.`
    : "Archivio Excel non ancora importato. Usa Admin → Importa archivio completo per recuperare tutti i fogli.";
  qs("#dailyHistory").innerHTML = state.history.length ? `<label>Filtra data <input id="dailyHistoryFilter" type="search" placeholder="es. 2026-10" /></label><div class="daily-history-list">${state.history.map((r) => `<details data-history-day="${r.day}"><summary>${escapeHtml(r.day)} · ${escapeHtml(r.source)}${r.row ? ` · riga ${r.row}` : ""}</summary><pre>${escapeHtml(JSON.stringify({ valori: typeof r.values === "string" ? JSON.parse(r.values) : r.values, formule: r.formulas }, null, 2))}</pre></details>`).join("")}</div>` : "Nessuna giornata precedente disponibile.";
  qs("#dailyHistoryFilter")?.addEventListener("input", (event) => qsa("[data-history-day]").forEach((el) => { el.hidden = !el.dataset.historyDay.includes(event.target.value); }));
}

async function dailySave(publish) {
  const form = qs("#dailyForm");
  if (dailyBusy || !dailyState.editable || !form.reportValidity()) return;
  dailyBusy = true;
  const { module, day } = dailyState;
  const values = Object.fromEntries(qsa("[data-entry-key]").map((input) => [input.dataset.entryKey, input.value]));
  values.notes = qs("#dailyNotes").value;
  qsa("#dailyForm button, #dailyForm input, #dailyForm textarea, #dailyDate, #dailyModule, [data-daily-day]").forEach((el) => { el.disabled = true; });
  try {
    const saved = await api(`/daily-entry/${module}/${day}/draft`, { method: "PUT", body: JSON.stringify({ expected_version: dailyState.version, values }) });
    dailyState.version = saved.version;
    dailyDirty = false;
    if (publish) {
      const dayId = await ensureOperationalDay(day);
      const result = await api(`/${module}`, { method: "POST", body: JSON.stringify({ operational_day_id: dayId, daily_version: saved.version, daily_snapshot_id: dailyState.snapshot_id, payload: {} }) });
      dailyState.snapshot_id = result.id;
      const p = payloadOf(result);
      qs("#dailyResult").textContent = `Registrazione salvata per ${day}. ${p.status === "COMPLETE" ? "Calcolo contabile disponibile." : `Calcolo incompleto: ${(p.missing_sources || []).join("; ")}`}${p.missing_product_fields?.length ? " Dati prodotto del mattino ancora da completare." : ""}`;
    } else {
      qs("#dailyResult").textContent = `Bozza salvata · revisione ${saved.version} · ${saved.missing.length} campi ancora da inserire. La bozza non modifica i saldi.`;
    }
    qs("#dailyStatus").textContent = `Giornata ${day} · registrazione ${new Date(saved.recorded_at).toLocaleString("it-IT", { timeZone: "Europe/Rome" })}`;
  } catch (error) {
    qs("#dailyResult").textContent = friendlyApiError(error);
  } finally {
    dailyBusy = false;
    qsa("#dailyForm button, #dailyForm input, #dailyForm textarea, #dailyDate, #dailyModule, [data-daily-day]").forEach((el) => { el.disabled = false; });
  }
}

window.addEventListener("beforeunload", (event) => { if (dailyDirty) { event.preventDefault(); event.returnValue = ""; } });
