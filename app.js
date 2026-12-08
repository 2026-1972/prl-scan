/* PRL Scan v2.0 — Offline + Google Gemini IA (lectura de placas y manuales) + Exportación exacta Carga Exel */
(function () {
  "use strict";

  const DB_NAME = "prlscan_local_v1";
  const STORE = "records";
  const ACTIVE_VISIT_KEY = "prlscan_active_visit_id";
  const INHERIT_PREF_KEY = "prlscan_inherit_enabled";
  const AI_KEY_STORAGE = "prlscan_gemini_api_key";
  const AI_MODEL_STORAGE = "prlscan_gemini_model";
  const TEMPLATE_RECORD_ID = "__custom_xlsx_template__";
  const BUNDLED_TEMPLATE_URL = "./TD_EXCEL_MAQUINARIA.xlsx";

  // Valores exactos de la pestaña oculta Hoja1 de TD_EXCEL_MAQUINARIA.xlsx
  const LISTA_4 = [
    { value: "SI", label: "SI" },
    { value: "NO", label: "NO" },
    { value: "NO PROCEDE", label: "NO PROCEDE" },
    { value: "NO SE PUDO VER/COMPROBAR", label: "NO SE PUDO VER" }
  ];

  const LISTA_2 = [
    { value: "SI", label: "SI" },
    { value: "NO", label: "NO" }
  ];

  // IMPORTANTE: el 6º valor conserva el texto exacto de Hoja1!C6 (incluyendo la coma y espacio final)
  const MACHINE_TYPES = [
    {
      value: "EQUIPO FIJO O PORTÁTIL (TORNO, BRAZO ROBOT, RADIAL,...)",
      title: "Equipo fijo o portátil",
      examples: "Torno, brazo robot, radial, taladro, sierra..."
    },
    {
      value: "EQUIPO FIJO ELEVACIÓN CARGAS (MONTACARGAS, MAQUINILLO, ELEVADOR COCHE, GRÚA TORRE,...)",
      title: "Equipo fijo elevación de cargas",
      examples: "Montacargas, maquinillo, elevador coche, grúa torre..."
    },
    {
      value: "EQUIPO FIJO ELEVACIÓN CARGAS Y PERSONAS (ASCENSOR, ANDAMIO MOTORIZADO,...)",
      title: "Equipo fijo elevación cargas y personas",
      examples: "Ascensor, andamio motorizado..."
    },
    {
      value: "EQUIPO MÓVIL (QUE SE DESPLAZA) (VEHÍCULOS, DUMPER, MAQUINARIA AGRICOLA,...)",
      title: "Equipo móvil (que se desplaza)",
      examples: "Vehículos, dumper, maquinaria agrícola..."
    },
    {
      value: "EQUIPO MÓVIL ELEVACIÓN DE CARGAS (PUENTE GRÚA, GRÚA AUTOCARGANTE,...)",
      title: "Equipo móvil elevación de cargas",
      examples: "Puente grúa, grúa autocargante..."
    },
    {
      value: "EQUIPO MÓVIL ELEVACIÓN DE CARGAS CON ELEVACIÓN O TRANSPORTE DE PERSONAS (CARRETILLA ELEVADORA, ",
      title: "Equipo móvil elevación cargas + personas",
      examples: "Carretilla elevadora, plataforma elevadora..."
    }
  ];

  const REQUIRED_FIELDS = [
    { key: "department", label: "Departamento (A)" },
    { key: "puesto", label: "Puesto (B)" },
    { key: "configuration", label: "Simple/Compuesta (C)" },
    { key: "machineType", label: "Tipo de máquina (D)" },
    { key: "name", label: "Nombre (E)" },
    { key: "serial", label: "Número de serie (H)" },
    { key: "checklist1215", label: "Check-List 1215/97 (K)" },
    { key: "oca", label: "Adecuada por O.C.A. (L)" },
    { key: "ceChassis", label: "Marcado CE chasis (M)" },
    { key: "ceDeclaration", label: "Declaración CE (N)" },
    { key: "authRequired", label: "Autorización de uso (O)" },
    { key: "manualSpanish", label: "Manual en castellano (P)" },
    { key: "maintSpec", label: "Mantenimiento fabricante (Q)" },
    { key: "maintRecord", label: "Registro mantenimientos (R)" }
  ];

  const AI_PROPOSAL_FIELD_META = [
    { key: "name", label: "E. Nombre de la máquina" },
    { key: "manufacturer", label: "F. Fabricante" },
    { key: "model", label: "G. Modelo" },
    { key: "serial", label: "H. Número de serie" },
    { key: "yearFab", label: "I. Año de fabricación" },
    { key: "machineType", label: "D. Tipo de máquina" },
    { key: "configuration", label: "C. Simple / Compuesta" },
    { key: "ceChassis", label: "M. Marcado CE en chasis" },
    { key: "authRequired", label: "O. Autorización de uso" }
  ];

  const INHERITABLE_KEYS = ["department", "puesto", "maintSpec", "maintRecord"];

  let db = null;
  let allRecords = [];
  let activeVisitId = localStorage.getItem(ACTIVE_VISIT_KEY) || "";
  let inheritEnabled = localStorage.getItem(INHERIT_PREF_KEY) !== "false";
  let currentEquipment = null;
  let pendingPhoto = null;
  let selectedPhotoKind = "placa";
  let lastPhotoSource = "camera";
  let currentInheritedFlags = {};
  let batchRunning = false;
  let batchAbort = false;

  const $ = sel => document.querySelector(sel);
  const $$ = sel => Array.from(document.querySelectorAll(sel));

  const uid = () => (crypto.randomUUID ? crypto.randomUUID() : String(Date.now()) + "_" + Math.random().toString(36).slice(2));

  function todayISO() {
    const d = new Date();
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, "0");
    const day = String(d.getDate()).padStart(2, "0");
    return `${y}-${m}-${day}`;
  }

  function sanitizeFilename(str) {
    return String(str || "sin_nombre")
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .replace(/[^a-zA-Z0-9_-]+/g, "_")
      .replace(/^_+|_+$/g, "")
      .slice(0, 40) || "sin_nombre";
  }

  function formatBytes(bytes) {
    if (bytes < 1024) return bytes + " B";
    if (bytes < 1048576) return (bytes / 1024).toFixed(0) + " KB";
    return (bytes / 1048576).toFixed(2) + " MB";
  }

  function escapeHtml(str) {
    return String(str ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function displayValueForField(key, val) {
    if (!val) return "";
    if (key === "machineType") {
      const m = MACHINE_TYPES.find(t => t.value === val);
      return m ? m.title : val;
    }
    return val;
  }

  // --- Clave API de Gemini (solo localStorage, nunca en IndexedDB ni backups JSON) ---
  function getApiKey() {
    return (localStorage.getItem(AI_KEY_STORAGE) || "").trim();
  }

  function getAiModel() {
    return (localStorage.getItem(AI_MODEL_STORAGE) || window.PRLGeminiAI.DEFAULT_MODEL).trim();
  }

  function updateAiHeaderBadge() {
    const btn = $("#btnAiSettings");
    const hasKey = Boolean(getApiKey());
    if (hasKey) {
      btn.textContent = "IA activa";
      btn.className = "ai-badge on";
    } else {
      btn.textContent = "IA";
      btn.className = "ai-badge off";
    }
  }

  // --- IndexedDB ---
  function openDB() {
    return new Promise((resolve, reject) => {
      const req = indexedDB.open(DB_NAME, 1);
      req.onupgradeneeded = () => {
        const d = req.result;
        if (!d.objectStoreNames.contains(STORE)) {
          d.createObjectStore(STORE, { keyPath: "id" });
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }

  function dbGetAll() {
    return new Promise((res, rej) => {
      const req = db.transaction(STORE).objectStore(STORE).getAll();
      req.onsuccess = () => res(req.result || []);
      req.onerror = () => rej(req.error);
    });
  }

  function dbGet(id) {
    return new Promise((res, rej) => {
      const req = db.transaction(STORE).objectStore(STORE).get(id);
      req.onsuccess = () => res(req.result || null);
      req.onerror = () => rej(req.error);
    });
  }

  function dbPut(obj) {
    return new Promise((res, rej) => {
      const req = db.transaction(STORE, "readwrite").objectStore(STORE).put(obj);
      req.onsuccess = () => res();
      req.onerror = () => rej(req.error);
    });
  }

  function dbDelete(id) {
    return new Promise((res, rej) => {
      const req = db.transaction(STORE, "readwrite").objectStore(STORE).delete(id);
      req.onsuccess = () => res();
      req.onerror = () => rej(req.error);
    });
  }

  // Normaliza registros heredados de v0.3.1 / v1.0 sin perder datos
  function normalizeEquipment(raw) {
    const eq = { ...raw };
    if (eq.configuration) {
      const up = String(eq.configuration).trim().toUpperCase();
      if (["SIMPLE", "COMPUESTA", "NO CHECKLIST"].includes(up)) eq.configuration = up;
    }
    if (!eq.yearFab && eq.year) eq.yearFab = eq.year;
    if (!Array.isArray(eq.photos)) eq.photos = [];
    if (!Array.isArray(eq.notes)) eq.notes = [];
    if (!Array.isArray(eq.manuals)) eq.manuals = [];
    return eq;
  }

  function getMissingRequired(eq) {
    return REQUIRED_FIELDS.filter(f => {
      const v = eq[f.key];
      return v === undefined || v === null || String(v).trim() === "";
    });
  }

  function needsBatchAi(eq) {
    if (!eq.photos || !eq.photos.length) return false;
    if (eq.aiProposal) return false;
    if (eq.aiAnalyzedAt) return false;
    // Pendiente si falta al menos algún campo clave de placa/tipo
    return !eq.manufacturer || !eq.model || !eq.serial || !eq.machineType || !eq.name || eq.name === "Máquina sin nombre";
  }

  function getVisits() {
    return allRecords
      .filter(r => r.type === "visit")
      .sort((a, b) => String(b.date || "").localeCompare(String(a.date || "")) || (b.updatedAt || 0) - (a.updatedAt || 0));
  }

  function getActiveVisit() {
    const visits = getVisits();
    if (!visits.length) return null;
    let found = visits.find(v => v.id === activeVisitId);
    if (!found) {
      found = visits[0];
      activeVisitId = found.id;
      localStorage.setItem(ACTIVE_VISIT_KEY, activeVisitId);
    }
    return found;
  }

  function getVisitEquipments(visitId) {
    return allRecords
      .filter(r => r.type === "equipment" && r.visitId === visitId)
      .map(normalizeEquipment)
      .sort((a, b) => (a.createdAt || 0) - (b.createdAt || 0));
  }

  function getLegacyEquipments() {
    const visitIds = new Set(getVisits().map(v => v.id));
    return allRecords
      .filter(r => r.type === "equipment" && (!r.visitId || !visitIds.has(r.visitId)))
      .map(normalizeEquipment);
  }

  // --- Inicialización de controles dinámicos ---
  function initStaticControls() {
    $$(".pill-group[data-list]").forEach(group => {
      const list = group.dataset.list === "lista4" ? LISTA_4 : LISTA_2;
      group.innerHTML = "";
      list.forEach(opt => {
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "pill";
        btn.dataset.value = opt.value;
        btn.textContent = opt.label;
        if (opt.value !== opt.label) btn.title = opt.value;
        group.appendChild(btn);
      });
    });

    const typeHost = $("#machineTypeCards");
    typeHost.innerHTML = "";
    MACHINE_TYPES.forEach(item => {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "type-card";
      btn.dataset.value = item.value;
      btn.innerHTML = `<strong>${escapeHtml(item.title)}</strong><small>${escapeHtml(item.examples)}</small>`;
      btn.addEventListener("click", () => {
        setFieldValue("machineType", item.value, false);
        updateCompletenessUI();
      });
      typeHost.appendChild(btn);
    });

    $$(".pill-group[data-target]").forEach(group => {
      const target = group.dataset.target;
      group.addEventListener("click", e => {
        const btn = e.target.closest(".pill");
        if (!btn) return;
        const val = btn.dataset.value;
        setFieldValue(target, val, false);
        clearInheritedBadge(target);
        updateCompletenessUI();
      });
    });

    $("#photoKindPills").addEventListener("click", e => {
      const btn = e.target.closest(".pill");
      if (!btn) return;
      selectedPhotoKind = btn.dataset.value;
      $$("#photoKindPills .pill").forEach(p => p.classList.toggle("active", p === btn));
    });

    const form = $("#equipmentForm");
    form.addEventListener("input", e => {
      const name = e.target.name;
      if (name) clearInheritedBadge(name);
      updateCompletenessUI();
    });

    $("#inheritToggle").checked = inheritEnabled;
    $("#inheritToggle").addEventListener("change", e => {
      inheritEnabled = e.target.checked;
      localStorage.setItem(INHERIT_PREF_KEY, String(inheritEnabled));
    });
  }

  function setFieldValue(name, value, isInherited) {
    const form = $("#equipmentForm");
    const input = form.elements[name];
    if (input) input.value = value ?? "";

    const group = form.querySelector(`.pill-group[data-target="${name}"]`);
    if (group) {
      group.querySelectorAll(".pill").forEach(btn => {
        btn.classList.toggle("active", btn.dataset.value === value);
      });
    }

    if (name === "machineType") {
      $$("#machineTypeCards .type-card").forEach(card => {
        card.classList.toggle("active", card.dataset.value === value);
      });
    }

    if (INHERITABLE_KEYS.includes(name)) {
      currentInheritedFlags[name] = Boolean(isInherited && value);
      const tag = form.querySelector(`.inh-tag[data-inh="${name}"]`);
      if (tag) tag.hidden = !currentInheritedFlags[name];
      updateInheritedBanner();
    }
  }

  function clearInheritedBadge(name) {
    if (!INHERITABLE_KEYS.includes(name)) return;
    currentInheritedFlags[name] = false;
    const tag = $("#equipmentForm").querySelector(`.inh-tag[data-inh="${name}"]`);
    if (tag) tag.hidden = true;
    updateInheritedBanner();
  }

  function updateInheritedBanner() {
    const anyInherited = Object.values(currentInheritedFlags).some(Boolean);
    $("#inheritedBanner").hidden = !anyInherited;
  }

  function readFormEquipment() {
    const f = $("#equipmentForm");
    const old = currentEquipment || {};
    const visit = getActiveVisit();
    return {
      ...old,
      id: f.elements.id.value || old.id || uid(),
      type: "equipment",
      visitId: old.visitId || (visit ? visit.id : ""),
      company: old.company || (visit ? visit.company : ""),
      center: old.center || (visit ? visit.center : ""),
      visitDate: old.visitDate || (visit ? visit.date : todayISO()),
      department: f.elements.department.value.trim(),
      puesto: f.elements.puesto.value.trim(),
      configuration: f.elements.configuration.value,
      machineType: f.elements.machineType.value, // SIN .trim() por Hoja1!C6
      name: f.elements.name.value.trim(),
      manufacturer: f.elements.manufacturer.value.trim(),
      model: f.elements.model.value.trim(),
      serial: f.elements.serial.value.trim(),
      yearFab: f.elements.yearFab.value.trim(),
      yearBuy: f.elements.yearBuy.value.trim(),
      checklist1215: f.elements.checklist1215.value,
      oca: f.elements.oca.value,
      ceChassis: f.elements.ceChassis.value,
      ceDeclaration: f.elements.ceDeclaration.value,
      authRequired: f.elements.authRequired.value,
      manualSpanish: f.elements.manualSpanish.value,
      maintSpec: f.elements.maintSpec.value,
      maintRecord: f.elements.maintRecord.value,
      status: f.elements.status.value || "Borrador",
      extraNotes: f.elements.extraNotes.value.trim(),
      photos: old.photos || [],
      notes: old.notes || [],
      manuals: old.manuals || [],
      aiProposal: old.aiProposal || null,
      aiAnalyzedAt: old.aiAnalyzedAt || null,
      createdAt: old.createdAt || Date.now(),
      updatedAt: Date.now()
    };
  }

  function updateCompletenessUI() {
    const eq = readFormEquipment();
    const missing = getMissingRequired(eq);
    const done = REQUIRED_FIELDS.length - missing.length;
    const badge = $("#completenessBar");
    if (missing.length === 0) {
      badge.textContent = `${done}/${REQUIRED_FIELDS.length} obligatorios completados`;
      badge.className = "completeness-badge complete";
    } else {
      badge.textContent = `${done}/${REQUIRED_FIELDS.length} obligatorios · Faltan ${missing.length}`;
      badge.className = "completeness-badge";
    }
  }

  // --- Modal Ajustes de IA ---
  function populateModelSelect(models, selectedId) {
    const sel = $("#aiModelSelect");
    const list = models && models.length
      ? models
      : window.PRLGeminiAI.PREFERRED_MODELS.slice(0, 5).map(id => ({ id, displayName: id }));
    sel.innerHTML = "";
    list.forEach(m => {
      const opt = document.createElement("option");
      opt.value = m.id;
      opt.textContent = m.displayName && m.displayName !== m.id ? `${m.id} (${m.displayName})` : m.id;
      sel.appendChild(opt);
    });
    if (selectedId && !list.some(m => m.id === selectedId)) {
      const opt = document.createElement("option");
      opt.value = selectedId;
      opt.textContent = selectedId;
      sel.prepend(opt);
    }
    sel.value = selectedId || list[0].id;
  }

  function openAiModal() {
    const key = getApiKey();
    const model = getAiModel();
    $("#aiApiKeyInput").value = key;
    $("#aiApiKeyInput").type = "password";
    $("#btnToggleKeyVis").textContent = "Ver";
    populateModelSelect(null, model);

    const status = $("#aiSettingsStatus");
    if (key) {
      status.className = "ai-status-box ok small-text";
      status.textContent = `Clave guardada en este navegador. Modelo seleccionado: ${model}.`;
    } else {
      status.className = "ai-status-box muted small-text";
      status.textContent = "Sin clave guardada. Pega tu clave de Google AI Studio y pulsa 'Guardar y probar conexión'.";
    }
    $("#aiSettingsModal").hidden = false;
  }

  function closeAiModal() {
    $("#aiSettingsModal").hidden = true;
  }

  $("#btnAiSettings").onclick = openAiModal;
  $("#btnOpenAiFromEditor").onclick = openAiModal;
  $("#btnCloseAiModal").onclick = closeAiModal;
  $("#aiSettingsModal").onclick = e => {
    if (e.target === $("#aiSettingsModal")) closeAiModal();
  };

  $("#btnToggleKeyVis").onclick = () => {
    const inp = $("#aiApiKeyInput");
    const showing = inp.type === "text";
    inp.type = showing ? "password" : "text";
    $("#btnToggleKeyVis").textContent = showing ? "Ver" : "Ocultar";
  };

  $("#btnSaveTestAi").onclick = async () => {
    const key = $("#aiApiKeyInput").value.trim();
    const preferred = $("#aiModelSelect").value;
    const status = $("#aiSettingsStatus");
    if (!key) {
      status.className = "ai-status-box err small-text";
      status.textContent = "Pega primero una clave API de Google AI Studio (empieza por AIza...).";
      return;
    }
    if (!navigator.onLine) {
      localStorage.setItem(AI_KEY_STORAGE, key);
      localStorage.setItem(AI_MODEL_STORAGE, preferred);
      updateAiHeaderBadge();
      status.className = "ai-status-box ok small-text";
      status.textContent = "Clave guardada localmente (estás sin conexión; se probará en cuanto vuelvas a estar Online).";
      return;
    }

    $("#btnSaveTestAi").disabled = true;
    status.className = "ai-status-box muted small-text";
    status.textContent = "Probando conexión con Google Gemini API y detectando modelos disponibles…";

    try {
      const { models, chosenModel } = await window.PRLGeminiAI.testAndDiscoverModels(key, preferred);
      localStorage.setItem(AI_KEY_STORAGE, key);
      localStorage.setItem(AI_MODEL_STORAGE, chosenModel);
      populateModelSelect(models, chosenModel);
      updateAiHeaderBadge();
      status.className = "ai-status-box ok small-text";
      status.textContent = `IA conectada correctamente. Modelo activo: ${chosenModel} (${models.length} modelos compatibles detectados).`;
    } catch (err) {
      status.className = "ai-status-box err small-text";
      status.textContent = err.message;
    } finally {
      $("#btnSaveTestAi").disabled = false;
    }
  };

  $("#aiModelSelect").onchange = e => {
    if (getApiKey()) {
      localStorage.setItem(AI_MODEL_STORAGE, e.target.value);
    }
  };

  $("#btnClearAiKey").onclick = () => {
    if (!getApiKey() && !$("#aiApiKeyInput").value) return;
    if (!confirm("¿Borrar la clave API de Gemini de este navegador?")) return;
    localStorage.removeItem(AI_KEY_STORAGE);
    localStorage.removeItem(AI_MODEL_STORAGE);
    $("#aiApiKeyInput").value = "";
    updateAiHeaderBadge();
    const status = $("#aiSettingsStatus");
    status.className = "ai-status-box muted small-text";
    status.textContent = "Clave eliminada de este navegador.";
  };

  // --- Render principal ---
  async function refreshAll() {
    allRecords = await dbGetAll();
    renderVisits();
    renderRecords();
    renderLegacyRecords();
    renderTemplateStatus();
  }

  function renderVisits() {
    const visits = getVisits();
    const hasVisits = visits.length > 0;
    $("#visitEmpty").hidden = hasVisits;
    $("#visitControls").hidden = !hasVisits;
    $("#exportPanel").hidden = !hasVisits;

    if (!hasVisits) return;

    const active = getActiveVisit();
    const sel = $("#visitSelect");
    sel.innerHTML = "";
    visits.forEach(v => {
      const opt = document.createElement("option");
      opt.value = v.id;
      const eqCount = allRecords.filter(r => r.type === "equipment" && r.visitId === v.id).length;
      opt.textContent = `${v.company} · ${v.center} (${v.date}) [${eqCount}]`;
      sel.appendChild(opt);
    });
    sel.value = active.id;

    const eqs = getVisitEquipments(active.id);
    const completeCount = eqs.filter(e => getMissingRequired(e).length === 0).length;
    const totalPhotos = eqs.reduce((acc, e) => acc + (e.photos?.length || 0), 0);

    $("#visitSummary").innerHTML = `
      <span><strong>Empresa:</strong> ${escapeHtml(active.company)}</span>
      <span><strong>Centro:</strong> ${escapeHtml(active.center)}</span>
      <span><strong>Fecha:</strong> ${escapeHtml(active.date)}</span>
      <span><strong>Equipos:</strong> ${eqs.length} (${completeCount} completos) · ${totalPhotos} fotos</span>
      ${active.notes ? `<span><strong>Notas:</strong> ${escapeHtml(active.notes)}</span>` : ""}
    `;

    const depts = [...new Set(eqs.map(e => e.department).filter(Boolean))];
    const puestos = [...new Set(eqs.map(e => e.puesto).filter(Boolean))];
    $("#deptSuggestions").innerHTML = depts.map(d => `<option value="${escapeHtml(d)}"></option>`).join("");
    $("#puestoSuggestions").innerHTML = puestos.map(p => `<option value="${escapeHtml(p)}"></option>`).join("");
  }

  function renderRecords() {
    const active = getActiveVisit();
    const host = $("#records");
    const query = ($("#searchInput").value || "").trim().toLowerCase();

    if (!active) {
      $("#recordsHeading").textContent = "2. Máquinas registradas";
      $("#recordsCounter").textContent = "0";
      $("#batchAiBar").hidden = true;
      host.innerHTML = `<p class="muted small-text">Crea una visita arriba para comenzar a registrar equipos.</p>`;
      return;
    }

    const eqs = getVisitEquipments(active.id);
    $("#recordsHeading").textContent = `2. Máquinas de ${active.company}`;
    $("#recordsCounter").textContent = String(eqs.length);

    // Barra de análisis IA en bloque (para fotos sacadas en modo offline)
    const pendingAi = eqs.filter(needsBatchAi);
    const withProposal = eqs.filter(e => Boolean(e.aiProposal));
    const batchBar = $("#batchAiBar");
    if (pendingAi.length > 0 || batchRunning || withProposal.length > 0) {
      batchBar.hidden = false;
      const btnBatch = $("#btnBatchAnalyze");
      btnBatch.hidden = pendingAi.length === 0 && !batchRunning;
      btnBatch.textContent = `Analizar pendientes con IA (${pendingAi.length})`;
      btnBatch.disabled = batchRunning;
      if (!batchRunning) {
        if (pendingAi.length > 0 && withProposal.length > 0) {
          $("#batchAiStatus").textContent = `${pendingAi.length} equipo(s) con fotos sin analizar y ${withProposal.length} propuesta(s) IA listas para revisar.`;
        } else if (pendingAi.length > 0) {
          $("#batchAiStatus").textContent = `Tienes ${pendingAi.length} equipo(s) con fotos listos para leer en bloque al tener cobertura.`;
        } else {
          $("#batchAiStatus").textContent = `${withProposal.length} equipo(s) con propuesta IA lista. Abre su ficha para revisar y aplicar.`;
        }
      }
    } else {
      batchBar.hidden = true;
    }

    const filtered = query
      ? eqs.filter(e => [e.name, e.serial, e.department, e.puesto, e.manufacturer, e.model].join(" ").toLowerCase().includes(query))
      : eqs;

    host.innerHTML = "";
    if (!filtered.length) {
      host.innerHTML = eqs.length
        ? `<p class="muted small-text">No hay máquinas que coincidan con "${escapeHtml(query)}".</p>`
        : `<p class="muted small-text">Todavía no has añadido máquinas en esta visita. Pulsa <strong>+ Nueva máquina</strong>.</p>`;
      return;
    }

    filtered.forEach((eq, idx) => {
      const missing = getMissingRequired(eq);
      const card = document.createElement("div");
      card.className = "record";
      const photoCount = eq.photos?.length || 0;
      const noteCount = (eq.notes?.length || 0) + (eq.extraNotes ? 1 : 0);
      const manualCount = eq.manuals?.length || 0;

      card.innerHTML = `
        <div class="record-top">
          <h3>${idx + 1}. ${escapeHtml(eq.name || "Máquina sin nombre")}</h3>
          <span class="chip ${missing.length === 0 ? "ok" : "warn"}">
            ${missing.length === 0 ? "Completa" : `Faltan ${missing.length}`}
          </span>
        </div>
        <p>${escapeHtml([eq.department, eq.puesto, eq.manufacturer, eq.model].filter(Boolean).join(" · ") || "Sin datos de ubicación")}</p>
        <div class="record-meta">
          ${eq.aiProposal ? `<span class="chip ai">Propuesta IA lista</span>` : ""}
          ${eq.serial ? `<span class="chip">S/N: ${escapeHtml(eq.serial)}</span>` : `<span class="chip warn">Sin nº serie</span>`}
          ${eq.configuration ? `<span class="chip">${escapeHtml(eq.configuration)}</span>` : ""}
          <span class="chip">${photoCount} foto${photoCount === 1 ? "" : "s"}</span>
          ${manualCount ? `<span class="chip ok">${manualCount} manual${manualCount === 1 ? "" : "es"}</span>` : ""}
          ${noteCount ? `<span class="chip">${noteCount} nota${noteCount === 1 ? "" : "s"}</span>` : ""}
        </div>
        <div class="record-actions">
          <button type="button" class="small ${eq.aiProposal ? "btn-ai" : ""}" data-act="edit">
            ${eq.aiProposal ? "Revisar propuesta IA" : "Editar ficha y fotos"}
          </button>
          <button type="button" class="secondary small" data-act="duplicate">Duplicar</button>
          <button type="button" class="danger-ghost small" data-act="delete">Eliminar</button>
        </div>
      `;

      card.querySelector('[data-act="edit"]').onclick = () => openEditor(eq, false);
      card.querySelector('[data-act="duplicate"]').onclick = () => duplicateEquipment(eq);
      card.querySelector('[data-act="delete"]').onclick = async () => {
        if (confirm(`¿Eliminar "${eq.name || "esta máquina"}" y sus fotografías?`)) {
          await dbDelete(eq.id);
          if (currentEquipment?.id === eq.id) closeEditor();
          await refreshAll();
        }
      };
      host.appendChild(card);
    });
  }

  function renderLegacyRecords() {
    const legacy = getLegacyEquipments();
    const panel = $("#legacyPanel");
    panel.hidden = legacy.length === 0;
    if (!legacy.length) return;

    $("#legacyCount").textContent = String(legacy.length);
    const host = $("#legacyRecords");
    host.innerHTML = "";
    const active = getActiveVisit();

    legacy.forEach(eq => {
      const div = document.createElement("div");
      div.className = "record";
      div.innerHTML = `
        <h3>${escapeHtml(eq.name || "Equipo")}</h3>
        <p>${escapeHtml([eq.company, eq.center, eq.department, eq.serial].filter(Boolean).join(" · "))}</p>
        <div class="record-actions">
          ${active ? `<button type="button" class="small" data-act="assign">Mover a "${escapeHtml(active.company)}"</button>` : ""}
          <button type="button" class="secondary small" data-act="edit">Editar</button>
          <button type="button" class="danger-ghost small" data-act="delete">Eliminar</button>
        </div>
      `;
      const assignBtn = div.querySelector('[data-act="assign"]');
      if (assignBtn) {
        assignBtn.onclick = async () => {
          eq.visitId = active.id;
          eq.company = active.company;
          eq.center = active.center;
          eq.visitDate = active.date;
          await dbPut(eq);
          await refreshAll();
        };
      }
      div.querySelector('[data-act="edit"]').onclick = () => openEditor(eq, false);
      div.querySelector('[data-act="delete"]').onclick = async () => {
        if (confirm("¿Eliminar este equipo anterior?")) {
          await dbDelete(eq.id);
          await refreshAll();
        }
      };
      host.appendChild(div);
    });
  }

  async function renderTemplateStatus() {
    const custom = await dbGet(TEMPLATE_RECORD_ID);
    const label = $("#templateStateLabel");
    const resetBtn = $("#btnResetTemplate");
    if (custom && custom.dataBase64) {
      label.textContent = `${custom.fileName || "TD_EXCEL_MAQUINARIA.xlsx"} (personalizado)`;
      resetBtn.hidden = false;
    } else {
      label.textContent = "TD_EXCEL_MAQUINARIA.xlsx (integrado)";
      resetBtn.hidden = true;
    }
  }

  // --- Gestión de Visitas ---
  function openVisitForm(visit) {
    const f = $("#visitForm");
    f.reset();
    f.elements.id.value = visit?.id || "";
    f.elements.company.value = visit?.company || "";
    f.elements.center.value = visit?.center || "";
    f.elements.date.value = visit?.date || todayISO();
    f.elements.notes.value = visit?.notes || "";
    $("#visitFormTitle").textContent = visit ? "Editar visita" : "Nueva visita";
    f.hidden = false;
    f.elements.company.focus();
  }

  $("#btnNewVisit").onclick = () => openVisitForm(null);
  $("#btnCreateFirstVisit").onclick = () => openVisitForm(null);
  $("#btnEditVisit").onclick = () => {
    const v = getActiveVisit();
    if (v) openVisitForm(v);
  };
  $("#btnCancelVisit").onclick = () => {
    $("#visitForm").hidden = true;
  };

  $("#visitForm").onsubmit = async e => {
    e.preventDefault();
    const f = e.target;
    const company = f.elements.company.value.trim();
    const center = f.elements.center.value.trim();
    const date = f.elements.date.value || todayISO();
    if (!company || !center) return;

    const existingId = f.elements.id.value;
    const existing = existingId ? allRecords.find(r => r.id === existingId) : null;
    const visit = {
      ...(existing || {}),
      id: existingId || uid(),
      type: "visit",
      company,
      center,
      date,
      notes: f.elements.notes.value.trim(),
      createdAt: existing?.createdAt || Date.now(),
      updatedAt: Date.now()
    };

    await dbPut(visit);
    activeVisitId = visit.id;
    localStorage.setItem(ACTIVE_VISIT_KEY, activeVisitId);
    f.hidden = true;
    await refreshAll();
  };

  $("#visitSelect").onchange = e => {
    activeVisitId = e.target.value;
    localStorage.setItem(ACTIVE_VISIT_KEY, activeVisitId);
    closeEditor();
    renderVisits();
    renderRecords();
    renderLegacyRecords();
  };

  $("#btnDeleteVisit").onclick = async () => {
    const v = getActiveVisit();
    if (!v) return;
    const eqs = getVisitEquipments(v.id);
    const msg = eqs.length
      ? `¿Eliminar la visita "${v.company} · ${v.center}" y sus ${eqs.length} máquina(s) registradas?`
      : `¿Eliminar la visita "${v.company} · ${v.center}"?`;
    if (!confirm(msg)) return;
    for (const eq of eqs) await dbDelete(eq.id);
    await dbDelete(v.id);
    activeVisitId = "";
    localStorage.removeItem(ACTIVE_VISIT_KEY);
    closeEditor();
    await refreshAll();
  };

  // --- Editor de Máquina y Herencia de Campos Repetitivos ---
  function getLastInheritedDefaults(visitId) {
    if (!inheritEnabled || !visitId) return {};
    const visit = allRecords.find(r => r.id === visitId);
    if (visit && visit.lastDefaults) {
      return { ...visit.lastDefaults };
    }
    const eqs = getVisitEquipments(visitId);
    if (!eqs.length) return {};
    const last = eqs[eqs.length - 1];
    return {
      department: last.department || "",
      puesto: last.puesto || "",
      maintSpec: last.maintSpec || "",
      maintRecord: last.maintRecord || ""
    };
  }

  function startNewMachine() {
    const visit = getActiveVisit();
    if (!visit) {
      openVisitForm(null);
      return;
    }
    const defaults = getLastInheritedDefaults(visit.id);
    const fresh = {
      id: uid(),
      type: "equipment",
      visitId: visit.id,
      company: visit.company,
      center: visit.center,
      visitDate: visit.date,
      department: defaults.department || "",
      puesto: defaults.puesto || "",
      configuration: "",
      machineType: "",
      name: "",
      manufacturer: "",
      model: "",
      serial: "",
      yearFab: "",
      yearBuy: "",
      checklist1215: "",
      oca: "",
      ceChassis: "",
      ceDeclaration: "",
      authRequired: "",
      manualSpanish: "",
      maintSpec: defaults.maintSpec || "",
      maintRecord: defaults.maintRecord || "",
      status: "Borrador",
      extraNotes: "",
      photos: [],
      notes: [],
      manuals: [],
      aiProposal: null,
      aiAnalyzedAt: null,
      createdAt: Date.now(),
      updatedAt: Date.now()
    };
    openEditor(fresh, true);
  }

  function duplicateEquipment(source) {
    const copy = normalizeEquipment(source);
    copy.id = uid();
    copy.name = (copy.name || "Equipo") + " (copia)";
    copy.serial = "";
    copy.photos = [];
    copy.notes = [];
    copy.aiProposal = null;
    copy.aiAnalyzedAt = null;
    copy.createdAt = Date.now();
    copy.updatedAt = Date.now();
    openEditor(copy, false);
  }

  function openEditor(eq, markInherited) {
    currentEquipment = normalizeEquipment(eq);
    currentInheritedFlags = {};
    pendingPhoto = null;
    $("#preview").hidden = true;
    $("#notePanel").hidden = true;
    $("#manualAddBox").hidden = true;
    $("#manualSearchResults").hidden = true;
    $("#manualSearchStatus").textContent = "";
    $("#compressionInfo").textContent = "";
    $("#aiAnalyzeStatus").textContent = "Saca foto de la placa o general y pulsa para extraer marca, modelo, serie, año, tipo y CE. Nunca sobrescribe sin tu revisión.";

    const f = $("#equipmentForm");
    f.reset();
    f.elements.id.value = currentEquipment.id;

    const textFields = [
      "department", "puesto", "name", "manufacturer", "model",
      "serial", "yearFab", "yearBuy", "extraNotes"
    ];
    textFields.forEach(k => {
      const isInh = Boolean(markInherited && INHERITABLE_KEYS.includes(k) && currentEquipment[k]);
      setFieldValue(k, currentEquipment[k] || "", isInh);
    });

    const pillFields = [
      "configuration", "machineType", "checklist1215", "oca",
      "ceChassis", "ceDeclaration", "authRequired", "manualSpanish",
      "maintSpec", "maintRecord"
    ];
    pillFields.forEach(k => {
      const isInh = Boolean(markInherited && INHERITABLE_KEYS.includes(k) && currentEquipment[k]);
      setFieldValue(k, currentEquipment[k] || "", isInh);
    });

    f.elements.status.value = currentEquipment.status || "Borrador";
    $("#editorTitle").textContent = currentEquipment.name
      ? `Editar: ${currentEquipment.name}`
      : "Nueva máquina";

    renderPhotos();
    renderNotes();
    renderSavedManuals();
    renderAiProposal(currentEquipment.aiProposal);
    updateCompletenessUI();
    $("#editor").hidden = false;
    $("#editor").scrollIntoView({ behavior: "smooth", block: "start" });
  }

  function closeEditor() {
    currentEquipment = null;
    pendingPhoto = null;
    $("#editor").hidden = true;
    $("#preview").hidden = true;
    $("#notePanel").hidden = true;
    $("#aiProposalCard").hidden = true;
    $("#manualSearchResults").hidden = true;
    $("#equipmentForm").reset();
  }

  async function saveCurrentEquipment() {
    const eq = readFormEquipment();
    if (!eq.name) {
      eq.name = prompt("Indica al menos el nombre de la máquina (Col. E):", "Máquina sin nombre") || "";
      if (!eq.name.trim()) return null;
      eq.name = eq.name.trim();
      $("#equipmentForm").elements.name.value = eq.name;
    }

    if (getMissingRequired(eq).length === 0 && eq.status === "Borrador") {
      eq.status = "Completada";
    }

    await dbPut(eq);

    if (eq.visitId) {
      const visit = allRecords.find(r => r.id === eq.visitId);
      if (visit) {
        visit.lastDefaults = {
          department: eq.department,
          puesto: eq.puesto,
          maintSpec: eq.maintSpec,
          maintRecord: eq.maintRecord
        };
        visit.updatedAt = Date.now();
        await dbPut(visit);
      }
    }

    currentEquipment = eq;
    await refreshAll();
    return eq;
  }

  $("#btnNewMachine").onclick = startNewMachine;
  $("#cancelEdit").onclick = closeEditor;
  $("#btnCloseEditorTop").onclick = closeEditor;

  $("#btnClearInherited").onclick = () => {
    INHERITABLE_KEYS.forEach(k => setFieldValue(k, "", false));
    updateCompletenessUI();
  };

  $("#btnSerialNoVisible").onclick = () => {
    const input = $("#equipmentForm").elements.serial;
    input.value = "NO VISIBLE / SOLICITAR";
    updateCompletenessUI();
  };

  $("#equipmentForm").onsubmit = async e => {
    e.preventDefault();
    const saved = await saveCurrentEquipment();
    if (saved) closeEditor();
  };

  $("#btnSaveAndNext").onclick = async () => {
    const saved = await saveCurrentEquipment();
    if (saved) {
      startNewMachine();
    }
  };

  // --- Lectura de placa / máquina con Google Gemini IA (con revisión previa) ---
  function renderAiProposal(proposal) {
    const card = $("#aiProposalCard");
    if (!proposal || !proposal.fields) {
      card.hidden = true;
      return;
    }

    const currentForm = readFormEquipment();
    $("#aiProposalMeta").textContent = `${proposal.modelUsed || "Gemini"} · ${proposal.photoCount || 1} foto(s) analizada(s)`;
    $("#aiProposalSummary").textContent = proposal.summary || "Revisa los campos detectados y marca los que quieras aplicar a la ficha.";

    const host = $("#aiProposalFields");
    host.innerHTML = "";
    let countDetected = 0;

    AI_PROPOSAL_FIELD_META.forEach(meta => {
      const proposed = proposal.fields[meta.key];
      if (!proposed) return;
      countDetected++;

      const currentVal = currentForm[meta.key] || "";
      const hasConflict = Boolean(currentVal && currentVal !== proposed);
      const conf = proposal.confidence?.[meta.key] || "media";

      const row = document.createElement("label");
      row.className = "ai-check-row";
      row.innerHTML = `
        <input type="checkbox" data-ai-key="${meta.key}" ${hasConflict ? "" : "checked"}>
        <div>
          <div class="ai-field-head">
            <strong>${escapeHtml(meta.label)}</strong>
            <span class="conf-pill ${conf}">Confianza ${conf}</span>
          </div>
          <div class="ai-val">${escapeHtml(displayValueForField(meta.key, proposed))}</div>
          ${hasConflict ? `<div class="ai-diff">Ya tienes escrito: "${escapeHtml(displayValueForField(meta.key, currentVal))}" (desmarcado por seguridad)</div>` : ""}
        </div>
      `;
      host.appendChild(row);
    });

    if (!countDetected) {
      host.innerHTML = `<p class="muted small-text">No se pudieron leer campos claros en las fotografías. Prueba con una foto más cerca y enfocada de la chapa.</p>`;
    }

    if (proposal.extraSpecs) {
      $("#aiExtraSpecsText").textContent = proposal.extraSpecs;
      $("#aiIncludeExtraSpecs").checked = true;
      $("#aiExtraSpecsWrap").hidden = false;
    } else {
      $("#aiExtraSpecsWrap").hidden = true;
    }

    card.hidden = false;
    card.scrollIntoView({ behavior: "smooth", block: "nearest" });
  }

  function applyAiProposal(onlyEmpty) {
    if (!currentEquipment?.aiProposal) return;
    const proposal = currentEquipment.aiProposal;
    const currentForm = readFormEquipment();
    let appliedCount = 0;

    $$("#aiProposalFields input[type=checkbox][data-ai-key]").forEach(cb => {
      if (!cb.checked) return;
      const key = cb.dataset.aiKey;
      const val = proposal.fields[key];
      if (!val) return;
      if (onlyEmpty && currentForm[key]) return;
      setFieldValue(key, val, false);
      appliedCount++;
    });

    if (proposal.extraSpecs && $("#aiIncludeExtraSpecs").checked) {
      const notesEl = $("#equipmentForm").elements.extraNotes;
      const curNotes = notesEl.value.trim();
      const specLine = `[Placa IA] ${proposal.extraSpecs}`;
      if (!curNotes.includes(proposal.extraSpecs)) {
        notesEl.value = curNotes ? `${curNotes}\n${specLine}` : specLine;
      }
    }

    currentEquipment.aiProposal = null;
    currentEquipment.aiAnalyzedAt = proposal.analyzedAt || new Date().toISOString();
    $("#aiProposalCard").hidden = true;
    $("#aiAnalyzeStatus").textContent = `Aplicados ${appliedCount} campo(s) de la lectura IA. Revisa la ficha y guarda cuando quieras.`;
    updateCompletenessUI();
  }

  $("#btnApplyAiSelected").onclick = () => applyAiProposal(false);
  $("#btnApplyAiEmptyOnly").onclick = () => applyAiProposal(true);
  $("#btnDiscardAiProposal").onclick = () => {
    if (currentEquipment) currentEquipment.aiProposal = null;
    $("#aiProposalCard").hidden = true;
  };

  $("#btnAnalyzePhotos").onclick = async () => {
    if (!currentEquipment) return;
    if (!getApiKey()) {
      openAiModal();
      return;
    }
    if (!navigator.onLine) {
      $("#aiAnalyzeStatus").textContent = "Estás sin cobertura. Guarda la ficha con sus fotos y usa 'Analizar pendientes con IA' al salir de la nave.";
      return;
    }
    const photos = currentEquipment.photos || [];
    if (!photos.length) {
      $("#aiAnalyzeStatus").textContent = "Primero haz o selecciona al menos una fotografía (de placa o general) y pulsa 'Sí, guardar foto'.";
      return;
    }

    const btn = $("#btnAnalyzePhotos");
    btn.disabled = true;
    $("#aiAnalyzeStatus").textContent = `Analizando ${Math.min(photos.length, 3)} fotografía(s) con Google Gemini (${getAiModel()})…`;

    try {
      const formSnapshot = readFormEquipment();
      const proposal = await window.PRLGeminiAI.analyzeMachinePhotos(
        getApiKey(),
        getAiModel(),
        photos,
        { existingName: formSnapshot.name }
      );
      currentEquipment.aiProposal = proposal;
      currentEquipment.aiAnalyzedAt = proposal.analyzedAt;
      renderAiProposal(proposal);
      $("#aiAnalyzeStatus").textContent = "Lectura completada. Revisa la propuesta arriba antes de aplicar.";
    } catch (err) {
      $("#aiAnalyzeStatus").textContent = "Error IA: " + err.message;
    } finally {
      btn.disabled = false;
    }
  };

  // --- Análisis IA en bloque para visitas sacadas offline ---
  $("#btnBatchAnalyze").onclick = async () => {
    const visit = getActiveVisit();
    if (!visit) return;
    if (!getApiKey()) {
      openAiModal();
      return;
    }
    if (!navigator.onLine) {
      $("#batchAiStatus").textContent = "Necesitas conexión a internet para ejecutar el análisis en bloque.";
      return;
    }

    const pending = getVisitEquipments(visit.id).filter(needsBatchAi);
    if (!pending.length) return;

    batchRunning = true;
    batchAbort = false;
    $("#btnBatchAnalyze").disabled = true;
    $("#btnStopBatchAi").hidden = false;

    let okCount = 0;
    let errCount = 0;

    for (let i = 0; i < pending.length; i++) {
      if (batchAbort) break;
      const eq = pending[i];
      $("#batchAiStatus").textContent = `Analizando ${i + 1} de ${pending.length}: ${eq.name || "Equipo sin nombre"}…`;
      try {
        const proposal = await window.PRLGeminiAI.analyzeMachinePhotos(
          getApiKey(),
          getAiModel(),
          eq.photos,
          { existingName: eq.name }
        );
        eq.aiProposal = proposal;
        eq.aiAnalyzedAt = proposal.analyzedAt;
        eq.updatedAt = Date.now();
        await dbPut(eq);
        okCount++;
      } catch (err) {
        errCount++;
        $("#batchAiStatus").textContent = `Aviso en "${eq.name || "Equipo"}": ${err.message}`;
        // Si es 429 o fallo de clave, parar para no quemar peticiones
        if (/429|clave|403|400/i.test(err.message)) {
          batchAbort = true;
          break;
        }
      }
    }

    batchRunning = false;
    $("#btnStopBatchAi").hidden = true;
    await refreshAll();
    $("#batchAiStatus").textContent = batchAbort
      ? `Análisis detenido: ${okCount} listo(s) para revisar, ${errCount} con error.`
      : `Análisis en bloque completado: ${okCount} propuesta(s) listas para revisar${errCount ? ` (${errCount} con error)` : ""}.`;
  };

  $("#btnStopBatchAi").onclick = () => {
    batchAbort = true;
    $("#batchAiStatus").textContent = "Deteniendo al acabar la máquina actual…";
  };

  // --- Buscador asistido de manuales en castellano ---
  function renderSavedManuals() {
    const manuals = currentEquipment?.manuals || [];
    $("#savedManualsChip").textContent = `${manuals.length} enlace${manuals.length === 1 ? "" : "s"}`;
    const host = $("#savedManualsList");
    host.innerHTML = "";
    const curManualSpanish = $("#equipmentForm").elements.manualSpanish.value;

    manuals.forEach((m, idx) => {
      const div = document.createElement("div");
      div.className = "saved-manual-row";
      div.innerHTML = `
        <a href="${escapeHtml(m.url)}" target="_blank" rel="noopener noreferrer">${escapeHtml(m.title || m.url)} ↗</a>
        <div class="manual-link-actions">
          <small class="muted">${escapeHtml(m.source || "Guardado")}</small>
          ${curManualSpanish !== "SI" ? `<button type="button" class="small" data-act="mark-si">Marcar Col. P = SI</button>` : ""}
          <button type="button" class="secondary small" data-act="remove">Quitar</button>
        </div>
      `;
      const markBtn = div.querySelector('[data-act="mark-si"]');
      if (markBtn) {
        markBtn.onclick = () => {
          setFieldValue("manualSpanish", "SI", false);
          updateCompletenessUI();
          renderSavedManuals();
        };
      }
      div.querySelector('[data-act="remove"]').onclick = () => {
        currentEquipment.manuals.splice(idx, 1);
        renderSavedManuals();
      };
      host.appendChild(div);
    });
  }

  function addManualLink(title, url, source) {
    if (!currentEquipment) return;
    const cleanUrl = String(url || "").trim();
    if (!/^https?:\/\//i.test(cleanUrl)) {
      alert("Introduce una URL válida que empiece por https:// o http://");
      return;
    }
    currentEquipment.manuals = currentEquipment.manuals || [];
    if (currentEquipment.manuals.some(m => m.url === cleanUrl)) {
      $("#manualSearchStatus").textContent = "Ese enlace ya estaba guardado en esta ficha.";
      return;
    }
    currentEquipment.manuals.push({
      title: String(title || cleanUrl).trim(),
      url: cleanUrl,
      source: source || "Manual",
      date: new Date().toISOString()
    });
    renderSavedManuals();
    $("#manualSearchStatus").textContent = "Manual guardado en la ficha (se incluirá en el paquete auxiliar ZIP).";
  }

  $("#btnGoogleManualPdf").onclick = () => {
    const urls = window.PRLGeminiAI.buildDirectGoogleUrls(readFormEquipment());
    window.open(urls.pdfUrl, "_blank", "noopener,noreferrer");
  };

  $("#btnGoogleSpecSheet").onclick = () => {
    const urls = window.PRLGeminiAI.buildDirectGoogleUrls(readFormEquipment());
    window.open(urls.specUrl, "_blank", "noopener,noreferrer");
  };

  $("#btnToggleAddManual").onclick = () => {
    const box = $("#manualAddBox");
    box.hidden = !box.hidden;
    if (!box.hidden) {
      const eq = readFormEquipment();
      $("#manualTitleInput").value = [eq.manufacturer, eq.model, eq.name].filter(Boolean).join(" ") || "Manual de instrucciones";
      $("#manualUrlInput").value = "";
      $("#manualUrlInput").focus();
    }
  };

  $("#btnCancelManualUrl").onclick = () => { $("#manualAddBox").hidden = true; };
  $("#btnSaveManualUrl").onclick = () => {
    addManualLink($("#manualTitleInput").value, $("#manualUrlInput").value, "Añadido manual");
    $("#manualAddBox").hidden = true;
  };

  $("#btnSearchManualAi").onclick = async () => {
    if (!currentEquipment) return;
    if (!getApiKey()) {
      openAiModal();
      return;
    }
    if (!navigator.onLine) {
      $("#manualSearchStatus").textContent = "Sin conexión. Necesitas cobertura para buscar manuales en internet.";
      return;
    }

    const eq = readFormEquipment();
    const btn = $("#btnSearchManualAi");
    btn.disabled = true;
    $("#manualSearchResults").hidden = true;
    $("#manualSearchStatus").textContent = "Buscando manuales oficiales en castellano con Gemini + Google Search…";

    try {
      const res = await window.PRLGeminiAI.searchManuals(getApiKey(), getAiModel(), eq);
      const host = $("#manualSearchResults");
      host.innerHTML = "";

      if (res.summary) {
        const p = document.createElement("p");
        p.className = "manual-res-summary";
        p.textContent = res.summary;
        host.appendChild(p);
      }

      if (res.links.length) {
        res.links.forEach(item => {
          const row = document.createElement("div");
          row.className = "manual-link-item";
          row.innerHTML = `
            <a href="${escapeHtml(item.url)}" target="_blank" rel="noopener noreferrer">${escapeHtml(item.title)} ↗</a>
            <div class="manual-link-actions">
              <button type="button" class="small" data-act="save">Guardar en ficha</button>
              <a href="${escapeHtml(item.url)}" target="_blank" rel="noopener noreferrer" class="link-btn">Comprobar documento</a>
            </div>
          `;
          row.querySelector('[data-act="save"]').onclick = () => addManualLink(item.title, item.url, item.source);
          host.appendChild(row);
        });
        $("#manualSearchStatus").textContent = `${res.links.length} enlace(s) encontrados. Ábrelo para verificar que corresponde al modelo y pulsa 'Guardar en ficha'.`;
      } else {
        $("#manualSearchStatus").textContent = "Gemini no encontró enlaces directos verificables. Prueba con el botón 'Google (PDF castellano)'.";
      }
      host.hidden = false;
    } catch (err) {
      $("#manualSearchStatus").textContent = "No se pudo completar la búsqueda con IA: " + err.message + " (puedes usar el botón 'Google (PDF castellano)').";
    } finally {
      btn.disabled = false;
    }
  };

  // --- Compresión automática de fotos (Canvas max 1600px JPEG 0.78) ---
  function compressImageFile(file, maxDim = 1600, quality = 0.78) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onerror = () => reject(new Error("No se pudo leer la imagen."));
      reader.onload = () => {
        const img = new Image();
        img.onerror = () => reject(new Error("Formato de imagen no válido."));
        img.onload = () => {
          let w = img.naturalWidth || img.width;
          let h = img.naturalHeight || img.height;
          if (w > maxDim || h > maxDim) {
            if (w >= h) {
              h = Math.round((h * maxDim) / w);
              w = maxDim;
            } else {
              w = Math.round((w * maxDim) / h);
              h = maxDim;
            }
          }
          const canvas = document.createElement("canvas");
          canvas.width = w;
          canvas.height = h;
          const ctx = canvas.getContext("2d");
          ctx.fillStyle = "#ffffff";
          ctx.fillRect(0, 0, w, h);
          ctx.drawImage(img, 0, 0, w, h);
          const dataUrl = canvas.toDataURL("image/jpeg", quality);
          const approxBytes = Math.round((dataUrl.length * 3) / 4);
          resolve({
            dataUrl,
            width: w,
            height: h,
            originalBytes: file.size || 0,
            compressedBytes: approxBytes
          });
        };
        img.src = reader.result;
      };
      reader.readAsDataURL(file);
    });
  }

  function resetPhotoInputs() {
    $("#cameraInput").value = "";
    $("#galleryInput").value = "";
  }

  async function handlePhotoSelection(fileList, source) {
    const files = Array.from(fileList || []).filter(f => f && f.type.startsWith("image/"));
    if (!files.length) return;
    lastPhotoSource = source;

    if (files.length === 1) {
      const file = files[0];
      $("#compressionInfo").textContent = "Comprimiendo fotografía…";
      try {
        const res = await compressImageFile(file);
        pendingPhoto = {
          id: uid(),
          data: res.dataUrl,
          kind: selectedPhotoKind,
          name: file.name || "foto.jpg",
          source,
          date: new Date().toISOString()
        };
        $("#previewImg").src = res.dataUrl;
        const originLabel = source === "gallery" ? "Galería" : "Cámara";
        $("#previewMeta").textContent = `${originLabel} · Tipo: ${selectedPhotoKind} · ${res.width}×${res.height}px · ${formatBytes(res.originalBytes)} → ${formatBytes(res.compressedBytes)}`;
        $("#preview").hidden = false;
        $("#compressionInfo").textContent = "";
      } catch (err) {
        $("#compressionInfo").textContent = "Error al procesar la foto: " + err.message;
      }
      return;
    }

    if (!currentEquipment) return;
    currentEquipment.photos = currentEquipment.photos || [];
    pendingPhoto = null;
    $("#preview").hidden = true;

    let added = 0;
    let totalOrig = 0;
    let totalComp = 0;
    for (let i = 0; i < files.length; i++) {
      $("#compressionInfo").textContent = `Comprimiendo foto ${i + 1} de ${files.length} desde galería…`;
      try {
        const res = await compressImageFile(files[i]);
        currentEquipment.photos.push({
          id: uid(),
          data: res.dataUrl,
          kind: selectedPhotoKind,
          name: files[i].name || `galeria_${i + 1}.jpg`,
          source: "gallery",
          date: new Date().toISOString()
        });
        added++;
        totalOrig += res.originalBytes;
        totalComp += res.compressedBytes;
      } catch (_) {}
    }
    resetPhotoInputs();
    renderPhotos();
    $("#compressionInfo").textContent = added
      ? `${added} foto${added === 1 ? "" : "s"} añadida${added === 1 ? "" : "s"} desde galería (${formatBytes(totalOrig)} → ${formatBytes(totalComp)}).`
      : "No se pudieron procesar las imágenes seleccionadas.";
  }

  $("#cameraInput").onchange = e => handlePhotoSelection(e.target.files, "camera");
  $("#galleryInput").onchange = e => handlePhotoSelection(e.target.files, "gallery");

  $("#acceptPhoto").onclick = async () => {
    if (!pendingPhoto || !currentEquipment) return;
    currentEquipment.photos = currentEquipment.photos || [];
    currentEquipment.photos.push(pendingPhoto);
    pendingPhoto = null;
    $("#preview").hidden = true;
    resetPhotoInputs();
    renderPhotos();
  };

  $("#noSavePhoto").onclick = () => {
    pendingPhoto = null;
    $("#preview").hidden = true;
    resetPhotoInputs();
    if (selectedPhotoKind === "general" || selectedPhotoKind === "placa") {
      $("#notePanel").hidden = false;
      $("#photoNote").value = "Solicitar información a la empresa.";
      $("#photoNote").focus();
    }
  };

  $("#retakePhoto").onclick = () => {
    resetPhotoInputs();
    if (lastPhotoSource === "gallery") {
      $("#galleryInput").click();
    } else {
      $("#cameraInput").click();
    }
  };

  $("#discardPhoto").onclick = () => {
    pendingPhoto = null;
    $("#preview").hidden = true;
    resetPhotoInputs();
  };

  $("#saveNote").onclick = () => {
    if (!currentEquipment) return;
    currentEquipment.notes = currentEquipment.notes || [];
    currentEquipment.notes.push({
      text: $("#photoNote").value.trim() || "Solicitar información a la empresa.",
      date: new Date().toISOString(),
      kind: selectedPhotoKind
    });
    $("#notePanel").hidden = true;
    $("#photoNote").value = "Solicitar información a la empresa.";
    renderNotes();
  };

  $("#cancelNote").onclick = () => {
    $("#notePanel").hidden = true;
    $("#photoNote").value = "Solicitar información a la empresa.";
  };

  function renderPhotos() {
    const photos = currentEquipment?.photos || [];
    $("#photoCountChip").textContent = `${photos.length} foto${photos.length === 1 ? "" : "s"}`;
    const host = $("#photoList");
    host.innerHTML = "";
    photos.forEach((p, idx) => {
      const wrap = document.createElement("div");
      wrap.className = "photo-item";
      const img = document.createElement("img");
      img.src = p.data;
      img.alt = p.kind || "foto";
      img.onclick = () => openLightbox(p.data, `${p.kind || "Foto"} · ${new Date(p.date || Date.now()).toLocaleString()}`);
      const lbl = document.createElement("small");
      lbl.textContent = p.kind || "foto";
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "secondary";
      btn.textContent = "Quitar";
      btn.onclick = () => {
        if (confirm("¿Quitar esta fotografía?")) {
          currentEquipment.photos.splice(idx, 1);
          renderPhotos();
        }
      };
      wrap.append(img, lbl, btn);
      host.appendChild(wrap);
    });
  }

  function renderNotes() {
    const notes = currentEquipment?.notes || [];
    const host = $("#notesList");
    host.innerHTML = "";
    notes.forEach((n, idx) => {
      const item = document.createElement("div");
      item.className = "note-item";
      item.innerHTML = `
        <div>
          <strong>${escapeHtml(n.text)}</strong>
          <small>${escapeHtml(n.kind || "observación")} · ${new Date(n.date || Date.now()).toLocaleDateString()}</small>
        </div>
        <button type="button" class="secondary small" aria-label="Eliminar nota">×</button>
      `;
      item.querySelector("button").onclick = () => {
        currentEquipment.notes.splice(idx, 1);
        renderNotes();
      };
      host.appendChild(item);
    });
  }

  function openLightbox(src, caption) {
    $("#lightboxImg").src = src;
    $("#lightboxCaption").textContent = caption || "";
    $("#lightbox").hidden = false;
  }
  $("#lightboxClose").onclick = () => { $("#lightbox").hidden = true; };
  $("#lightbox").onclick = e => {
    if (e.target === $("#lightbox")) $("#lightbox").hidden = true;
  };

  // --- Plantilla Excel personalizada opcional ---
  function arrayBufferToBase64(buffer) {
    const bytes = new Uint8Array(buffer);
    let binary = "";
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
      binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    return btoa(binary);
  }

  function base64ToArrayBuffer(b64) {
    const binary = atob(b64);
    const bytes = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
    return bytes.buffer;
  }

  function dataUrlToUint8Array(dataUrl) {
    const comma = dataUrl.indexOf(",");
    const b64 = comma >= 0 ? dataUrl.slice(comma + 1) : dataUrl;
    return new Uint8Array(base64ToArrayBuffer(b64));
  }

  async function loadTemplateArrayBuffer() {
    const custom = await dbGet(TEMPLATE_RECORD_ID);
    if (custom && custom.dataBase64) {
      return base64ToArrayBuffer(custom.dataBase64);
    }
    const resp = await fetch(BUNDLED_TEMPLATE_URL);
    if (!resp.ok) {
      throw new Error("No se encontró TD_EXCEL_MAQUINARIA.xlsx en el servidor/caché. Asegúrate de subir todos los archivos del ZIP.");
    }
    return resp.arrayBuffer();
  }

  $("#btnLoadCustomTemplate").onclick = () => $("#customTemplateInput").click();
  $("#customTemplateInput").onchange = async e => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const buf = await file.arrayBuffer();
      await dbPut({
        id: TEMPLATE_RECORD_ID,
        type: "template",
        fileName: file.name,
        dataBase64: arrayBufferToBase64(buf),
        updatedAt: Date.now()
      });
      await renderTemplateStatus();
      $("#exportStatus").textContent = `Plantilla personalizada "${file.name}" guardada correctamente.`;
    } catch (err) {
      $("#exportStatus").textContent = "Error al guardar plantilla: " + err.message;
    } finally {
      e.target.value = "";
    }
  };

  $("#btnResetTemplate").onclick = async () => {
    await dbDelete(TEMPLATE_RECORD_ID);
    await renderTemplateStatus();
    $("#exportStatus").textContent = "Restaurado el molde integrado TD_EXCEL_MAQUINARIA.xlsx.";
  };

  function triggerDownload(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1500);
  }

  // --- Exportar Excel (Carga Exel exacto) ---
  $("#btnExportExcel").onclick = async () => {
    const visit = getActiveVisit();
    if (!visit) return;
    const eqs = getVisitEquipments(visit.id);
    if (!eqs.length) {
      alert("Esta visita todavía no tiene máquinas registradas.");
      return;
    }

    const incomplete = eqs.filter(e => getMissingRequired(e).length > 0);
    if (incomplete.length > 0) {
      const ok = confirm(
        `Hay ${incomplete.length} máquina(s) con campos obligatorios (*) sin rellenar.\n\n` +
        `¿Quieres exportar el Excel igualmente ahora?`
      );
      if (!ok) return;
    }

    $("#exportStatus").textContent = "Generando archivo Excel sobre plantilla Carga Exel…";
    try {
      const templateBuf = await loadTemplateArrayBuffer();
      const rows = eqs.map(eq => [
        eq.department || "",
        eq.puesto || "",
        eq.configuration || "",
        eq.machineType || "",
        eq.name || "",
        eq.manufacturer || "",
        eq.model || "",
        eq.serial || "",
        eq.yearFab || "",
        eq.yearBuy || "",
        eq.checklist1215 || "",
        eq.oca || "",
        eq.ceChassis || "",
        eq.ceDeclaration || "",
        eq.authRequired || "",
        eq.manualSpanish || "",
        eq.maintSpec || "",
        eq.maintRecord || ""
      ]);

      const blob = await window.PRLXlsxExporter.generateXlsxFromTemplate(templateBuf, rows);
      const fname = `MAQUINARIA_${sanitizeFilename(visit.company)}_${sanitizeFilename(visit.center)}_${visit.date || todayISO()}.xlsx`;
      triggerDownload(blob, fname);
      $("#exportStatus").textContent = `Excel generado: ${fname} (${eqs.length} equipos, molde Carga Exel + Hoja1 intactos).`;
    } catch (err) {
      $("#exportStatus").textContent = "Error al exportar Excel: " + err.message;
    }
  };

  // --- Exportar Paquete Auxiliar (Fotos + Manuales + Observaciones + Informe HTML) ---
  $("#btnExportAuxZip").onclick = async () => {
    const visit = getActiveVisit();
    if (!visit) return;
    const eqs = getVisitEquipments(visit.id);
    if (!eqs.length) {
      alert("Esta visita todavía no tiene máquinas registradas.");
      return;
    }

    $("#exportStatus").textContent = "Empaquetando fotografías, manuales y observaciones en ZIP…";
    try {
      const zipFiles = [];
      const obsLines = [
        `PRL SCAN v2.0 - RESUMEN DE OBSERVACIONES Y MANUALES`,
        `Empresa: ${visit.company}`,
        `Centro: ${visit.center}`,
        `Fecha: ${visit.date}`,
        visit.notes ? `Notas visita: ${visit.notes}` : "",
        `==================================================`,
        ""
      ].filter(Boolean);

      const htmlCards = [];
      let totalPhotos = 0;
      let totalManuals = 0;

      eqs.forEach((eq, i) => {
        const num = String(i + 1).padStart(2, "0");
        const safeName = sanitizeFilename(eq.name || "equipo");
        const safeSerial = sanitizeFilename(eq.serial || "sin_serie");
        const photoNames = [];

        (eq.photos || []).forEach((p, pi) => {
          const kind = sanitizeFilename(p.kind || "foto");
          const photoPath = `fotos/${num}_${safeName}_${safeSerial}_${kind}_${pi + 1}.jpg`;
          zipFiles.push({
            name: photoPath,
            data: dataUrlToUint8Array(p.data),
            compress: false
          });
          photoNames.push(photoPath);
          totalPhotos++;
        });

        const eqNotes = [];
        if (eq.extraNotes) eqNotes.push(eq.extraNotes);
        (eq.notes || []).forEach(n => eqNotes.push(`[${n.kind || "nota"}] ${n.text}`));

        const eqManuals = eq.manuals || [];
        totalManuals += eqManuals.length;

        const missing = getMissingRequired(eq).map(m => m.label);
        if (eqNotes.length || eqManuals.length || missing.length) {
          obsLines.push(`${num}. ${eq.name || "Sin nombre"} (S/N: ${eq.serial || "—"}) · ${eq.department || "—"} / ${eq.puesto || "—"}`);
          if (missing.length) obsLines.push(`   Pendiente obligatorio: ${missing.join(", ")}`);
          eqNotes.forEach(t => obsLines.push(`   Nota: ${t}`));
          eqManuals.forEach(m => obsLines.push(`   Manual: ${m.title || m.url} -> ${m.url}`));
          obsLines.push("");
        }

        htmlCards.push(`
          <section class="card">
            <h2>${num}. ${escapeHtml(eq.name || "Sin nombre")} <small>(${escapeHtml(eq.serial || "Sin nº serie")})</small></h2>
            <p><strong>Ubicación:</strong> ${escapeHtml(eq.department || "—")} · ${escapeHtml(eq.puesto || "—")}</p>
            <p><strong>Marca / Modelo / Años:</strong> ${escapeHtml(eq.manufacturer || "—")} / ${escapeHtml(eq.model || "—")} · Fab: ${escapeHtml(eq.yearFab || "—")} · Compra: ${escapeHtml(eq.yearBuy || "—")}</p>
            <p><strong>Clasificación:</strong> ${escapeHtml(eq.configuration || "—")} · ${escapeHtml(eq.machineType || "—")}</p>
            ${missing.length ? `<p class="warn"><strong>Faltan campos obligatorios:</strong> ${escapeHtml(missing.join(", "))}</p>` : ""}
            ${eqManuals.length ? `<p><strong>Manuales / fichas localizadas:</strong><br>${eqManuals.map(m => `<a href="${escapeHtml(m.url)}" target="_blank">${escapeHtml(m.title || m.url)}</a>`).join("<br>")}</p>` : ""}
            ${eqNotes.length ? `<p><strong>Observaciones:</strong><br>${eqNotes.map(escapeHtml).join("<br>")}</p>` : ""}
            ${photoNames.length ? `<div class="thumbs">${photoNames.map(pn => `<figure><img src="${escapeHtml(pn)}" alt=""><figcaption>${escapeHtml(pn.replace("fotos/", ""))}</figcaption></figure>`).join("")}</div>` : "<p><em>Sin fotografías</em></p>"}
          </section>
        `);
      });

      const reportHtml = `<!doctype html><html lang="es"><head><meta charset="utf-8"><title>Informe auxiliar - ${escapeHtml(visit.company)}</title>
<style>body{font:14px/1.45 system-ui,sans-serif;max-width:960px;margin:20px auto;padding:0 14px;color:#172633}h1{color:#173b57;border-bottom:2px solid #173b57;padding-bottom:8px}.card{border:1px solid #d5e0e7;border-radius:10px;padding:12px 14px;margin:12px 0;page-break-inside:avoid}.warn{color:#b45309;background:#fef3c7;padding:6px 8px;border-radius:6px}.thumbs{display:flex;flex-wrap:wrap;gap:10px;margin-top:8px}figure{margin:0;width:210px}figure img{width:100%;height:150px;object-fit:cover;border-radius:6px;border:1px solid #cbd7e0}figcaption{font-size:11px;color:#5c707e;word-break:break-all}a{color:#176b9b}</style></head>
<body><h1>Informe auxiliar de visita · PRL Scan v2.0</h1>
<p><strong>Empresa:</strong> ${escapeHtml(visit.company)} · <strong>Centro:</strong> ${escapeHtml(visit.center)} · <strong>Fecha:</strong> ${escapeHtml(visit.date)}</p>
${visit.notes ? `<p><strong>Notas de visita:</strong> ${escapeHtml(visit.notes)}</p>` : ""}
${htmlCards.join("")}
</body></html>`;

      zipFiles.push({ name: "resumen_visita.html", data: reportHtml, compress: true });
      zipFiles.push({ name: "observaciones.txt", data: obsLines.join("\n"), compress: true });

      const zipBlob = await window.PRLXlsxExporter.createZipArchive(zipFiles);
      const fname = `FOTOS_NOTAS_${sanitizeFilename(visit.company)}_${sanitizeFilename(visit.center)}_${visit.date || todayISO()}.zip`;
      triggerDownload(zipBlob, fname);
      $("#exportStatus").textContent = `Paquete auxiliar descargado: ${fname} (${totalPhotos} fotos, ${totalManuals} manuales, resumen HTML y observaciones).`;
    } catch (err) {
      $("#exportStatus").textContent = "Error al crear paquete auxiliar: " + err.message;
    }
  };

  // --- Copias de seguridad JSON (nunca incluyen la clave API de Gemini) ---
  function validBackup(data) {
    return (
      data &&
      data.app === "PRL Scan" &&
      Array.isArray(data.records) &&
      data.records.every(
        x =>
          x &&
          typeof x === "object" &&
          typeof x.id === "string" &&
          ["visit", "company", "center", "department", "section", "equipment"].includes(x.type)
      )
    );
  }

  $("#exportBackup").onclick = async () => {
    try {
      const records = (await dbGetAll()).filter(r => r.type !== "template");
      const backup = {
        app: "PRL Scan",
        backupVersion: 3,
        exportedAt: new Date().toISOString(),
        records
      };
      const stamp = new Date().toISOString().replace(/[:.]/g, "-").slice(0, 19);
      const blob = new Blob([JSON.stringify(backup, null, 2)], { type: "application/json;charset=utf-8" });
      triggerDownload(blob, `PRLScan_copia_${stamp}.json`);
      $("#backupStatus").textContent = `Copia descargada correctamente (${records.length} registros, sin clave API).`;
    } catch (err) {
      $("#backupStatus").textContent = "No se pudo crear la copia: " + err.message;
    }
  };

  $("#importBackupButton").onclick = () => $("#importBackupFile").click();
  $("#importBackupFile").onchange = async e => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const parsed = JSON.parse(await file.text());
      if (!validBackup(parsed)) {
        throw new Error("El archivo no tiene el formato válido de una copia de PRL Scan.");
      }
      if (
        !confirm(
          `La copia contiene ${parsed.records.length} registros.\n` +
          `Se añadirán los nuevos y se actualizarán los que tengan el mismo ID. ¿Continuar?`
        )
      ) {
        return;
      }
      const tx = db.transaction(STORE, "readwrite");
      const store = tx.objectStore(STORE);
      for (const rec of parsed.records) {
        store.put(rec.type === "equipment" ? normalizeEquipment(rec) : rec);
      }
      await new Promise((resolve, reject) => {
        tx.oncomplete = resolve;
        tx.onerror = () => reject(tx.error);
        tx.onabort = () => reject(tx.error || new Error("Importación cancelada"));
      });
      await refreshAll();
      $("#backupStatus").textContent = `Importación completada: ${parsed.records.length} registros procesados.`;
    } catch (err) {
      $("#backupStatus").textContent = "No se pudo importar la copia: " + err.message;
    } finally {
      e.target.value = "";
    }
  };

  // --- Buscador y estado de red ---
  $("#searchInput").addEventListener("input", renderRecords);

  function updateOnlineBadge() {
    const badge = $("#netBadge");
    if (navigator.onLine) {
      badge.textContent = "Online";
      badge.className = "net-badge online";
    } else {
      badge.textContent = "Modo Offline";
      badge.className = "net-badge offline";
    }
  }
  window.addEventListener("online", updateOnlineBadge);
  window.addEventListener("offline", updateOnlineBadge);

  // --- Arranque ---
  if ("serviceWorker" in navigator) {
    window.addEventListener("load", () => {
      navigator.serviceWorker.register("./sw.js").catch(() => {});
    });
  }

  (async () => {
    try {
      initStaticControls();
      updateOnlineBadge();
      updateAiHeaderBadge();
      db = await openDB();
      await refreshAll();
    } catch (err) {
      alert("No se pudo abrir el almacenamiento local: " + err.message);
    }
  })();
})();
