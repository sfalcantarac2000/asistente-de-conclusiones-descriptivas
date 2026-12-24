/* ============================================================================
   Asistente de Conclusiones Descriptivas — Versión Online (Vercel Stateless)
   - Autoguardado local en el navegador (localStorage, 0 bytes en servidor/Drive)
   - Llenado pantalla por pantalla (libro por libro) como tabla de Excel
   - Dashboard dinámico con filtros Glassmorphism + desplegables por calificación
   - Entregables:
       1. Excel base de datos lleno con exactamente el mismo nombre subido (.xlsx)
       2. Consolidación de Evaluación en Word lleno (.docx)
   ============================================================================ */

const STORAGE_KEY = "asistente_conclusiones_online_v1";
const AUTH_SESSION_KEY = "holapp_conclusiones_auth_v1";

let appInitialized = false;

// --- HolApp Interactive Particle Background (Tono Plomo) -------------------

function initHolAppPlomoBackground() {
  const canvas = document.getElementById("holapp-bg");
  if (!canvas || canvas.dataset.init === "1") return;
  canvas.dataset.init = "1";
  const ctx = canvas.getContext("2d");
  let width = 0;
  let height = 0;
  let dpr = Math.min(window.devicePixelRatio || 1, 2);
  const pointer = { x: null, y: null, smoothX: null, smoothY: null, radius: 185 };
  let nodes = [];

  function NodeItem() {
    this.x = Math.random() * width;
    this.y = Math.random() * height;
    this.vx = (Math.random() - 0.5) * 0.4;
    this.vy = (Math.random() - 0.5) * 0.4;
    this.baseR = Math.random() * 1.8 + 1.0;
    this.r = this.baseR;
    this.alpha = Math.random() * 0.4 + 0.22;
    this.color = Math.random() > 0.45 ? "#cbd5e1" : "#64748b";
  }

  NodeItem.prototype.update = function () {
    this.x += this.vx;
    this.y += this.vy;
    if (this.x < 0 || this.x > width) this.vx *= -1;
    if (this.y < 0 || this.y > height) this.vy *= -1;
    if (pointer.smoothX !== null && pointer.smoothY !== null) {
      const dx = pointer.smoothX - this.x;
      const dy = pointer.smoothY - this.y;
      const dist = Math.hypot(dx, dy);
      if (dist < pointer.radius && dist > 1) {
        const force = (pointer.radius - dist) / pointer.radius;
        this.x -= (dx / dist) * force * 1.9;
        this.y -= (dy / dist) * force * 1.9;
        this.r = this.baseR + force * 2.2;
      } else {
        this.r += (this.baseR - this.r) * 0.08;
      }
    }
  };

  NodeItem.prototype.draw = function () {
    ctx.beginPath();
    ctx.arc(this.x, this.y, this.r, 0, Math.PI * 2);
    ctx.fillStyle = this.color;
    ctx.globalAlpha = this.alpha;
    ctx.fill();
  };

  function setupCanvas() {
    width = document.documentElement.clientWidth || window.innerWidth;
    height = document.documentElement.clientHeight || window.innerHeight;
    dpr = Math.min(window.devicePixelRatio || 1, 2);
    canvas.width = width * dpr;
    canvas.height = height * dpr;
    canvas.style.width = width + "px";
    canvas.style.height = height + "px";
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    const count = Math.min(85, Math.max(36, Math.floor((width * height) / 15500)));
    nodes = Array.from({ length: count }, () => new NodeItem());
  }

  function render() {
    const gate = document.getElementById("loginGate");
    if (!gate || gate.classList.contains("hidden")) {
      requestAnimationFrame(render);
      return;
    }
    ctx.clearRect(0, 0, width, height);
    if (pointer.x !== null && pointer.y !== null) {
      if (pointer.smoothX === null) {
        pointer.smoothX = pointer.x;
        pointer.smoothY = pointer.y;
      } else {
        pointer.smoothX += (pointer.x - pointer.smoothX) * 0.12;
        pointer.smoothY += (pointer.y - pointer.smoothY) * 0.12;
      }
      const glow = ctx.createRadialGradient(
        pointer.smoothX,
        pointer.smoothY,
        0,
        pointer.smoothX,
        pointer.smoothY,
        260
      );
      glow.addColorStop(0, "rgba(203, 213, 225, 0.16)");
      glow.addColorStop(0.5, "rgba(100, 116, 139, 0.07)");
      glow.addColorStop(1, "rgba(11, 13, 17, 0)");
      ctx.globalAlpha = 1;
      ctx.fillStyle = glow;
      ctx.fillRect(0, 0, width, height);
    }
    for (let i = 0; i < nodes.length; i++) {
      nodes[i].update();
      nodes[i].draw();
    }
    for (let i = 0; i < nodes.length; i++) {
      for (let j = i + 1; j < nodes.length; j++) {
        const dist = Math.hypot(nodes[i].x - nodes[j].x, nodes[i].y - nodes[j].y);
        if (dist < 135) {
          ctx.beginPath();
          ctx.strokeStyle = "#94a3b8";
          ctx.globalAlpha = (1 - dist / 135) * 0.16;
          ctx.lineWidth = 0.9;
          ctx.moveTo(nodes[i].x, nodes[i].y);
          ctx.lineTo(nodes[j].x, nodes[j].y);
          ctx.stroke();
        }
      }
      if (pointer.smoothX !== null && pointer.smoothY !== null) {
        const pDist = Math.hypot(nodes[i].x - pointer.smoothX, nodes[i].y - pointer.smoothY);
        if (pDist < 175) {
          ctx.beginPath();
          ctx.strokeStyle = "#cbd5e1";
          ctx.globalAlpha = (1 - pDist / 175) * 0.34;
          ctx.lineWidth = 1.05;
          ctx.moveTo(nodes[i].x, nodes[i].y);
          ctx.lineTo(pointer.smoothX, pointer.smoothY);
          ctx.stroke();
        }
      }
    }
    requestAnimationFrame(render);
  }

  window.addEventListener("resize", setupCanvas);
  window.addEventListener("mousemove", (e) => {
    pointer.x = e.clientX;
    pointer.y = e.clientY;
  });
  window.addEventListener("mouseleave", () => {
    pointer.x = pointer.y = pointer.smoothX = pointer.smoothY = null;
  });
  setupCanvas();
  render();
}

function getSavedAuthUser() {
  try {
    const raw = sessionStorage.getItem(AUTH_SESSION_KEY);
    return raw ? JSON.parse(raw) : null;
  } catch {
    return null;
  }
}

function enterAuthenticatedApp(userObj, { skipInit = false } = {}) {
  try {
    sessionStorage.setItem(AUTH_SESSION_KEY, JSON.stringify(userObj));
  } catch {
    // ignore
  }
  document.body.classList.remove("login-locked");
  $("loginGate").classList.add("hidden");
  $("app").classList.remove("hidden");

  const displayName =
    userObj.nombreCompleto || userObj.usuario || "Usuario";
  $("userDisplayName").textContent = displayName;

  if (!appInitialized && !skipInit) {
    appInitialized = true;
    initApp();
  }
}

function logoutToLoginGate() {
  try {
    sessionStorage.removeItem(AUTH_SESSION_KEY);
  } catch {
    // ignore
  }
  $("app").classList.add("hidden");
  $("loginGate").classList.remove("hidden");
  document.body.classList.add("login-locked");
  $("loginPassword").value = "";
  $("loginError").classList.add("hidden");
  $("loginUsuario").focus();
}

function setupLoginGate() {
  initHolAppPlomoBackground();

  // Mouse-reactive specular glow on glass card
  const card = $("loginForm");
  card.addEventListener("mousemove", (e) => {
    const rect = card.getBoundingClientRect();
    card.style.setProperty("--mx", `${e.clientX - rect.left}px`);
    card.style.setProperty("--my", `${e.clientY - rect.top}px`);
  });

  // Show/hide password toggle
  $("btnTogglePass").addEventListener("click", () => {
    const inp = $("loginPassword");
    inp.type = inp.type === "password" ? "text" : "password";
  });

  // Logout button
  $("btnLogout").addEventListener("click", logoutToLoginGate);

  // Form submit -> validate against HolApp GAS via /api/auth
  card.addEventListener("submit", async (e) => {
    e.preventDefault();
    const usuario = $("loginUsuario").value.trim();
    const password = $("loginPassword").value;
    const errEl = $("loginError");
    const btn = $("btnLoginSubmit");
    const lbl = $("loginBtnLabel");
    const spin = $("loginSpinner");

    errEl.classList.add("hidden");
    if (!usuario || !password) {
      errEl.textContent = "Ingresa tu usuario y contraseña.";
      errEl.classList.remove("hidden");
      return;
    }

    btn.disabled = true;
    lbl.textContent = "Validando...";
    spin.classList.remove("hidden");

    try {
      const res = await fetch("/api/auth", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ usuario, password }),
      });
      const data = await res.json();

      if (data && data.ok && data.acceso) {
        enterAuthenticatedApp(data.usuario || { usuario });
      } else {
        errEl.textContent =
          (data && data.mensaje) || "Usuario o contraseña incorrectos.";
        errEl.classList.remove("hidden");
      }
    } catch {
      errEl.textContent =
        "No se pudo conectar con el servidor de autenticación. Inténtalo nuevamente.";
      errEl.classList.remove("hidden");
    } finally {
      btn.disabled = false;
      lbl.textContent = "Iniciar sesión";
      spin.classList.add("hidden");
    }
  });

  // Direct Demo launch from Login Gate
  $("btnLoginDemo").addEventListener("click", async () => {
    const errEl = $("loginError");
    const demoBtn = $("btnLoginDemo");
    const demoLbl = $("loginDemoLabel");
    const demoSpin = $("loginDemoSpinner");

    errEl.classList.add("hidden");
    demoBtn.disabled = true;
    demoLbl.textContent = "Cargando Demo...";
    demoSpin.classList.remove("hidden");

    try {
      const res = await fetch("/api/load-demo", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({}),
      });
      const data = await res.json();
      if (!data.ok) throw new Error(data.error || "No se pudo cargar la versión Demo.");

      appInitialized = true;
      enterAuthenticatedApp(
        { usuario: "demo", nombreCompleto: "Modo Demo", isDemoSession: true },
        { skipInit: true }
      );
      hydrateFromServerState(data, { autoRoute: true, isDemo: true });
      showToast("✨ Versión Demo desplegada. Explora las hojas o el Dashboard.");
    } catch (err) {
      errEl.textContent = err.message || "Error al iniciar el Modo Demo.";
      errEl.classList.remove("hidden");
    } finally {
      demoBtn.disabled = false;
      demoLbl.textContent = "✨ Demo";
      demoSpin.classList.add("hidden");
    }
  });

  const existing = getSavedAuthUser();
  if (existing) {
    enterAuthenticatedApp(existing);
  } else {
    $("loginUsuario").focus();
  }
}

const state = {
  excelBase64: null,
  schema: null,
  values: {},
  dashboard: null,
  activeSheetIdx: 0,
  view: "upload", // 'upload' | 'fill' | 'dashboard'
  searchQuery: "",
  isDemoActive: false,
  docenteName: "",
  dashTab: "areas", // 'areas' | 'students'
  dashSelectedAreas: [],
  dashSelectedComp: "ALL",
  dashStudentQuery: "",
  dashStudentSort: "order",
  areaGradeDrill: null,
  studentDrill: new Map(),
};

const VALID_NL = ["AD", "A", "B", "C"];
const NL_LABELS = {
  AD: "Logro destacado",
  A: "Logro esperado",
  B: "En proceso",
  C: "En inicio",
};

// --- Helpers ---------------------------------------------------------------

function $(id) {
  return document.getElementById(id);
}

function escapeHtml(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function showToast(msg) {
  const el = $("toast");
  el.textContent = msg;
  el.classList.remove("hidden");
  clearTimeout(showToast._t);
  showToast._t = setTimeout(() => el.classList.add("hidden"), 2800);
}

function saveSessionToLocalStorage() {
  if (!state.schema || !state.excelBase64) return;
  try {
    const payload = {
      excelBase64: state.excelBase64,
      schema: state.schema,
      values: state.values,
      docenteName: state.docenteName,
      isDemoActive: state.isDemoActive,
      savedAt: new Date().toISOString(),
    };
    localStorage.setItem(STORAGE_KEY, JSON.stringify(payload));
  } catch {
    // Ignore storage quota issues silently
  }
}

function clearSessionLocalStorage() {
  try {
    localStorage.removeItem(STORAGE_KEY);
  } catch {
    // ignore
  }
}

function getCellValue(sheetName, studentId, compCode) {
  const sData = state.values[sheetName] || {};
  const stData = sData[String(studentId)] || {};
  if (compCode === "COMENTARIO") {
    return { comment: stData.comment || "" };
  }
  const cData = stData[compCode] || {};
  return { nl: cData.nl || "", conclusion: cData.conclusion || "" };
}

function setLocalCellValue(sheetName, studentId, compCode, patch) {
  if (!state.values[sheetName]) state.values[sheetName] = {};
  const sid = String(studentId);
  if (!state.values[sheetName][sid]) state.values[sheetName][sid] = {};
  if (compCode === "COMENTARIO") {
    if (patch.comment !== undefined) state.values[sheetName][sid].comment = patch.comment;
  } else {
    if (!state.values[sheetName][sid][compCode]) {
      state.values[sheetName][sid][compCode] = { nl: "", conclusion: "" };
    }
    if (patch.nl !== undefined) state.values[sheetName][sid][compCode].nl = patch.nl;
    if (patch.conclusion !== undefined) {
      state.values[sheetName][sid][compCode].conclusion = patch.conclusion;
    }
  }
  saveSessionToLocalStorage();
}

function getSheetProgress(sheet) {
  const students = sheet.students;
  if (sheet.type === "comments") {
    let filled = 0;
    for (const st of students) {
      if (getCellValue(sheet.sheet_name, st.id, "COMENTARIO").comment.trim()) filled++;
    }
    return {
      filled,
      total: students.length,
      pct: students.length ? Math.round((filled / students.length) * 100) : 0,
    };
  }
  let filled = 0;
  const total = students.length * sheet.competencies.length;
  for (const comp of sheet.competencies) {
    for (const st of students) {
      if (getCellValue(sheet.sheet_name, st.id, comp.code).nl) filled++;
    }
  }
  return { filled, total, pct: total ? Math.round((filled / total) * 100) : 0 };
}

// --- Boot & Excel Upload ---------------------------------------------------

async function initApp() {
  try {
    const res = await fetch("/api/config");
    const cfg = await res.json();
    if (cfg.ok && cfg.default_excel_available) {
      $("defaultExcelName").textContent = cfg.default_excel_name;
      $("btnUseDefaultExcel").classList.remove("hidden");
    }
  } catch {
    // ignore
  }

  // Restore saved browser session if user had work in progress
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (raw) {
      const saved = JSON.parse(raw);
      if (saved && saved.schema && saved.excelBase64) {
        state.excelBase64 = saved.excelBase64;
        state.schema = saved.schema;
        state.values = saved.values || {};
        state.docenteName = saved.docenteName || "";
        state.isDemoActive = Boolean(saved.isDemoActive);
        if ($("docenteInput")) $("docenteInput").value = state.docenteName;
        await refreshDashboard();
        $("mainStepNav").classList.remove("hidden");
        $("btnChangeExcel").classList.remove("hidden");
        $("metaStrip").classList.remove("hidden");
        $("demoBanner").classList.toggle("hidden", !state.isDemoActive);
        renderHeaderMeta();
        updateExportLabels();
        showToast("Sesión anterior recuperada desde tu navegador.");
        switchView("fill");
        return;
      }
    }
  } catch {
    clearSessionLocalStorage();
  }

  switchView("upload");
}

function hydrateFromServerState(data, { autoRoute = true, isDemo = false } = {}) {
  state.excelBase64 = data.excel_base64 || state.excelBase64;
  state.schema = data.schema;
  state.values = data.values || {};
  state.dashboard = data.dashboard;
  state.activeSheetIdx = 0;
  state.isDemoActive = isDemo;
  state.areaGradeDrill = null;
  state.studentDrill.clear();

  state.dashSelectedAreas = getEvaluatedAreas().map((a) => a.sheet_name);
  state.dashSelectedComp = "ALL";

  $("mainStepNav").classList.remove("hidden");
  $("btnChangeExcel").classList.remove("hidden");
  $("metaStrip").classList.remove("hidden");
  $("demoBanner").classList.toggle("hidden", !isDemo);

  renderHeaderMeta();
  updateExportLabels();
  saveSessionToLocalStorage();

  if (data.has_prefilled_data && !isDemo) {
    $("prefilledMessage").innerHTML = `✅ <strong>Excel con notas detectado:</strong> se cargaron automáticamente <strong>${data.prefilled_count}</strong> calificaciones de <strong>${state.schema.total_students}</strong> estudiantes.`;
    $("prefilledBanner").classList.remove("hidden");
  } else {
    $("prefilledBanner").classList.add("hidden");
  }

  if (autoRoute) {
    if (data.has_prefilled_data && !isDemo) {
      switchView("dashboard");
    } else {
      switchView("fill");
    }
  }
}

function updateExportLabels() {
  const info = state.schema?.info || {};
  const consName = info.consolidation_filename || "CONSOLIDACIÓN DE EVALUACIÓN.docx";
  $("consolidationBtnLabel").textContent = consName;
}

async function uploadExcelFile(file) {
  if (!file) return;
  const statusEl = $("uploadStatus");
  statusEl.className = "upload-status";
  statusEl.textContent = `Analizando "${file.name}"...`;
  statusEl.classList.remove("hidden");

  const formData = new FormData();
  formData.append("file", file);

  try {
    const res = await fetch("/api/upload-excel", {
      method: "POST",
      body: formData,
    });
    const data = await res.json();
    if (!data.ok) throw new Error(data.error || "Error al procesar el archivo Excel.");

    statusEl.classList.add("hidden");
    hydrateFromServerState(data, { autoRoute: true, isDemo: false });
    if (data.has_prefilled_data) {
      showToast(`Excel cargado con ${data.prefilled_count} notas. Mostrando Dashboard.`);
    } else {
      showToast(`Base cargada (${data.schema.total_students} alumnos). Comienza llenando hoja por hoja.`);
    }
  } catch (err) {
    statusEl.className = "upload-status error";
    statusEl.textContent = err.message;
  }
}

async function useDefaultExcel() {
  const statusEl = $("uploadStatus");
  statusEl.className = "upload-status";
  statusEl.textContent = "Cargando plantilla de ejemplo...";
  statusEl.classList.remove("hidden");

  try {
    const res = await fetch("/api/use-default-excel", { method: "POST" });
    const data = await res.json();
    if (!data.ok) throw new Error(data.error || "No se pudo cargar la plantilla.");
    statusEl.classList.add("hidden");
    hydrateFromServerState(data, { autoRoute: true, isDemo: false });
    showToast(`Plantilla cargada: ${data.schema.total_students} estudiantes.`);
  } catch (err) {
    statusEl.className = "upload-status error";
    statusEl.textContent = err.message;
  }
}

async function refreshDashboard() {
  if (!state.schema) return;
  const res = await fetch("/api/dashboard", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      schema: state.schema,
      values: state.values,
    }),
  });
  const data = await res.json();
  if (data.ok) {
    state.dashboard = data.dashboard;
    const validAreaNames = new Set(getEvaluatedAreas().map((a) => a.sheet_name));
    state.dashSelectedAreas = state.dashSelectedAreas.filter((a) => validAreaNames.has(a));
    if (state.dashSelectedAreas.length === 0 && validAreaNames.size > 0) {
      state.dashSelectedAreas = [...validAreaNames];
    }
  }
}

async function downloadFromPost(url, bodyObj, fallbackFilename) {
  try {
    const res = await fetch(url, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(bodyObj),
    });
    if (!res.ok) {
      let errMsg = "Error al generar el documento.";
      try {
        const j = await res.json();
        if (j.error) errMsg = j.error;
      } catch {
        // ignore
      }
      throw new Error(errMsg);
    }
    const blob = await res.blob();
    const blobUrl = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = blobUrl;
    a.download = fallbackFilename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(blobUrl), 2500);
  } catch (err) {
    showToast(err.message);
  }
}

// --- View Switching --------------------------------------------------------

async function switchView(viewName) {
  if (viewName !== "upload" && !state.schema) {
    viewName = "upload";
  }

  state.view = viewName;
  $("viewUpload").classList.toggle("hidden", viewName !== "upload");
  $("viewFill").classList.toggle("hidden", viewName !== "fill");
  $("viewDashboard").classList.toggle("hidden", viewName !== "dashboard");

  $("navFill").classList.toggle("active", viewName === "fill");
  $("navDashboard").classList.toggle("active", viewName === "dashboard");

  if (viewName === "fill") {
    renderSheetEditor();
  } else if (viewName === "dashboard") {
    await refreshDashboard();
    renderDashboard();
  }

  window.scrollTo({ top: 0, behavior: "smooth" });
}

// --- Render: Metadata ------------------------------------------------------

function renderHeaderMeta() {
  const info = state.schema.info || {};
  $("schoolSubtitle").textContent = `${info.institucion || "Institución Educativa"} · ${info.nivel || "Inicial"} · ${info.periodo || ""} ${info.anio || ""}`;

  const items = [
    ["Cód. Modular", info.codigo_modular],
    ["Aula", info.aula || `${info.grado || ""} - ${info.seccion || ""}`],
    ["Período", `${info.periodo || ""} (${info.anio || ""})`],
    ["Estudiantes", state.schema.total_students],
  ];

  $("metaStrip").innerHTML = `
    <div class="meta-strip-inner">
      ${items
        .map(
          ([k, v]) =>
            `<span class="meta-item"><strong>${escapeHtml(k)}:</strong> ${escapeHtml(v || "-")}</span>`
        )
        .join("")}
    </div>
  `;
}

// --- Render: View 1 — Screen-by-Screen Excel-Style Sheet Editor ------------

function renderSheetEditor() {
  const sheets = state.schema?.sheets || [];
  if (sheets.length === 0) return;
  if (state.activeSheetIdx >= sheets.length) state.activeSheetIdx = 0;

  const sheet = sheets[state.activeSheetIdx];

  const navBar = $("sheetNavBar");
  navBar.innerHTML = "";
  sheets.forEach((sObj, idx) => {
    const p = getSheetProgress(sObj);
    const btn = document.createElement("button");
    btn.className = `sheet-tab${idx === state.activeSheetIdx ? " active" : ""}`;
    btn.innerHTML = `
      <span>${idx + 1}. ${escapeHtml(sObj.full_name)}</span>
      <span class="tab-pct">${p.pct}%</span>
    `;
    btn.addEventListener("click", () => {
      state.activeSheetIdx = idx;
      renderSheetEditor();
    });
    navBar.appendChild(btn);
  });

  $("editorSheetCode").textContent = sheet.sheet_name;
  $("editorSheetFullName").textContent = sheet.full_name;
  updateActiveSheetHeaderStats(sheet);

  const isComments = sheet.type === "comments";
  $("quickFillBar").classList.toggle("hidden", isComments);
  if (!isComments) {
    const sel = $("bulkCompTarget");
    sel.innerHTML =
      sheet.competencies
        .map(
          (c) =>
            `<option value="${escapeHtml(c.code)}">Comp. ${escapeHtml(c.code)}</option>`
        )
        .join("") +
      (sheet.competencies.length > 1
        ? `<option value="ALL">Todas (${sheet.competencies.length})</option>`
        : "");
  }

  renderExcelTable(sheet);
  renderSheetLegend(sheet);

  $("btnPrevSheet").disabled = state.activeSheetIdx === 0;
  $("wizardStatus").textContent = `Hoja ${state.activeSheetIdx + 1} de ${sheets.length} · ${sheet.full_name}`;
  if (state.activeSheetIdx < sheets.length - 1) {
    const nextSheet = sheets[state.activeSheetIdx + 1];
    $("btnNextSheet").textContent = `Siguiente: ${nextSheet.full_name} →`;
  } else {
    $("btnNextSheet").textContent = "Finalizar y ver Dashboard →";
  }
}

function updateActiveSheetHeaderStats(sheet) {
  const sheets = state.schema.sheets;
  const sp = getSheetProgress(sheet);
  $("editorSheetMeta").textContent =
    sheet.type === "comments"
      ? `Hoja ${state.activeSheetIdx + 1} de ${sheets.length} · Comentario general por estudiante (vacío = No aplica)`
      : `Hoja ${state.activeSheetIdx + 1} de ${sheets.length} · ${sheet.competencies.length} competencia${sheet.competencies.length > 1 ? "s" : ""} · Llena directamente como en Excel (vacío = No aplica)`;
  $("sheetProgressPill").textContent = `${sp.filled} / ${sp.total} (${sp.pct}%)`;

  const tabs = $("sheetNavBar").querySelectorAll(".sheet-tab");
  if (tabs[state.activeSheetIdx]) {
    tabs[state.activeSheetIdx].querySelector(".tab-pct").textContent = `${sp.pct}%`;
  }
}

function renderExcelTable(sheet) {
  const thead = $("editorTableHead");
  const tbody = $("editorTableBody");
  const isComments = sheet.type === "comments";

  if (isComments) {
    thead.innerHTML = `
      <tr class="excel-group-row">
        <th class="sticky-col-1">#</th>
        <th class="sticky-col-2">Estudiante (Protegido)</th>
        <th>Comentario General (10 a 500 caracteres · vacío = No aplica)</th>
      </tr>
    `;
  } else {
    const groupHeaders = sheet.competencies
      .map((c) => {
        const shortDesc =
          c.description.length > 62 ? c.description.slice(0, 59) + "..." : c.description;
        return `<th colspan="2" title="${escapeHtml(c.description)}"><strong>${escapeHtml(c.code)}</strong> — ${escapeHtml(shortDesc)}</th>`;
      })
      .join("");

    const subHeaders = sheet.competencies
      .map(() => `<th>NL (Nivel de logro)</th><th>Conclusión descriptiva</th>`)
      .join("");

    thead.innerHTML = `
      <tr class="excel-group-row">
        <th rowspan="2" class="sticky-col-1">#</th>
        <th rowspan="2" class="sticky-col-2">Estudiante (ID · Código · Nombres)</th>
        ${groupHeaders}
      </tr>
      <tr class="excel-sub-row">
        ${subHeaders}
      </tr>
    `;
  }

  tbody.innerHTML = "";
  const query = state.searchQuery.trim().toLowerCase();
  let visibleCount = 0;

  sheet.students.forEach((st, idx) => {
    if (
      query &&
      !st.nombres.toLowerCase().includes(query) &&
      !st.codigo.toLowerCase().includes(query) &&
      !st.id.toLowerCase().includes(query)
    ) {
      return;
    }

    visibleCount++;
    const tr = document.createElement("tr");

    let cellsHtml = `
      <td class="sticky-col-1"><strong>${idx + 1}</strong></td>
      <td class="sticky-col-2">
        <div class="student-name">${escapeHtml(st.nombres)}</div>
        <div class="student-ids">
          <span class="lock-tag">${escapeHtml(st.id)}</span>
          <span class="lock-tag">${escapeHtml(st.codigo)}</span>
        </div>
      </td>
    `;

    if (isComments) {
      const val = getCellValue(sheet.sheet_name, st.id, "COMENTARIO");
      const len = val.comment.length;
      const warn = len > 0 && len < 10;
      cellsHtml += `
        <td class="excel-conc-cell">
          <textarea
            class="excel-conc-input${warn ? " warn" : ""}"
            maxlength="500"
            data-comment-st="${escapeHtml(st.id)}"
            placeholder="Dejar vacío si no aplica (10 a 500 caracteres si ingresa texto)..."
          >${escapeHtml(val.comment)}</textarea>
          <div class="char-meta">
            <span class="warn-msg">${warn ? "Mínimo 10 caracteres en SIAGIE" : ""}</span>
            <span class="char-count">${len} / 500</span>
          </div>
        </td>
      `;
    } else {
      for (const comp of sheet.competencies) {
        const val = getCellValue(sheet.sheet_name, st.id, comp.code);
        const len = val.conclusion.length;
        const warn = len > 0 && len < 10;

        cellsHtml += `
          <td class="excel-nl-cell" data-nl-cell="${escapeHtml(comp.code)}">
            <div class="excel-nl-group">
              ${VALID_NL.map(
                (grade) =>
                  `<button type="button" class="excel-nl-btn${val.nl === grade ? ` active-${grade}` : ""}" data-comp="${escapeHtml(comp.code)}" data-nl="${grade}">${grade}</button>`
              ).join("")}
              <button type="button" class="nl-clear" title="Limpiar (No aplica)" data-comp="${escapeHtml(comp.code)}" data-nl="">×</button>
            </div>
          </td>
          <td class="excel-conc-cell">
            <textarea
              class="excel-conc-input${warn ? " warn" : ""}"
              maxlength="500"
              data-conc-comp="${escapeHtml(comp.code)}"
              placeholder="Conclusión comp. ${escapeHtml(comp.code)}..."
            >${escapeHtml(val.conclusion)}</textarea>
            <div class="char-meta">
              <span class="warn-msg">${warn ? "Mínimo 10 caracteres" : ""}</span>
              <span class="char-count">${len} / 500</span>
            </div>
          </td>
        `;
      }
    }

    tr.innerHTML = cellsHtml;

    if (isComments) {
      const ta = tr.querySelector("textarea");
      const warnEl = tr.querySelector(".warn-msg");
      const countEl = tr.querySelector(".char-count");
      ta.addEventListener("input", () => {
        const txt = ta.value;
        const l = txt.length;
        const w = l > 0 && l < 10;
        ta.classList.toggle("warn", w);
        warnEl.textContent = w ? "Mínimo 10 caracteres en SIAGIE" : "";
        countEl.textContent = `${l} / 500`;
        setLocalCellValue(sheet.sheet_name, st.id, "COMENTARIO", { comment: txt });
        updateActiveSheetHeaderStats(sheet);
      });
    } else {
      tr.querySelectorAll(".excel-nl-btn, .nl-clear").forEach((btn) => {
        btn.addEventListener("click", () => {
          const compCode = btn.dataset.comp;
          const chosen = btn.dataset.nl;
          setLocalCellValue(sheet.sheet_name, st.id, compCode, { nl: chosen });

          const cell = btn.closest("td");
          cell.querySelectorAll(".excel-nl-btn").forEach((b) => {
            b.className = `excel-nl-btn${b.dataset.nl === chosen ? ` active-${chosen}` : ""}`;
          });
          updateActiveSheetHeaderStats(sheet);
        });
      });

      tr.querySelectorAll("textarea[data-conc-comp]").forEach((ta) => {
        const compCode = ta.dataset.concComp;
        const td = ta.closest("td");
        const warnEl = td.querySelector(".warn-msg");
        const countEl = td.querySelector(".char-count");
        ta.addEventListener("input", () => {
          const txt = ta.value;
          const l = txt.length;
          const w = l > 0 && l < 10;
          ta.classList.toggle("warn", w);
          warnEl.textContent = w ? "Mínimo 10 caracteres" : "";
          countEl.textContent = `${l} / 500`;
          setLocalCellValue(sheet.sheet_name, st.id, compCode, { conclusion: txt });
        });
      });
    }

    tbody.appendChild(tr);
  });

  if (visibleCount === 0) {
    const colSpan = isComments ? 3 : 2 + sheet.competencies.length * 2;
    tbody.innerHTML = `
      <tr>
        <td colspan="${colSpan}" style="text-align:center; padding: 36px; color: var(--text-muted);">
          No hay estudiantes que coincidan con la búsqueda.
        </td>
      </tr>
    `;
  }
}

function renderSheetLegend(sheet) {
  const card = $("sheetLegendCard");
  if (sheet.type === "comments") {
    card.innerHTML = `
      <h4>Leyenda — Comentario General</h4>
      <p class="muted">${escapeHtml(sheet.competencies[0]?.description || "")}</p>
    `;
    return;
  }

  const items = [
    `<li><strong>NL</strong> = Nivel de logro alcanzado (<strong>AD</strong>: Logro destacado · <strong>A</strong>: Logro esperado · <strong>B</strong>: En proceso · <strong>C</strong>: En inicio)</li>`,
    ...sheet.competencies.map(
      (c) => `<li><strong>${escapeHtml(c.code)}</strong> = ${escapeHtml(c.description)}</li>`
    ),
  ];

  card.innerHTML = `
    <h4>Leyenda de la hoja (${escapeHtml(sheet.sheet_name)})</h4>
    <ul class="sheet-legend-list">${items.join("")}</ul>
  `;
}

function applyBulkNL(grade) {
  const sheet = state.schema?.sheets[state.activeSheetIdx];
  if (!sheet || sheet.type === "comments") return;

  const target = $("bulkCompTarget").value;
  const targetComps =
    target === "ALL"
      ? sheet.competencies
      : sheet.competencies.filter((c) => c.code === target);

  let count = 0;
  for (const comp of targetComps) {
    for (const st of sheet.students) {
      const current = getCellValue(sheet.sheet_name, st.id, comp.code);
      if (!current.nl) {
        setLocalCellValue(sheet.sheet_name, st.id, comp.code, { nl: grade });
        count++;
      }
    }
  }

  if (count === 0) {
    showToast("No hay celdas vacías en la competencia seleccionada.");
    return;
  }

  renderSheetEditor();
  showToast(`Se asignó "${grade}" a ${count} celda(s) vacías.`);
}

// --- Render: View 2 — Unified Dynamic Dashboard + Drill-Downs --------------

function renderStackedBar(pcts) {
  return `
    <div class="stacked-bar" title="AD: ${pcts.AD}% | A: ${pcts.A}% | B: ${pcts.B}% | C: ${pcts.C}%">
      <div class="seg-AD" style="width:${pcts.AD}%"></div>
      <div class="seg-A" style="width:${pcts.A}%"></div>
      <div class="seg-B" style="width:${pcts.B}%"></div>
      <div class="seg-C" style="width:${pcts.C}%"></div>
    </div>
  `;
}

function getEvaluatedAreas() {
  return (state.dashboard?.areas || []).filter((a) => a.evaluated > 0);
}

function getEvaluatedCompetencies() {
  const validAreaNames = new Set(getEvaluatedAreas().map((a) => a.sheet_name));
  return (state.dashboard?.competencies || []).filter((c) =>
    validAreaNames.has(c.sheet_name)
  );
}

function switchDashTab(tab) {
  state.dashTab = tab;
  $("tabDashAreas").classList.toggle("active", tab === "areas");
  $("tabDashStudents").classList.toggle("active", tab === "students");
  $("dashPanelAreas").classList.toggle("hidden", tab !== "areas");
  $("dashPanelStudents").classList.toggle("hidden", tab !== "students");

  if (tab === "areas") {
    renderUnifiedAreaDashboard();
  } else {
    renderStudentsDashboard();
  }
}

function renderDashboard() {
  if (!state.dashboard) return;
  const activeAreas = getEvaluatedAreas();
  const validNames = new Set(activeAreas.map((a) => a.sheet_name));
  state.dashSelectedAreas = state.dashSelectedAreas.filter((a) => validNames.has(a));
  if (state.dashSelectedAreas.length === 0 && activeAreas.length > 0) {
    state.dashSelectedAreas = activeAreas.map((a) => a.sheet_name);
  }

  buildAreaMultiSelect();
  buildDependentCompetencyFilter();

  if (state.dashboard.comments && state.dashboard.comments.total_students) {
    const cm = state.dashboard.comments;
    $("dashCommentsStatus").textContent = `Comentarios generales: ${cm.filled} registrados · ${cm.not_applicable} no aplica`;
  }

  switchDashTab(state.dashTab);
}

function buildAreaMultiSelect() {
  const areas = getEvaluatedAreas();
  const optionsEl = $("areaMultiOptions");
  optionsEl.innerHTML = "";

  areas.forEach((a) => {
    const checked = state.dashSelectedAreas.includes(a.sheet_name);
    const label = document.createElement("label");
    label.className = "multi-opt";
    label.innerHTML = `
      <input type="checkbox" value="${escapeHtml(a.sheet_name)}" ${checked ? "checked" : ""} />
      <span><strong>${escapeHtml(a.full_name)}</strong> <small class="muted">(${a.num_competencies} comp.)</small></span>
    `;
    label.querySelector("input").addEventListener("change", (e) => {
      const val = e.target.value;
      if (e.target.checked) {
        if (!state.dashSelectedAreas.includes(val)) state.dashSelectedAreas.push(val);
      } else {
        state.dashSelectedAreas = state.dashSelectedAreas.filter((x) => x !== val);
      }
      state.areaGradeDrill = null;
      updateAreaMultiLabel();
      buildDependentCompetencyFilter();
      renderUnifiedAreaDashboard();
    });
    optionsEl.appendChild(label);
  });

  updateAreaMultiLabel();
}

function updateAreaMultiLabel() {
  const areas = getEvaluatedAreas();
  const total = areas.length;
  const sel = state.dashSelectedAreas.length;
  if (total === 0) {
    $("areaMultiLabel").textContent = "Sin áreas evaluadas";
  } else if (sel === 0) {
    $("areaMultiLabel").textContent = "Ningún área seleccionada";
  } else if (sel === total) {
    $("areaMultiLabel").textContent = `Todas las áreas (${total})`;
  } else if (sel === 1) {
    const a = areas.find((x) => x.sheet_name === state.dashSelectedAreas[0]);
    $("areaMultiLabel").textContent = a ? a.full_name : "1 área seleccionada";
  } else {
    $("areaMultiLabel").textContent = `${sel} de ${total} áreas seleccionadas`;
  }
}

function buildDependentCompetencyFilter() {
  const select = $("dashCompFilter");
  const selectedSet = new Set(state.dashSelectedAreas);
  const matchingComps = getEvaluatedCompetencies().filter((c) =>
    selectedSet.has(c.sheet_name)
  );

  const validKeys = new Set(matchingComps.map((c) => `${c.sheet_name}::${c.code}`));
  if (state.dashSelectedComp !== "ALL" && !validKeys.has(state.dashSelectedComp)) {
    state.dashSelectedComp = "ALL";
  }

  select.innerHTML =
    `<option value="ALL">Todas las competencias (${matchingComps.length})</option>` +
    matchingComps
      .map((c) => {
        const key = `${c.sheet_name}::${c.code}`;
        const shortDesc =
          c.description.length > 72 ? c.description.slice(0, 69) + "..." : c.description;
        return `<option value="${escapeHtml(key)}">${escapeHtml(c.area_full_name)} · ${escapeHtml(c.code)} — ${escapeHtml(shortDesc)}</option>`;
      })
      .join("");

  select.value = state.dashSelectedComp;
}

function renderGradeCellButton(pct, count, grade, isActive) {
  if (count === 0) {
    return `<span class="pct-pill pct-${grade}" style="opacity:0.45">${pct}%</span> <small>(0)</small>`;
  }
  return `
    <button
      type="button"
      class="pct-pill-btn pct-${grade}${isActive ? " active-drill" : ""}"
      data-grade-btn="${grade}"
      title="Clic para desplegar detalle de ${grade}"
    >
      ${pct}% <small>(${count})</small> <span class="drill-caret">${isActive ? "▴" : "▾"}</span>
    </button>
  `;
}

function renderUnifiedAreaDashboard() {
  const selectedSet = new Set(state.dashSelectedAreas);
  let rows = getEvaluatedCompetencies().filter((c) =>
    selectedSet.has(c.sheet_name)
  );
  if (state.dashSelectedComp !== "ALL") {
    rows = rows.filter((c) => `${c.sheet_name}::${c.code}` === state.dashSelectedComp);
  }

  const agg = {
    evaluated: 0,
    not_applicable: 0,
    total: 0,
    counts: { AD: 0, A: 0, B: 0, C: 0 },
  };
  for (const r of rows) {
    agg.evaluated += r.evaluated;
    agg.not_applicable += r.not_applicable;
    agg.total += r.total_students;
    for (const k of VALID_NL) agg.counts[k] += r.counts[k];
  }
  const aggPcts = {};
  for (const k of VALID_NL) {
    aggPcts[k] = agg.evaluated > 0 ? Number(((agg.counts[k] / agg.evaluated) * 100).toFixed(1)) : 0;
  }

  $("kpiGrid").innerHTML = `
    <div class="kpi-card">
      <div class="kpi-label">Total de evaluaciones</div>
      <div class="kpi-value">${agg.evaluated}</div>
      <div class="kpi-sub">${agg.not_applicable} no aplica · ${agg.total} total</div>
    </div>
    <div class="kpi-card kpi-AD">
      <div class="kpi-label">AD — Logro Destacado</div>
      <div class="kpi-value">${aggPcts.AD}%</div>
      <div class="kpi-sub">${agg.counts.AD} calificación(es)</div>
    </div>
    <div class="kpi-card kpi-A">
      <div class="kpi-label">A — Logro Esperado</div>
      <div class="kpi-value">${aggPcts.A}%</div>
      <div class="kpi-sub">${agg.counts.A} calificación(es)</div>
    </div>
    <div class="kpi-card kpi-B">
      <div class="kpi-label">B — En Proceso</div>
      <div class="kpi-value">${aggPcts.B}%</div>
      <div class="kpi-sub">${agg.counts.B} calificación(es)</div>
    </div>
    <div class="kpi-card kpi-C">
      <div class="kpi-label">C — En Inicio</div>
      <div class="kpi-value">${aggPcts.C}%</div>
      <div class="kpi-sub">${agg.counts.C} calificación(es)</div>
    </div>
  `;

  $("dashFilterSummary").textContent = `${rows.length} competencia(s) · Haz clic en AD, A, B o C para ver los alumnos`;

  const table = $("dashUnifiedTable");
  if (rows.length === 0) {
    const emptyMsg =
      getEvaluatedAreas().length === 0
        ? "Aún no hay áreas con calificaciones registradas. Las áreas sin llenar no se muestran en el dashboard."
        : "Selecciona al menos un Área en el filtro superior para visualizar los resultados.";
    table.innerHTML = `<tbody><tr><td style="padding: 36px; color: var(--text-muted);">${emptyMsg}</td></tr></tbody>`;
    return;
  }

  table.innerHTML = `
    <thead>
      <tr>
        <th class="left">Área</th>
        <th>N°</th>
        <th class="left">Competencia</th>
        <th>Evaluados</th>
        <th>No aplica</th>
        <th>Distribución</th>
        <th>AD</th>
        <th>A</th>
        <th>B</th>
        <th>C</th>
      </tr>
    </thead>
    <tbody id="dashUnifiedTbody"></tbody>
  `;

  const tbody = $("dashUnifiedTbody");

  rows.forEach((c) => {
    const compKey = `${c.sheet_name}::${c.code}`;
    const activeGrade =
      state.areaGradeDrill && state.areaGradeDrill.compKey === compKey
        ? state.areaGradeDrill.grade
        : null;

    const tr = document.createElement("tr");
    tr.innerHTML = `
      <td class="left">
        <strong>${escapeHtml(c.area_full_name)}</strong><br />
        <small class="muted">${escapeHtml(c.sheet_name)}</small>
      </td>
      <td><span class="badge badge-blue">${escapeHtml(c.code)}</span></td>
      <td class="left">${escapeHtml(c.description)}</td>
      <td><strong>${c.evaluated}</strong></td>
      <td><span class="na-pill">${c.not_applicable}</span></td>
      <td>${renderStackedBar(c.percentages)}</td>
      <td>${renderGradeCellButton(c.percentages.AD, c.counts.AD, "AD", activeGrade === "AD")}</td>
      <td>${renderGradeCellButton(c.percentages.A, c.counts.A, "A", activeGrade === "A")}</td>
      <td>${renderGradeCellButton(c.percentages.B, c.counts.B, "B", activeGrade === "B")}</td>
      <td>${renderGradeCellButton(c.percentages.C, c.counts.C, "C", activeGrade === "C")}</td>
    `;

    tr.querySelectorAll("[data-grade-btn]").forEach((btn) => {
      btn.addEventListener("click", (e) => {
        e.stopPropagation();
        const grade = btn.dataset.gradeBtn;
        if (activeGrade === grade) {
          state.areaGradeDrill = null;
        } else {
          state.areaGradeDrill = { compKey, grade };
        }
        renderUnifiedAreaDashboard();
      });
    });

    tbody.appendChild(tr);

    if (activeGrade) {
      const list = (c.students_by_nl && c.students_by_nl[activeGrade]) || [];
      const drillTr = document.createElement("tr");
      drillTr.className = "drilldown-row";
      drillTr.innerHTML = `
        <td colspan="10">
          <div class="drilldown-card">
            <div class="drilldown-header">
              <div class="drilldown-title">
                <span class="pct-pill pct-${activeGrade}">${activeGrade} — ${NL_LABELS[activeGrade]}</span>
                <span>${list.length} alumno(s) en <strong>${escapeHtml(c.area_full_name)}</strong> (Comp. ${escapeHtml(c.code)})</span>
              </div>
              <button type="button" class="btn btn-sm btn-outline" data-close-drill>Cerrar ✕</button>
            </div>
            <div class="drilldown-list">
              ${list
                .map(
                  (st, i) => `
                  <div class="drilldown-item">
                    <strong>${i + 1}. ${escapeHtml(st.nombres)}</strong>
                    <small>Cód: ${escapeHtml(st.codigo)}</small>
                    ${st.conclusion ? `<small style="margin-top:4px; font-style:italic;">“${escapeHtml(st.conclusion)}”</small>` : ""}
                  </div>
                `
                )
                .join("")}
            </div>
          </div>
        </td>
      `;
      drillTr.querySelector("[data-close-drill]").addEventListener("click", () => {
        state.areaGradeDrill = null;
        renderUnifiedAreaDashboard();
      });
      tbody.appendChild(drillTr);
    }
  });

  if (rows.length > 1) {
    const totTr = document.createElement("tr");
    totTr.className = "dash-total-row";
    totTr.innerHTML = `
      <td class="left" colspan="3">TOTAL DE LA SELECCIÓN (${rows.length} competencias)</td>
      <td>${agg.evaluated}</td>
      <td>${agg.not_applicable}</td>
      <td>${renderStackedBar(aggPcts)}</td>
      <td><span class="pct-pill pct-AD">${aggPcts.AD}%</span> <small>(${agg.counts.AD})</small></td>
      <td><span class="pct-pill pct-A">${aggPcts.A}%</span> <small>(${agg.counts.A})</small></td>
      <td><span class="pct-pill pct-B">${aggPcts.B}%</span> <small>(${agg.counts.B})</small></td>
      <td><span class="pct-pill pct-C">${aggPcts.C}%</span> <small>(${agg.counts.C})</small></td>
    `;
    tbody.appendChild(totTr);
  }
}

function renderStudentsDashboard() {
  const students = [...(state.dashboard.students || [])];
  const q = state.dashStudentQuery.trim().toLowerCase();

  let filtered = students.filter(
    (s) =>
      !q ||
      s.nombres.toLowerCase().includes(q) ||
      s.codigo.toLowerCase().includes(q) ||
      s.id.toLowerCase().includes(q)
  );

  if (state.dashStudentSort === "ad_desc") {
    filtered.sort((a, b) => b.percentages.AD - a.percentages.AD);
  } else if (state.dashStudentSort === "a_desc") {
    filtered.sort((a, b) => b.percentages.A - a.percentages.A);
  } else if (state.dashStudentSort === "bc_desc") {
    filtered.sort(
      (a, b) =>
        b.percentages.C + b.percentages.B - (a.percentages.C + a.percentages.B)
    );
  }

  const table = $("dashStudentsTable");
  table.innerHTML = `
    <thead>
      <tr>
        <th class="col-num">#</th>
        <th class="left">Alumno</th>
        <th>Evaluadas</th>
        <th>No aplica</th>
        <th>Distribución NL</th>
        <th>AD</th>
        <th>A</th>
        <th>B</th>
        <th>C</th>
        <th>Resumen</th>
      </tr>
    </thead>
    <tbody id="dashStudentsTbody"></tbody>
  `;

  const tbody = $("dashStudentsTbody");

  if (filtered.length === 0) {
    tbody.innerHTML = `
      <tr>
        <td colspan="10" style="padding: 36px; color: var(--text-muted);">
          No se encontraron alumnos con el filtro ingresado.
        </td>
      </tr>
    `;
    return;
  }

  filtered.forEach((st, idx) => {
    const drill = state.studentDrill.get(st.id) || null;
    const isAllOpen = drill && drill.mode === "all";
    const activeGrade = drill && drill.mode === "grade" ? drill.grade : null;

    const tr = document.createElement("tr");
    tr.innerHTML = `
      <td class="col-num">${idx + 1}</td>
      <td class="left">
        <strong>${escapeHtml(st.nombres)}</strong><br />
        <small class="muted">ID: ${escapeHtml(st.id)} · Cód: ${escapeHtml(st.codigo)}</small>
      </td>
      <td><strong>${st.evaluated}</strong></td>
      <td><span class="na-pill">${st.not_applicable}</span></td>
      <td>${renderStackedBar(st.percentages)}</td>
      <td>${renderGradeCellButton(st.percentages.AD, st.counts.AD, "AD", activeGrade === "AD")}</td>
      <td>${renderGradeCellButton(st.percentages.A, st.counts.A, "A", activeGrade === "A")}</td>
      <td>${renderGradeCellButton(st.percentages.B, st.counts.B, "B", activeGrade === "B")}</td>
      <td>${renderGradeCellButton(st.percentages.C, st.counts.C, "C", activeGrade === "C")}</td>
      <td>
        <button type="button" class="btn-expand" data-expand-all>${isAllOpen ? "Ocultar ▴" : "Ver todo ▾"}</button>
      </td>
    `;

    tr.querySelectorAll("[data-grade-btn]").forEach((btn) => {
      btn.addEventListener("click", (e) => {
        e.stopPropagation();
        const grade = btn.dataset.gradeBtn;
        if (activeGrade === grade) {
          state.studentDrill.delete(st.id);
        } else {
          state.studentDrill.set(st.id, { mode: "grade", grade });
        }
        renderStudentsDashboard();
      });
    });

    tr.querySelector("[data-expand-all]").addEventListener("click", (e) => {
      e.stopPropagation();
      if (isAllOpen) {
        state.studentDrill.delete(st.id);
      } else {
        state.studentDrill.set(st.id, { mode: "all" });
      }
      renderStudentsDashboard();
    });

    tbody.appendChild(tr);

    if (activeGrade) {
      const items = (st.items_by_nl && st.items_by_nl[activeGrade]) || [];
      const drillTr = document.createElement("tr");
      drillTr.className = "drilldown-row";
      drillTr.innerHTML = `
        <td colspan="10">
          <div class="drilldown-card">
            <div class="drilldown-header">
              <div class="drilldown-title">
                <span class="pct-pill pct-${activeGrade}">${activeGrade} — ${NL_LABELS[activeGrade]}</span>
                <span>Áreas y competencias de <strong>${escapeHtml(st.nombres)}</strong> (${items.length})</span>
              </div>
              <button type="button" class="btn btn-sm btn-outline" data-close-st-drill>Cerrar ✕</button>
            </div>
            <div class="drilldown-list">
              ${items
                .map(
                  (it) => `
                  <div class="drilldown-item">
                    <strong>${escapeHtml(it.area_full_name)} · Comp. ${escapeHtml(it.code)}</strong>
                    <small>${escapeHtml(it.description)}</small>
                    ${it.conclusion ? `<small style="margin-top:4px; font-style:italic;">“${escapeHtml(it.conclusion)}”</small>` : ""}
                  </div>
                `
                )
                .join("")}
            </div>
          </div>
        </td>
      `;
      drillTr.querySelector("[data-close-st-drill]").addEventListener("click", () => {
        state.studentDrill.delete(st.id);
        renderStudentsDashboard();
      });
      tbody.appendChild(drillTr);
    } else if (isAllOpen) {
      const detailTr = document.createElement("tr");
      detailTr.className = "student-detail-row";
      const areaCards = st.areas
        .filter((area) => area.evaluated > 0)
        .map(
          (area) => `
          <div class="student-area-box">
            <h4 class="student-area-title">
              <span>${escapeHtml(area.full_name)}</span>
              <span class="badge">${escapeHtml(area.sheet_name)}</span>
            </h4>
            ${area.competencies
              .map((c) => {
                const nlBadge = c.nl
                  ? `<span class="pct-pill pct-${c.nl}">${c.nl}</span>`
                  : `<span class="na-pill">No aplica</span>`;
                return `
                  <div class="student-comp-item">
                    <div class="student-comp-head">
                      <span class="student-comp-desc"><strong>${escapeHtml(c.code)}.</strong> ${escapeHtml(c.description)}</span>
                      ${nlBadge}
                    </div>
                    ${
                      c.conclusion
                        ? `<p class="student-comp-conc">“${escapeHtml(c.conclusion)}”</p>`
                        : ""
                    }
                  </div>
                `;
              })
              .join("")}
          </div>
        `
        )
        .join("");

      const commentBlock = `
        <div class="student-general-comment">
          <strong>Comentario General:</strong>
          ${st.comment ? escapeHtml(st.comment) : '<span class="na-pill">No aplica</span>'}
        </div>
      `;

      detailTr.innerHTML = `
        <td colspan="10">
          <div class="student-detail-grid">${areaCards || '<p class="muted">Sin áreas evaluadas aún.</p>'}</div>
          ${commentBlock}
        </td>
      `;
      tbody.appendChild(detailTr);
    }
  });
}

// --- Demo & Clear Handlers -------------------------------------------------

async function handleLoadDemo() {
  const hasProgress =
    state.dashboard &&
    (state.dashboard.global.evaluated > 0 ||
      (state.dashboard.comments && state.dashboard.comments.filled > 0));
  if (hasProgress && !state.isDemoActive) {
    const ok = window.confirm(
      "Ya tienes datos cargados. ¿Deseas reemplazarlos temporalmente con datos de demostración?"
    );
    if (!ok) return;
  }

  try {
    const res = await fetch("/api/load-demo", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        excel_base64: state.excelBase64,
        file_name: state.schema?.file_name,
      }),
    });
    const data = await res.json();
    if (!data.ok) throw new Error(data.error || "Error al cargar demo");
    hydrateFromServerState(data, { autoRoute: true, isDemo: true });
    showToast("✨ Datos de demostración cargados. Revisa las hojas o ve al Dashboard.");
  } catch (err) {
    showToast(err.message);
  }
}

async function handleClearAllData(message) {
  const ok = window.confirm(message);
  if (!ok) return;
  state.values = {};
  state.isDemoActive = false;
  $("demoBanner").classList.add("hidden");
  saveSessionToLocalStorage();
  await refreshDashboard();
  switchView("fill");
  showToast("Borrador limpiado correctamente.");
}

// --- Event Listeners -------------------------------------------------------

document.addEventListener("DOMContentLoaded", () => {
  const dropZone = $("dropZone");
  const fileInput = $("excelFileInput");

  $("btnPickExcel").addEventListener("click", (e) => {
    e.stopPropagation();
    fileInput.click();
  });
  dropZone.addEventListener("click", () => fileInput.click());
  dropZone.addEventListener("keydown", (e) => {
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      fileInput.click();
    }
  });
  dropZone.addEventListener("dragover", (e) => {
    e.preventDefault();
    dropZone.classList.add("dragover");
  });
  dropZone.addEventListener("dragleave", () => dropZone.classList.remove("dragover"));
  dropZone.addEventListener("drop", (e) => {
    e.preventDefault();
    dropZone.classList.remove("dragover");
    if (e.dataTransfer.files && e.dataTransfer.files[0]) {
      uploadExcelFile(e.dataTransfer.files[0]);
    }
  });
  fileInput.addEventListener("change", (e) => {
    if (e.target.files && e.target.files[0]) {
      uploadExcelFile(e.target.files[0]);
      fileInput.value = "";
    }
  });

  $("btnUseDefaultExcel").addEventListener("click", useDefaultExcel);
  $("btnUploadDemo").addEventListener("click", handleLoadDemo);
  $("btnChangeExcel").addEventListener("click", () => switchView("upload"));

  $("navFill").addEventListener("click", () => switchView("fill"));
  $("navDashboard").addEventListener("click", () => switchView("dashboard"));
  $("btnGoEditPrefilled").addEventListener("click", () => switchView("fill"));

  $("btnPrevSheet").addEventListener("click", () => {
    if (state.activeSheetIdx > 0) {
      state.activeSheetIdx--;
      renderSheetEditor();
      window.scrollTo({ top: 0, behavior: "smooth" });
    }
  });
  $("btnNextSheet").addEventListener("click", () => {
    const sheets = state.schema?.sheets || [];
    if (state.activeSheetIdx < sheets.length - 1) {
      state.activeSheetIdx++;
      renderSheetEditor();
      window.scrollTo({ top: 0, behavior: "smooth" });
    } else {
      switchView("dashboard");
    }
  });

  $("studentSearch").addEventListener("input", (e) => {
    state.searchQuery = e.target.value;
    const sheet = state.schema?.sheets[state.activeSheetIdx];
    if (sheet) renderExcelTable(sheet);
  });

  document.querySelectorAll("[data-bulk-nl]").forEach((btn) => {
    btn.addEventListener("click", () => applyBulkNL(btn.dataset.bulkNl));
  });

  $("tabDashAreas").addEventListener("click", () => switchDashTab("areas"));
  $("tabDashStudents").addEventListener("click", () => switchDashTab("students"));

  const multiMenu = $("areaMultiMenu");
  const multiTrigger = $("areaMultiTrigger");
  multiTrigger.addEventListener("click", (e) => {
    e.stopPropagation();
    const isHidden = multiMenu.classList.toggle("hidden");
    multiTrigger.setAttribute("aria-expanded", String(!isHidden));
  });
  multiMenu.addEventListener("click", (e) => e.stopPropagation());
  document.addEventListener("click", () => {
    multiMenu.classList.add("hidden");
    multiTrigger.setAttribute("aria-expanded", "false");
  });

  $("btnAreasAll").addEventListener("click", () => {
    state.dashSelectedAreas = getEvaluatedAreas().map((a) => a.sheet_name);
    state.areaGradeDrill = null;
    buildAreaMultiSelect();
    buildDependentCompetencyFilter();
    renderUnifiedAreaDashboard();
  });
  $("btnAreasNone").addEventListener("click", () => {
    state.dashSelectedAreas = [];
    state.areaGradeDrill = null;
    buildAreaMultiSelect();
    buildDependentCompetencyFilter();
    renderUnifiedAreaDashboard();
  });

  $("dashCompFilter").addEventListener("change", (e) => {
    state.dashSelectedComp = e.target.value;
    state.areaGradeDrill = null;
    renderUnifiedAreaDashboard();
  });

  $("dashStudentSearch").addEventListener("input", (e) => {
    state.dashStudentQuery = e.target.value;
    renderStudentsDashboard();
  });
  $("dashStudentSort").addEventListener("change", (e) => {
    state.dashStudentSort = e.target.value;
    renderStudentsDashboard();
  });

  $("docenteInput").addEventListener("input", (e) => {
    state.docenteName = e.target.value;
    saveSessionToLocalStorage();
  });

  // Exports (Stateless POST -> Blob download)
  $("btnDownloadFilled").addEventListener("click", () => {
    const fname = state.schema?.file_name || "registro.xlsx";
    showToast(`Generando "${fname}"...`);
    downloadFromPost(
      "/api/export/filled",
      {
        excel_base64: state.excelBase64,
        file_name: fname,
        schema: state.schema,
        values: state.values,
      },
      fname
    );
  });

  $("btnDownloadConsolidation").addEventListener("click", () => {
    const fname = state.schema?.info?.consolidation_filename || "CONSOLIDACIÓN DE EVALUACIÓN.docx";
    showToast(`Generando "${fname}"...`);
    downloadFromPost(
      "/api/export/consolidation",
      {
        schema: state.schema,
        values: state.values,
        docente: state.docenteName,
      },
      fname
    );
  });

  $("btnBackToFill").addEventListener("click", () => switchView("fill"));
  $("btnLoadDemo").addEventListener("click", handleLoadDemo);
  $("btnClearDemo").addEventListener("click", () =>
    handleClearAllData("¿Deseas limpiar los datos de demostración y volver al formato vacío?")
  );
  $("btnResetDraft").addEventListener("click", () =>
    handleClearAllData(
      "¿Seguro que deseas borrar todo el borrador guardado en tu navegador?"
    )
  );

  setupLoginGate();
});
