// ============================================================================
// CONFIGURACIÓN SUPABASE AUTH
// ============================================================================
const SUPABASE_URL = "https://nczpkdbzkrghxhzzdvnt.supabase.co";
const SUPABASE_ANON_KEY = "sb_publishable_z_CzWscGpT0IDv2QxJ6-1Q_pGs3bK1a";
const supabaseClient = window.supabase.createClient(SUPABASE_URL, SUPABASE_ANON_KEY);

// Nombre del archivo Excel base general (respaldo si una temporada no tiene archivo propio)
const ARCHIVO_EXCEL_BASE = "cuarentena.xlsx";

// Temporadas configuradas y nombres de archivos precargados esperados en la raíz
const TEMPORADAS = ["2025", "2026", "2027"];
const ARCHIVOS_TEMPORADA_PRECARGADOS = {
  "2025": [
    "TEMPORADA 2025.xlsx", "Temporada 2025.xlsx", "TEMPORADA_2025.xlsx",
    "TEMPORADA 2025.xls",  "Temporada 2025.xls",  "TEMPORADA 2025.csv"
  ],
  "2026": [
    "TEMPORADA 2026.xlsx", "Temporada 2026.xlsx", "TEMPORADA_2026.xlsx",
    "TEMPORADA 2026.xls",  "Temporada 2026.xls",  "TEMPORADA 2026.csv"
  ],
  "2027": [
    "TEMPORADA 2027.xlsx", "Temporada 2027.xlsx", "TEMPORADA_2027.xlsx",
    "TEMPORADA 2027.xls",  "Temporada 2027.xls",  "TEMPORADA 2027.csv"
  ]
};

// IndexedDB para persistir archivos cargados por el usuario en instalaciones PWA/móviles
const IDB_NAME = "cuarentena_db_v1";
const IDB_STORE = "seasons_manual";

function abrirIDB() {
  return new Promise((resolve, reject) => {
    if (!("indexedDB" in window)) {
      resolve(null);
      return;
    }
    const req = indexedDB.open(IDB_NAME, 1);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(IDB_STORE)) {
        db.createObjectStore(IDB_STORE, { keyPath: "season" });
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

async function guardarBaseManualIDB(season, payload) {
  try {
    const db = await abrirIDB();
    if (!db) return;
    await new Promise((resolve, reject) => {
      const tx = db.transaction(IDB_STORE, "readwrite");
      tx.objectStore(IDB_STORE).put({ season, ...payload, updatedAt: Date.now() });
      tx.oncomplete = resolve;
      tx.onerror = () => reject(tx.error);
    });
  } catch (err) {
    console.warn("No se pudo guardar en IndexedDB:", err);
  }
}

async function eliminarBaseManualIDB(season) {
  try {
    const db = await abrirIDB();
    if (!db) return;
    await new Promise((resolve, reject) => {
      const tx = db.transaction(IDB_STORE, "readwrite");
      tx.objectStore(IDB_STORE).delete(season);
      tx.oncomplete = resolve;
      tx.onerror = () => reject(tx.error);
    });
  } catch (err) {
    console.warn("No se pudo eliminar de IndexedDB:", err);
  }
}

async function cargarBasesManualesIDB() {
  const resultado = {};
  try {
    const db = await abrirIDB();
    if (!db) return resultado;
    await new Promise((resolve, reject) => {
      const tx = db.transaction(IDB_STORE, "readonly");
      const req = tx.objectStore(IDB_STORE).getAll();
      req.onsuccess = () => {
        for (const item of req.result || []) {
          if (item && item.season && Array.isArray(item.rows)) {
            resultado[item.season] = {
              fileName: item.fileName || `TEMPORADA ${item.season}.xlsx`,
              rows: item.rows,
              precargada: false
            };
          }
        }
        resolve();
      };
      req.onerror = () => reject(req.error);
    });
  } catch (err) {
    console.warn("No se pudieron leer bases manuales de IndexedDB:", err);
  }
  return resultado;
}

// Tabla maestra de productos (N° corto -> Nro. Item / Codigo Segmentado)
const CATALOGO_BASE = {
  "99687":   { nroItem: "50300201686", desc: "TOM.EN.24X400.ME.IN" },
  "99691":   { nroItem: "50300201690", desc: "TOM.CUB.EXPO.CAL+A.24X400G" },
  "99693":   { nroItem: "50300201692", desc: "TOM.CU.24X400.M.IN.SE" },
  "105796":  { nroItem: "50300201781", desc: "TOM.CUBA/FEXPO.CAL+A.24X400G" },
  "148928":  { nroItem: "50300202362", desc: "TOM.ENT.A/F.EXPO.CAL+A.24X400G" },
  "203310":  { nroItem: "50300209409", desc: "TOM.ENT.24X400.NECK.MI" },
  "344504":  { nroItem: "50300205695", desc: "TOM.ENT.EXPO.CAL+A.24X400G" },
  "563341":  { nroItem: "50300208553", desc: "TOM.ENT.A/F.EXPO.CAL+B.24X400G" },
  "564269":  { nroItem: "50300608559", desc: "TOM.CUB.A/F.EXPO.CAL+B.24X400G" },
  "564271":  { nroItem: "50300208561", desc: "TOM.ENT.EXPO.CAL+B.24X400G" },
  "564272":  { nroItem: "50300208562", desc: "TOM.CUB.EXPO.CAL+B.24X400G" },
  "1108341": { nroItem: "50300109958", desc: "SE.TOM.ENT.+PURE.SINGLU.8°BX" },
  "1108342": { nroItem: "50300109960", desc: "SE.TOM.CUB+PURE8°BX.SINGL.SALS" },
  "1797610": { nroItem: "50300310580", desc: "TOM.CUB.A/F.CAL+USA.24X411G" }
};

let catalogoProductos = { ...CATALOGO_BASE };
let registrosBase = [];
let archivoBaseCargado = false;

// Bases precargadas desde el repositorio por temporada
let basesPrecargadas = {};

// Bases subidas manualmente por el usuario (tienen prioridad sobre las precargadas)
let basesManuales = {};

let html5QrCode = null;
let cameraActive = false;
let datosCargadosIniciales = false;

const authGate = document.getElementById("authGate");
const appShell = document.getElementById("appShell");
const loginForm = document.getElementById("loginForm");
const loginEmail = document.getElementById("loginEmail");
const loginPassword = document.getElementById("loginPassword");
const loginError = document.getElementById("loginError");
const btnLoginSubmit = document.getElementById("btnLoginSubmit");
const btnTogglePassword = document.getElementById("btnTogglePassword");
const btnLogout = document.getElementById("btnLogout");

const dbStatus = document.getElementById("dbStatus");
const dbStatusText = document.getElementById("dbStatusText");
const btnOpenDbModal = document.getElementById("btnOpenDbModal");
const btnCloseDbModal = document.getElementById("btnCloseDbModal");
const btnDoneDbModal = document.getElementById("btnDoneDbModal");
const dbModal = document.getElementById("dbModal");

const scanInput = document.getElementById("scanInput");
const btnCheck = document.getElementById("btnCheck");
const manualItemInput = document.getElementById("manualItemInput");
const manualLoteInput = document.getElementById("manualLoteInput");
const btnManualSearch = document.getElementById("btnManualSearch");
const btnToggleCamera = document.getElementById("btnToggleCamera");
const readerDiv = document.getElementById("reader");
const alertBox = document.getElementById("alertBox");
const historyList = document.getElementById("historyList");

function obtenerBaseEfectivaTemporada(temp) {
  if (basesManuales[temp] && Array.isArray(basesManuales[temp].rows) && basesManuales[temp].rows.length > 0) {
    return { ...basesManuales[temp], esManual: true };
  }
  if (basesPrecargadas[temp] && Array.isArray(basesPrecargadas[temp].rows) && basesPrecargadas[temp].rows.length > 0) {
    return { ...basesPrecargadas[temp], esManual: false };
  }
  return null;
}

function actualizarBadgeGeneral() {
  const activas = TEMPORADAS.filter((t) => Boolean(obtenerBaseEfectivaTemporada(t)));
  const tieneBase = registrosBase.length > 0;

  if (!tieneBase && activas.length === 0) {
    dbStatusText.textContent = "Sin base";
    dbStatus.classList.remove("ready");
    return;
  }

  dbStatus.classList.add("ready");
  if (activas.length > 0) {
    const hayManual = activas.some((t) => obtenerBaseEfectivaTemporada(t)?.esManual);
    const prefijo = hayManual ? "Archivo propio" : "Base precargada";
    dbStatusText.textContent = `${prefijo} · Temp. ${activas.join(", ")}`;
  } else {
    dbStatusText.textContent = `Base precargada · Lotes Cargados: ${registrosBase.length}`;
  }
}

function refrescarUIModalTemporadas() {
  TEMPORADAS.forEach((temp) => {
    const slot = document.querySelector(`.season-slot[data-season="${temp}"]`);
    const statusEl = document.getElementById(`seasonStatus${temp}`);
    const fileEl = document.getElementById(`seasonFile${temp}`);
    const clearBtn = document.querySelector(`[data-clear-season="${temp}"]`);
    if (!slot || !statusEl || !fileEl) return;

    const efectiva = obtenerBaseEfectivaTemporada(temp);
    if (efectiva) {
      slot.classList.add("has-file");
      statusEl.textContent = efectiva.esManual ? "Archivo propio" : "Archivo cargado";
      if (efectiva.esManual) {
        fileEl.textContent = `Archivo cargado por usuario: ${efectiva.fileName} · Lotes Cargados: ${efectiva.rows.length}`;
      } else {
        fileEl.textContent = `Archivo precargado (raíz): ${efectiva.fileName} · Lotes Cargados: ${efectiva.rows.length}`;
      }
      if (clearBtn) {
        clearBtn.disabled = !efectiva.esManual;
        clearBtn.title = efectiva.esManual
          ? "Volver al archivo base de la raíz para esta temporada"
          : "Ya estás usando el archivo base de la raíz";
      }
    } else {
      slot.classList.remove("has-file");
      statusEl.textContent = "Sin archivo";
      fileEl.textContent = archivoBaseCargado
        ? `Sin archivo de temporada · Lotes Cargados: ${registrosBase.length} (base raíz)`
        : "Sin archivo cargado";
      if (clearBtn) clearBtn.disabled = true;
    }
  });
  actualizarBadgeGeneral();
}

async function inicializarDatosCuarentena() {
  if (datosCargadosIniciales) {
    refrescarUIModalTemporadas();
    scanInput.focus();
    return;
  }
  datosCargadosIniciales = true;

  const savedCat = localStorage.getItem("catalogo_tomate_v1");
  if (savedCat) {
    try {
      catalogoProductos = { ...CATALOGO_BASE, ...JSON.parse(savedCat) };
    } catch (e) {
      catalogoProductos = { ...CATALOGO_BASE };
    }
  }

  basesManuales = await cargarBasesManualesIDB();

  await Promise.all([
    cargarExcelBaseDesdeServidor(),
    cargarTemporadasPrecargadasDesdeServidor()
  ]);

  refrescarUIModalTemporadas();
  scanInput.focus();
}

async function aplicarEstadoSesion(session) {
  if (session) {
    authGate.classList.add("hidden");
    authGate.setAttribute("aria-hidden", "true");
    appShell.classList.remove("app-hidden");
    loginError.classList.remove("visible");
    loginError.textContent = "";
    await inicializarDatosCuarentena();
  } else {
    await detenerCamara();
    cerrarModalDb();
    appShell.classList.add("app-hidden");
    authGate.classList.remove("hidden");
    authGate.setAttribute("aria-hidden", "false");
    loginEmail.focus();
  }
}

btnTogglePassword.addEventListener("click", () => {
  const esClave = loginPassword.type === "password";
  loginPassword.type = esClave ? "text" : "password";
  btnTogglePassword.textContent = esClave ? "🙈" : "👁";
});

loginForm.addEventListener("submit", async (e) => {
  e.preventDefault();
  loginError.classList.remove("visible");
  loginError.textContent = "";
  btnLoginSubmit.disabled = true;
  btnLoginSubmit.textContent = "Validando...";

  const email = loginEmail.value.trim();
  const password = loginPassword.value;

  const { data, error } = await supabaseClient.auth.signInWithPassword({ email, password });

  btnLoginSubmit.disabled = false;
  btnLoginSubmit.textContent = "Ingresar";

  if (error) {
    loginError.textContent = "Correo o contraseña inválidos.";
    loginError.classList.add("visible");
    return;
  }

  loginPassword.value = "";
  await aplicarEstadoSesion(data.session);
});

btnLogout.addEventListener("click", async () => {
  await supabaseClient.auth.signOut();
  await aplicarEstadoSesion(null);
});

window.addEventListener("DOMContentLoaded", async () => {
  const { data: { session } } = await supabaseClient.auth.getSession();
  await aplicarEstadoSesion(session);

  supabaseClient.auth.onAuthStateChange((_event, nextSession) => {
    aplicarEstadoSesion(nextSession);
  });
});

// Control modal de Bases por Temporada
btnOpenDbModal.addEventListener("click", () => {
  refrescarUIModalTemporadas();
  dbModal.classList.add("open");
  dbModal.setAttribute("aria-hidden", "false");
});

function cerrarModalDb() {
  dbModal.classList.remove("open");
  dbModal.setAttribute("aria-hidden", "true");
  if (!appShell.classList.contains("app-hidden")) {
    scanInput.focus();
  }
}

btnCloseDbModal.addEventListener("click", cerrarModalDb);
btnDoneDbModal.addEventListener("click", cerrarModalDb);
dbModal.addEventListener("click", (e) => {
  if (e.target === dbModal) cerrarModalDb();
});

async function cargarExcelBaseDesdeServidor() {
  try {
    dbStatusText.textContent = "Cargando base...";
    dbStatus.classList.remove("ready");

    const response = await fetch(`${ARCHIVO_EXCEL_BASE}?v=${Date.now()}`);
    if (!response.ok) return;

    const arrayBuffer = await response.arrayBuffer();
    const rows = extraerFilasCuarentena(arrayBuffer, { silencioso: true });
    if (rows) {
      registrosBase = rows;
      archivoBaseCargado = true;
    }
  } catch (err) {
    console.warn("Base general no encontrada:", err);
  } finally {
    actualizarBadgeGeneral();
  }
}

async function cargarTemporadasPrecargadasDesdeServidor() {
  for (const temp of TEMPORADAS) {
    const candidatos = ARCHIVOS_TEMPORADA_PRECARGADOS[temp] || [];
    for (const nombreArchivo of candidatos) {
      try {
        const encodedName = encodeURIComponent(nombreArchivo);
        const response = await fetch(`./${encodedName}?v=${Date.now()}`);
        if (!response.ok) continue;

        const arrayBuffer = await response.arrayBuffer();
        const rows = extraerFilasCuarentena(arrayBuffer, { silencioso: true });
        if (rows && rows.length > 0) {
          basesPrecargadas[temp] = {
            fileName: nombreArchivo,
            rows,
            precargada: true
          };
          break;
        }
      } catch (e) {
        // Si no existe ese archivo en la raíz, continúa con el siguiente candidato
      }
    }
  }
  refrescarUIModalTemporadas();
}

function formatExcelDate(val) {
  if (val === null || val === undefined || val === "") return "-";

  if (val instanceof Date && !isNaN(val)) {
    const d = String(val.getUTCDate()).padStart(2, "0");
    const m = String(val.getUTCMonth() + 1).padStart(2, "0");
    const y = val.getUTCFullYear();
    return `${d}/${m}/${y}`;
  }

  const str = String(val).trim();
  if (/^\d{1,2}[\/\-]\d{1,2}([\/\-]\d{2,4})?$/.test(str) || /[a-zA-Z]/.test(str)) {
    return str;
  }

  const num = Number(str);
  if (!isNaN(num) && num > 20000 && num < 80000) {
    const utcDays = Math.floor(num - 25569);
    const dateObj = new Date(utcDays * 86400 * 1000);
    const d = String(dateObj.getUTCDate()).padStart(2, "0");
    const m = String(dateObj.getUTCMonth() + 1).padStart(2, "0");
    const y = dateObj.getUTCFullYear();
    return `${d}/${m}/${y}`;
  }

  return str;
}

function formatLinea(lineaVal) {
  const clean = String(lineaVal || "").trim();
  if (clean === "1") return "Baño Maria";
  if (clean === "2") return "Dall Argine";
  return clean || "-";
}

function extraerFilasCuarentena(arrayBuffer, { silencioso = false } = {}) {
  const data = new Uint8Array(arrayBuffer);
  const workbook = XLSX.read(data, { type: "array" });

  const sheetName = workbook.SheetNames.find(
    (name) => normKey(name) === "cuarentena"
  );

  if (!sheetName) {
    if (!silencioso) {
      alert('No se encontró la hoja llamada "CUARENTENA" en el archivo Excel.');
    }
    return null;
  }

  const sheet = workbook.Sheets[sheetName];
  const rawRows = XLSX.utils.sheet_to_json(sheet, { defval: "" });

  const parsedRows = rawRows
    .map((row) => {
      const mapped = {};
      for (const key in row) {
        mapped[normKey(key)] = row[key];
      }

      const fechaKey = Object.keys(mapped).find((k) => k.includes("fecha"));
      const rawFecha = fechaKey ? mapped[fechaKey] : "";

      return {
        estado: String(mapped["estado"] || "").trim(),
        fecha: formatExcelDate(rawFecha),
        mes: String(mapped["mes"] || "").trim(),
        lote: stripLeadingZeros(mapped["lote juliano"]),
        codigoSegmentado: String(mapped["codigo segmentado"] || "").trim(),
        linea: String(mapped["linea"] || "").trim(),
        defecto: String(mapped["defecto"] || "").trim(),
        cantDefecto: String(mapped["cantidad del defecto"] || "").trim(),
        observaciones: String(mapped["observaciones"] || "").trim()
      };
    })
    .filter((r) => r.codigoSegmentado !== "" && r.lote !== "");

  // Actualizar catálogo si existe la hoja CODIGOS TOMATE
  const codigosSheetName = workbook.SheetNames.find(
    (name) => normKey(name) === "codigos tomate"
  );
  if (codigosSheetName) {
    const codRows = XLSX.utils.sheet_to_json(workbook.Sheets[codigosSheetName], { defval: "" });
    codRows.forEach((row) => {
      const m = {};
      for (const k in row) m[normKey(k)] = row[k];
      const cortoRaw = m["n° corto de item"] || m["n corto de item"] || m["nro corto de item"];
      const nroItemRaw = m["nro. item"] || m["nro item"] || m["codigo segmentado"];
      const descRaw = m["descripcion"] || "";
      if (cortoRaw && nroItemRaw) {
        catalogoProductos[stripLeadingZeros(cortoRaw)] = {
          nroItem: String(nroItemRaw).trim(),
          desc: String(descRaw).trim()
        };
      }
    });
    localStorage.setItem("catalogo_tomate_v1", JSON.stringify(catalogoProductos));
  }

  return parsedRows;
}

// Subir archivo manual para una temporada específica (2025, 2026, 2027)
document.querySelectorAll(".season-file-input").forEach((input) => {
  input.addEventListener("change", (e) => {
    const file = e.target.files[0];
    const season = e.target.getAttribute("data-season");
    if (!file || !season) return;

    const reader = new FileReader();
    reader.onload = async (evt) => {
      try {
        const rows = extraerFilasCuarentena(evt.target.result, { silencioso: false });
        if (!rows) return;

        const payload = {
          fileName: file.name,
          rows,
          precargada: false
        };
        basesManuales[season] = payload;
        await guardarBaseManualIDB(season, payload);
        refrescarUIModalTemporadas();
      } catch (err) {
        console.error(err);
        alert("Error al procesar el archivo Excel. Verifica que no esté dañado.");
      }
    };
    reader.readAsArrayBuffer(file);
    e.target.value = "";
  });
});

// Restaurar temporada al archivo base de la raíz (elimina la carga manual si existía)
document.querySelectorAll("[data-clear-season]").forEach((btn) => {
  btn.addEventListener("click", async () => {
    const season = btn.getAttribute("data-clear-season");
    if (!season) return;
    delete basesManuales[season];
    await eliminarBaseManualIDB(season);
    refrescarUIModalTemporadas();
  });
});

// Determina la temporada a partir del lote juliano
function obtenerTemporadaPorLote(loteJuliano) {
  const digits = String(loteJuliano || "").replace(/\D/g, "");
  if (digits.length < 2) return null;

  const lastYearDigit = Number(digits.charAt(0));
  const dayOfYear = Number(digits.slice(1));

  let baseYear = 2020 + lastYearDigit;
  if (baseYear < 2024) {
    baseYear += 10;
  }

  const seasonYear = dayOfYear >= 335 ? baseYear + 1 : baseYear;
  return String(seasonYear);
}

// Selecciona los registros de la temporada del lote; prioriza carga manual, luego base precargada
// del repositorio y finalmente la base general como respaldo.
function obtenerRegistrosParaLote(loteJuliano) {
  const temporada = obtenerTemporadaPorLote(loteJuliano);
  const efectiva = temporada ? obtenerBaseEfectivaTemporada(temporada) : null;

  if (efectiva) {
    const tipoLabel = efectiva.esManual
      ? "Archivo propio guardado"
      : "Archivo precargado (raíz)";
    return {
      temporada,
      origen: `${tipoLabel} · TEMPORADA ${temporada} (${efectiva.fileName})`,
      rows: efectiva.rows
    };
  }

  return {
    temporada,
    origen: temporada ? `Base general (sin archivo TEMPORADA ${temporada})` : "Base general",
    rows: registrosBase
  };
}

function normKey(str) {
  return String(str || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .trim()
    .toLowerCase();
}

function stripLeadingZeros(str) {
  const clean = String(str || "").trim().replace(/^0+/, "");
  return clean === "" ? "0" : clean;
}

function extractLot4FromBlock8(rawLote8) {
  const loteDigitsOnly = String(rawLote8 || "").replace(/\D/g, "");
  if (loteDigitsOnly.length < 4) return "";
  const sinCeros = stripLeadingZeros(loteDigitsOnly);
  const lote4 = sinCeros.length >= 4 ? sinCeros.slice(-4) : loteDigitsOnly.slice(-4);
  return stripLeadingZeros(lote4);
}

function parseScannedBarcode(rawCode) {
  const trimmed = String(rawCode || "").trim();
  const candidates = [];

  for (const digitsLen of [7, 6, 5]) {
    const inicioSeparador = 1 + digitsLen;
    const inicioLote = inicioSeparador + 4;
    const finLote = inicioLote + 8;

    if (trimmed.length < finLote || trimmed.substring(inicioSeparador, inicioLote) !== "0000") {
      continue;
    }

    const corto = stripLeadingZeros(trimmed.substring(1, inicioSeparador).replace(/\D/g, ""));
    const lote = extractLot4FromBlock8(trimmed.substring(inicioLote, finLote));

    if (corto.length === digitsLen && lote && lote !== "0") {
      candidates.push({ nroCorto: corto, loteJuliano: lote, digitsLen });
    }
  }

  if (candidates.length === 0) {
    return {
      valid: false,
      error: "Formato de código no reconocido. No se encontró el bloque 0000 + 8 caracteres de lote."
    };
  }

  return {
    valid: true,
    candidates,
    nroCorto: candidates[0].nroCorto,
    loteJuliano: candidates[0].loteJuliano
  };
}

function buscarProductoPorItemLargo(itemLargoRaw) {
  const itemLargo = String(itemLargoRaw || "").replace(/\D/g, "").trim();
  const entry = Object.entries(catalogoProductos).find(
    ([, info]) => String(info.nroItem).trim() === itemLargo
  );
  return {
    nroItem: itemLargo,
    nroCorto: entry ? entry[0] : "-",
    desc: entry ? entry[1].desc : "Producto por Ítem Largo"
  };
}

function enfocarAlerta() {
  alertBox.style.display = "block";
  requestAnimationFrame(() => {
    alertBox.scrollIntoView({ behavior: "smooth", block: "start" });
    alertBox.focus({ preventScroll: true });
  });
}

function playFeedbackSound(type) {
  try {
    const ctx = new (window.AudioContext || window.webkitAudioContext)();
    const osc = ctx.createOscillator();
    const gain = ctx.createGain();
    osc.connect(gain);
    gain.connect(ctx.destination);

    if (type === "ok") {
      osc.type = "sine";
      osc.frequency.setValueAtTime(880, ctx.currentTime);
      gain.gain.setValueAtTime(0.15, ctx.currentTime);
      osc.start();
      osc.stop(ctx.currentTime + 0.16);
    } else {
      osc.type = "sawtooth";
      osc.frequency.setValueAtTime(220, ctx.currentTime);
      osc.frequency.setValueAtTime(160, ctx.currentTime + 0.18);
      gain.gain.setValueAtTime(0.22, ctx.currentTime);
      osc.start();
      osc.stop(ctx.currentTime + 0.4);
    }
  } catch (e) {}
}

function consultarEnPlanilla(producto, loteJuliano, fromCamera = false) {
  const { temporada, origen, rows } = obtenerRegistrosParaLote(loteJuliano);

  if (!rows || rows.length === 0) {
    alert("No hay datos cargados. Abre 'Cargar archivo de lotes' y sube el archivo Excel correspondiente.");
    return;
  }

  const coincidencias = rows.filter(
    (r) =>
      r.codigoSegmentado === producto.nroItem &&
      r.lote === loteJuliano
  );

  const infoBase = {
    "Producto": producto.desc,
    "Nro. Item (Segmentado)": producto.nroCorto !== "-"
      ? `${producto.nroItem} (Corto: ${producto.nroCorto})`
      : producto.nroItem,
    "Lote Juliano": `${loteJuliano} (Temp. ${temporada || "-"})`,
    "Registros en Excel": `${coincidencias.length} · ${origen}`
  };

  if (coincidencias.length === 0) {
    mostrarAlerta(
      "yellow",
      "❓",
      "SIN REGISTRO EN HOJA CUARENTENA",
      `No se encontró este Nro. Item + Lote Juliano en ${origen}.`,
      infoBase,
      [],
      fromCamera
    );
    agregarHistorial("warn", `${producto.nroItem} | Lote ${loteJuliano} (T${temporada}) → Sin registro`);
    playFeedbackSound("error");
    return;
  }

  const retenidos = coincidencias.filter(
    (r) => normKey(r.estado) !== "liberado"
  );

  if (retenidos.length > 0) {
    mostrarAlerta(
      "red",
      "⛔",
      "PRODUCTO RETENIDO (CUARENTENA)",
      "Este lote se encuentra en CUARENTENA.",
      infoBase,
      coincidencias,
      fromCamera
    );
    agregarHistorial("ret", `RETENIDO | ${producto.desc} | Lote ${loteJuliano}`);
    playFeedbackSound("error");
    if (navigator.vibrate) navigator.vibrate([300, 100, 300]);
  } else {
    mostrarAlerta(
      "green",
      "✅",
      "PRODUCTO OK - LIBERADO",
      "Estado verificado en hoja CUARENTENA: LIBERADO.",
      infoBase,
      coincidencias,
      fromCamera
    );
    agregarHistorial("ok", `OK LIBERADO | ${producto.desc} | Lote ${loteJuliano}`);
    playFeedbackSound("ok");
    if (navigator.vibrate) navigator.vibrate(120);
  }
}

function evaluarCodigo(rawValue, fromCamera = false) {
  const code = String(rawValue || "").trim();
  if (!code) return;

  const parsed = parseScannedBarcode(code);
  if (!parsed.valid) {
    mostrarAlerta("yellow", "⚠️", "CÓDIGO INVÁLIDO", parsed.error, {}, [], fromCamera);
    playFeedbackSound("error");
    return;
  }

  const matchedCandidate =
    parsed.candidates.find((c) => Boolean(catalogoProductos[c.nroCorto])) ||
    parsed.candidates[0];

  const productoInfo = catalogoProductos[matchedCandidate.nroCorto];
  if (!productoInfo) {
    mostrarAlerta(
      "yellow",
      "⚠️",
      "ÍTEM NO ENCONTRADO",
      `El N° corto "${matchedCandidate.nroCorto}" no está en la tabla de productos.`,
      {
        "N° Corto": matchedCandidate.nroCorto,
        "Lote Juliano": matchedCandidate.loteJuliano
      },
      [],
      fromCamera
    );
    agregarHistorial("warn", `Ítem ${matchedCandidate.nroCorto} desconocido - Lote ${matchedCandidate.loteJuliano}`);
    playFeedbackSound("error");
    return;
  }

  consultarEnPlanilla(
    {
      nroItem: productoInfo.nroItem,
      nroCorto: matchedCandidate.nroCorto,
      desc: productoInfo.desc
    },
    matchedCandidate.loteJuliano,
    fromCamera
  );
}

function evaluarManual(itemLargoRaw, loteRaw) {
  const itemClean = String(itemLargoRaw || "").replace(/\D/g, "").trim();
  const loteClean = stripLeadingZeros(String(loteRaw || "").replace(/\D/g, "").slice(0, 4));

  if (!itemClean || !loteClean || loteClean === "0") {
    alert("Ingresa el Ítem Largo y el Lote (4 dígitos).");
    return;
  }

  const producto = buscarProductoPorItemLargo(itemClean);
  consultarEnPlanilla(producto, loteClean, false);
}

function mostrarAlerta(color, icon, title, subtitle, detailsObj, rows, fromCamera = false) {
  alertBox.className = `alert-box alert-${color}`;
  document.getElementById("alertIcon").textContent = icon;
  document.getElementById("alertTitle").textContent = title;
  document.getElementById("alertSubtitle").textContent = subtitle;

  const detailsContainer = document.getElementById("alertDetails");
  detailsContainer.innerHTML = Object.entries(detailsObj)
    .map(
      ([k, v]) => `
      <div class="detail-item">
        <span>${k}</span>
        <strong>${v}</strong>
      </div>`
    )
    .join("");

  const matchesContainer = document.getElementById("alertMatches");
  if (rows.length > 0) {
    matchesContainer.innerHTML = rows
      .map(
        (r) => `
        <div class="match-card">
          <span class="match-row"><strong>Estado:</strong> ${r.estado.toUpperCase()}</span>
          <span class="match-row"><strong>Línea:</strong> ${formatLinea(r.linea)}</span>
          <span class="match-row"><strong>Fecha:</strong> ${formatExcelDate(r.fecha)}</span>
          <span class="match-row"><strong>Defecto:</strong> ${r.defecto || "Sin detalle"}</span>
          <span class="match-row"><strong>Cant. Defecto:</strong> ${r.cantDefecto || "-"}</span>
          <span class="match-row"><strong>Obs:</strong> ${r.observaciones || "-"}</span>
        </div>`
      )
      .join("");
  } else {
    matchesContainer.innerHTML = "";
  }

  enfocarAlerta();
  if (fromCamera) {
    detenerCamara();
  }
}

function agregarHistorial(tipo, texto) {
  if (historyList.children.length === 1 && historyList.children[0].classList.contains("empty-history")) {
    historyList.innerHTML = "";
  }
  const hora = new Date().toLocaleTimeString([], { hour: "2-digit", minute: "2-digit", second: "2-digit" });
  const item = document.createElement("div");
  item.className = `history-item ${tipo}`;
  item.innerHTML = `<span>${texto}</span><small>${hora}</small>`;
  historyList.prepend(item);
}

scanInput.addEventListener("keydown", (e) => {
  if (e.key === "Enter") {
    e.preventDefault();
    evaluarCodigo(scanInput.value, false);
    scanInput.value = "";
  }
});

btnCheck.addEventListener("click", () => {
  evaluarCodigo(scanInput.value, false);
  scanInput.value = "";
  scanInput.focus();
});

btnManualSearch.addEventListener("click", () => {
  evaluarManual(manualItemInput.value, manualLoteInput.value);
});

manualLoteInput.addEventListener("keydown", (e) => {
  if (e.key === "Enter") {
    e.preventDefault();
    evaluarManual(manualItemInput.value, manualLoteInput.value);
  }
});

document.getElementById("btnClearHistory").addEventListener("click", () => {
  historyList.innerHTML = '<div class="empty-history">Aún no hay escaneos realizados.</div>';
});

btnToggleCamera.addEventListener("click", async () => {
  if (!cameraActive) {
    readerDiv.style.display = "block";
    const formatsToSupport = [
      Html5QrcodeSupportedFormats.QR_CODE,
      Html5QrcodeSupportedFormats.CODE_128,
      Html5QrcodeSupportedFormats.CODE_39,
      Html5QrcodeSupportedFormats.CODE_93,
      Html5QrcodeSupportedFormats.EAN_13,
      Html5QrcodeSupportedFormats.EAN_8,
      Html5QrcodeSupportedFormats.ITF,
      Html5QrcodeSupportedFormats.CODABAR,
      Html5QrcodeSupportedFormats.DATA_MATRIX,
      Html5QrcodeSupportedFormats.PDF_417
    ];

    html5QrCode = new Html5Qrcode("reader", {
      formatsToSupport,
      verbose: false
    });

    try {
      await html5QrCode.start(
        { facingMode: "environment" },
        {
          fps: 12,
          qrbox: (viewfinderWidth, viewfinderHeight) => {
            const width = Math.min(340, Math.floor(viewfinderWidth * 0.85));
            const height = Math.min(220, Math.floor(viewfinderHeight * 0.55));
            return { width, height };
          }
        },
        (decodedText) => {
          scanInput.value = decodedText;
          evaluarCodigo(decodedText, true);
        }
      );
      cameraActive = true;
      btnToggleCamera.textContent = "⏹ Cerrar Cámara";
      btnToggleCamera.classList.add("stop");
    } catch (err) {
      readerDiv.style.display = "none";
      alert("No se pudo acceder a la cámara. Asegúrate de abrir la página por HTTPS o localhost y dar permisos.");
    }
  } else {
    await detenerCamara();
  }
});

async function detenerCamara() {
  if (html5QrCode && cameraActive) {
    try {
      await html5QrCode.stop();
      html5QrCode.clear();
    } catch (e) {}
  }
  cameraActive = false;
  readerDiv.style.display = "none";
  btnToggleCamera.textContent = "📷 Abrir Cámara para Escanear";
  btnToggleCamera.classList.remove("stop");
}
