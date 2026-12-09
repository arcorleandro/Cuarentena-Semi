// Nombre del archivo Excel base incluido en la misma carpeta del repositorio
const ARCHIVO_EXCEL_BASE = "cuarentena.xlsx";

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
let registrosCuarentena = [];
let html5QrCode = null;
let cameraActive = false;

const excelInput = document.getElementById("excelInput");
const fileInfo = document.getElementById("fileInfo");
const dbStatus = document.getElementById("dbStatus");
const dbStatusText = document.getElementById("dbStatusText");
const btnResetBase = document.getElementById("btnResetBase");
const scanInput = document.getElementById("scanInput");
const btnCheck = document.getElementById("btnCheck");
const manualItemInput = document.getElementById("manualItemInput");
const manualLoteInput = document.getElementById("manualLoteInput");
const btnManualSearch = document.getElementById("btnManualSearch");
const btnToggleCamera = document.getElementById("btnToggleCamera");
const readerDiv = document.getElementById("reader");
const alertBox = document.getElementById("alertBox");
const historyList = document.getElementById("historyList");

function actualizarEstadoBase({ badgeLabel, isReady, archivoTexto, totalFilas }) {
  dbStatusText.textContent = badgeLabel;
  dbStatus.classList.toggle("ready", Boolean(isReady));

  const cant = Number(totalFilas) || 0;
  fileInfo.innerHTML = `
    <div class="file-main">${archivoTexto}</div>
    <div id="fileRowsBadge" class="file-rows-pill">${cant} ${cant === 1 ? "fila" : "filas"}</div>
  `;
}

window.addEventListener("DOMContentLoaded", async () => {
  const savedCustomData = localStorage.getItem("cuarentena_custom_data_v1");
  const savedCustomMeta = localStorage.getItem("cuarentena_custom_meta_v1");
  const savedCat = localStorage.getItem("catalogo_tomate_v1");

  if (savedCat) {
    catalogoProductos = { ...CATALOGO_BASE, ...JSON.parse(savedCat) };
  }

  if (savedCustomData) {
    registrosCuarentena = JSON.parse(savedCustomData);
    actualizarEstadoBase({
      badgeLabel: "Listo · Actualizado",
      isReady: true,
      archivoTexto: savedCustomMeta || "Archivo manual cargado",
      totalFilas: registrosCuarentena.length
    });
    btnResetBase.style.display = "inline-flex";
  } else {
    await cargarExcelBaseDesdeServidor();
  }

  scanInput.focus();
});

async function cargarExcelBaseDesdeServidor() {
  try {
    actualizarEstadoBase({
      badgeLabel: "Cargando base...",
      isReady: false,
      archivoTexto: `Cargando archivo base (${ARCHIVO_EXCEL_BASE})...`,
      totalFilas: 0
    });

    const response = await fetch(`${ARCHIVO_EXCEL_BASE}?v=${Date.now()}`);
    if (!response.ok) {
      throw new Error(`No se pudo cargar ${ARCHIVO_EXCEL_BASE} (HTTP ${response.status})`);
    }

    const arrayBuffer = await response.arrayBuffer();
    procesarWorkbook(arrayBuffer, `${ARCHIVO_EXCEL_BASE} (Base del sistema)`, false);
  } catch (err) {
    console.error(err);
    actualizarEstadoBase({
      badgeLabel: "Error al cargar base",
      isReady: false,
      archivoTexto: `No se encontró "${ARCHIVO_EXCEL_BASE}". Puedes cargar un Excel manualmente abajo.`,
      totalFilas: 0
    });
  }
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

function procesarWorkbook(arrayBuffer, etiquetaOrigen, esManual) {
  const data = new Uint8Array(arrayBuffer);
  const workbook = XLSX.read(data, { type: "array" });

  const sheetName = workbook.SheetNames.find(
    (name) => normKey(name) === "cuarentena"
  );

  if (!sheetName) {
    alert('No se encontró la hoja llamada "CUARENTENA" en el archivo Excel.');
    return false;
  }

  const sheet = workbook.Sheets[sheetName];
  const rawRows = XLSX.utils.sheet_to_json(sheet, { defval: "" });

  registrosCuarentena = rawRows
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

  const etiquetaCompleta = `Archivo activo: ${etiquetaOrigen}`;
  actualizarEstadoBase({
    badgeLabel: esManual ? "Listo · Actualizado" : "Listo",
    isReady: true,
    archivoTexto: etiquetaCompleta,
    totalFilas: registrosCuarentena.length
  });

  if (esManual) {
    localStorage.setItem("cuarentena_custom_data_v1", JSON.stringify(registrosCuarentena));
    localStorage.setItem("cuarentena_custom_meta_v1", etiquetaCompleta);
    btnResetBase.style.display = "inline-flex";
  } else {
    localStorage.removeItem("cuarentena_custom_data_v1");
    localStorage.removeItem("cuarentena_custom_meta_v1");
    btnResetBase.style.display = "none";
  }

  return true;
}

excelInput.addEventListener("change", (e) => {
  const file = e.target.files[0];
  if (!file) return;

  const reader = new FileReader();
  reader.onload = (evt) => {
    try {
      procesarWorkbook(evt.target.result, `${file.name} (Manual)`, true);
    } catch (err) {
      console.error(err);
      alert("Error al procesar el archivo Excel. Verifica que no esté dañado.");
    }
  };
  reader.readAsArrayBuffer(file);
});

btnResetBase.addEventListener("click", async () => {
  excelInput.value = "";
  await cargarExcelBaseDesdeServidor();
});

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

// Lee códigos con ítem corto de 7 dígitos (0 + 7 dígitos + 0000 + 8 lote)
// o de 6 dígitos (0 + 6 dígitos + 0000 + 8 lote), ignorando lo que sigue después.
function parseScannedBarcode(rawCode) {
  const trimmed = String(rawCode || "").trim();
  const candidates = [];

  // Candidato A: Ítem corto de 7 dígitos -> trimmed[1..8], separador "0000" en [8..12], lote8 en [12..20]
  if (trimmed.length >= 20 && trimmed.substring(8, 12) === "0000") {
    const corto7 = stripLeadingZeros(trimmed.substring(1, 8).replace(/\D/g, ""));
    const lote7 = extractLot4FromBlock8(trimmed.substring(12, 20));
    if (corto7 && lote7 && lote7 !== "0") {
      candidates.push({ nroCorto: corto7, loteJuliano: lote7, digitsLen: 7 });
    }
  }

  // Candidato B: Ítem corto de 6 dígitos -> trimmed[1..7], separador "0000" en [7..11], lote8 en [11..19]
  if (trimmed.length >= 19 && trimmed.substring(7, 11) === "0000") {
    const corto6 = stripLeadingZeros(trimmed.substring(1, 7).replace(/\D/g, ""));
    const lote6 = extractLot4FromBlock8(trimmed.substring(11, 19));
    if (corto6 && lote6 && lote6 !== "0") {
      candidates.push({ nroCorto: corto6, loteJuliano: lote6, digitsLen: 6 });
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
  if (registrosCuarentena.length === 0) {
    alert("No hay datos cargados. Verifica el archivo base o carga un Excel manualmente.");
    return;
  }

  const coincidencias = registrosCuarentena.filter(
    (r) =>
      r.codigoSegmentado === producto.nroItem &&
      r.lote === loteJuliano
  );

  const infoBase = {
    "Producto": producto.desc,
    "Nro. Item (Segmentado)": producto.nroCorto !== "-"
      ? `${producto.nroItem} (Corto: ${producto.nroCorto})`
      : producto.nroItem,
    "Lote Juliano": loteJuliano,
    "Registros en Excel": coincidencias.length
  };

  if (coincidencias.length === 0) {
    mostrarAlerta(
      "yellow",
      "❓",
      "SIN REGISTRO EN HOJA CUARENTENA",
      "No se encontró este Nro. Item + Lote Juliano en la planilla activa.",
      infoBase,
      [],
      fromCamera
    );
    agregarHistorial("warn", `${producto.nroItem} | Lote ${loteJuliano} → No figura en hoja`);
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

  if (registrosCuarentena.length === 0) {
    alert("No hay datos cargados. Verifica el archivo base o carga un Excel manualmente.");
    return;
  }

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