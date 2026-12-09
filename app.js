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
const btnResetBase = document.getElementById("btnResetBase");
const scanInput = document.getElementById("scanInput");
const btnCheck = document.getElementById("btnCheck");
const btnToggleCamera = document.getElementById("btnToggleCamera");
const readerDiv = document.getElementById("reader");
const alertBox = document.getElementById("alertBox");
const historyList = document.getElementById("historyList");

window.addEventListener("DOMContentLoaded", async () => {
  const savedCustomData = localStorage.getItem("cuarentena_custom_data_v1");
  const savedCustomMeta = localStorage.getItem("cuarentena_custom_meta_v1");
  const savedCat = localStorage.getItem("catalogo_tomate_v1");

  if (savedCat) {
    catalogoProductos = { ...CATALOGO_BASE, ...JSON.parse(savedCat) };
  }

  if (savedCustomData) {
    registrosCuarentena = JSON.parse(savedCustomData);
    dbStatus.textContent = `Actualizado (${registrosCuarentena.length} filas)`;
    dbStatus.classList.add("ready");
    fileInfo.textContent = savedCustomMeta || "Archivo manual cargado";
    btnResetBase.style.display = "inline-flex";
  } else {
    await cargarExcelBaseDesdeServidor();
  }

  scanInput.focus();
});

async function cargarExcelBaseDesdeServidor() {
  try {
    dbStatus.textContent = "Cargando base...";
    dbStatus.classList.remove("ready");
    fileInfo.textContent = `Cargando archivo base (${ARCHIVO_EXCEL_BASE})...`;

    const response = await fetch(`${ARCHIVO_EXCEL_BASE}?v=${Date.now()}`);
    if (!response.ok) {
      throw new Error(`No se pudo cargar ${ARCHIVO_EXCEL_BASE} (HTTP ${response.status})`);
    }

    const arrayBuffer = await response.arrayBuffer();
    procesarWorkbook(arrayBuffer, `${ARCHIVO_EXCEL_BASE} (Base del sistema)`, false);
  } catch (err) {
    console.error(err);
    dbStatus.textContent = "Error al cargar base";
    fileInfo.textContent = `No se encontró "${ARCHIVO_EXCEL_BASE}". Puedes cargar un Excel manualmente abajo.`;
  }
}

// Convierte fechas seriales de Excel (ej. 46057 -> 12/02/2026) o cadenas de fecha
function formatExcelDate(val) {
  if (val === null || val === undefined || val === "") return "-";

  if (val instanceof Date && !isNaN(val)) {
    const d = String(val.getUTCDate()).padStart(2, "0");
    const m = String(val.getUTCMonth() + 1).padStart(2, "0");
    const y = val.getUTCFullYear();
    return `${d}/${m}/${y}`;
  }

  const str = String(val).trim();
  // Si ya está en formato DD/MM/YYYY o DD-MM-YYYY o texto como "18-dic", devolver tal cual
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

      // Buscar cualquier columna que contenga "fecha"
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

  const metaText = `Activo: ${etiquetaOrigen} — ${registrosCuarentena.length} registros`;
  fileInfo.textContent = metaText;
  dbStatus.textContent = `Listo (${registrosCuarentena.length} filas)`;
  dbStatus.classList.add("ready");

  if (esManual) {
    localStorage.setItem("cuarentena_custom_data_v1", JSON.stringify(registrosCuarentena));
    localStorage.setItem("cuarentena_custom_meta_v1", metaText);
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

function parseScannedBarcode(rawCode) {
  const digitsOnly = String(rawCode || "").replace(/\D/g, "");

  if (digitsOnly.length < 19) {
    return {
      valid: false,
      error: `Código incompleto (${digitsOnly.length} dígitos). Se requieren al menos 19 dígitos.`
    };
  }

  const rawCorto = digitsOnly.substring(0, 7);
  const cuatroCeros = digitsOnly.substring(7, 11);
  const rawLote = digitsOnly.substring(11, 19);

  const nroCorto = stripLeadingZeros(rawCorto);
  const loteJuliano = stripLeadingZeros(rawLote);

  return {
    valid: true,
    rawCorto,
    nroCorto,
    cuatroCeros,
    rawLote,
    loteJuliano
  };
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

function evaluarCodigo(rawValue) {
  const code = rawValue.trim();
  if (!code) return;

  if (registrosCuarentena.length === 0) {
    alert("No hay datos cargados. Verifica el archivo base o carga un Excel manualmente.");
    return;
  }

  const parsed = parseScannedBarcode(code);
  if (!parsed.valid) {
    mostrarAlerta("yellow", "⚠️", "CÓDIGO INVÁLIDO", parsed.error, {}, []);
    playFeedbackSound("error");
    return;
  }

  const producto = catalogoProductos[parsed.nroCorto];
  if (!producto) {
    mostrarAlerta(
      "yellow",
      "⚠️",
      "ÍTEM NO ENCONTRADO",
      `El N° corto "${parsed.nroCorto}" (leído: ${parsed.rawCorto}) no está en la tabla de productos.`,
      {
        "N° Corto Leído": parsed.nroCorto,
        "Lote Juliano": parsed.loteJuliano
      },
      []
    );
    agregarHistorial("warn", `Ítem ${parsed.nroCorto} desconocido - Lote ${parsed.loteJuliano}`);
    playFeedbackSound("error");
    return;
  }

  const coincidencias = registrosCuarentena.filter(
    (r) =>
      r.codigoSegmentado === producto.nroItem &&
      r.lote === parsed.loteJuliano
  );

  const infoBase = {
    "Producto": producto.desc,
    "Nro. Item (Segmentado)": `${producto.nroItem} (Corto: ${parsed.nroCorto})`,
    "Lote Juliano": parsed.loteJuliano,
    "Registros en Excel": coincidencias.length
  };

  if (coincidencias.length === 0) {
    mostrarAlerta(
      "yellow",
      "❓",
      "SIN REGISTRO EN HOJA CUARENTENA",
      "No se encontró este Nro. Item + Lote Juliano en la planilla activa.",
      infoBase,
      []
    );
    agregarHistorial("warn", `${producto.nroItem} | Lote ${parsed.loteJuliano} → No figura en hoja`);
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
      "¡ATENCIÓN! Este lote se encuentra en CUARENTENA. No despachar.",
      infoBase,
      coincidencias
    );
    agregarHistorial("ret", `RETENIDO | ${producto.desc} | Lote ${parsed.loteJuliano}`);
    playFeedbackSound("error");
    if (navigator.vibrate) navigator.vibrate([300, 100, 300]);
  } else {
    mostrarAlerta(
      "green",
      "✅",
      "PRODUCTO OK - LIBERADO",
      "Estado verificado en hoja CUARENTENA: LIBERADO.",
      infoBase,
      coincidencias
    );
    agregarHistorial("ok", `OK LIBERADO | ${producto.desc} | Lote ${parsed.loteJuliano}`);
    playFeedbackSound("ok");
    if (navigator.vibrate) navigator.vibrate(120);
  }
}

function mostrarAlerta(color, icon, title, subtitle, detailsObj, rows) {
  alertBox.className = `alert-box alert-${color}`;
  alertBox.style.display = "block";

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
          <strong>Estado:</strong> ${r.estado.toUpperCase()} &nbsp;|&nbsp;
          <strong>Línea:</strong> ${r.linea || "-"} &nbsp;|&nbsp;
          <strong>Fecha:</strong> ${formatExcelDate(r.fecha)}<br>
          <strong>Defecto:</strong> ${r.defecto || "Sin detalle"}<br>
          <strong>Cant. Defecto:</strong> ${r.cantDefecto || "-"} &nbsp;|&nbsp;
          <strong>Obs:</strong> ${r.observaciones || "-"}
        </div>`
      )
      .join("");
  } else {
    matchesContainer.innerHTML = "";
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
    evaluarCodigo(scanInput.value);
    scanInput.value = "";
  }
});

btnCheck.addEventListener("click", () => {
  evaluarCodigo(scanInput.value);
  scanInput.value = "";
  scanInput.focus();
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
          evaluarCodigo(decodedText);
          html5QrCode.pause(true);
          setTimeout(() => {
            if (cameraActive) html5QrCode.resume();
          }, 1500);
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
    await html5QrCode.stop();
    html5QrCode.clear();
  }
  cameraActive = false;
  readerDiv.style.display = "none";
  btnToggleCamera.textContent = "📷 Abrir Cámara para Escanear";
  btnToggleCamera.classList.remove("stop");
}