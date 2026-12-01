/* global pdfjsLib, XLSX, ExcelJS */

pdfjsLib.GlobalWorkerOptions.workerSrc =
  "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";

const DATE_RE = /^\d{4}\/\d{2}\/\d{2}$/;
const NUM_RE = /^-?[\d,]+\.\d{2}$/;
const FOOTER_RE = /^P[áa]gina\s+\d+\s*de\s*\d+$/i;
const DEFAULT_BOUNDS = [70.0, 238.0, 327.0, 396.0, 465.0, 525.0];
const MAX_PREVIEW_ROWS = 500;

// ============================================================
// CONFIGURACIÓN DE MÓDULOS
// ============================================================

const MODES = {
  bancolombia: {
    id: "bancolombia",
    kind: "pdf",
    label: "Bancolombia",
    title: "PDF Bancolombia → Excel (1 sola hoja)",
    desc: "Extrae todas las páginas del extracto/movimientos de Bancolombia en una sola hoja con totales, filtros y ceros a la izquierda.",
    accept: ".pdf,application/pdf",
    dropTitle: "Arrastra aquí tus PDF de Bancolombia",
    dropSubtitle: "o haz clic para seleccionar uno o varios archivos PDF desde tu computador",
    btnText: "Seleccionar PDF",
    mergedFilename: "Bancolombia_Consolidado.xlsx",
    columns: [
      { key: "fecha", label: "FECHA", type: "date", width: 14 },
      { key: "descripcion", label: "DESCRIPCIÓN", type: "text", width: 36 },
      { key: "sucursal", label: "SUCURSAL/CANAL", type: "text", width: 20 },
      { key: "ref1", label: "REFERENCIA 1", type: "id", width: 28 },
      { key: "ref2", label: "REFERENCIA 2", type: "id", width: 22 },
      { key: "documento", label: "DOCUMENTO", type: "id", width: 15 },
      { key: "valor", label: "VALOR", type: "currency", width: 18 },
    ],
  },
  pdfgeneral: {
    id: "pdfgeneral",
    kind: "pdf",
    label: "PDF GENERAL",
    title: "PDF GENERAL → Excel (1 sola hoja)",
    desc: "Convierte cualquier PDF (tablas, reportes, facturas, extractos o listados) en un Excel de una sola hoja, detectando columnas automáticamente por posición.",
    accept: ".pdf,application/pdf",
    dropTitle: "Arrastra aquí cualquier archivo PDF",
    dropSubtitle: "o haz clic para seleccionar uno o varios PDFs desde tu computador",
    btnText: "Seleccionar PDF",
    mergedFilename: "PDF_General_Consolidado.xlsx",
    columns: [],
  },
  ganagana: {
    id: "ganagana",
    kind: "excel",
    label: "GanaGana",
    title: "Excel GanaGana → Columnas depuradas (1 sola hoja)",
    desc: "Deja únicamente las 7 columnas requeridas de GanaGana, limpias, formateadas y con fila de TOTAL.",
    accept: ".xlsx,.xls,.csv",
    dropTitle: "Arrastra aquí tus archivos Excel de GanaGana",
    dropSubtitle: "Formatos admitidos: .xlsx, .xls, .csv (uno o varios archivos)",
    btnText: "Seleccionar Excel GanaGana",
    mergedFilename: "GanaGana_Consolidado.xlsx",
    columns: [
      { key: "fecha", label: "FECHA", aliases: ["fecha", "fecha recaudo", "fecha pago"], type: "date", width: 14 },
      { key: "oficina", label: "Nombre Oficina", aliases: ["nombre oficina", "oficina", "nom oficina"], type: "text", width: 24 },
      { key: "colilla", label: "Colilla", aliases: ["colilla", "no colilla", "numero colilla"], type: "id", width: 15 },
      { key: "cliente", label: "Nombre Cliente", aliases: ["nombre cliente", "cliente", "nombre"], type: "text", width: 30 },
      { key: "factura", label: "Número Factura", aliases: ["numero factura", "no factura", "nro factura", "factura"], type: "id", width: 18 },
      { key: "valor", label: "Valor Recaudado", aliases: ["valor recaudado", "valor recaudo", "valor"], type: "currency", width: 18 },
      { key: "referencia", label: "Referencia de Pago", aliases: ["referencia de pago", "referencia pago", "referencia"], type: "id", width: 20 },
    ],
  },
  suchance: {
    id: "suchance",
    kind: "excel",
    label: "SuChance",
    title: "Excel SuChance → Columnas depuradas (1 sola hoja)",
    desc: "Deja únicamente las 6 columnas requeridas de SuChance, limpias, formateadas y con fila de TOTAL.",
    accept: ".xlsx,.xls,.csv",
    dropTitle: "Arrastra aquí tus archivos Excel de SuChance",
    dropSubtitle: "Formatos admitidos: .xlsx, .xls, .csv (uno o varios archivos)",
    btnText: "Seleccionar Excel SuChance",
    mergedFilename: "SuChance_Consolidado.xlsx",
    columns: [
      { key: "fecha", label: "Fecha Pago", aliases: ["fecha", "fecha pago", "fecha de pago"], type: "date", width: 15 },
      { key: "idOficina", label: "id oficina", aliases: ["ide oficina", "id oficina", "id_oficina", "cod oficina", "codigo oficina"], type: "id", width: 14 },
      { key: "nomOficina", label: "nom oficina", aliases: ["nom oficina", "nom_oficina", "nombre oficina", "oficina"], type: "text", width: 26 },
      { key: "cliente", label: "Nombre Cliente", aliases: ["nombre cliente", "nombre_cliente", "cliente", "nombre"], type: "text", width: 30 },
      { key: "valor", label: "Valor Recaudo", aliases: ["valor recaudo", "valor_recaudo", "valor recaudado", "valor"], type: "currency", width: 18 },
      { key: "cc", label: "cc", aliases: ["referencia de pago", "referencia pago", "cc", "c c"], type: "id", width: 18 },
    ],
  },
  pagatodo: {
    id: "pagatodo",
    kind: "excel",
    label: "Paga Todo",
    title: "Excel Paga Todo (SIVEM) → Columnas depuradas (1 sola hoja)",
    desc: "Toma únicamente el bloque SIVEM (omite Contabilidad y resúmenes) y deja las 10 columnas requeridas con fila de TOTAL.",
    accept: ".xlsx,.xls,.csv",
    dropTitle: "Arrastra aquí tus archivos Excel de Paga Todo",
    dropSubtitle: "Formatos admitidos: .xlsx, .xls, .csv (uno o varios archivos)",
    btnText: "Seleccionar Excel Paga Todo",
    mergedFilename: "PagaTodo_Consolidado.xlsx",
    stopOnSectionEnd: true,
    columns: [
      { key: "fecha", label: "Fecha", aliases: ["fecha", "fecha transaccion", "fecha pago"], type: "date", width: 15 },
      { key: "tipoUsuario", label: "Tipo de Usuario", aliases: ["tipo de usuario", "tipo usuario", "tipo_usuario"], type: "text", width: 20 },
      { key: "usuario", label: "Usuario", aliases: ["usuario", "user"], type: "id", width: 16 },
      { key: "terminal", label: "Terminal (Volumen)", aliases: ["terminal volumen mac o imei", "terminal volumen", "terminal (volumen", "terminal (volumen)", "terminal"], type: "id", width: 20 },
      { key: "cedula", label: "cedula", aliases: ["referencia 1", "cedula", "cc", "documento"], type: "id", width: 16 },
      { key: "nombre", label: "NOMBRE", aliases: ["referencia 2", "nombre", "nombre cliente", "cliente"], type: "text", width: 30 },
      { key: "telefono", label: "TELEFONO", aliases: ["referencia 3", "telefono", "celular", "tel"], type: "id", width: 16 },
      { key: "idTransaccion", label: "Id Transaccion", aliases: ["id transaccion", "id_transaccion", "id trans"], type: "id", width: 18 },
      { key: "valor", label: "Valor", aliases: ["valor", "valor recaudo", "valor recaudado", "monto"], type: "currency", width: 18 },
      { key: "numTransaccion", label: "Numero Transaccion", aliases: ["numero transaccion", "nro transaccion", "no transaccion", "num transaccion"], type: "id", width: 24 },
    ],
  },
};

const state = {
  mode: "bancolombia",
  files: [], // { name, baseName, mode, metadata, rows, totalPages, warnings }
  activeIndex: 0,
};

// DOM elements
const modeTabs = document.querySelectorAll(".mode-tab");
const modeTitle = document.getElementById("modeTitle");
const modeDesc = document.getElementById("modeDesc");
const modeColsWrap = document.getElementById("modeColsWrap");
const dropZone = document.getElementById("dropZone");
const dropTitle = document.getElementById("dropTitle");
const dropSubtitle = document.getElementById("dropSubtitle");
const fileInput = document.getElementById("fileInput");
const selectBtn = document.getElementById("selectBtn");
const statusBar = document.getElementById("statusBar");
const statusText = document.getElementById("statusText");
const warnBox = document.getElementById("warnBox");
const errorBox = document.getElementById("errorBox");
const resultsSection = document.getElementById("resultsSection");
const multiFileBar = document.getElementById("multiFileBar");
const multiCountText = document.getElementById("multiCountText");
const downloadMergedBtn = document.getElementById("downloadMergedBtn");
const clearBtn = document.getElementById("clearBtn");
const fileTabs = document.getElementById("fileTabs");
const activeFileName = document.getElementById("activeFileName");
const activeMetaLine = document.getElementById("activeMetaLine");
const downloadBtn = document.getElementById("downloadBtn");
const resetBtn = document.getElementById("resetBtn");
const kpiGrid = document.getElementById("kpiGrid");
const searchInput = document.getElementById("searchInput");
const filteredBadge = document.getElementById("filteredBadge");
const previewHead = document.getElementById("previewHead");
const previewBody = document.getElementById("previewBody");
const previewFooter = document.getElementById("previewFooter");

// ============================================================
// UTILIDADES
// ============================================================

function formatCurrency(val) {
  return (
    "$" +
    Number(val || 0).toLocaleString("en-US", {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2,
    })
  );
}

function sanitizeSheetName(name) {
  const cleaned = String(name || "").replace(/[\\/*?:[\]]/g, "").trim();
  return cleaned.slice(0, 31) || "Datos";
}

function normalizeHeader(str) {
  return String(str || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .replace(/[(),_.\-:/]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function escapeHtml(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function showStatus(msg) {
  statusText.textContent = msg;
  statusBar.classList.remove("hidden");
}

function hideStatus() {
  statusBar.classList.add("hidden");
}

function showWarning(msg) {
  warnBox.textContent = msg;
  warnBox.classList.remove("hidden");
}

function hideWarning() {
  warnBox.classList.add("hidden");
}

function showError(msg) {
  errorBox.textContent = msg;
  errorBox.classList.remove("hidden");
}

function hideError() {
  errorBox.classList.add("hidden");
}

function parseNumericValue(raw) {
  if (typeof raw === "number" && !Number.isNaN(raw)) return raw;
  if (raw === null || raw === undefined) return 0;
  let s = String(raw).trim();
  if (!s) return 0;
  s = s.replace(/[$\s]/g, "");
  // Detectar formato europeo/colombiano (1.234,56) vs US (1,234.56)
  if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)) {
    s = s.replace(/\./g, "").replace(",", ".");
  } else if (/^-?\d+,\d{1,2}$/.test(s)) {
    s = s.replace(",", ".");
  } else {
    s = s.replace(/,/g, "");
  }
  const n = parseFloat(s);
  return Number.isNaN(n) ? 0 : n;
}

function parseExcelDate(raw) {
  if (raw === null || raw === undefined || raw === "") return { date: null, display: "" };
  if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
    const yyyy = raw.getUTCFullYear();
    const mm = String(raw.getUTCMonth() + 1).padStart(2, "0");
    const dd = String(raw.getUTCDate()).padStart(2, "0");
    return { date: new Date(Date.UTC(yyyy, raw.getUTCMonth(), raw.getUTCDate())), display: `${yyyy}/${mm}/${dd}` };
  }
  if (typeof raw === "number" && raw > 20000 && raw < 80000) {
    // Número serial de fecha en Excel (Math.floor elimina la hora de pago)
    const parsed = XLSX.SSF.parse_date_code(Math.floor(raw));
    if (parsed && parsed.y) {
      const mm = String(parsed.m).padStart(2, "0");
      const dd = String(parsed.d).padStart(2, "0");
      return { date: new Date(Date.UTC(parsed.y, parsed.m - 1, parsed.d)), display: `${parsed.y}/${mm}/${dd}` };
    }
  }
  const s = String(raw).trim();
  // YYYY-MM-DD o YYYY/MM/DD (con o sin hora)
  let m = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (m) {
    const yyyy = Number(m[1]), mm = Number(m[2]), dd = Number(m[3]);
    return {
      date: new Date(Date.UTC(yyyy, mm - 1, dd)),
      display: `${yyyy}/${String(mm).padStart(2, "0")}/${String(dd).padStart(2, "0")}`,
    };
  }
  // DD/MM/YYYY o DD-MM-YYYY
  m = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/);
  if (m) {
    const dd = Number(m[1]), mm = Number(m[2]), yyyy = Number(m[3]);
    return {
      date: new Date(Date.UTC(yyyy, mm - 1, dd)),
      display: `${yyyy}/${String(mm).padStart(2, "0")}/${String(dd).padStart(2, "0")}`,
    };
  }
  return { date: null, display: s };
}

function cleanIdValue(raw) {
  if (raw === null || raw === undefined) return "";
  if (typeof raw === "number") {
    return Number.isInteger(raw) ? String(raw) : String(raw);
  }
  return String(raw).trim();
}

// ============================================================
// 1. PARSER PDF BANCOLOMBIA (PDF.js)
// ============================================================

async function extractPageTokens(page) {
  const viewport = page.getViewport({ scale: 1.0 });
  const textContent = await page.getTextContent();
  const tokens = [];

  for (const item of textContent.items) {
    const raw = item.str;
    if (!raw || !raw.trim()) continue;
    tokens.push({
      text: raw.trim(),
      x0: item.transform[4],
      top: viewport.height - item.transform[5],
      width: item.width || 0,
    });
  }
  return { tokens, pageHeight: viewport.height };
}

function groupTokensIntoLines(tokens, yTol = 3.5) {
  const sorted = [...tokens].sort((a, b) => a.top - b.top || a.x0 - b.x0);
  const lines = [];
  for (const t of sorted) {
    const last = lines[lines.length - 1];
    if (!last || Math.abs(t.top - last.y) > yTol) {
      lines.push({ y: t.top, tokens: [t] });
    } else {
      last.tokens.push(t);
    }
  }
  for (const line of lines) {
    line.tokens.sort((a, b) => a.x0 - b.x0);
  }
  return lines;
}

function detectPdfLayout(page1Lines) {
  let headerY = null;
  const headerXs = {};

  for (const line of page1Lines) {
    const joined = line.tokens.map((t) => t.text.toUpperCase()).join(" ");
    if (joined.includes("FECHA") && joined.includes("VALOR")) {
      headerY = line.y;
      for (const tok of line.tokens) {
        const up = tok.text.toUpperCase();
        if (up.includes("FECHA") && headerXs.FECHA === undefined) headerXs.FECHA = tok.x0;
        else if (up.includes("DESCRIPCI") && headerXs.DESC === undefined) headerXs.DESC = tok.x0;
        else if (up.includes("SUCURSAL") && headerXs.SUC === undefined) headerXs.SUC = tok.x0;
        else if (up.includes("REFERENCIA")) {
          if (headerXs.REF1 === undefined) headerXs.REF1 = tok.x0;
          else if (headerXs.REF2 === undefined) headerXs.REF2 = tok.x0;
        } else if (up.includes("DOCUMENTO") && headerXs.DOC === undefined) headerXs.DOC = tok.x0;
        else if (up.includes("VALOR") && headerXs.VALOR === undefined) headerXs.VALOR = tok.x0;
      }
      break;
    }
  }

  if (headerY === null) return { minY: 210.0, bounds: DEFAULT_BOUNDS };

  const keys = ["DESC", "SUC", "REF1", "REF2", "DOC", "VALOR"];
  const bounds = keys.every((k) => headerXs[k] !== undefined)
    ? keys.map((k) => headerXs[k] - 2.0)
    : DEFAULT_BOUNDS;
  return { minY: headerY + 6.0, bounds };
}

function extractPdfMetadata(page1Lines) {
  const metadata = {};
  for (const line of page1Lines) {
    const text = line.tokens.map((t) => t.text).join(" ");
    let m;
    m = text.match(/Empresa:\s*(.+?)\s+N[úu]mero de Cuenta:\s*(\S+)\s+Fecha y Hora Actual:\s*(.+)/i);
    if (m) {
      metadata.Empresa = m[1].trim();
      metadata["Número de Cuenta"] = m[2].trim();
      metadata["Fecha y Hora Actual"] = m[3].trim();
    }
    m = text.match(/NIT:\s*(\S+)\s+Tipo de cuenta:\s*(\S+)\s+Fecha y Hora Consulta:\s*(.+)/i);
    if (m) {
      metadata.NIT = m[1].trim();
      metadata["Tipo de cuenta"] = m[2].trim();
      metadata["Fecha y Hora Consulta"] = m[3].trim();
    }
    m = text.match(/Saldo Efectivo Actual:\s*(\S+)\s+Saldo en Canje Actual:\s*(\S+)\s+Saldo Total Actual:\s*(\S+)/i);
    if (m) {
      metadata["Saldo Efectivo Actual"] = m[1].trim();
      metadata["Saldo en Canje Actual"] = m[2].trim();
      metadata["Saldo Total Actual"] = m[3].trim();
    }
  }
  return metadata;
}

function colIndex(x0, bounds) {
  for (let i = 0; i < bounds.length; i++) {
    if (x0 < bounds[i]) return i;
  }
  return bounds.length;
}

function isFooterLine(line, pageHeight) {
  if (line.y <= pageHeight - 45) return false;
  const joined = line.tokens.map((t) => t.text).join(" ").trim();
  return FOOTER_RE.test(joined) || /^p[áa]gina\s+/i.test(joined);
}

function isHeaderRepeatLine(line) {
  const joined = line.tokens.map((t) => t.text.toUpperCase()).join(" ");
  return joined.includes("FECHA") && joined.includes("VALOR") && joined.includes("DESCRIPCI");
}

async function parseBancolombiaPdf(file) {
  const buffer = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: buffer }).promise;
  const totalPages = pdf.numPages;
  if (totalPages === 0) throw new Error("El PDF no contiene páginas.");

  const rawRecords = [];
  let metadata = {};
  let minYPage1 = 210.0;
  let bounds = DEFAULT_BOUNDS;

  for (let pageNum = 1; pageNum <= totalPages; pageNum++) {
    showStatus(`Leyendo "${file.name}" — página ${pageNum} de ${totalPages}...`);
    const page = await pdf.getPage(pageNum);
    const { tokens, pageHeight } = await extractPageTokens(page);
    const allLines = groupTokensIntoLines(tokens, 3.5);

    if (pageNum === 1) {
      metadata = extractPdfMetadata(allLines);
      const layout = detectPdfLayout(allLines);
      minYPage1 = layout.minY;
      bounds = layout.bounds;
    }

    for (const line of allLines) {
      if (pageNum === 1 && line.y < minYPage1) continue;
      if (isFooterLine(line, pageHeight) || isHeaderRepeatLine(line)) continue;

      const cols = [[], [], [], [], [], [], []];
      for (const tok of line.tokens) {
        cols[colIndex(tok.x0, bounds)].push(tok.text);
      }
      const colTexts = cols.map((c) => c.join(" ").replace(/\s+/g, " ").trim());
      if (!colTexts.some(Boolean)) continue;

      if (colTexts[0] && DATE_RE.test(colTexts[0])) {
        rawRecords.push({
          fecha: colTexts[0],
          descripcion: colTexts[1],
          sucursal: colTexts[2],
          ref1: colTexts[3],
          ref2: colTexts[4],
          documento: colTexts[5],
          valorStr: colTexts[6],
        });
      } else if (rawRecords.length > 0) {
        const prev = rawRecords[rawRecords.length - 1];
        const keys = ["fecha", "descripcion", "sucursal", "ref1", "ref2", "documento", "valorStr"];
        keys.forEach((k, ci) => {
          if (colTexts[ci]) prev[k] = prev[k] ? `${prev[k]} ${colTexts[ci]}`.trim() : colTexts[ci];
        });
      }
    }
  }

  if (rawRecords.length === 0) {
    throw new Error(`No se encontraron movimientos con formato Bancolombia en "${file.name}".`);
  }

  const rows = rawRecords.map((r, i) => {
    if (!DATE_RE.test(r.fecha)) throw new Error(`Fila ${i + 1}: fecha inválida "${r.fecha}"`);
    if (!NUM_RE.test(r.valorStr)) throw new Error(`Fila ${i + 1}: valor inválido "${r.valorStr}"`);
    const [yyyy, mm, dd] = r.fecha.split("/").map(Number);
    return {
      fecha: { date: new Date(Date.UTC(yyyy, mm - 1, dd)), display: r.fecha },
      descripcion: r.descripcion,
      sucursal: r.sucursal,
      ref1: r.ref1,
      ref2: r.ref2,
      documento: r.documento,
      valor: parseFloat(r.valorStr.replace(/,/g, "")),
    };
  });

  return {
    name: file.name,
    baseName: file.name.replace(/\.pdf$/i, ""),
    mode: "bancolombia",
    metadata,
    rows,
    totalPages,
    warnings: [],
  };
}

// ============================================================
// 1B. PARSER PDF GENERAL (cualquier PDF -> columnas automáticas)
// ============================================================

function buildLineSegments(lineTokens) {
  const segments = [];
  for (const tok of lineTokens) {
    const w = tok.width > 0 ? tok.width : tok.text.length * 4.5;
    const x1 = tok.x0 + w;
    const prev = segments[segments.length - 1];
    if (!prev) {
      segments.push({ x0: tok.x0, x1, text: tok.text });
    } else {
      const avgCharW = Math.max(3.5, Math.min(8, w / Math.max(1, tok.text.length)));
      const gap = tok.x0 - prev.x1;
      if (gap <= Math.max(9, avgCharW * 2.3)) {
        prev.text = `${prev.text} ${tok.text}`.replace(/\s+/g, " ").trim();
        prev.x1 = Math.max(prev.x1, x1);
      } else {
        segments.push({ x0: tok.x0, x1, text: tok.text });
      }
    }
  }
  return segments;
}

/**
 * Detecta divisores verticales de columnas mediante proyección horizontal de espacios
 * en blanco (gutters) a través de todas las líneas tabulares del PDF.
 * Funciona igual de bien para columnas alineadas a la izquierda, centradas o a la derecha.
 */
function detectColumnCutsByGutters(allLines) {
  const multiTokenLines = allLines.filter((l) => l.tokens.length >= 2);
  if (multiTokenLines.length < 3) return [];

  let maxX = 0;
  for (const line of multiTokenLines) {
    for (const tok of line.tokens) {
      const w = tok.width > 0 ? tok.width : tok.text.length * 4.5;
      if (tok.x0 + w > maxX) maxX = tok.x0 + w;
    }
  }
  const widthPx = Math.ceil(maxX) + 2;
  if (widthPx <= 20) return [];

  // Contar cuántas líneas ocupan cada coordenada X (en píxeles enteros).
  // Unimos con un pequeño relleno de 2.2pt las palabras contiguas dentro de una misma frase
  // para que los espacios normales entre palabras (~4-5pt) no generen cortes falsos.
  const coverage = new Uint32Array(widthPx);
  for (const line of multiTokenLines) {
    const lineMask = [];
    for (const tok of line.tokens) {
      const w = tok.width > 0 ? tok.width : tok.text.length * 4.5;
      const start = Math.max(0, Math.floor(tok.x0 - 2.3));
      const end = Math.min(widthPx - 1, Math.ceil(tok.x0 + w + 2.3));
      const prev = lineMask[lineMask.length - 1];
      if (prev && start <= prev[1]) {
        prev[1] = Math.max(prev[1], end);
      } else {
        lineMask.push([start, end]);
      }
    }
    for (const [s, e] of lineMask) {
      for (let x = s; x <= e; x++) coverage[x]++;
    }
  }

  // Encontrar el rango útil [minActiveX, maxActiveX] donde realmente hay tabla
  const activeThreshold = Math.max(2, Math.floor(multiTokenLines.length * 0.12));
  let minActiveX = -1;
  let maxActiveX = -1;
  for (let x = 0; x < widthPx; x++) {
    if (coverage[x] >= activeThreshold) {
      if (minActiveX === -1) minActiveX = x;
      maxActiveX = x;
    }
  }
  if (minActiveX === -1 || maxActiveX <= minActiveX) return [];

  // Un "gutter" (separador de columna) es una franja vertical dentro de [minActiveX, maxActiveX]
  // casi vacía (<= 2% de las líneas) con al menos 1px libre después del relleno de palabras.
  const gutterMaxCov = Math.max(1, Math.floor(multiTokenLines.length * 0.02));
  const cuts = [];
  let inGutter = false;
  let gStart = 0;

  for (let x = minActiveX; x <= maxActiveX; x++) {
    if (coverage[x] <= gutterMaxCov) {
      if (!inGutter) {
        inGutter = true;
        gStart = x;
      }
    } else if (inGutter) {
      const gEnd = x - 1;
      const gWidth = gEnd - gStart + 1;
      if (gWidth >= 1) {
        cuts.push((gStart + gEnd) / 2);
      }
      inGutter = false;
    }
  }

  return cuts;
}

function assignColByCuts(xCenter, cuts) {
  for (let i = 0; i < cuts.length; i++) {
    if (xCenter < cuts[i]) return i;
  }
  return cuts.length;
}

function clusterColumnAnchors(allLineSegments, tol = 15) {
  const xs = [];
  for (const item of allLineSegments) {
    for (const seg of item.segments) xs.push(seg.x0);
  }
  if (xs.length === 0) return [0];
  xs.sort((a, b) => a - b);

  const clusters = [];
  for (const x of xs) {
    const last = clusters[clusters.length - 1];
    if (!last || x - last.center > tol) {
      clusters.push({ sum: x, count: 1, center: x });
    } else {
      last.sum += x;
      last.count += 1;
      last.center = last.sum / last.count;
    }
  }
  return clusters.map((c) => c.center);
}

function nearestAnchorIdx(x0, anchors) {
  let best = 0;
  let bestDist = Math.abs(x0 - anchors[0]);
  for (let i = 1; i < anchors.length; i++) {
    const d = Math.abs(x0 - anchors[i]);
    if (d < bestDist) {
      bestDist = d;
      best = i;
    }
  }
  return best;
}

function looksLikeAmount(str) {
  const s = String(str || "").trim();
  if (!s) return false;
  if (/^0\d+/.test(s)) return false;
  return /^-?\$?\s*\d{1,3}(,\d{3})+(\.\d{1,2})?$/.test(s) || /^-?\$?\s*\d+\.\d{2}$/.test(s);
}

async function parseGeneralPdf(file) {
  const buffer = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: buffer }).promise;
  const totalPages = pdf.numPages;
  if (totalPages === 0) throw new Error("El PDF no contiene páginas.");

  const allLines = [];
  for (let pageNum = 1; pageNum <= totalPages; pageNum++) {
    showStatus(`Leyendo "${file.name}" — página ${pageNum} de ${totalPages}...`);
    const page = await pdf.getPage(pageNum);
    const { tokens } = await extractPageTokens(page);
    const lines = groupTokensIntoLines(tokens, 3.5);
    for (const line of lines) {
      if (line.tokens.length > 0) {
        allLines.push({ page: pageNum, tokens: line.tokens });
      }
    }
  }

  if (allLines.length === 0) {
    throw new Error(
      `No se encontró texto seleccionable en "${file.name}" (puede ser un PDF escaneado como imagen).`
    );
  }

  // Estrategia 1: divisores verticales por proyección de espacios en blanco (gutters)
  const gutterCuts = detectColumnCutsByGutters(allLines);
  let rawGrid;
  let colCount;

  if (gutterCuts.length >= 1) {
    colCount = gutterCuts.length + 1;
    rawGrid = allLines.map((item) => {
      const cells = new Array(colCount).fill("");
      for (const tok of item.tokens) {
        const w = tok.width > 0 ? tok.width : tok.text.length * 4.5;
        const ci = assignColByCuts(tok.x0 + w / 2, gutterCuts);
        cells[ci] = cells[ci] ? `${cells[ci]} ${tok.text}` : tok.text;
      }
      return { page: item.page, cells };
    });
  } else {
    // Estrategia 2 (respaldo): agrupación por espacios horizontales
    const allLineSegments = allLines.map((item) => ({
      page: item.page,
      segments: buildLineSegments(item.tokens),
    }));
    const anchors = clusterColumnAnchors(allLineSegments, 15);
    colCount = anchors.length;
    rawGrid = allLineSegments.map((item) => {
      const cells = new Array(colCount).fill("");
      for (const seg of item.segments) {
        const ci = nearestAnchorIdx(seg.x0, anchors);
        cells[ci] = cells[ci] ? `${cells[ci]} ${seg.text}` : seg.text;
      }
      return { page: item.page, cells };
    });
  }

  // Eliminar columnas que hayan quedado completamente vacías
  const nonEmptyCols = [];
  for (let ci = 0; ci < colCount; ci++) {
    if (rawGrid.some((r) => r.cells[ci] !== "")) nonEmptyCols.push(ci);
  }

  const columns = [
    { key: "pagina", label: "Página", type: "id", width: 10 },
    ...nonEmptyCols.map((_, idx) => ({
      key: `c${idx}`,
      label: `Columna ${idx + 1}`,
      type: "auto",
      width: 22,
    })),
  ];

  const rows = rawGrid.map((r) => {
    const rec = { pagina: String(r.page) };
    nonEmptyCols.forEach((origIdx, idx) => {
      rec[`c${idx}`] = r.cells[origIdx];
    });
    return rec;
  });

  return {
    name: file.name,
    baseName: file.name.replace(/\.pdf$/i, ""),
    mode: "pdfgeneral",
    metadata: {
      Fuente: "PDF GENERAL",
      InfoEncabezado: `${totalPages} página(s) · ${nonEmptyCols.length} columna(s) detectadas`,
    },
    columns,
    rows,
    totalPages,
    warnings: [],
  };
}

// ============================================================
// 2. PARSER EXCEL (GanaGana, SuChance, Paga Todo) con SheetJS
// ============================================================

function matchColumnIndex(headerRow, colDef, usedIndices) {
  // Prioridad: primero los aliases definidos en orden, luego el label de salida
  const targets = [...(colDef.aliases || []), colDef.label].map(normalizeHeader);

  // 1. Coincidencia exacta normalizada (respetando el orden de prioridad de targets)
  for (const t of targets) {
    if (!t) continue;
    for (let i = 0; i < headerRow.length; i++) {
      if (usedIndices.has(i)) continue;
      const h = normalizeHeader(headerRow[i]);
      if (h && h === t) return i;
    }
  }

  // 2. Coincidencia parcial (respetando prioridad de targets)
  for (const t of targets) {
    if (t.length < 4) continue;
    for (let i = 0; i < headerRow.length; i++) {
      if (usedIndices.has(i)) continue;
      const h = normalizeHeader(headerRow[i]);
      if (h && (h.includes(t) || t.includes(h))) {
        return i;
      }
    }
  }
  return -1;
}

function findHeaderRow(matrix, columns) {
  let bestRowIdx = -1;
  let bestScore = 0;
  let bestMapping = null;

  const limit = Math.min(matrix.length, 100);
  for (let r = 0; r < limit; r++) {
    const row = matrix[r] || [];
    const used = new Set();
    const mapping = {};
    let score = 0;

    for (const col of columns) {
      const idx = matchColumnIndex(row, col, used);
      if (idx !== -1) {
        mapping[col.key] = idx;
        used.add(idx);
        score++;
      } else {
        mapping[col.key] = -1;
      }
    }

    if (score > bestScore) {
      bestScore = score;
      bestRowIdx = r;
      bestMapping = mapping;
    }
  }

  return { headerRowIdx: bestRowIdx, score: bestScore, mapping: bestMapping };
}

async function parseRecaudoExcel(file, modeId) {
  const modeCfg = MODES[modeId];
  showStatus(`Leyendo "${file.name}" (${modeCfg.label})...`);

  const buffer = await file.arrayBuffer();
  const wb = XLSX.read(buffer, { type: "array", cellDates: false });
  if (!wb.SheetNames || wb.SheetNames.length === 0) {
    throw new Error(`El archivo "${file.name}" no contiene hojas.`);
  }

  // Buscar la hoja que mejor coincida con las columnas esperadas
  let chosenSheet = null;
  let chosenMatrix = null;
  let chosenMatch = { headerRowIdx: -1, score: 0, mapping: null };

  for (const sName of wb.SheetNames) {
    const ws = wb.Sheets[sName];
    const matrix = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "", raw: true });
    const match = findHeaderRow(matrix, modeCfg.columns);
    if (match.score > chosenMatch.score) {
      chosenMatch = match;
      chosenSheet = sName;
      chosenMatrix = matrix;
    }
  }

  const minRequired = Math.min(3, modeCfg.columns.length);
  if (chosenMatch.score < minRequired) {
    throw new Error(
      `No se reconocieron las columnas de ${modeCfg.label} en "${file.name}". Verifica que seleccionaste el módulo correcto.`
    );
  }

  const missingCols = modeCfg.columns
    .filter((c) => chosenMatch.mapping[c.key] === -1)
    .map((c) => c.label);

  const warnings = [];
  if (missingCols.length > 0) {
    warnings.push(
      `En "${file.name}" no se encontraron estas columnas (se dejaron vacías): ${missingCols.join(", ")}.`
    );
  }

  // Extraer metadata si existe antes de la fila de encabezado (ej. Fila 1 de GanaGana)
  const preHeaderLines = [];
  for (let r = 0; r < chosenMatch.headerRowIdx; r++) {
    const vals = (chosenMatrix[r] || []).map((v) => String(v ?? "").trim()).filter(Boolean);
    if (vals.length > 0) preHeaderLines.push(vals.join(" · "));
  }

  const rows = [];
  for (let r = chosenMatch.headerRowIdx + 1; r < chosenMatrix.length; r++) {
    const rawRow = chosenMatrix[r] || [];
    // Saltar filas completamente vacías
    const nonEmpty = rawRow.filter((v) => v !== null && v !== undefined && String(v).trim() !== "");
    if (nonEmpty.length === 0) continue;

    // Saltar o detener en filas de totales / inicio de otra sección (ej. CONTABILIDAD en Paga Todo)
    const firstNonEmpty = String(nonEmpty[0]).trim().toUpperCase();
    if (/^(TOTAL|SUBTOTAL|GRAN TOTAL)\b/.test(firstNonEmpty)) {
      if (modeCfg.stopOnSectionEnd && rows.length > 0) break;
      continue;
    }
    if (
      modeCfg.stopOnSectionEnd &&
      /^(CONTABILIDAD|DCOANO|SIVEM)\b/.test(firstNonEmpty)
    ) {
      break;
    }

    const record = {};
    let hasMeaningfulData = false;

    for (const col of modeCfg.columns) {
      const idx = chosenMatch.mapping[col.key];
      const rawVal = idx !== -1 ? rawRow[idx] : "";

      if (col.type === "date") {
        const d = parseExcelDate(rawVal);
        record[col.key] = d;
        if (d.display) hasMeaningfulData = true;
      } else if (col.type === "currency") {
        const n = parseNumericValue(rawVal);
        record[col.key] = n;
        if (rawVal !== "" && rawVal !== null && rawVal !== undefined) hasMeaningfulData = true;
      } else if (col.type === "id") {
        const s = cleanIdValue(rawVal);
        record[col.key] = s;
        if (s) hasMeaningfulData = true;
      } else {
        const s = String(rawVal ?? "").trim();
        record[col.key] = s;
        if (s) hasMeaningfulData = true;
      }
    }

    if (hasMeaningfulData) {
      rows.push(record);
    }
  }

  if (rows.length === 0) {
    throw new Error(`No se encontraron filas de datos en "${file.name}".`);
  }

  return {
    name: file.name,
    baseName: file.name.replace(/\.(xlsx|xls|csv)$/i, ""),
    mode: modeId,
    metadata: {
      Fuente: modeCfg.label,
      HojaOrigen: chosenSheet,
      InfoEncabezado: preHeaderLines.join(" | "),
    },
    rows,
    totalPages: wb.SheetNames.length,
    warnings,
  };
}

// ============================================================
// 3. GENERACIÓN DE EXCEL (.xlsx en 1 sola hoja con ExcelJS)
// ============================================================

async function generateAndDownloadExcel({ modeId, metadata, rows, columnsOverride, sheetTitle, filename }) {
  const modeCfg = MODES[modeId];
  const cols = columnsOverride || modeCfg.columns;
  const colCount = cols.length;
  const isBancolombia = modeId === "bancolombia";
  const isGeneral = modeId === "pdfgeneral";
  const headerRowNum = isBancolombia ? 6 : 3;

  const wb = new ExcelJS.Workbook();
  wb.creator = "Convertidor Bancolombia & Recaudos a Excel";
  wb.created = new Date();

  const ws = wb.addWorksheet(sanitizeSheetName(sheetTitle), {
    views: [{ state: "frozen", ySplit: headerRowNum }],
    pageSetup: {
      orientation: "landscape",
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
    },
  });

  const navyFill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1F3864" } };
  const subFill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFD9E1F2" } };
  const zebraFill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF7F9FC" } };
  const totalFill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFE9EDF4" } };

  const thinBorder = {
    top: { style: "thin", color: { argb: "FFD0D7DE" } },
    left: { style: "thin", color: { argb: "FFD0D7DE" } },
    bottom: { style: "thin", color: { argb: "FFD0D7DE" } },
    right: { style: "thin", color: { argb: "FFD0D7DE" } },
  };
  const totalBorder = {
    top: { style: "medium", color: { argb: "FF1F3864" } },
    bottom: { style: "medium", color: { argb: "FF1F3864" } },
    left: { style: "thin", color: { argb: "FFD0D7DE" } },
    right: { style: "thin", color: { argb: "FFD0D7DE" } },
  };

  if (isBancolombia) {
    // Banner + 3 filas de metadatos de Bancolombia
    ws.mergeCells(1, 1, 1, colCount);
    const empresa = metadata.Empresa || "";
    const titleCell = ws.getCell(1, 1);
    titleCell.value = empresa
      ? `BANCOLOMBIA - MOVIMIENTOS DE CUENTA (${empresa})`
      : "BANCOLOMBIA - MOVIMIENTOS DE CUENTA";
    titleCell.font = { name: "Calibri", size: 13, bold: true, color: { argb: "FFFFFFFF" } };
    titleCell.fill = navyFill;
    titleCell.alignment = { horizontal: "left", vertical: "middle", indent: 1 };
    ws.getRow(1).height = 26;

    const metaRows = [
      ["Empresa:", metadata.Empresa || "", "Número de Cuenta:", metadata["Número de Cuenta"] || "", "Fecha y Hora Actual:", metadata["Fecha y Hora Actual"] || ""],
      ["NIT:", metadata.NIT || "", "Tipo de Cuenta:", metadata["Tipo de cuenta"] || "", "Fecha y Hora Consulta:", metadata["Fecha y Hora Consulta"] || ""],
      ["Saldo Efectivo Actual:", metadata["Saldo Efectivo Actual"] || "", "Saldo en Canje Actual:", metadata["Saldo en Canje Actual"] || "", "Saldo Total Actual:", metadata["Saldo Total Actual"] || ""],
    ];

    metaRows.forEach((vals, idx) => {
      const rNum = 2 + idx;
      const row = ws.getRow(rNum);
      row.height = 19;
      vals.forEach((v, ci) => {
        const cell = row.getCell(ci + 1);
        cell.value = v;
        cell.font = {
          name: "Calibri",
          size: 10,
          bold: ci % 2 === 0,
          color: { argb: ci % 2 === 0 ? "FF1F3864" : "FF000000" },
        };
        cell.fill = subFill;
        cell.alignment = { horizontal: "left", vertical: "middle" };
      });
      ws.mergeCells(rNum, 6, rNum, 7);
      row.getCell(7).fill = subFill;
    });

    ws.getRow(5).height = 8;
  } else {
    // Banner limpio para PDF GENERAL / GanaGana / SuChance / Paga Todo
    ws.mergeCells(1, 1, 1, colCount);
    const titleCell = ws.getCell(1, 1);
    const extra = metadata.InfoEncabezado ? ` — ${metadata.InfoEncabezado}` : "";
    titleCell.value = isGeneral
      ? `PDF GENERAL A EXCEL${extra}`
      : `RECAUDO ${modeCfg.label.toUpperCase()}${extra}`;
    titleCell.font = { name: "Calibri", size: 12, bold: true, color: { argb: "FFFFFFFF" } };
    titleCell.fill = navyFill;
    titleCell.alignment = { horizontal: "left", vertical: "middle", indent: 1 };
    ws.getRow(1).height = 25;
    ws.getRow(2).height = 8;
  }

  // Fila de encabezados
  const headerRow = ws.getRow(headerRowNum);
  headerRow.height = 22;
  cols.forEach((col, idx) => {
    const cell = headerRow.getCell(idx + 1);
    cell.value = col.label;
    cell.font = { name: "Calibri", size: 10, bold: true, color: { argb: "FFFFFFFF" } };
    cell.fill = navyFill;
    cell.alignment = { horizontal: col.type === "currency" ? "right" : "center", vertical: "middle" };
    cell.border = thinBorder;
  });

  // Filas de datos
  const startDataRow = headerRowNum + 1;
  const maxLens = cols.map((c) => Math.max(c.width || 16, c.label.length + 4));

  rows.forEach((rec, i) => {
    const rNum = startDataRow + i;
    const row = ws.getRow(rNum);
    row.height = 18;
    const isEven = i % 2 === 1;

    cols.forEach((col, ci) => {
      const cell = row.getCell(ci + 1);
      const val = rec[col.key];
      cell.font = { name: "Calibri", size: 10, color: { argb: "FF000000" } };
      cell.border = thinBorder;
      if (isEven) cell.fill = zebraFill;

      if (col.type === "date") {
        if (val && val.date) {
          cell.value = val.date;
          cell.numFmt = "yyyy/mm/dd";
        } else {
          cell.value = val ? val.display : "";
        }
        cell.alignment = { horizontal: "center", vertical: "middle" };
      } else if (col.type === "currency") {
        cell.value = typeof val === "number" ? val : 0;
        cell.numFmt = "#,##0.00";
        cell.alignment = { horizontal: "right", vertical: "middle" };
      } else if (col.type === "id") {
        cell.value = val ?? "";
        cell.numFmt = "@";
        cell.alignment = { horizontal: "left", vertical: "middle" };
      } else if (col.type === "auto") {
        if (looksLikeAmount(val)) {
          cell.value = parseNumericValue(val);
          cell.numFmt = "#,##0.00";
          cell.alignment = { horizontal: "right", vertical: "middle" };
        } else {
          cell.value = val ?? "";
          cell.alignment = { horizontal: "left", vertical: "middle" };
        }
      } else {
        cell.value = val ?? "";
        cell.alignment = { horizontal: "left", vertical: "middle" };
      }

      if (col.type !== "date") {
        const strLen = String(cell.value ?? "").length + 3;
        if (strLen > maxLens[ci]) maxLens[ci] = Math.min(strLen, 48);
      }
    });
  });

  const endDataRow = startDataRow + rows.length - 1;

  // Fila de TOTAL (para Bancolombia y módulos con columna de moneda)
  if (!isGeneral) {
    const totalRowNum = endDataRow + 1;
    const totalRow = ws.getRow(totalRowNum);
    totalRow.height = 22;
    totalRow.getCell(1).value = "TOTAL";
    if (colCount >= 2) {
      totalRow.getCell(2).value = `${rows.length} registros`;
    }

    const currencyColIdx = cols.findIndex((c) => c.type === "currency");
    if (currencyColIdx !== -1) {
      const colLetter = ws.getColumn(currencyColIdx + 1).letter;
      const totCell = totalRow.getCell(currencyColIdx + 1);
      totCell.value = { formula: `SUM(${colLetter}${startDataRow}:${colLetter}${endDataRow})` };
      totCell.numFmt = "#,##0.00";
      totCell.alignment = { horizontal: "right", vertical: "middle" };
    }

    for (let c = 1; c <= colCount; c++) {
      const cell = totalRow.getCell(c);
      cell.font = { name: "Calibri", size: 10, bold: true, color: { argb: "FF1F3864" } };
      cell.fill = totalFill;
      cell.border = totalBorder;
    }
  }

  // AutoFilter
  ws.autoFilter = {
    from: { row: headerRowNum, column: 1 },
    to: { row: endDataRow, column: colCount },
  };

  // Ancho de columnas
  maxLens.forEach((w, idx) => {
    ws.getColumn(idx + 1).width = w;
  });

  const outBuffer = await wb.xlsx.writeBuffer();
  const blob = new Blob([outBuffer], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 2000);
}

// ============================================================
// 4. INTERFAZ Y EVENTOS
// ============================================================

function applyModeUI(modeId) {
  state.mode = modeId;
  const cfg = MODES[modeId];

  modeTabs.forEach((btn) => {
    const active = btn.dataset.mode === modeId;
    btn.classList.toggle("active", active);
    btn.setAttribute("aria-selected", String(active));
  });

  modeTitle.textContent = cfg.title;
  modeDesc.textContent = cfg.desc;
  dropTitle.textContent = cfg.dropTitle;
  dropSubtitle.textContent = cfg.dropSubtitle;
  selectBtn.textContent = cfg.btnText;
  fileInput.setAttribute("accept", cfg.accept);

  if (cfg.kind === "excel") {
    modeColsWrap.innerHTML = cfg.columns
      .map((c) => `<span class="col-chip">${escapeHtml(c.label)}</span>`)
      .join("");
    modeColsWrap.classList.remove("hidden");
  } else {
    modeColsWrap.classList.add("hidden");
  }

  resetAll();
}

function renderTabs() {
  if (state.files.length <= 1) {
    multiFileBar.classList.add("hidden");
    fileTabs.classList.add("hidden");
    return;
  }

  multiFileBar.classList.remove("hidden");
  fileTabs.classList.remove("hidden");
  multiCountText.textContent = `${state.files.length} archivos procesados`;

  fileTabs.innerHTML = "";
  state.files.forEach((f, idx) => {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "file-tab" + (idx === state.activeIndex ? " active" : "");
    btn.textContent = `${f.baseName} (${f.rows.length})`;
    btn.addEventListener("click", () => {
      state.activeIndex = idx;
      searchInput.value = "";
      renderActiveFile();
      renderTabs();
    });
    fileTabs.appendChild(btn);
  });
}

function renderKpis(current) {
  const cols = current.columns || MODES[current.mode].columns;
  const currencyCol = cols.find((c) => c.type === "currency");

  if (current.mode === "bancolombia") {
    let credits = 0, debits = 0;
    for (const r of current.rows) {
      if (r.valor >= 0) credits += r.valor;
      else debits += r.valor;
    }
    const net = credits + debits;
    kpiGrid.innerHTML = `
      <div class="kpi"><span class="kpi-label">Páginas leídas</span><strong id="kpiPages" class="kpi-value">${current.totalPages}</strong></div>
      <div class="kpi"><span class="kpi-label">Movimientos</span><strong id="kpiCount" class="kpi-value">${current.rows.length.toLocaleString("en-US")}</strong></div>
      <div class="kpi"><span class="kpi-label">Créditos</span><strong id="kpiCredits" class="kpi-value positive">${formatCurrency(credits)}</strong></div>
      <div class="kpi"><span class="kpi-label">Débitos</span><strong id="kpiDebits" class="kpi-value negative">${formatCurrency(debits)}</strong></div>
      <div class="kpi"><span class="kpi-label">Neto</span><strong id="kpiNet" class="kpi-value ${net >= 0 ? "positive" : "negative"}">${formatCurrency(net)}</strong></div>
    `;
  } else if (current.mode === "pdfgeneral") {
    kpiGrid.innerHTML = `
      <div class="kpi"><span class="kpi-label">Modo</span><strong class="kpi-value">PDF GENERAL</strong></div>
      <div class="kpi"><span class="kpi-label">Páginas leídas</span><strong id="kpiPages" class="kpi-value">${current.totalPages}</strong></div>
      <div class="kpi"><span class="kpi-label">Filas extraídas</span><strong id="kpiCount" class="kpi-value">${current.rows.length.toLocaleString("en-US")}</strong></div>
      <div class="kpi"><span class="kpi-label">Columnas detectadas</span><strong id="kpiCols" class="kpi-value">${Math.max(0, cols.length - 1)}</strong></div>
    `;
  } else {
    let total = 0;
    if (currencyCol) {
      for (const r of current.rows) total += Number(r[currencyCol.key] || 0);
    }
    kpiGrid.innerHTML = `
      <div class="kpi"><span class="kpi-label">Recaudador</span><strong class="kpi-value">${escapeHtml(MODES[current.mode].label)}</strong></div>
      <div class="kpi"><span class="kpi-label">Columnas finales</span><strong class="kpi-value">${cols.length}</strong></div>
      <div class="kpi"><span class="kpi-label">Registros</span><strong id="kpiCount" class="kpi-value">${current.rows.length.toLocaleString("en-US")}</strong></div>
      <div class="kpi"><span class="kpi-label">Total Recaudado</span><strong id="kpiTotal" class="kpi-value positive">${formatCurrency(total)}</strong></div>
    `;
  }
}

function renderTable(current, query = "") {
  const cols = current.columns || MODES[current.mode].columns;
  const q = query.trim().toLowerCase();

  // Header
  previewHead.innerHTML = `
    <tr>
      <th>#</th>
      ${cols
        .map((c) => `<th class="${c.type === "currency" ? "num" : ""}">${escapeHtml(c.label)}</th>`)
        .join("")}
    </tr>
  `;

  const filtered = q
    ? current.rows.filter((r) =>
        cols.some((c) => {
          const val = r[c.key];
          const text =
            c.type === "date"
              ? val?.display || ""
              : c.type === "currency"
              ? String(val ?? "")
              : String(val ?? "");
          return text.toLowerCase().includes(q);
        })
      )
    : current.rows;

  filteredBadge.textContent = `${filtered.length} de ${current.rows.length} registros`;

  const slice = filtered.slice(0, MAX_PREVIEW_ROWS);
  const frag = document.createDocumentFragment();

  slice.forEach((r, idx) => {
    const tr = document.createElement("tr");
    const cellsHtml = cols
      .map((c) => {
        const val = r[c.key];
        if (c.type === "date") {
          return `<td>${escapeHtml(val?.display || "")}</td>`;
        }
        if (c.type === "currency") {
          const n = Number(val || 0);
          const cls = n >= 0 ? "num positive" : "num negative";
          return `<td class="${cls}">${n.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</td>`;
        }
        return `<td>${escapeHtml(val ?? "")}</td>`;
      })
      .join("");
    tr.innerHTML = `<td>${idx + 1}</td>${cellsHtml}`;
    frag.appendChild(tr);
  });

  previewBody.innerHTML = "";
  previewBody.appendChild(frag);

  if (filtered.length > MAX_PREVIEW_ROWS) {
    previewFooter.textContent = `Mostrando los primeros ${MAX_PREVIEW_ROWS} de ${filtered.length} registros en la vista previa. El archivo Excel descargado incluye el 100% (${current.rows.length} registros).`;
  } else {
    previewFooter.textContent = `Mostrando ${filtered.length} registros.`;
  }
}

function renderActiveFile() {
  const current = state.files[state.activeIndex];
  if (!current) return;

  activeFileName.textContent = current.name;
  const m = current.metadata || {};

  if (current.mode === "bancolombia") {
    const parts = [];
    if (m.Empresa) parts.push(m.Empresa);
    if (m["Número de Cuenta"]) parts.push(`Cuenta ${m["Tipo de cuenta"] || ""} ${m["Número de Cuenta"]}`.trim());
    if (m.NIT) parts.push(`NIT ${m.NIT}`);
    activeMetaLine.textContent = parts.join(" · ") || "Extracto Bancolombia";
  } else {
    const parts = [`Módulo ${MODES[current.mode].label}`];
    if (m.HojaOrigen) parts.push(`Hoja origen: ${m.HojaOrigen}`);
    if (m.InfoEncabezado) parts.push(m.InfoEncabezado);
    activeMetaLine.textContent = parts.join(" · ");
  }

  renderKpis(current);
  renderTable(current, searchInput.value);
  resultsSection.classList.remove("hidden");
}

async function handleFiles(fileList) {
  hideError();
  hideWarning();
  const modeCfg = MODES[state.mode];
  const all = Array.from(fileList);

  const validFiles =
    modeCfg.kind === "pdf"
      ? all.filter((f) => f.type === "application/pdf" || f.name.toLowerCase().endsWith(".pdf"))
      : all.filter((f) => /\.(xlsx|xls|csv)$/i.test(f.name));

  if (validFiles.length === 0) {
    showError(
      modeCfg.kind === "pdf"
        ? "Por favor selecciona al menos un archivo PDF válido."
        : `Por favor selecciona al menos un archivo Excel (.xlsx, .xls o .csv) de ${modeCfg.label}.`
    );
    return;
  }

  const parsed = [];
  const errors = [];
  const warnings = [];

  try {
    for (const file of validFiles) {
      try {
        let res;
        if (state.mode === "bancolombia") {
          res = await parseBancolombiaPdf(file);
        } else if (state.mode === "pdfgeneral") {
          res = await parseGeneralPdf(file);
        } else {
          res = await parseRecaudoExcel(file, state.mode);
        }
        parsed.push(res);
        if (res.warnings && res.warnings.length > 0) warnings.push(...res.warnings);
      } catch (err) {
        errors.push(`${file.name}: ${err.message}`);
      }
    }
  } finally {
    hideStatus();
  }

  if (warnings.length > 0) showWarning(warnings.join(" "));
  if (errors.length > 0) showError(errors.join(" | "));

  if (parsed.length > 0) {
    state.files = parsed;
    state.activeIndex = 0;
    searchInput.value = "";
    renderTabs();
    renderActiveFile();
  }
}

function resetAll() {
  state.files = [];
  state.activeIndex = 0;
  searchInput.value = "";
  resultsSection.classList.add("hidden");
  hideError();
  hideWarning();
  hideStatus();
}

// Event listeners
modeTabs.forEach((btn) => {
  btn.addEventListener("click", () => applyModeUI(btn.dataset.mode));
});

selectBtn.addEventListener("click", (e) => {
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

fileInput.addEventListener("change", (e) => {
  if (e.target.files && e.target.files.length > 0) {
    handleFiles(e.target.files);
    fileInput.value = "";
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
  if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
    handleFiles(e.dataTransfer.files);
  }
});

searchInput.addEventListener("input", () => {
  const current = state.files[state.activeIndex];
  if (current) renderTable(current, searchInput.value);
});

downloadBtn.addEventListener("click", async () => {
  const current = state.files[state.activeIndex];
  if (!current) return;
  const suffix = current.mode === "bancolombia" || current.mode === "pdfgeneral" ? "" : "_Depurado";
  const outName = `${current.baseName}${suffix}.xlsx`;
  showStatus(`Generando ${outName}...`);
  try {
    await generateAndDownloadExcel({
      modeId: current.mode,
      metadata: current.metadata,
      rows: current.rows,
      columnsOverride: current.columns,
      sheetTitle: current.baseName,
      filename: outName,
    });
  } catch (err) {
    showError(`Error al generar Excel: ${err.message}`);
  } finally {
    hideStatus();
  }
});

downloadMergedBtn.addEventListener("click", async () => {
  if (state.files.length === 0) return;
  const modeId = state.files[0].mode;
  const outName = MODES[modeId].mergedFilename;
  showStatus(`Generando ${outName}...`);
  try {
    const allRows = state.files.flatMap((f) => f.rows);
    let columnsOverride = undefined;
    if (modeId === "pdfgeneral") {
      const maxCols = Math.max(...state.files.map((f) => (f.columns ? f.columns.length : 1)));
      columnsOverride = [
        { key: "pagina", label: "Página", type: "id", width: 10 },
        ...Array.from({ length: Math.max(0, maxCols - 1) }, (_, idx) => ({
          key: `c${idx}`,
          label: `Columna ${idx + 1}`,
          type: "auto",
          width: 22,
        })),
      ];
    }
    await generateAndDownloadExcel({
      modeId,
      metadata: state.files[0].metadata,
      rows: allRows,
      columnsOverride,
      sheetTitle: "Consolidado",
      filename: outName,
    });
  } catch (err) {
    showError(`Error al generar Excel consolidado: ${err.message}`);
  } finally {
    hideStatus();
  }
});

resetBtn.addEventListener("click", resetAll);
clearBtn.addEventListener("click", resetAll);

// Inicializar
applyModeUI("bancolombia");
