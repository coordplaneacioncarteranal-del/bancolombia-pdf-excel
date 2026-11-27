/* global pdfjsLib, ExcelJS */

pdfjsLib.GlobalWorkerOptions.workerSrc =
  "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";

const DATE_RE = /^\d{4}\/\d{2}\/\d{2}$/;
const NUM_RE = /^-?[\d,]+\.\d{2}$/;
const FOOTER_RE = /^P[áa]gina\s+\d+\s*de\s*\d+$/i;
const DEFAULT_BOUNDS = [70.0, 238.0, 327.0, 396.0, 465.0, 525.0];
const MAX_PREVIEW_ROWS = 500;

const state = {
  files: [], // { name, baseName, metadata, records, totalPages }
  activeIndex: 0,
};

// DOM elements
const dropZone = document.getElementById("dropZone");
const fileInput = document.getElementById("fileInput");
const selectBtn = document.getElementById("selectBtn");
const statusBar = document.getElementById("statusBar");
const statusText = document.getElementById("statusText");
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
const kpiPages = document.getElementById("kpiPages");
const kpiCount = document.getElementById("kpiCount");
const kpiCredits = document.getElementById("kpiCredits");
const kpiDebits = document.getElementById("kpiDebits");
const kpiNet = document.getElementById("kpiNet");
const searchInput = document.getElementById("searchInput");
const filteredBadge = document.getElementById("filteredBadge");
const previewBody = document.getElementById("previewBody");
const previewFooter = document.getElementById("previewFooter");

// Formatters
function formatCurrency(val) {
  return (
    "$" +
    Number(val).toLocaleString("en-US", {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2,
    })
  );
}

function sanitizeSheetName(name) {
  const cleaned = name.replace(/[\\/*?:[\]]/g, "").trim();
  return cleaned.slice(0, 31) || "Movimientos";
}

function showStatus(msg) {
  statusText.textContent = msg;
  statusBar.classList.remove("hidden");
}

function hideStatus() {
  statusBar.classList.add("hidden");
}

function showError(msg) {
  errorBox.textContent = msg;
  errorBox.classList.remove("hidden");
}

function hideError() {
  errorBox.classList.add("hidden");
}

// ============================================================
// PDF PARSING (100% client-side con PDF.js)
// ============================================================

async function extractPageTokens(page) {
  const viewport = page.getViewport({ scale: 1.0 });
  const textContent = await page.getTextContent();
  const tokens = [];

  for (const item of textContent.items) {
    const raw = item.str;
    if (!raw || !raw.trim()) continue;

    const x0 = item.transform[4];
    const yBottom = item.transform[5];
    const top = viewport.height - yBottom;
    const trimmed = raw.trim();

    tokens.push({
      text: trimmed,
      x0,
      top,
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

function detectLayout(page1Lines) {
  let headerY = null;
  const headerXs = {};

  for (const line of page1Lines) {
    const joined = line.tokens.map((t) => t.text.toUpperCase()).join(" ");
    if (joined.includes("FECHA") && joined.includes("VALOR")) {
      headerY = line.y;
      for (const tok of line.tokens) {
        const up = tok.text.toUpperCase();
        if (up.includes("FECHA") && headerXs.FECHA === undefined) {
          headerXs.FECHA = tok.x0;
        } else if (up.includes("DESCRIPCI") && headerXs.DESC === undefined) {
          headerXs.DESC = tok.x0;
        } else if (up.includes("SUCURSAL") && headerXs.SUC === undefined) {
          headerXs.SUC = tok.x0;
        } else if (up.includes("REFERENCIA")) {
          if (headerXs.REF1 === undefined) headerXs.REF1 = tok.x0;
          else if (headerXs.REF2 === undefined) headerXs.REF2 = tok.x0;
        } else if (up.includes("DOCUMENTO") && headerXs.DOC === undefined) {
          headerXs.DOC = tok.x0;
        } else if (up.includes("VALOR") && headerXs.VALOR === undefined) {
          headerXs.VALOR = tok.x0;
        }
      }
      break;
    }
  }

  if (headerY === null) {
    return { minY: 210.0, bounds: DEFAULT_BOUNDS };
  }

  const keys = ["DESC", "SUC", "REF1", "REF2", "DOC", "VALOR"];
  const allFound = keys.every((k) => headerXs[k] !== undefined);
  const bounds = allFound ? keys.map((k) => headerXs[k] - 2.0) : DEFAULT_BOUNDS;
  return { minY: headerY + 6.0, bounds };
}

function extractMetadata(page1Lines) {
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
    m = text.match(
      /Saldo Efectivo Actual:\s*(\S+)\s+Saldo en Canje Actual:\s*(\S+)\s+Saldo Total Actual:\s*(\S+)/i
    );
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

  if (totalPages === 0) {
    throw new Error("El PDF no contiene páginas.");
  }

  const records = [];
  let metadata = {};
  let minYPage1 = 210.0;
  let bounds = DEFAULT_BOUNDS;

  for (let pageNum = 1; pageNum <= totalPages; pageNum++) {
    showStatus(`Leyendo "${file.name}" — página ${pageNum} de ${totalPages}...`);
    const page = await pdf.getPage(pageNum);
    const { tokens, pageHeight } = await extractPageTokens(page);
    const allLines = groupTokensIntoLines(tokens, 3.5);

    if (pageNum === 1) {
      metadata = extractMetadata(allLines);
      const layout = detectLayout(allLines);
      minYPage1 = layout.minY;
      bounds = layout.bounds;
    }

    for (const line of allLines) {
      if (pageNum === 1 && line.y < minYPage1) continue;
      if (isFooterLine(line, pageHeight) || isHeaderRepeatLine(line)) continue;

      const cols = [[], [], [], [], [], [], []];
      for (const tok of line.tokens) {
        const ci = colIndex(tok.x0, bounds);
        cols[ci].push(tok.text);
      }
      const colTexts = cols.map((c) => c.join(" ").replace(/\s+/g, " ").trim());

      if (!colTexts.some(Boolean)) continue;

      if (colTexts[0] && DATE_RE.test(colTexts[0])) {
        records.push({
          fecha: colTexts[0],
          descripcion: colTexts[1],
          sucursal: colTexts[2],
          ref1: colTexts[3],
          ref2: colTexts[4],
          documento: colTexts[5],
          valorStr: colTexts[6],
          page: pageNum,
        });
      } else {
        if (records.length === 0) continue;
        const prev = records[records.length - 1];
        const keys = ["fecha", "descripcion", "sucursal", "ref1", "ref2", "documento", "valorStr"];
        for (let ci = 0; ci < keys.length; ci++) {
          if (colTexts[ci]) {
            const k = keys[ci];
            prev[k] = prev[k] ? `${prev[k]} ${colTexts[ci]}`.trim() : colTexts[ci];
          }
        }
      }
    }
  }

  if (records.length === 0) {
    throw new Error(
      `No se encontraron movimientos con formato Bancolombia en "${file.name}".`
    );
  }

  for (let i = 0; i < records.length; i++) {
    const r = records[i];
    if (!DATE_RE.test(r.fecha)) {
      throw new Error(`Fila ${i + 1}: fecha inválida "${r.fecha}"`);
    }
    if (!NUM_RE.test(r.valorStr)) {
      throw new Error(`Fila ${i + 1}: valor inválido "${r.valorStr}" (${r.descripcion})`);
    }
    const [yyyy, mm, dd] = r.fecha.split("/").map(Number);
    r.fechaDate = new Date(Date.UTC(yyyy, mm - 1, dd));
    r.valor = parseFloat(r.valorStr.replace(/,/g, ""));
  }

  const baseName = file.name.replace(/\.pdf$/i, "");
  return {
    name: file.name,
    baseName,
    metadata,
    records,
    totalPages,
  };
}

// ============================================================
// EXCEL GENERATION (1 sola hoja con ExcelJS)
// ============================================================

async function generateAndDownloadExcel({ metadata, records, sheetTitle, filename }) {
  const wb = new ExcelJS.Workbook();
  wb.creator = "Convertidor PDF Bancolombia a Excel";
  wb.created = new Date();

  const ws = wb.addWorksheet(sanitizeSheetName(sheetTitle), {
    views: [{ state: "frozen", ySplit: 6 }],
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

  // Row 1: Title banner
  ws.mergeCells("A1:G1");
  const empresa = metadata.Empresa || "";
  const titleCell = ws.getCell("A1");
  titleCell.value = empresa
    ? `BANCOLOMBIA - MOVIMIENTOS DE CUENTA (${empresa})`
    : "BANCOLOMBIA - MOVIMIENTOS DE CUENTA";
  titleCell.font = { name: "Calibri", size: 13, bold: true, color: { argb: "FFFFFFFF" } };
  titleCell.fill = navyFill;
  titleCell.alignment = { horizontal: "left", vertical: "middle", indent: 1 };
  ws.getRow(1).height = 26;

  // Rows 2-4: Metadata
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

  // Row 5: spacer
  ws.getRow(5).height = 8;

  // Row 6: Table headers
  const headers = [
    "FECHA",
    "DESCRIPCIÓN",
    "SUCURSAL/CANAL",
    "REFERENCIA 1",
    "REFERENCIA 2",
    "DOCUMENTO",
    "VALOR",
  ];
  const headerRow = ws.getRow(6);
  headerRow.height = 22;
  headers.forEach((h, idx) => {
    const cell = headerRow.getCell(idx + 1);
    cell.value = h;
    cell.font = { name: "Calibri", size: 10, bold: true, color: { argb: "FFFFFFFF" } };
    cell.fill = navyFill;
    cell.alignment = { horizontal: idx === 6 ? "right" : "center", vertical: "middle" };
    cell.border = thinBorder;
  });

  // Data rows
  const startDataRow = 7;
  const maxLens = [14, 36, 20, 28, 22, 15, 18];

  records.forEach((rec, i) => {
    const rNum = startDataRow + i;
    const row = ws.getRow(rNum);
    row.height = 18;
    const isEven = i % 2 === 1;

    const vals = [
      rec.fechaDate,
      rec.descripcion,
      rec.sucursal,
      rec.ref1,
      rec.ref2,
      rec.documento,
      rec.valor,
    ];

    vals.forEach((val, ci) => {
      const cell = row.getCell(ci + 1);
      cell.value = val;
      cell.font = { name: "Calibri", size: 10, color: { argb: "FF000000" } };
      cell.border = thinBorder;
      if (isEven) cell.fill = zebraFill;

      if (ci === 0) {
        cell.numFmt = "yyyy/mm/dd";
        cell.alignment = { horizontal: "center", vertical: "middle" };
      } else if (ci === 3 || ci === 4 || ci === 5) {
        cell.numFmt = "@";
        cell.alignment = { horizontal: "left", vertical: "middle" };
      } else if (ci === 6) {
        cell.numFmt = "#,##0.00";
        cell.alignment = { horizontal: "right", vertical: "middle" };
      } else {
        cell.alignment = { horizontal: "left", vertical: "middle" };
      }

      if (val !== null && val !== undefined && ci !== 0) {
        const len = String(val).length + 3;
        if (len > maxLens[ci]) maxLens[ci] = Math.min(len, 50);
      }
    });
  });

  const endDataRow = startDataRow + records.length - 1;

  // Total row
  const totalRowNum = endDataRow + 1;
  const totalRow = ws.getRow(totalRowNum);
  totalRow.height = 22;
  totalRow.getCell(1).value = "TOTAL";
  totalRow.getCell(2).value = `${records.length} movimientos`;
  totalRow.getCell(7).value = { formula: `SUM(G${startDataRow}:G${endDataRow})` };
  totalRow.getCell(7).numFmt = "#,##0.00";
  totalRow.getCell(7).alignment = { horizontal: "right", vertical: "middle" };

  for (let c = 1; c <= 7; c++) {
    const cell = totalRow.getCell(c);
    cell.font = { name: "Calibri", size: 10, bold: true, color: { argb: "FF1F3864" } };
    cell.fill = totalFill;
    cell.border = totalBorder;
  }

  // AutoFilter
  ws.autoFilter = {
    from: { row: 6, column: 1 },
    to: { row: endDataRow, column: 7 },
  };

  // Column widths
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
// UI RENDERING & EVENTS
// ============================================================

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
    btn.textContent = `${f.baseName} (${f.records.length})`;
    btn.addEventListener("click", () => {
      state.activeIndex = idx;
      searchInput.value = "";
      renderActiveFile();
      renderTabs();
    });
    fileTabs.appendChild(btn);
  });
}

function renderTable(records, query = "") {
  const q = query.trim().toLowerCase();
  const filtered = q
    ? records.filter(
        (r) =>
          r.fecha.toLowerCase().includes(q) ||
          r.descripcion.toLowerCase().includes(q) ||
          r.sucursal.toLowerCase().includes(q) ||
          r.ref1.toLowerCase().includes(q) ||
          r.ref2.toLowerCase().includes(q) ||
          r.documento.toLowerCase().includes(q) ||
          r.valorStr.toLowerCase().includes(q)
      )
    : records;

  filteredBadge.textContent = `${filtered.length} de ${records.length} registros`;

  const slice = filtered.slice(0, MAX_PREVIEW_ROWS);
  const frag = document.createDocumentFragment();

  slice.forEach((r, idx) => {
    const tr = document.createElement("tr");
    const valClass = r.valor >= 0 ? "num positive" : "num negative";
    tr.innerHTML = `
      <td>${idx + 1}</td>
      <td>${escapeHtml(r.fecha)}</td>
      <td>${escapeHtml(r.descripcion)}</td>
      <td>${escapeHtml(r.sucursal)}</td>
      <td>${escapeHtml(r.ref1)}</td>
      <td>${escapeHtml(r.ref2)}</td>
      <td>${escapeHtml(r.documento)}</td>
      <td class="${valClass}">${escapeHtml(r.valorStr)}</td>
    `;
    frag.appendChild(tr);
  });

  previewBody.innerHTML = "";
  previewBody.appendChild(frag);

  if (filtered.length > MAX_PREVIEW_ROWS) {
    previewFooter.textContent = `Mostrando los primeros ${MAX_PREVIEW_ROWS} de ${filtered.length} movimientos en la vista previa. El archivo Excel descargado incluye el 100% (${records.length} movimientos).`;
  } else {
    previewFooter.textContent = `Mostrando ${filtered.length} movimientos.`;
  }
}

function escapeHtml(str) {
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function renderActiveFile() {
  const current = state.files[state.activeIndex];
  if (!current) return;

  activeFileName.textContent = current.name;
  const m = current.metadata;
  const parts = [];
  if (m.Empresa) parts.push(m.Empresa);
  if (m["Número de Cuenta"]) parts.push(`Cuenta ${m["Tipo de cuenta"] || ""} ${m["Número de Cuenta"]}`.trim());
  if (m.NIT) parts.push(`NIT ${m.NIT}`);
  activeMetaLine.textContent = parts.join(" · ") || "Extracto Bancolombia";

  let credits = 0;
  let debits = 0;
  for (const r of current.records) {
    if (r.valor >= 0) credits += r.valor;
    else debits += r.valor;
  }
  const net = credits + debits;

  kpiPages.textContent = current.totalPages;
  kpiCount.textContent = current.records.length.toLocaleString("en-US");
  kpiCredits.textContent = formatCurrency(credits);
  kpiDebits.textContent = formatCurrency(debits);
  kpiNet.textContent = formatCurrency(net);
  kpiNet.className = "kpi-value " + (net >= 0 ? "positive" : "negative");

  renderTable(current.records, searchInput.value);
  resultsSection.classList.remove("hidden");
}

async function handleFiles(fileList) {
  hideError();
  const pdfFiles = Array.from(fileList).filter(
    (f) => f.type === "application/pdf" || f.name.toLowerCase().endsWith(".pdf")
  );
  if (pdfFiles.length === 0) {
    showError("Por favor selecciona al menos un archivo PDF válido.");
    return;
  }

  const parsed = [];
  const errors = [];

  try {
    for (const file of pdfFiles) {
      try {
        const res = await parseBancolombiaPdf(file);
        parsed.push(res);
      } catch (err) {
        errors.push(`${file.name}: ${err.message}`);
      }
    }
  } finally {
    hideStatus();
  }

  if (errors.length > 0) {
    showError(errors.join(" | "));
  }

  if (parsed.length > 0) {
    state.files = parsed;
    state.activeIndex = 0;
    searchInput.value = "";
    renderTabs();
    renderActiveFile();
  }
}

// Event listeners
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

dropZone.addEventListener("dragleave", () => {
  dropZone.classList.remove("dragover");
});

dropZone.addEventListener("drop", (e) => {
  e.preventDefault();
  dropZone.classList.remove("dragover");
  if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
    handleFiles(e.dataTransfer.files);
  }
});

searchInput.addEventListener("input", () => {
  const current = state.files[state.activeIndex];
  if (current) renderTable(current.records, searchInput.value);
});

downloadBtn.addEventListener("click", async () => {
  const current = state.files[state.activeIndex];
  if (!current) return;
  showStatus(`Generando ${current.baseName}.xlsx...`);
  try {
    await generateAndDownloadExcel({
      metadata: current.metadata,
      records: current.records,
      sheetTitle: current.baseName,
      filename: `${current.baseName}.xlsx`,
    });
  } catch (err) {
    showError(`Error al generar Excel: ${err.message}`);
  } finally {
    hideStatus();
  }
});

downloadMergedBtn.addEventListener("click", async () => {
  if (state.files.length === 0) return;
  showStatus("Generando Excel consolidado...");
  try {
    const allRecords = state.files.flatMap((f) => f.records);
    const firstMeta = state.files[0].metadata;
    await generateAndDownloadExcel({
      metadata: firstMeta,
      records: allRecords,
      sheetTitle: "Consolidado",
      filename: "Bancolombia_Consolidado.xlsx",
    });
  } catch (err) {
    showError(`Error al generar Excel consolidado: ${err.message}`);
  } finally {
    hideStatus();
  }
});

function resetAll() {
  state.files = [];
  state.activeIndex = 0;
  searchInput.value = "";
  resultsSection.classList.add("hidden");
  hideError();
  hideStatus();
}

resetBtn.addEventListener("click", resetAll);
clearBtn.addEventListener("click", resetAll);
