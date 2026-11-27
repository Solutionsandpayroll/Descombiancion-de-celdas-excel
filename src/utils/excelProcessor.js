import JSZip from "jszip";
import { detectReportType, processGenericReport } from "./genericProcessor";

/* ============================================================
    HELPERS DE PARSEO / LECTURA (compartidos, para evitar
    duplicación entre analyzeGTNFile y processExcelWithJSZip)
    ============================================================ */

function parseXmlSafe(xmlText, context = "XML") {
  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(xmlText, "application/xml");
  const errorNode = xmlDoc.getElementsByTagName("parsererror")[0];
  if (errorNode) {
    throw new Error(`Error al parsear ${context}: ${errorNode.textContent}`);
  }
  return xmlDoc;
}

async function loadSharedStrings(zip) {
  const sharedStrings = [];
  if (zip.files["xl/sharedStrings.xml"]) {
    const sharedStringsText = await zip.files["xl/sharedStrings.xml"].async("text");
    const sharedDoc = parseXmlSafe(sharedStringsText, "xl/sharedStrings.xml");
    const siNodes = sharedDoc.getElementsByTagName("si");
    for (const si of siNodes) {
      sharedStrings.push(si.textContent || "");
    }
  }
  return sharedStrings;
}

function getCellRawText(cell, sharedStrings) {
  if (!cell) return "";

  const t = cell.getAttribute("t");
  const isNode = cell.getElementsByTagName("is")[0];
  if (isNode) return isNode.textContent.trim();

  const vNode = cell.getElementsByTagName("v")[0];
  if (!vNode) return cell.textContent.trim();

  let val = vNode.textContent.trim();

  if (t === "s") {
    const index = parseInt(val, 10);
    val = sharedStrings[index] !== undefined ? sharedStrings[index].trim() : val;
  } else if (t === "b") {
    val = val === "1" ? "VERDADERO" : "FALSO";
  }

  return val;
}

function getCellTextWithDateDetection(cell, sharedStrings) {
  if (!cell) return "";
  const t = cell.getAttribute("t");
  const val = getCellRawText(cell, sharedStrings);

  const isPlainNumericCell = !t || t === "n";
  if (
    isPlainNumericCell &&
    val !== "" &&
    !isNaN(val) &&
    Number(val) > 30000 &&
    Number(val) < 60000
  ) {
    return excelSerialToDateTime(Number(val));
  }

  return val;
}

function detectMetadataFromSheet(xmlDoc, sharedStrings) {
  const sheetDataNode = xmlDoc.getElementsByTagName("sheetData")[0];

  const result = { company: "", nit: "", dateTime: "", usuario: "" };
  if (!sheetDataNode) return result;

  const rows = Array.from(sheetDataNode.getElementsByTagName("row"));
  for (const row of rows) {
    const rowNum = parseInt(row.getAttribute("r"), 10);
    if (!(rowNum >= 1 && rowNum <= 10)) continue;

    const cells = Array.from(row.getElementsByTagName("c"));
    for (let cIdx = 0; cIdx < cells.length; cIdx++) {
      const cell = cells[cIdx];
      const txt = getCellTextWithDateDetection(cell, sharedStrings);
      if (!txt) continue;

      if (!result.nit) {
        const cleanNumMatch =
          txt.match(/\b(\d{1,3}[.,]?\d{3}[.,]?\d{3}-\d)\b/) ||
          txt.match(/\b(\d{8,11})\b/);
        if (
          cleanNumMatch &&
          !txt.includes("/") &&
          !txt.includes(":") &&
          !/página|usuario|reporte/i.test(txt)
        ) {
          result.nit = txt.trim();
        }
      }

      if (!result.dateTime) {
        const matchDateTime =
          txt.match(/\b\d{2}\/\d{2}\/\d{4}(?:\s+\d{1,2}:\d{2}:\d{2}\s*[ap]\.?\s*m\.?)?/i) ||
          txt.match(/\b\d{4}-\d{2}-\d{2}(?:[ T]\d{2}:\d{2}(?::\d{2})?)?/);
        if (matchDateTime) {
          result.dateTime = matchDateTime[0];
        } else if (/fecha/i.test(txt)) {
          const cleanDate = txt.replace(/fecha[:\s]*/gi, "").trim();
          if (cleanDate.length >= 6) {
            result.dateTime = cleanDate;
          } else if (cIdx + 1 < cells.length) {
            const nextCellText = getCellTextWithDateDetection(cells[cIdx + 1], sharedStrings);
            if (nextCellText) result.dateTime = nextCellText;
          }
        }
      }

      if (!result.usuario) {
        const userPatternMatch = txt.match(/\b[\w.-]+\\[\w.-]+\b/);
        if (userPatternMatch) {
          result.usuario = userPatternMatch[0];
        } else if (/usuario/i.test(txt)) {
          const cleanUser = txt.replace(/usuario[:\s]*/gi, "").trim();
          if (cleanUser.length >= 3) {
            result.usuario = cleanUser;
          } else if (cIdx + 1 < cells.length) {
            const nextCellText = getCellTextWithDateDetection(cells[cIdx + 1], sharedStrings);
            if (nextCellText) result.usuario = nextCellText;
          }
        }
      }

      if (
        !result.company &&
        txt.length > 4 &&
        isNaN(txt) &&
        !/REPORTE|COLUMNARIO|FECHA|USUARIO|P[ÁA]GINA|NOMPLCOL/i.test(txt) &&
        !/\d{2}\/\d{2}\/\d{4}/.test(txt) &&
        !/\b\d{7,12}(-\d)?\b/.test(txt)
      ) {
        result.company = txt;
      }
    }
  }

  return result;
}

function detectTableHeaderRow(xmlDoc, sharedStrings, defaultRow = 18) {
  const sheetDataNode = xmlDoc.getElementsByTagName("sheetData")[0];
  if (!sheetDataNode) return { row: defaultRow, detected: false };

  const rows = Array.from(sheetDataNode.getElementsByTagName("row"));
  for (const row of rows) {
    const rowNum = parseInt(row.getAttribute("r"), 10);
    if (rowNum < 10) continue;

    const cells = Array.from(row.getElementsByTagName("c"));

    let textCellsCount = 0;
    let rowTextCombined = "";

    for (const cell of cells) {
      const txt = getCellRawText(cell, sharedStrings).trim();
      if (txt.length > 0) {
        textCellsCount++;
        rowTextCombined += " " + txt;
      }
    }

    const isMainHeader = textCellsCount >= 2 &&
      /(Codigo|C[ée]dula|Nombre|Empleado|Trabajador|Documento|Doc|Identificaci[oó]n|Concepto|Devengado|Deducido|Neto|Deveng|Deduc|Aport|Total|Incap|Prestac|No\s*opera)/i.test(rowTextCombined);

    if (isMainHeader) {
      return { row: rowNum, detected: true };
    }
  }
  return { row: defaultRow, detected: false };
}

/* ============================================================
    API PÚBLICA
    ============================================================ */

export const analyzeGTNFile = async (file) => {
  const arrayBuffer = await file.arrayBuffer();
  const zip = await JSZip.loadAsync(arrayBuffer);

  const sheetFiles = Object.keys(zip.files).filter((name) =>
    /^xl\/worksheets\/sheet\d+\.xml$/i.test(name)
  );

  let totalMerges = 0;
  const sheetsInfo = [];

  let fileCompany = "";
  let fileNit = "";
  let fileDateTime = "";

  const sharedStrings = await loadSharedStrings(zip);

  // Tipo de reporte detectado: "gtn" (flujo original) o "generic" (NOM714, NOM1571, ...)
  const detected = await detectReportType(zip, sharedStrings);

  for (let i = 0; i < sheetFiles.length; i++) {
    const fileName = sheetFiles[i];
    const xmlText = await zip.files[fileName].async("text");
    const xmlDoc = parseXmlSafe(xmlText, fileName);
    const mergeCells = xmlDoc.getElementsByTagName("mergeCell");

    totalMerges += mergeCells.length;

    const meta = detectMetadataFromSheet(xmlDoc, sharedStrings);
    if (!fileCompany && meta.company) fileCompany = meta.company;
    if (!fileNit && meta.nit) fileNit = meta.nit;
    if (!fileDateTime && meta.dateTime) fileDateTime = meta.dateTime;

    sheetsInfo.push({
      name: `Hoja ${i + 1}`,
      file: fileName,
      merges: mergeCells.length,
    });
  }

  return {
    zip,
    sheetFiles,
    sheetNames: sheetsInfo.map((s) => s.name),
    sheetsInfo,
    mergesCount: totalMerges,
    reportType: detected.type,
    reportCode: detected.reportCode,
    metadata: {
      empresa: fileCompany || "EMPRESA DESCONOCIDA",
      nit: fileNit || "NIT NO ENCONTRADO",
      fecha: fileDateTime || "FECHA NO ENCONTRADA",
    },
  };
};

/**
 * options.mode:
 *   "auto"    (por defecto) -> detecta el tipo de archivo
 *   "gtn"     -> fuerza el flujo original de columnarios GTN
 *   "generic" -> fuerza el flujo genérico (NOM714, NOM1571, ...)
 */
export const processExcelWithJSZip = async (file, options = {}) => {
  const arrayBuffer = await file.arrayBuffer();
  const zip = await JSZip.loadAsync(arrayBuffer);

  const sharedStrings = await loadSharedStrings(zip);

  const mode = options.mode || "auto";
  const reportType =
    mode === "auto" ? (await detectReportType(zip, sharedStrings)).type : mode;

  if (reportType === "generic") {
    await processGenericReport(zip, sharedStrings);
    zip.__reportType = "generic";
    zip.extractedMetadata = { empresa: "", nit: "", fecha: "", usuario: "" };
    return zip;
  }

  zip.__reportType = "gtn";

  await ensureCenteredHeaderStyle(zip);
  await ensureCenterContinuousStyle(zip);

  const sheetFiles = Object.keys(zip.files).filter((name) =>
    /^xl\/worksheets\/sheet\d+\.xml$/i.test(name)
  );

  let totalProcessed = 0;

  let globalCompany = "";
  let globalNit = "";
  let globalDateTime = "";
  let globalUsuario = "";

  const parsedSheets = [];

  for (const sheetFile of sheetFiles) {
    const xmlText = await zip.files[sheetFile].async("text");
    const xmlDoc = parseXmlSafe(xmlText, sheetFile);

    const meta = detectMetadataFromSheet(xmlDoc, sharedStrings);
    if (!globalCompany && meta.company) globalCompany = meta.company;
    if (!globalNit && meta.nit) globalNit = meta.nit;
    if (!globalDateTime && meta.dateTime) globalDateTime = meta.dateTime;
    if (!globalUsuario && meta.usuario) globalUsuario = meta.usuario;

    const headerDetection = detectTableHeaderRow(xmlDoc, sharedStrings, 18);
    const tableHeaderRow = headerDetection.row;
    const tableHeaderDetected = headerDetection.detected;

    parsedSheets.push({ sheetFile, xmlDoc, tableHeaderRow, tableHeaderDetected });
  }

  for (const { sheetFile, xmlDoc, tableHeaderRow, tableHeaderDetected } of parsedSheets) {
    const mergeCellsNode = xmlDoc.getElementsByTagName("mergeCells")[0];

    // Grupos de encabezado (categorías tipo DEVENGO/DEDUCCION/NO OPERA, o
    // cualquier otro nombre/cantidad) detectados a partir de los propios
    // mergeCell del archivo, sin depender de texto ni cantidad fija.
    // Se usan luego en cleanEmptyDataColumns para reubicar la etiqueta de
    // la categoría si su columna ancla original queda vacía y se elimina,
    // pero otras columnas del mismo grupo sí sobreviven.
    const headerGroups = [];

    if (mergeCellsNode) {
      const mergeCells = Array.from(mergeCellsNode.getElementsByTagName("mergeCell"));

      for (const mergeCell of mergeCells) {
        const ref = mergeCell.getAttribute("ref");
        if (!ref) continue;

        const parts = ref.split(":");
        if (parts.length !== 2) continue;

        const start = decodeCell(parts[0]);
        const end = decodeCell(parts[1]);

        if (end.col > start.col && Math.abs(start.row - tableHeaderRow) <= 2) {
          headerGroups.push({ row: start.row, startCol: start.col, endCol: end.col });
        }

        const newRefStart = `${numberToColumn(start.col)}${start.row}`;
        const newRefEnd = `${numberToColumn(end.col)}${end.row}`;
        mergeCell.setAttribute("ref", `${newRefStart}:${newRefEnd}`);

        const sourceCell = findOrCreateCell(xmlDoc, start.row, start.col);
        if (!sourceCell) continue;

        const targetCol = start.col;
        const contentClone = sourceCell.cloneNode(true);

        for (let r = start.row; r <= end.row; r++) {
          for (let c = start.col; c <= end.col; c++) {
            const cell = findOrCreateCell(xmlDoc, r, c);

            if (sourceCell.hasAttribute("s")) {
              cell.setAttribute("s", sourceCell.getAttribute("s"));
            }

            while (cell.firstChild) {
              cell.removeChild(cell.firstChild);
            }
            cell.removeAttribute("t");

            if (c === targetCol && r === start.row) {
              copyCellContent(contentClone, cell);
            }
          }
        }

        totalProcessed++;
      }

      mergeCellsNode.parentNode.removeChild(mergeCellsNode);
    }

    forceHeaderElements(
      xmlDoc,
      sharedStrings,
      globalCompany,
      globalNit,
      globalDateTime,
      globalUsuario,
      tableHeaderRow,
      tableHeaderDetected
    );

    const resolvedGroups = cleanEmptyDataColumns(xmlDoc, sharedStrings, tableHeaderRow, headerGroups);

    applyCenteredHeadersToTable(xmlDoc, tableHeaderRow, sharedStrings);

    applyCenterContinuousToHeaderGroups(xmlDoc, resolvedGroups, zip.__centerContinuousStyleIndex);

    adjustHeaderRowsHeight(xmlDoc);
    applyColumnWidths(xmlDoc, sharedStrings);

    const serializer = new XMLSerializer();
    const newXmlText = serializer.serializeToString(xmlDoc);

    zip.file(sheetFile, newXmlText);
  }

  await adjustDrawings(zip);

  zip.__gtnProcessedMerges = totalProcessed;

  zip.extractedMetadata = {
    empresa: globalCompany || "EMPRESA DESCONOCIDA",
    nit: globalNit ? globalNit.replace(/[^0-9.-]/g, "").trim() : "NIT NO ENCONTRADO",
    fecha: globalDateTime
      ? globalDateTime.replace(/^fecha[:\s]*/i, "").trim()
      : "FECHA NO ENCONTRADA",
    usuario: globalUsuario
      ? globalUsuario.replace(/^usuario[:\s]*/i, "").trim()
      : "novacloud\\sol-dpreciado",
  };

  return zip;
};

export const downloadProcessedExcel = async (zip, originalFileName) => {
  if (!zip) {
    throw new Error("No existe un archivo procesado.");
  }

  const baseName = originalFileName.replace(/\.[^/.]+$/, "");
  const newFileName = `${baseName}_Descombinado.xlsx`;

  const blob = await zip.generateAsync({
    type: "blob",
    compression: "DEFLATE",
    compressionOptions: {
      level: 6,
    },
  });

  const url = window.URL.createObjectURL(blob);
  const link = document.createElement("a");

  link.href = url;
  link.download = newFileName;

  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);

  window.URL.revokeObjectURL(url);
};

/* ============================================================
    FUNCIONES INTERNAS ACTUALIZADAS (flujo GTN original)
    ============================================================ */

async function ensureCenteredHeaderStyle(zip) {
  const stylesPath = "xl/styles.xml";
  if (!zip.files[stylesPath]) return;

  const stylesText = await zip.files[stylesPath].async("text");
  const stylesDoc = parseXmlSafe(stylesText, stylesPath);

  let cellXfs = stylesDoc.getElementsByTagName("cellXfs")[0];
  let centeredStyleIndex = -1;
  const xfs = stylesDoc.getElementsByTagName("xf");

  for (let i = 0; i < xfs.length; i++) {
    const align = xfs[i].getElementsByTagName("alignment")[0];
    if (align && align.getAttribute("horizontal") === "center") {
      centeredStyleIndex = i;
      break;
    }
  }

  if (centeredStyleIndex === -1 && cellXfs) {
    const newXf = stylesDoc.createElementNS(cellXfs.namespaceURI, "xf");
    newXf.setAttribute("numFmtId", "0");
    newXf.setAttribute("fontId", "0");
    newXf.setAttribute("fillId", "0");
    newXf.setAttribute("borderId", "0");
    newXf.setAttribute("xfId", "0");
    newXf.setAttribute("applyAlignment", "1");

    const newAlignment = stylesDoc.createElementNS(cellXfs.namespaceURI, "alignment");
    newAlignment.setAttribute("horizontal", "center");
    newAlignment.setAttribute("vertical", "center");
    newXf.appendChild(newAlignment);

    cellXfs.appendChild(newXf);
    centeredStyleIndex = cellXfs.getElementsByTagName("xf").length - 1;
    cellXfs.setAttribute("count", centeredStyleIndex + 1);
  }

  zip.__centeredStyleIndex = centeredStyleIndex !== -1 ? centeredStyleIndex : 1;

  const serializer = new XMLSerializer();
  zip.file(stylesPath, serializer.serializeToString(stylesDoc));
}

/**
 * Crea (o reutiliza si ya existe) un estilo de celda con alineación
 * horizontal "centerContinuous" ("centrar en la selección" de Excel).
 * A diferencia de "center", este estilo hace que el texto de la celda
 * se vea centrado visualmente a lo largo de todas las celdas vecinas
 * vacías que compartan el mismo estilo — sin necesidad de volver a
 * combinar celdas. Es justo lo que necesitamos para que cada categoría
 * (DEVENGO/DEDUCCION/NO OPERA o las que sean) se vea centrada sobre sus
 * columnas de datos aunque ya no estén combinadas.
 */
async function ensureCenterContinuousStyle(zip) {
  const stylesPath = "xl/styles.xml";
  if (!zip.files[stylesPath]) return;

  const stylesText = await zip.files[stylesPath].async("text");
  const stylesDoc = parseXmlSafe(stylesText, stylesPath);

  const cellXfs = stylesDoc.getElementsByTagName("cellXfs")[0];
  let centerContinuousIndex = -1;
  const xfs = stylesDoc.getElementsByTagName("xf");

  for (let i = 0; i < xfs.length; i++) {
    const align = xfs[i].getElementsByTagName("alignment")[0];
    if (align && align.getAttribute("horizontal") === "centerContinuous") {
      centerContinuousIndex = i;
      break;
    }
  }

  if (centerContinuousIndex === -1 && cellXfs) {
    // Reutiliza fuente/relleno/borde del MISMO estilo gris que ya usa
    // applyCenteredHeadersToTable (índice "1"), para que la categoría
    // se vea igual de gris que el resto del encabezado — solo cambia
    // la alineación horizontal a "centerContinuous".
    // OJO: el índice "1" que usan las celdas (atributo s="1") se refiere
    // a la posición dentro de <cellXfs>, no a todos los <xf> del archivo
    // (que también incluyen <cellStyleXfs>, que va antes). Por eso hay
    // que tomar el xf de referencia de cellXfs directamente.
    const cellXfsList = cellXfs.getElementsByTagName("xf");
    const referenceXf = cellXfsList[1] || null;

    const newXf = stylesDoc.createElementNS(cellXfs.namespaceURI, "xf");
    newXf.setAttribute("numFmtId", referenceXf ? referenceXf.getAttribute("numFmtId") || "0" : "0");
    newXf.setAttribute("fontId", referenceXf ? referenceXf.getAttribute("fontId") || "0" : "0");
    newXf.setAttribute("fillId", referenceXf ? referenceXf.getAttribute("fillId") || "0" : "0");
    newXf.setAttribute("borderId", referenceXf ? referenceXf.getAttribute("borderId") || "0" : "0");
    newXf.setAttribute("xfId", "0");
    if (referenceXf && referenceXf.getAttribute("applyFont")) newXf.setAttribute("applyFont", referenceXf.getAttribute("applyFont"));
    if (referenceXf && referenceXf.getAttribute("applyFill")) newXf.setAttribute("applyFill", referenceXf.getAttribute("applyFill"));
    if (referenceXf && referenceXf.getAttribute("applyBorder")) newXf.setAttribute("applyBorder", referenceXf.getAttribute("applyBorder"));
    newXf.setAttribute("applyAlignment", "1");

    const referenceAlignment = referenceXf ? referenceXf.getElementsByTagName("alignment")[0] : null;

    const newAlignment = stylesDoc.createElementNS(cellXfs.namespaceURI, "alignment");
    newAlignment.setAttribute("horizontal", "centerContinuous");
    newAlignment.setAttribute("vertical", referenceAlignment ? referenceAlignment.getAttribute("vertical") || "center" : "center");
    if (referenceAlignment && referenceAlignment.getAttribute("wrapText")) {
      newAlignment.setAttribute("wrapText", referenceAlignment.getAttribute("wrapText"));
    }
    if (referenceAlignment && referenceAlignment.getAttribute("readingOrder")) {
      newAlignment.setAttribute("readingOrder", referenceAlignment.getAttribute("readingOrder"));
    }
    newXf.appendChild(newAlignment);

    cellXfs.appendChild(newXf);
    centerContinuousIndex = cellXfsList.length - 1;
    cellXfs.setAttribute("count", centerContinuousIndex + 1);
  }

  zip.__centerContinuousStyleIndex = centerContinuousIndex !== -1 ? centerContinuousIndex : null;

  const serializer = new XMLSerializer();
  zip.file(stylesPath, serializer.serializeToString(stylesDoc));
}

/**
 * Aplica el estilo "centerContinuous" a las columnas que le quedaron a cada
 * grupo de encabezado (categoría) DESPUÉS de eliminar columnas vacías y
 * renumerar. Se ejecuta después de applyCenteredHeadersToTable a propósito,
 * para que el centrado-a-lo-largo pise el centrado simple que esa función
 * ya aplicó sobre esas mismas celdas.
 */
function applyCenterContinuousToHeaderGroups(xmlDoc, resolvedGroups, styleIndex) {
  if (!resolvedGroups || resolvedGroups.length === 0) return;
  if (styleIndex === undefined || styleIndex === null) return;

  for (const group of resolvedGroups) {
    if (group.endCol <= group.startCol) continue; // una sola columna no necesita "centrar a lo largo"

    for (let c = group.startCol; c <= group.endCol; c++) {
      const cell = findOrCreateCell(xmlDoc, group.row, c);
      if (cell) {
        cell.setAttribute("s", String(styleIndex));
      }
    }
  }
}

function applyCenteredHeadersToTable(xmlDoc, tableHeaderRow, sharedStrings) {
  const sheetData = xmlDoc.getElementsByTagName("sheetData")[0];
  if (!sheetData) return;

  const rows = Array.from(sheetData.getElementsByTagName("row"));
  for (const row of rows) {
    const rowNum = parseInt(row.getAttribute("r"), 10);

    const isTableHeader = rowNum === tableHeaderRow;
    const isCategoryHeader = rowNum >= tableHeaderRow - 2 && rowNum < tableHeaderRow;

    if (isTableHeader || isCategoryHeader) {
      const cells = Array.from(row.getElementsByTagName("c"));
      for (const cell of cells) {
        const ref = cell.getAttribute("r");
        if (!ref) continue;
        const { col } = decodeCell(ref);

        if (col <= 1) continue;

        if (isTableHeader) {
          cell.setAttribute("s", "1");
        } else if (isCategoryHeader) {
          const text = getCellRawText(cell, sharedStrings).trim();
          // Mantiene cada categoría superior exactamente en su celda individual separada,
          // aplicándole el estilo centrado sin forzar agrupaciones automáticas de ancho.
          if (text.length > 0) {
            cell.setAttribute("s", "1");
          }
        }
      }
    }
  }
}

async function adjustDrawings(zip) {
  const drawingFiles = Object.keys(zip.files).filter((name) =>
    /^xl\/drawings\/drawing\d+\.xml$/i.test(name)
  );

  if (drawingFiles.length === 0) return;

  const serializer = new XMLSerializer();

  for (const drawingFile of drawingFiles) {
    const xmlText = await zip.files[drawingFile].async("text");
    const xmlDoc = parseXmlSafe(xmlText, drawingFile);

    const twoCellAnchors = Array.from(xmlDoc.getElementsByTagName("xdr:twoCellAnchor"));

    twoCellAnchors.forEach((anchor, idx) => {
      if (idx > 0) return;

      const fromNode = anchor.getElementsByTagName("xdr:from")[0];
      const toNode = anchor.getElementsByTagName("xdr:to")[0];
      if (!fromNode || !toNode) return;

      const fromCol = fromNode.getElementsByTagName("xdr:col")[0];
      const fromRow = fromNode.getElementsByTagName("xdr:row")[0];
      const toCol = toNode.getElementsByTagName("xdr:col")[0];
      const toRow = toNode.getElementsByTagName("xdr:row")[0];

      if (fromCol) fromCol.textContent = "1";
      if (fromRow) fromRow.textContent = "1";
      if (toCol) toCol.textContent = "2";
      if (toRow) toRow.textContent = "5";
    });

    const newXmlText = serializer.serializeToString(xmlDoc);
    zip.file(drawingFile, newXmlText);
  }
}

function copyCellContent(sourceCell, targetCell) {
  while (targetCell.firstChild) {
    targetCell.removeChild(targetCell.firstChild);
  }

  if (sourceCell.hasAttribute("t")) {
    targetCell.setAttribute("t", sourceCell.getAttribute("t"));
  } else {
    targetCell.removeAttribute("t");
  }

  const childNodes = Array.from(sourceCell.childNodes);
  for (const child of childNodes) {
    targetCell.appendChild(child.cloneNode(true));
  }
}

function forceHeaderElements(
  xmlDoc,
  sharedStrings,
  globalCompany,
  globalNit,
  globalDateTime,
  globalUsuario,
  tableHeaderRow,
  tableHeaderDetected
) {
  const sheetData = xmlDoc.getElementsByTagName("sheetData")[0];
  if (!sheetData) return;

  const safeLimitRow = Math.min(17, Math.max(0, tableHeaderRow - 1));

  const setCalibriBoldInlineText = (cell, text) => {
    cell.setAttribute("t", "inlineStr");
    const isNode = xmlDoc.createElementNS(sheetData.namespaceURI, "is");
    const rNode = xmlDoc.createElementNS(sheetData.namespaceURI, "r");
    const rPrNode = xmlDoc.createElementNS(sheetData.namespaceURI, "rPr");

    const rFontNode = xmlDoc.createElementNS(sheetData.namespaceURI, "rFont");
    rFontNode.setAttribute("val", "Calibri");
    const bNode = xmlDoc.createElementNS(sheetData.namespaceURI, "b");

    rPrNode.appendChild(rFontNode);
    rPrNode.appendChild(bNode);
    rNode.appendChild(rPrNode);

    const tNode = xmlDoc.createElementNS(sheetData.namespaceURI, "t");
    tNode.textContent = text;
    rNode.appendChild(tNode);

    while (cell.firstChild) {
      cell.removeChild(cell.firstChild);
    }

    isNode.appendChild(rNode);
    cell.appendChild(isNode);
  };

  const rows = Array.from(sheetData.getElementsByTagName("row"));

  for (const row of rows) {
    const rowNum = parseInt(row.getAttribute("r"), 10);
    if (rowNum >= 1 && rowNum <= 17) {
      const hSize = rowNum <= 9 ? "14" : "6";
      row.setAttribute("ht", hSize);
      row.setAttribute("customHeight", "1");

      if (tableHeaderDetected && rowNum <= safeLimitRow) {
        const cells = Array.from(row.getElementsByTagName("c"));
        for (const cell of cells) {
          const ref = cell.getAttribute("r");
          if (!ref) continue;
          const decoded = decodeCell(ref);

          if (decoded.col >= 4) {
            const cellText = getCellRawText(cell, sharedStrings);
            const looksLikeRealTableHeader =
              /Codigo|C[ée]dula|Nombre|Empleado|Trabajador|Documento|Doc|Identificaci[oó]n|Concepto|Devengado|Deducido|Neto|Deveng|Deduc|Aport|Total|Incap|Prestac|No\s*opera/i.test(
                cellText
              );

            if (!looksLikeRealTableHeader) {
              row.removeChild(cell);
            }
          }
        }
      }
    }
  }

  const companyName = globalCompany ? String(globalCompany).trim() : "EMPRESA DESCONOCIDA";
  const nitValue = globalNit
    ? String(globalNit).replace(/[^0-9.-]/g, "").trim()
    : "(Verificar archivo original)";

  let dateTimeValue = globalDateTime ? String(globalDateTime).replace(/^fecha[:\s]*/i, "").trim() : "";

  if (!dateTimeValue || dateTimeValue.includes("FECHA NO ENCONTRADA") || dateTimeValue.length < 6) {
    const today = new Date();
    dateTimeValue = `${String(today.getDate()).padStart(2, "0")}/${String(
      today.getMonth() + 1
    ).padStart(2, "0")}/${today.getFullYear()}`;
  }

  const usuarioValue = globalUsuario
    ? String(globalUsuario).replace(/^usuario[:\s]*/i, "").trim()
    : "novacloud\\sol-dpreciado";

  const leftConfigs = [
    { row: 2, text: "REPORTE COLUMNARIO" },
    { row: 3, text: companyName },
    { row: 4, text: nitValue },
    { row: 6, text: "GTN COLUMNARIO" },
  ];

  for (const config of leftConfigs) {
    const cell = findOrCreateCell(xmlDoc, config.row, 4);
    setCalibriBoldInlineText(cell, config.text);
  }

  const rightConfigs = [
    { row: 2, label: "Fecha:", val: dateTimeValue },
    { row: 4, label: "Usuario:", val: usuarioValue },
    { row: 5, label: "Reporte:", val: "NOMPLCOL" },
    { row: 8, label: "Página:", val: "1" },
  ];

  for (const config of rightConfigs) {
    const lblCell = findOrCreateCell(xmlDoc, config.row, 5);
    setCalibriBoldInlineText(lblCell, config.label);

    if (config.val !== "") {
      const valCell = findOrCreateCell(xmlDoc, config.row, 6);
      setCalibriBoldInlineText(valCell, config.val);
    }
  }
}

function excelSerialToDateTime(serial) {
  const utc_days = Math.floor(serial - 25569);
  const utc_value = utc_days * 86400;
  const fractional_day = serial - Math.floor(serial);
  let total_seconds = Math.round(fractional_day * 86400);

  const hours = Math.floor(total_seconds / 3600);
  total_seconds %= 3600;
  const minutes = Math.floor(total_seconds / 60);
  const seconds = total_seconds % 60;

  const date_info = new Date(utc_value * 1000);
  const day = String(date_info.getUTCDate()).padStart(2, "0");
  const month = String(date_info.getUTCMonth() + 1).padStart(2, "0");
  const year = date_info.getUTCFullYear();

  const hour12 = hours % 12 === 0 ? 12 : hours % 12;
  const ampm = hours >= 12 ? "p. m." : "a. m.";

  const timeStr = `${hour12}:${String(minutes).padStart(2, "0")}:${String(seconds).padStart(
    2,
    "0"
  )} ${ampm}`;

  if (fractional_day > 0) {
    return `${day}/${month}/${year} ${timeStr}`;
  }
  return `${day}/${month}/${year}`;
}

function adjustHeaderRowsHeight(xmlDoc) {
  const sheetData = xmlDoc.getElementsByTagName("sheetData")[0];
  if (!sheetData) return;

  const rows = Array.from(sheetData.getElementsByTagName("row"));

  for (const row of rows) {
    const rowNum = parseInt(row.getAttribute("r"), 10);

    if (rowNum >= 10 && rowNum <= 17) {
      row.setAttribute("ht", "5");
      row.setAttribute("customHeight", "1");
    }
  }
}

/**
 * Reubica la etiqueta de cada grupo de encabezado (categoría) cuando su
 * columna ancla original (la primera del rango combinado) va a ser
 * eliminada por estar vacía, pero otras columnas del mismo grupo sí
 * sobreviven. No depende del texto ni de la cantidad de categorías: usa
 * únicamente los rangos capturados de los mergeCell originales.
 *
 * Debe llamarse ANTES de que se borren/renumeren las celdas, usando el
 * mismo criterio de "columna activa" que luego construye colMap.
 */
function realignHeaderGroupLabels(xmlDoc, headerGroups, activeCols) {
  if (!headerGroups || headerGroups.length === 0) return;

  for (const group of headerGroups) {
    const survivors = [];
    for (let c = group.startCol; c <= group.endCol; c++) {
      if (activeCols.has(c)) survivors.push(c);
    }

    if (survivors.length === 0) continue; // toda la categoría desapareció, nada que reubicar

    const newAnchorCol = Math.min(...survivors);
    if (newAnchorCol === group.startCol) continue; // el ancla original ya sobrevive, no hay nada que mover

    const oldAnchorCell = findOrCreateCell(xmlDoc, group.row, group.startCol);
    const newAnchorCell = findOrCreateCell(xmlDoc, group.row, newAnchorCol);
    if (!oldAnchorCell || !newAnchorCell) continue;

    while (newAnchorCell.firstChild) {
      newAnchorCell.removeChild(newAnchorCell.firstChild);
    }
    if (oldAnchorCell.hasAttribute("t")) {
      newAnchorCell.setAttribute("t", oldAnchorCell.getAttribute("t"));
    } else {
      newAnchorCell.removeAttribute("t");
    }
    const childNodes = Array.from(oldAnchorCell.childNodes);
    for (const child of childNodes) {
      newAnchorCell.appendChild(child.cloneNode(true));
    }

    while (oldAnchorCell.firstChild) {
      oldAnchorCell.removeChild(oldAnchorCell.firstChild);
    }
    oldAnchorCell.removeAttribute("t");
  }
}

/**
 * Elimina las columnas de datos vacías y re-numera las columnas restantes.
 *
 * FIX: las cabeceras de categoría (Apellido 2 / DEVENGO / DEDUCCION / NO OPERA)
 * viven 2 filas por encima de tableHeaderRow (ver applyCenteredHeadersToTable).
 * Antes, el remapeo de columnas solo se aplicaba a partir de tableHeaderRow,
 * así que esas filas de categoría nunca se re-numeraban cuando se eliminaban
 * columnas vacías más abajo, y quedaban desalineadas respecto a las columnas
 * reales de la tabla. Ahora se remapean también, usando el mismo colMap.
 *
 * FIX 2: además, si la columna ancla de un grupo de categoría (headerGroups)
 * queda vacía y se elimina, pero otras columnas de ese mismo grupo sobreviven,
 * la etiqueta de la categoría se reubica en la nueva primera columna viva del
 * grupo antes de calcular colMap, para que no desaparezca ni quede
 * desalineada sin importar cuántas categorías tenga la tabla ni cómo se llamen.
 */
function cleanEmptyDataColumns(xmlDoc, sharedStrings, tableHeaderRow = 18, headerGroups = []) {
  const sheetData = xmlDoc.getElementsByTagName("sheetData")[0];
  if (!sheetData) return [];

  const rows = Array.from(sheetData.getElementsByTagName("row"));
  if (rows.length === 0) return [];

  const categoryHeaderStartRow = tableHeaderRow - 2;

  const activeCols = new Set();

  // La detección de columnas activas se sigue basando solo en datos + fila de tabla.
  for (const row of rows) {
    const rowNum = parseInt(row.getAttribute("r"), 10);
    if (rowNum < tableHeaderRow) continue;

    const cells = Array.from(row.getElementsByTagName("c"));

    for (const cell of cells) {
      const ref = cell.getAttribute("r");
      if (!ref) continue;

      const { col } = decodeCell(ref);
      if (col < 2) continue;

      const text = getCellRawText(cell, sharedStrings);
      const cleanText = text ? text.trim() : "";

      if (cleanText.length > 0) {
        activeCols.add(col);
      }
    }
  }

  if (activeCols.size === 0) {
    for (let c = 2; c <= 30; c++) activeCols.add(c);
  }

  realignHeaderGroupLabels(xmlDoc, headerGroups, activeCols);

  const sortedCols = Array.from(activeCols).sort((a, b) => a - b);
  const colMap = {};

  sortedCols.forEach((oldCol, index) => {
    colMap[oldCol] = index + 2;
  });

  // Traduce cada grupo de encabezado (categoría) a su rango de columnas YA
  // renumerado, para que quien llame pueda aplicarle el estilo "centrar en
  // la selección" sobre las columnas reales que le quedaron, sin importar
  // cuántas categorías haya ni cuántas columnas perdió cada una.
  const resolvedGroups = [];
  for (const group of headerGroups) {
    const newCols = [];
    for (let c = group.startCol; c <= group.endCol; c++) {
      if (colMap[c]) newCols.push(colMap[c]);
    }
    if (newCols.length > 0) {
      resolvedGroups.push({
        row: group.row,
        startCol: Math.min(...newCols),
        endCol: Math.max(...newCols),
      });
    }
  }

  // El remapeo/limpieza ahora arranca en categoryHeaderStartRow, no en tableHeaderRow,
  // para que las etiquetas de categoría se muevan junto con sus columnas de datos.
  for (const row of rows) {
    const rowNum = parseInt(row.getAttribute("r"), 10);
    if (rowNum < categoryHeaderStartRow) continue;

    const cells = Array.from(row.getElementsByTagName("c"));

    for (const cell of cells) {
      const ref = cell.getAttribute("r");
      if (!ref) continue;

      const { col } = decodeCell(ref);
      if (col < 2) continue;

      if (!colMap[col]) {
        row.removeChild(cell);
      } else {
        const newCol = colMap[col];
        const newRef = `${numberToColumn(newCol)}${rowNum}`;
        cell.setAttribute("r", newRef);
      }
    }

    const updatedCells = Array.from(row.getElementsByTagName("c"));
    updatedCells.sort((a, b) => {
      const colA = decodeCell(a.getAttribute("r")).col;
      const colB = decodeCell(b.getAttribute("r")).col;
      return colA - colB;
    });

    for (const cell of updatedCells) {
      row.appendChild(cell);
    }
  }

  return resolvedGroups;
}

function columnToNumber(column) {
  let result = 0;
  for (let i = 0; i < column.length; i++) {
    result = result * 26 + column.charCodeAt(i) - 64;
  }
  return result;
}

function numberToColumn(number) {
  let result = "";
  while (number > 0) {
    const remainder = (number - 1) % 26;
    result = String.fromCharCode(65 + remainder) + result;
    number = Math.floor((number - 1) / 26);
  }
  return result;
}

function decodeCell(address) {
  const match = address.match(/^([A-Z]+)(\d+)$/i);
  if (!match) {
    return { row: 1, col: 1 };
  }
  return {
    row: parseInt(match[2], 10),
    col: columnToNumber(match[1].toUpperCase()),
  };
}

function findOrCreateCell(xmlDoc, rowNum, colNum) {
  const sheetData = xmlDoc.getElementsByTagName("sheetData")[0];
  if (!sheetData) return null;

  let rowNode = null;
  const rows = sheetData.getElementsByTagName("row");

  for (let i = 0; i < rows.length; i++) {
    if (parseInt(rows[i].getAttribute("r"), 10) === rowNum) {
      rowNode = rows[i];
      break;
    }
  }

  if (!rowNode) {
    rowNode = xmlDoc.createElementNS(sheetData.namespaceURI, "row");
    rowNode.setAttribute("r", rowNum);
    sheetData.appendChild(rowNode);
  }

  const targetRef = `${numberToColumn(colNum)}${rowNum}`;
  const cells = rowNode.getElementsByTagName("c");

  for (let i = 0; i < cells.length; i++) {
    if (cells[i].getAttribute("r") === targetRef) {
      return cells[i];
    }
  }

  const newCell = xmlDoc.createElementNS(sheetData.namespaceURI, "c");
  newCell.setAttribute("r", targetRef);

  let inserted = false;
  for (let i = 0; i < cells.length; i++) {
    const currentRef = cells[i].getAttribute("r");
    const currentCol = decodeCell(currentRef).col;

    if (currentCol > colNum) {
      rowNode.insertBefore(newCell, cells[i]);
      inserted = true;
      break;
    }
  }

  if (!inserted) {
    rowNode.appendChild(newCell);
  }

  return newCell;
}

function applyColumnWidths(xmlDoc, sharedStrings) {
  const worksheet = xmlDoc.getElementsByTagName("worksheet")[0];
  const sheetData = xmlDoc.getElementsByTagName("sheetData")[0];
  if (!worksheet || !sheetData) return;

  let colsNode = xmlDoc.getElementsByTagName("cols")[0];
  if (!colsNode) {
    colsNode = xmlDoc.createElementNS(worksheet.namespaceURI, "cols");
    worksheet.insertBefore(colsNode, sheetData);
  } else {
    while (colsNode.firstChild) {
      colsNode.removeChild(colsNode.firstChild);
    }
  }

  const colWidths = {};
  colWidths[1] = 1;

  const rows = Array.from(sheetData.getElementsByTagName("row"));

  for (const row of rows) {
    const cells = Array.from(row.getElementsByTagName("c"));

    for (const cell of cells) {
      const ref = cell.getAttribute("r");
      if (!ref) continue;

      const { col } = decodeCell(ref);
      if (col === 1) continue;

      const textLen = getCellRawText(cell, sharedStrings).length;

      const minW = col === 4 ? 38 : col === 5 ? 15 : col === 6 ? 28 : 18;
      const calculatedWidth = Math.min(Math.max(textLen + 6, minW), 45);

      if (!colWidths[col] || calculatedWidth > colWidths[col]) {
        colWidths[col] = calculatedWidth;
      }
    }
  }

  Object.keys(colWidths).forEach((colIndex) => {
    const w = colWidths[colIndex];
    const colNode = xmlDoc.createElementNS(worksheet.namespaceURI, "col");
    colNode.setAttribute("min", colIndex);
    colNode.setAttribute("max", colIndex);
    colNode.setAttribute("width", w);
    colNode.setAttribute("customWidth", "1");
    colsNode.appendChild(colNode);
  });
}