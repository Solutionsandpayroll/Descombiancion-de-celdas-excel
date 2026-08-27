import JSZip from "jszip";

/* ============================================================
   HELPERS DE PARSEO / LECTURA (compartidos, para evitar
   duplicación entre analyzeGTNFile y processExcelWithJSZip)
   ============================================================ */

// FIX #6: valida que el XML se haya parseado correctamente y no
// contenga un nodo <parsererror>. Antes se ignoraba silenciosamente
// cualquier XML corrupto y el proceso seguía con un DOM vacío/roto.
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

// FIX #7: ahora distingue explícitamente t="s" (shared string),
// t="str" (resultado de fórmula, ya es texto), t="b" (booleano) y
// t="n" / sin atributo (numérico). Antes solo se contemplaba "s" y
// todo lo demás se trataba igual, lo que podía dar valores erróneos
// para fórmulas y booleanos.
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
  // t === "str" (fórmula) y t === "n"/sin atributo (número) ya vienen
  // como texto plano en <v>, no requieren transformación adicional aquí.

  return val;
}

// FIX #3: la auto-conversión a fecha ahora SOLO se aplica a celdas
// genuinamente numéricas (sin atributo "t" o t="n"). Antes se aplicaba
// también a shared strings / texto que simplemente "parecía" un número
// en el rango 30000-60000 (ej. un salario o un consecutivo), lo que
// los convertía incorrectamente en fechas.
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

// FIX #8: lógica de detección de empresa/NIT/fecha extraída a una
// única función compartida (antes estaba duplicada casi idéntica en
// analyzeGTNFile y processExcelWithJSZip, con riesgo de que ambas
// copias se desincronizaran).
function detectMetadataFromSheet(xmlDoc, sharedStrings) {
  const sheetDataNode = xmlDoc.getElementsByTagName("sheetData")[0];

  const result = { company: "", nit: "", dateTime: "" };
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
          txt.match(/\b\d{2}\/\d{2}\/\d{4}\b/) || txt.match(/\b\d{4}-\d{2}-\d{2}\b/);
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

// Detecta en qué fila empieza la tabla real de datos (encabezados
// como "Codigo", "Nombre", "Cédula", etc.)
function detectTableHeaderRow(xmlDoc, sharedStrings, defaultRow = 18) {
  const sheetDataNode = xmlDoc.getElementsByTagName("sheetData")[0];
  if (!sheetDataNode) return defaultRow;

  const rows = Array.from(sheetDataNode.getElementsByTagName("row"));
  for (const row of rows) {
    const rowNum = parseInt(row.getAttribute("r"), 10);
    const cells = Array.from(row.getElementsByTagName("c"));
    const textContent = cells.map((c) => getCellRawText(c, sharedStrings)).join(" ");

    if (/Codigo|Nombre|Empleado|NO OPERA|Concepto|Cédula|Cedula/i.test(textContent)) {
      return rowNum;
    }
  }
  return defaultRow;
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
    metadata: {
      empresa: fileCompany || "EMPRESA DESCONOCIDA",
      nit: fileNit || "NIT NO ENCONTRADO",
      fecha: fileDateTime || "FECHA NO ENCONTRADA",
    },
  };
};

export const processExcelWithJSZip = async (file) => {
  const arrayBuffer = await file.arrayBuffer();
  const zip = await JSZip.loadAsync(arrayBuffer);

  const sharedStrings = await loadSharedStrings(zip);

  const sheetFiles = Object.keys(zip.files).filter((name) =>
    /^xl\/worksheets\/sheet\d+\.xml$/i.test(name)
  );

  let totalProcessed = 0;

  // FIX #2: PRIMERA PASADA -> se detectan los metadatos globales
  // (empresa / NIT / fecha) recorriendo TODAS las hojas ANTES de
  // modificar nada. Antes se iba llenando "globalCompany/Nit/DateTime"
  // hoja por hoja mientras se procesaba y modificaba cada hoja en el
  // mismo loop, así que si el dato solo estaba en la Hoja 2, la Hoja 1
  // ya se escribía con "EMPRESA DESCONOCIDA" y quedaba inconsistente
  // con el resto del archivo.
  let globalCompany = "";
  let globalNit = "";
  let globalDateTime = "";

  const parsedSheets = [];

  for (const sheetFile of sheetFiles) {
    const xmlText = await zip.files[sheetFile].async("text");
    const xmlDoc = parseXmlSafe(xmlText, sheetFile);

    const meta = detectMetadataFromSheet(xmlDoc, sharedStrings);
    if (!globalCompany && meta.company) globalCompany = meta.company;
    if (!globalNit && meta.nit) globalNit = meta.nit;
    if (!globalDateTime && meta.dateTime) globalDateTime = meta.dateTime;

    const tableHeaderRow = detectTableHeaderRow(xmlDoc, sharedStrings, 18);

    parsedSheets.push({ sheetFile, xmlDoc, tableHeaderRow });
  }

  // SEGUNDA PASADA -> ahora sí se modifica cada hoja, ya con los
  // metadatos globales completos y consistentes en todas las hojas.
  for (const { sheetFile, xmlDoc, tableHeaderRow } of parsedSheets) {
    const mergeCellsNode = xmlDoc.getElementsByTagName("mergeCells")[0];

    if (mergeCellsNode) {
      const mergeCells = Array.from(mergeCellsNode.getElementsByTagName("mergeCell"));

      for (const mergeCell of mergeCells) {
        const ref = mergeCell.getAttribute("ref");
        if (!ref) continue;

        const parts = ref.split(":");
        if (parts.length !== 2) continue;

        const start = decodeCell(parts[0]);
        const end = decodeCell(parts[1]);

        const newRefStart = `${numberToColumn(start.col)}${start.row}`;
        const newRefEnd = `${numberToColumn(end.col)}${end.row}`;
        mergeCell.setAttribute("ref", `${newRefStart}:${newRefEnd}`);

        const sourceCell = findOrCreateCell(xmlDoc, start.row, start.col);
        if (!sourceCell) continue;

        const cellText = getCellRawText(sourceCell, sharedStrings);

        const isHeaderCategoryRow =
          start.row <= 12 && /Deveng|Deduc|Aport|Concept|Total|Incap|Prestac/i.test(cellText);

        const isHorizontalHeaderMerge =
          start.row === end.row && (isHeaderCategoryRow || cellText.length > 0);

        const targetCol = isHorizontalHeaderMerge
          ? Math.floor((start.col + end.col) / 2)
          : start.col;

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

    // Se inyectan los valores globales (ya completos gracias a la
    // primera pasada) en lugar de los individuales por hoja.
    // FIX #1: se pasa tableHeaderRow para no borrar los encabezados
    // reales de la tabla de datos si esta empieza antes de la fila 18.
    forceHeaderElements(
      xmlDoc,
      globalCompany,
      globalNit,
      globalDateTime,
      tableHeaderRow
    );

    cleanEmptyDataColumns(xmlDoc, tableHeaderRow);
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
   FUNCIONES INTERNAS
   ============================================================ */

// FIX #4: antes se reposicionaban TODOS los <xdr:twoCellAnchor> a las
// mismas coordenadas (1,1)-(2,5), lo que hacía que si había más de un
// drawing/imagen en la hoja, todos quedaran apilados exactamente en el
// mismo lugar. Ahora solo se reposiciona el primero (se asume que es
// el logo de encabezado); los demás se dejan intactos para no
// superponerlos. Si tu caso de uso siempre tiene una sola imagen por
// hoja esto no cambia el comportamiento observable.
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
      if (idx > 0) return; // solo se reposiciona el primer drawing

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

// FIX #1: ahora recibe tableHeaderRow y limita el borrado de celdas
// (col >= 4, filas 1-17) para que nunca alcance ni sobrepase la fila
// donde realmente empieza la tabla de datos. Antes, si "Codigo" /
// "Nombre" / "Cédula" aparecían, por ejemplo, en la fila 12, esta
// función igual barría columnas >= 4 hasta la fila 17 y borraba esos
// encabezados reales antes de que cleanEmptyDataColumns los usara.
function forceHeaderElements(xmlDoc, globalCompany, globalNit, globalDateTime, tableHeaderRow) {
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

      // Solo se limpian columnas >= 4 hasta safeLimitRow (nunca hasta
      // o más allá de tableHeaderRow), para no borrar los encabezados
      // reales de la tabla si esta arranca antes de la fila 17.
      if (rowNum <= safeLimitRow) {
        const cells = Array.from(row.getElementsByTagName("c"));
        for (const cell of cells) {
          const ref = cell.getAttribute("r");
          if (!ref) continue;
          const decoded = decodeCell(ref);

          if (decoded.col >= 4) {
            row.removeChild(cell);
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
    { row: 4, label: "Usuario:", val: "novacloud\\sol-dpreciado" },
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

function cleanEmptyDataColumns(xmlDoc, tableHeaderRow = 18) {
  const sheetData = xmlDoc.getElementsByTagName("sheetData")[0];
  if (!sheetData) return;

  const rows = Array.from(sheetData.getElementsByTagName("row"));
  if (rows.length === 0) return;

  const activeCols = new Set();

  for (const row of rows) {
    const rowNum = parseInt(row.getAttribute("r"), 10);
    if (rowNum < tableHeaderRow) continue;

    const cells = Array.from(row.getElementsByTagName("c"));

    for (const cell of cells) {
      const ref = cell.getAttribute("r");
      if (!ref) continue;

      const { col } = decodeCell(ref);
      const valueNode = cell.getElementsByTagName("v")[0];
      const inlineStrNode = cell.getElementsByTagName("is")[0];

      const hasValue = valueNode && valueNode.textContent.trim().length > 0;
      const hasInlineString = inlineStrNode && inlineStrNode.textContent.trim().length > 0;
      const hasDirectText = cell.textContent && cell.textContent.trim().length > 0;

      if (hasValue || hasInlineString || hasDirectText) {
        activeCols.add(col);
      }
    }
  }

  if (activeCols.size === 0) return;

  const sortedCols = Array.from(activeCols).sort((a, b) => a - b);
  const colMap = {};

  sortedCols.forEach((oldCol, index) => {
    colMap[oldCol] = index + 2;
  });

  for (const row of rows) {
    const rowNum = parseInt(row.getAttribute("r"), 10);
    if (rowNum < tableHeaderRow) continue;

    const cells = Array.from(row.getElementsByTagName("c"));

    for (const cell of cells) {
      const ref = cell.getAttribute("r");
      if (!ref) continue;

      const { col } = decodeCell(ref);

      if (!activeCols.has(col)) {
        row.removeChild(cell);
      } else {
        const newCol = colMap[col];
        const newRef = `${numberToColumn(newCol)}${rowNum}`;
        cell.setAttribute("r", newRef);
      }
    }
  }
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

// FIX #5: en lugar de construir un string HTML y asignarlo con
// colsNode.innerHTML (poco fiable sobre nodos XML, ya que innerHTML
// no está garantizado sobre documentos application/xml en todos los
// entornos), ahora se limpian y crean los nodos <col> con
// createElementNS/setAttribute, igual que el resto del archivo.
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

      // FIX #3 (aplicado también aquí): se usa getCellRawText (sin
      // conversión de número a fecha) para calcular el ancho de
      // columna, así un salario o consecutivo entre 30000-60000 ya
      // no infla artificialmente el ancho por convertirse en texto
      // de fecha.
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