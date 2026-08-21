import JSZip from "jszip";

/*
==========================================================
UTILIDADES
==========================================================
*/

const COLUMN_WIDTH = 24;

/*
==========================================================
ANÁLISIS PREVIO DEL ARCHIVO
==========================================================
*/

export const analyzeGTNFile = async (file) => {
  const arrayBuffer = await file.arrayBuffer();
  const zip = await JSZip.loadAsync(arrayBuffer);

  const sheetFiles = Object.keys(zip.files).filter((name) =>
    /^xl\/worksheets\/sheet\d+\.xml$/i.test(name)
  );

  let totalMerges = 0;
  const sheetsInfo = [];

  for (let i = 0; i < sheetFiles.length; i++) {
    const fileName = sheetFiles[i];
    const xmlText = await zip.files[fileName].async("text");
    const parser = new DOMParser();
    const xmlDoc = parser.parseFromString(xmlText, "application/xml");
    const mergeCells = xmlDoc.getElementsByTagName("mergeCell");

    totalMerges += mergeCells.length;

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
  };
};

/*
==========================================================
PROCESAMIENTO DEL EXCEL
==========================================================
*/

export const processExcelWithJSZip = async (file) => {
  const arrayBuffer = await file.arrayBuffer();
  const zip = await JSZip.loadAsync(arrayBuffer);

  const sheetFiles = Object.keys(zip.files).filter((name) =>
    /^xl\/worksheets\/sheet\d+\.xml$/i.test(name)
  );

  let totalProcessed = 0;

  for (const sheetFile of sheetFiles) {
    const xmlText = await zip.files[sheetFile].async("text");
    const parser = new DOMParser();
    const xmlDoc = parser.parseFromString(xmlText, "application/xml");

    /*
    ========================================================
    DESCOMBINAR CELDAS
    ========================================================
    */

    const mergeCellsNode = xmlDoc.getElementsByTagName("mergeCells")[0];

    if (mergeCellsNode) {
      const mergeCells = Array.from(
        mergeCellsNode.getElementsByTagName("mergeCell")
      );

      for (const mergeCell of mergeCells) {
        const ref = mergeCell.getAttribute("ref");
        if (!ref) continue;

        const parts = ref.split(":");
        if (parts.length !== 2) continue;

        const start = decodeCell(parts[0]);
        const end = decodeCell(parts[1]);

        const sourceCell = findOrCreateCell(xmlDoc, start.row, start.col);
        if (!sourceCell) continue;

        const isVerticalMerge = start.col === end.col;

        for (let r = start.row; r <= end.row; r++) {
          for (let c = start.col; c <= end.col; c++) {
            if (r === start.row && c === start.col) continue;

            const targetCell = findOrCreateCell(xmlDoc, r, c);

            if (isVerticalMerge) {
              copyCellContent(sourceCell, targetCell);
            } else {
              targetCell.textContent = "";
              targetCell.removeAttribute("t");
            }

            if (sourceCell.hasAttribute("s")) {
              targetCell.setAttribute("s", sourceCell.getAttribute("s"));
            }
          }
        }

        totalProcessed++;
      }

      mergeCellsNode.parentNode.removeChild(mergeCellsNode);
    }

    /*
    ========================================================
    COMPACTAR COLUMNAS DE LA TABLA INFERIOR
    ========================================================
    */

    cleanEmptyDataColumns(xmlDoc);

    /*
    ========================================================
    COMPACTAR PARTE SUPERIOR
    ========================================================
    */

    adjustHeaderRowsHeight(xmlDoc);

    /*
    ========================================================
    AJUSTAR ANCHO DE COLUMNAS
    ========================================================
    */

    applyColumnWidths(xmlDoc, COLUMN_WIDTH);

    /*
    ========================================================
    GUARDAR XML
    ========================================================
    */

    const serializer = new XMLSerializer();
    const newXmlText = serializer.serializeToString(xmlDoc);
    zip.file(sheetFile, newXmlText);
  }

  await adjustDrawings(zip);

  zip.__gtnProcessedMerges = totalProcessed;

  return zip;
};

/*
==========================================================
DESCARGAR EXCEL
==========================================================
*/

export const downloadProcessedExcel = async (zip, originalFileName) => {
  if (!zip) {
    throw new Error("No existe un archivo procesado.");
  }

  const baseName = originalFileName.replace(/\.[^/.]+$/, "");
  const newFileName = `${baseName}_Descombinado.xlsx`;

  const blob = await zip.generateAsync({
    type: "blob",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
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

/*
==========================================================
AJUSTAR IMÁGENES
==========================================================
*/

async function adjustDrawings(zip) {
  const drawingFiles = Object.keys(zip.files).filter((name) =>
    /^xl\/drawings\/drawing\d+\.xml$/i.test(name)
  );

  if (drawingFiles.length === 0) return;

  const parser = new DOMParser();
  const serializer = new XMLSerializer();

  for (const drawingFile of drawingFiles) {
    const xmlText = await zip.files[drawingFile].async("text");
    const xmlDoc = parser.parseFromString(xmlText, "application/xml");

    const twoCellAnchors = Array.from(
      xmlDoc.getElementsByTagName("xdr:twoCellAnchor")
    );

    for (const anchor of twoCellAnchors) {
      const fromNode = anchor.getElementsByTagName("xdr:from")[0];
      const toNode = anchor.getElementsByTagName("xdr:to")[0];

      if (!fromNode || !toNode) continue;

      const fromCol = fromNode.getElementsByTagName("xdr:col")[0];
      const fromRow = fromNode.getElementsByTagName("xdr:row")[0];

      if (fromCol) fromCol.textContent = "0";
      if (fromRow) fromRow.textContent = "0";

      const toRow = toNode.getElementsByTagName("xdr:row")[0];
      if (toRow) toRow.textContent = "3";

      const fromColOff = fromNode.getElementsByTagName("xdr:colOff")[0];
      const fromRowOff = fromNode.getElementsByTagName("xdr:rowOff")[0];
      const toColOff = toNode.getElementsByTagName("xdr:colOff")[0];
      const toRowOff = toNode.getElementsByTagName("xdr:rowOff")[0];

      if (fromColOff) fromColOff.textContent = "0";
      if (fromRowOff) fromRowOff.textContent = "0";
      if (toColOff) toColOff.textContent = "0";
      if (toRowOff) toRowOff.textContent = "0";
    }

    const newXmlText = serializer.serializeToString(xmlDoc);
    zip.file(drawingFile, newXmlText);
  }
}

/*
==========================================================
COPIAR CONTENIDO DE CELDA
==========================================================
*/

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

/*
==========================================================
AJUSTAR PARTE SUPERIOR
==========================================================
*/

function adjustHeaderRowsHeight(xmlDoc) {
  const sheetData = xmlDoc.getElementsByTagName("sheetData")[0];
  if (!sheetData) return;

  const rows = Array.from(sheetData.getElementsByTagName("row"));

  for (const row of rows) {
    const rowNum = parseInt(row.getAttribute("r"), 10);

    if (rowNum <= 12) {
      const cells = Array.from(row.getElementsByTagName("c"));
      const hasContent = cells.some((cell) => {
        const val = cell.getElementsByTagName("v")[0];
        const inlineStr = cell.getElementsByTagName("is")[0];
        const text = cell.textContent || "";
        return (
          (val && val.textContent.trim().length > 0) ||
          (inlineStr && inlineStr.textContent.trim().length > 0) ||
          text.trim().length > 0
        );
      });

      if (!hasContent) {
        sheetData.removeChild(row);
      } else {
        if (rowNum === 6) {
          row.setAttribute("ht", "30");
        } else {
          row.setAttribute("ht", "15");
        }
        row.setAttribute("customHeight", "1");
      }
    }
  }
}

/*
==========================================================
COMPACTAR COLUMNAS VACÍAS EN LA TABLA DE ABAJO
==========================================================
*/

function cleanEmptyDataColumns(xmlDoc) {
  const sheetData = xmlDoc.getElementsByTagName("sheetData")[0];
  if (!sheetData) return;

  const rows = Array.from(sheetData.getElementsByTagName("row"));
  if (rows.length === 0) return;

  let tableHeaderRow = 1;

  // Localizar dónde empieza la tabla de datos
  for (const row of rows) {
    const rowNum = parseInt(row.getAttribute("r"), 10);
    const cells = Array.from(row.getElementsByTagName("c"));
    const textContent = cells.map((c) => c.textContent || "").join(" ");

    if (
      /Codigo|Nombre|Empleado|NO OPERA|Concepto|Cédula|Cedula/i.test(
        textContent
      )
    ) {
      tableHeaderRow = rowNum;
      break;
    }
  }

  // 1. Determinar el rango de columnas que usa la tabla
  let maxColInTable = 1;
  const colsWithDataInTable = new Set();

  for (const row of rows) {
    const rowNum = parseInt(row.getAttribute("r"), 10);
    if (rowNum < tableHeaderRow) continue;

    const cells = Array.from(row.getElementsByTagName("c"));

    for (const cell of cells) {
      const ref = cell.getAttribute("r");
      if (!ref) continue;

      const { col } = decodeCell(ref);
      if (col > maxColInTable) maxColInTable = col;

      const val = cell.getElementsByTagName("v")[0];
      const inlineStr = cell.getElementsByTagName("is")[0];

      const hasVal = val && val.textContent.trim().length > 0;
      const hasStr = inlineStr && inlineStr.textContent.trim().length > 0;

      if (hasVal || hasStr) {
        colsWithDataInTable.add(col);
      }
    }
  }

  // 2. Mapear cada columna a su nueva posición compacta dentro de la tabla
  const sortedActiveCols = Array.from(colsWithDataInTable).sort((a, b) => a - b);
  const tableColMap = {};

  sortedActiveCols.forEach((oldCol, index) => {
    tableColMap[oldCol] = index + 1;
  });

  // 3. Reorganizar el contenido en cada fila inferior sin tocar las celdas de arriba
  for (const row of rows) {
    const rowNum = parseInt(row.getAttribute("r"), 10);
    if (rowNum < tableHeaderRow) continue;

    const cells = Array.from(row.getElementsByTagName("c"));
    const cellByOldCol = {};

    // Extraer celdas existentes
    cells.forEach((cell) => {
      const ref = cell.getAttribute("r");
      if (ref) {
        const { col } = decodeCell(ref);
        cellByOldCol[col] = cell;
      }
    });

    // Limpiar fila
    while (row.firstChild) {
      row.removeChild(row.firstChild);
    }

    // Reinsertar sólo las celdas correspondientes a las columnas con datos reales
    sortedActiveCols.forEach((oldCol) => {
      const newColIndex = tableColMap[oldCol];
      const newRef = `${numberToColumn(newColIndex)}${rowNum}`;

      if (cellByOldCol[oldCol]) {
        const cellNode = cellByOldCol[oldCol];
        cellNode.setAttribute("r", newRef);
        row.appendChild(cellNode);
      } else {
        // Si no existía el nodo en esa columna, se crea una celda vacía con la nueva referencia
        const emptyCell = xmlDoc.createElementNS(sheetData.namespaceURI, "c");
        emptyCell.setAttribute("r", newRef);
        row.appendChild(emptyCell);
      }
    });
  }
}

/*
==========================================================
COLUMNA → NÚMERO
==========================================================
*/

function columnToNumber(column) {
  let result = 0;
  for (let i = 0; i < column.length; i++) {
    result = result * 26 + column.charCodeAt(i) - 64;
  }
  return result;
}

/*
==========================================================
NÚMERO → COLUMNA
==========================================================
*/

function numberToColumn(number) {
  let result = "";
  while (number > 0) {
    const remainder = (number - 1) % 26;
    result = String.fromCharCode(65 + remainder) + result;
    number = Math.floor((number - 1) / 26);
  }
  return result;
}

/*
==========================================================
DECODIFICAR CELDA
==========================================================
*/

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

/*
==========================================================
BUSCAR O CREAR CELDA
==========================================================
*/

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

/*
==========================================================
APLICAR ANCHO DE COLUMNAS
==========================================================
*/

function applyColumnWidths(xmlDoc, defaultWidth) {
  const worksheet = xmlDoc.getElementsByTagName("worksheet")[0];
  const sheetData = xmlDoc.getElementsByTagName("sheetData")[0];

  if (!worksheet || !sheetData) return;

  let colsNode = xmlDoc.getElementsByTagName("cols")[0];

  if (!colsNode) {
    colsNode = xmlDoc.createElementNS(worksheet.namespaceURI, "cols");
    worksheet.insertBefore(colsNode, sheetData);
  }

  let maxCol = 1;
  const cells = xmlDoc.getElementsByTagName("c");

  for (let i = 0; i < cells.length; i++) {
    const ref = cells[i].getAttribute("r");
    if (ref) {
      const col = decodeCell(ref).col;
      if (col > maxCol) {
        maxCol = col;
      }
    }
  }

  const C_COLUMN_WIDTH = 45;
  let colsXML = "";

  if (maxCol >= 1) {
    colsXML += `<col min="1" max="2" width="${defaultWidth}" customWidth="1"/>`;
  }

  colsXML += `<col min="3" max="3" width="${C_COLUMN_WIDTH}" customWidth="1"/>`;

  if (maxCol >= 4) {
    colsXML += `<col min="4" max="${maxCol}" width="${defaultWidth}" customWidth="1"/>`;
  }

  colsNode.innerHTML = colsXML;
}