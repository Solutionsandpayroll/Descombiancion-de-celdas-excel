import JSZip from "jszip";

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

    const sheetDataNode = xmlDoc.getElementsByTagName("sheetData")[0];
    
    let tableHeaderRow = 18;
    if (sheetDataNode) {
      const rows = Array.from(sheetDataNode.getElementsByTagName("row"));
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
    }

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

        const newRefStart = `${numberToColumn(start.col)}${start.row}`;
        const newRefEnd = `${numberToColumn(end.col)}${end.row}`;
        mergeCell.setAttribute("ref", `${newRefStart}:${newRefEnd}`);

        const sourceCell = findOrCreateCell(xmlDoc, start.row, start.col);

        if (!sourceCell) continue;

        const cellText = (sourceCell.textContent || "").trim();
        
        const isHeaderCategoryRow =
          start.row <= 12 &&
          /Deveng|Deduc|Aport|Concept|Total|Incap|Prestac/i.test(cellText);
        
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

    forceHeaderElements(xmlDoc);

    cleanEmptyDataColumns(xmlDoc, tableHeaderRow);

    adjustHeaderRowsHeight(xmlDoc);

    applyColumnWidths(xmlDoc);

    const serializer = new XMLSerializer();
    const newXmlText = serializer.serializeToString(xmlDoc);

    zip.file(sheetFile, newXmlText);
  }

  await adjustDrawings(zip);

  zip.__gtnProcessedMerges = totalProcessed;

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
      const toCol = toNode.getElementsByTagName("xdr:col")[0];
      const toRow = toNode.getElementsByTagName("xdr:row")[0];

      if (fromCol) fromCol.textContent = "1"; 
      if (fromRow) fromRow.textContent = "1"; 
      if (toCol) toCol.textContent = "2";   
      if (toRow) toRow.textContent = "5";   
    }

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

function forceHeaderElements(xmlDoc) {
  const sheetData = xmlDoc.getElementsByTagName("sheetData")[0];
  if (!sheetData) return;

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
      // Filas 2 a 9 un poco más grandes (14), el resto ultra delgadas (6)
      const hSize = rowNum <= 9 ? "14" : "6";
      row.setAttribute("ht", hSize);
      row.setAttribute("customHeight", "1");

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

  const leftConfigs = [
    { row: 2, text: "REPORTE COLUMNARIO" }, 
    { row: 3, text: "SHERWIN WILLIAMS COLOMBIA S.A.S." },
    { row: 4, text: "900.492.755-7" },
    { row: 6, text: "GTN COLUMNARIO" }
  ];

  for (const config of leftConfigs) {
    const cell = findOrCreateCell(xmlDoc, config.row, 4);
    setCalibriBoldInlineText(cell, config.text);
  }

  const rightConfigs = [
    { row: 2, label: "Fecha:", val: "28/07/2026 12:15:10 PM" },
    { row: 4, label: "Usuario:", val: "novacloud\\sol-dpreciado" },
    { row: 5, label: "Reporte:", val: "NOMPLCOL" },
    { row: 8, label: "Página:", val: "1" }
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

function adjustHeaderRowsHeight(xmlDoc) {
  const sheetData = xmlDoc.getElementsByTagName("sheetData")[0];
  if (!sheetData) return;

  const rows = Array.from(sheetData.getElementsByTagName("row"));

  for (const row of rows) {
    const rowNum = parseInt(row.getAttribute("r"), 10);

    if (rowNum >= 10 && rowNum <= 17) {
      row.setAttribute("ht", "5"); // Altura ultra delgada para las filas de separación 10-17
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
      const hasInlineString =
        inlineStrNode && inlineStrNode.textContent.trim().length > 0;
      const hasDirectText =
        cell.textContent && cell.textContent.trim().length > 0;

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

function applyColumnWidths(xmlDoc) {
  const worksheet = xmlDoc.getElementsByTagName("worksheet")[0];
  const sheetData = xmlDoc.getElementsByTagName("sheetData")[0];
  if (!worksheet || !sheetData) return;

  let colsNode = xmlDoc.getElementsByTagName("cols")[0];
  if (!colsNode) {
    colsNode = xmlDoc.createElementNS(worksheet.namespaceURI, "cols");
    worksheet.insertBefore(colsNode, sheetData);
  }

  const colWidths = {};
  
  colWidths[1] = 2;

  const rows = Array.from(sheetData.getElementsByTagName("row"));

  for (const row of rows) {
    const cells = Array.from(row.getElementsByTagName("c"));

    for (const cell of cells) {
      const ref = cell.getAttribute("r");
      if (!ref) continue;

      const { col } = decodeCell(ref);
      if (col === 1) continue;

      const textLen = (cell.textContent || "").trim().length;
      
      const minW = col === 4 ? 38 : (col === 5 ? 15 : (col === 6 ? 28 : 18));
      const calculatedWidth = Math.min(Math.max(textLen + 6, minW), 45);

      if (!colWidths[col] || calculatedWidth > colWidths[col]) {
        colWidths[col] = calculatedWidth;
      }
    }
  }

  let colsHtml = "";
  Object.keys(colWidths).forEach((colIndex) => {
    const w = colWidths[colIndex];
    colsHtml += `<col min="${colIndex}" max="${colIndex}" width="${w}" customWidth="1"/>`;
  });

  colsNode.innerHTML = colsHtml;
}