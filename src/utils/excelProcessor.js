import JSZip from "jszip";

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

  let sharedStrings = [];
  if (zip.files["xl/sharedStrings.xml"]) {
    const sharedStringsText = await zip.files["xl/sharedStrings.xml"].async("text");
    const parser = new DOMParser();
    const sharedDoc = parser.parseFromString(sharedStringsText, "application/xml");
    const siNodes = sharedDoc.getElementsByTagName("si");
    for (const si of siNodes) {
      sharedStrings.push(si.textContent || "");
    }
  }

  for (let i = 0; i < sheetFiles.length; i++) {
    const fileName = sheetFiles[i];
    const xmlText = await zip.files[fileName].async("text");
    const parser = new DOMParser();
    const xmlDoc = parser.parseFromString(xmlText, "application/xml");
    const mergeCells = xmlDoc.getElementsByTagName("mergeCell");

    totalMerges += mergeCells.length;

    const sheetDataNode = xmlDoc.getElementsByTagName("sheetData")[0];
    const getCellRealText = (cell) => {
      if (!cell) return "";
      const t = cell.getAttribute("t");
      const vNode = cell.getElementsByTagName("v")[0];
      const isNode = cell.getElementsByTagName("is")[0];
      if (isNode) return isNode.textContent.trim();
      if (!vNode) return cell.textContent.trim();
      const val = vNode.textContent.trim();
      if (t === "s") {
        const index = parseInt(val, 10);
        return sharedStrings[index] !== undefined ? sharedStrings[index].trim() : val;
      }
      return val;
    };

    if (sheetDataNode) {
      const rows = Array.from(sheetDataNode.getElementsByTagName("row"));
      for (const row of rows) {
        const rowNum = parseInt(row.getAttribute("r"), 10);
        
        if (rowNum >= 1 && rowNum <= 10) {
          const cells = Array.from(row.getElementsByTagName("c"));
          for (let cIdx = 0; cIdx < cells.length; cIdx++) {
            const cell = cells[cIdx];
            const txt = getCellRealText(cell);
            if (!txt) continue;

            if (!fileNit) {
              const cleanNumMatch = txt.match(/\b(\d{1,3}[.,]?\d{3}[.,]?\d{3}-\d)\b/) || txt.match(/\b(\d{8,11})\b/);
              if (cleanNumMatch && !txt.includes("/") && !txt.includes(":") && !/página|usuario|reporte/i.test(txt)) {
                fileNit = txt.trim();
              }
            }

            if (!fileDateTime) {
              if (/fecha/i.test(txt)) {
                let cleanDate = txt.replace(/fecha[:\s]*/gi, "").trim();
                if (cleanDate.length >= 6) {
                  fileDateTime = cleanDate;
                } else if (cIdx + 1 < cells.length) {
                  const nextCellText = getCellRealText(cells[cIdx + 1]);
                  if (nextCellText) fileDateTime = nextCellText;
                }
              } else {
                const matchDateTime = txt.match(/\b\d{2}\/\d{2}\/\d{4}\s+\d{2}:\d{2}(?::\d{2})?\b/) || txt.match(/\b\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}(?::\d{2})?\b/) || txt.match(/\b\d{2}\/\d{2}\/\d{4}\b/);
                if (matchDateTime) {
                  fileDateTime = matchDateTime[0];
                } else if (!isNaN(txt) && Number(txt) > 30000 && Number(txt) < 60000) {
                  const serialDate = excelSerialToDateTime(Number(txt));
                  if (serialDate) fileDateTime = serialDate;
                }
              }
            }

            if (
              !fileCompany &&
              txt.length > 4 &&
              isNaN(txt) &&
              !/REPORTE|COLUMNARIO|FECHA|USUARIO|P[ÁA]GINA|NOMPLCOL/i.test(txt) &&
              !/\d{2}\/\d{2}\/\d{4}/.test(txt) &&
              !/\b\d{7,12}(-\d)?\b/.test(txt)
            ) {
              fileCompany = txt;
            }
          }
        }
      }
    }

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
      fecha: fileDateTime || "FECHA NO ENCONTRADA"
    }
  };
};

export const processExcelWithJSZip = async (file) => {
  const arrayBuffer = await file.arrayBuffer();
  const zip = await JSZip.loadAsync(arrayBuffer);

  let sharedStrings = [];
  if (zip.files["xl/sharedStrings.xml"]) {
    const sharedStringsText = await zip.files["xl/sharedStrings.xml"].async("text");
    const parser = new DOMParser();
    const sharedDoc = parser.parseFromString(sharedStringsText, "application/xml");
    const siNodes = sharedDoc.getElementsByTagName("si");
    for (const si of siNodes) {
      sharedStrings.push(si.textContent || "");
    }
  }

  const sheetFiles = Object.keys(zip.files).filter((name) =>
    /^xl\/worksheets\/sheet\d+\.xml$/i.test(name)
  );

  let totalProcessed = 0;
  let globalCompany = "";
  let globalNit = "";
  let globalDateTime = "";

  for (const sheetFile of sheetFiles) {
    const xmlText = await zip.files[sheetFile].async("text");
    const parser = new DOMParser();
    const xmlDoc = parser.parseFromString(xmlText, "application/xml");

    const sheetDataNode = xmlDoc.getElementsByTagName("sheetData")[0];
    
    const getCellRealText = (cell) => {
      if (!cell) return "";
      const t = cell.getAttribute("t");
      const vNode = cell.getElementsByTagName("v")[0];
      const isNode = cell.getElementsByTagName("is")[0];
      
      if (isNode) return isNode.textContent.trim();
      if (!vNode) return cell.textContent.trim();
      
      const val = vNode.textContent.trim();
      if (t === "s") {
        const index = parseInt(val, 10);
        return sharedStrings[index] !== undefined ? sharedStrings[index].trim() : val;
      }
      return val;
    };

    let detectedCompany = "";
    let detectedNit = "";
    let detectedDateTime = "";

    if (sheetDataNode) {
      const rows = Array.from(sheetDataNode.getElementsByTagName("row"));
      for (const row of rows) {
        const rowNum = parseInt(row.getAttribute("r"), 10);
        
        if (rowNum >= 1 && rowNum <= 10) {
          const cells = Array.from(row.getElementsByTagName("c"));
          for (let cIdx = 0; cIdx < cells.length; cIdx++) {
            const cell = cells[cIdx];
            const txt = getCellRealText(cell);
            if (!txt) continue;

            if (!detectedNit) {
              const cleanNumMatch = txt.match(/\b(\d{1,3}[.,]?\d{3}[.,]?\d{3}-\d)\b/) || txt.match(/\b(\d{8,11})\b/);
              if (cleanNumMatch && !txt.includes("/") && !txt.includes(":") && !/página|usuario|reporte/i.test(txt)) {
                detectedNit = txt.trim();
              }
            }

            if (!detectedDateTime) {
              if (/fecha/i.test(txt)) {
                let cleanDate = txt.replace(/fecha[:\s]*/gi, "").trim();
                if (cleanDate.length >= 6) {
                  detectedDateTime = cleanDate;
                } else if (cIdx + 1 < cells.length) {
                  const nextCellText = getCellRealText(cells[cIdx + 1]);
                  if (nextCellText) detectedDateTime = nextCellText;
                }
              } else {
                const matchDateTime = txt.match(/\b\d{2}\/\d{2}\/\d{4}\s+\d{2}:\d{2}(?::\d{2})?\b/) || txt.match(/\b\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}(?::\d{2})?\b/) || txt.match(/\b\d{2}\/\d{2}\/\d{4}\b/);
                if (matchDateTime) {
                  detectedDateTime = matchDateTime[0];
                } else if (!isNaN(txt) && Number(txt) > 30000 && Number(txt) < 60000) {
                  const serialDate = excelSerialToDateTime(Number(txt));
                  if (serialDate) detectedDateTime = serialDate;
                }
              }
            }

            if (
              !detectedCompany &&
              txt.length > 4 &&
              isNaN(txt) &&
              !/REPORTE|COLUMNARIO|FECHA|USUARIO|P[ÁA]GINA|NOMPLCOL/i.test(txt) &&
              !/\d{2}\/\d{2}\/\d{4}/.test(txt) &&
              !/\b\d{7,12}(-\d)?\b/.test(txt)
            ) {
              detectedCompany = txt;
            }
          }
        }
      }
    }

    if (detectedCompany && !globalCompany) globalCompany = detectedCompany;
    if (detectedNit && !globalNit) globalNit = detectedNit;
    if (detectedDateTime && !globalDateTime) globalDateTime = detectedDateTime;

    let tableHeaderRow = 18;
    if (sheetDataNode) {
      const rows = Array.from(sheetDataNode.getElementsByTagName("row"));
      for (const row of rows) {
        const rowNum = parseInt(row.getAttribute("r"), 10);
        const cells = Array.from(row.getElementsByTagName("c"));
        const textContent = cells.map((c) => getCellRealText(c)).join(" ");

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

        const cellText = getCellRealText(sourceCell);
        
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

    forceHeaderElements(xmlDoc, sharedStrings, detectedCompany, detectedNit, detectedDateTime);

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
    fecha: globalDateTime ? globalDateTime.replace(/^fecha[:\s]*/i, "").trim() : "FECHA NO ENCONTRADA"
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

function forceHeaderElements(xmlDoc, sharedStrings, detectedCompany, detectedNit, detectedDateTime) {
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

  const companyName = detectedCompany || "EMPRESA DESCONOCIDA";
  
  const nitValue = detectedNit 
    ? detectedNit.replace(/[^0-9.-]/g, "").trim() 
    : "(Verificar archivo original)";
  
  const dateTimeValue = detectedDateTime ? detectedDateTime.replace(/^fecha[:\s]*/i, "").trim() : "";

  const leftConfigs = [
    { row: 2, text: "REPORTE COLUMNARIO" }, 
    { row: 3, text: companyName },
    { row: 4, text: nitValue }, 
    { row: 6, text: "GTN COLUMNARIO" }
  ];

  for (const config of leftConfigs) {
    const cell = findOrCreateCell(xmlDoc, config.row, 4);
    setCalibriBoldInlineText(cell, config.text);
  }

  const rightConfigs = [
    { row: 2, label: "Fecha:", val: dateTimeValue },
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
  const day = String(date_info.getUTCDate()).padStart(2, '0');
  const month = String(date_info.getUTCMonth() + 1).padStart(2, '0');
  const year = date_info.getUTCFullYear();

  // Convertir a formato de 12 horas con AM/PM
  const hour12 = hours % 12 === 0 ? 12 : hours % 12;
  const ampm = hours >= 12 ? 'p. m.' : 'a. m.';
  
  const timeStr = `${hour12}:${String(minutes).padStart(2, '0')}:${String(seconds).padStart(2, '0')} ${ampm}`;
  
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

function applyColumnWidths(xmlDoc, sharedStrings) {
  const worksheet = xmlDoc.getElementsByTagName("worksheet")[0];
  const sheetData = xmlDoc.getElementsByTagName("sheetData")[0];
  if (!worksheet || !sheetData) return;

  let colsNode = xmlDoc.getElementsByTagName("cols")[0];
  if (!colsNode) {
    colsNode = xmlDoc.createElementNS(worksheet.namespaceURI, "cols");
    worksheet.insertBefore(colsNode, sheetData);
  }

  const getCellText = (cell) => {
    if (!cell) return "";
    const t = cell.getAttribute("t");
    const vNode = cell.getElementsByTagName("v")[0];
    const isNode = cell.getElementsByTagName("is")[0];
    
    if (isNode) return isNode.textContent.trim();
    if (!vNode) return cell.textContent.trim();
    
    const val = vNode.textContent.trim();
    if (t === "s") {
      const index = parseInt(val, 10);
      return sharedStrings[index] !== undefined ? sharedStrings[index].trim() : val;
    }
    return val;
  };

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

      const textLen = getCellText(cell).length;
      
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