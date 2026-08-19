import * as XLSX from "xlsx";
 
/**
* Analiza el archivo Excel y obtiene información
* sobre sus hojas y celdas combinadas.
*/
export const analyzeGTNFile = async (file) => {
  const data = await file.arrayBuffer();
 
  const workbook = XLSX.read(data, {
    type: "array",
    cellStyles: true,
    cellDates: true,
    cellFormula: true,
  });
 
  let totalMerges = 0;
 
  const sheetsInfo = workbook.SheetNames.map((sheetName) => {
    const sheet = workbook.Sheets[sheetName];
 
    const merges = sheet["!merges"] || [];
 
    totalMerges += merges.length;
 
    return {
      name: sheetName,
      merges: merges.length,
    };
  });
 
  return {
    workbook,
    sheetNames: workbook.SheetNames,
    sheetsInfo,
    mergesCount: totalMerges,
  };
};
 
 
/**
* Descombina todas las celdas combinadas.
*
* Regla:
*
* Si tenemos:
*
* C25:E25
*
* y C25 contiene:
*
* PAULA LICETH
*
* el resultado será:
*
* C25 = PAULA LICETH
* D25 = PAULA LICETH
* E25 = PAULA LICETH
*
* Además, intenta conservar el formato,
* tipo de dato y demás propiedades de la celda.
*/
export const processGTNExcel = async (workbook) => {
 
  let totalProcessed = 0;
 
  workbook.SheetNames.forEach((sheetName) => {
 
    const sheet = workbook.Sheets[sheetName];
 
    const merges = sheet["!merges"] || [];
 
    if (merges.length === 0) {
      return;
    }
 
    // Copia de los merges originales
    const originalMerges = [...merges];
 
 
    originalMerges.forEach((merge) => {
 
      const startRow = merge.s.r;
      const startCol = merge.s.c;
 
      const endRow = merge.e.r;
      const endCol = merge.e.c;
 
 
      // ======================================================
      // CELDA PRINCIPAL DEL MERGE
      // ======================================================
 
      const mainAddress = XLSX.utils.encode_cell({
        r: startRow,
        c: startCol,
      });
 
      const mainCell = sheet[mainAddress];
 
 
      // Si la celda principal no existe,
      // usamos una celda vacía.
      const sourceCell = mainCell
        ? { ...mainCell }
        : {
            t: "s",
            v: "",
          };
 
 
      // Valor que se va a repetir
      const value = sourceCell.v ?? "";
 
 
      // ======================================================
      // RECORRER TODAS LAS CELDAS DEL RANGO
      // ======================================================
 
      for (
        let row = startRow;
        row <= endRow;
        row++
      ) {
 
        for (
          let col = startCol;
          col <= endCol;
          col++
        ) {
 
          const address = XLSX.utils.encode_cell({
            r: row,
            c: col,
          });
 
 
          // --------------------------------------------------
          // Copiar las propiedades de la celda original
          // --------------------------------------------------
 
          const newCell = {
            ...sourceCell,
          };
 
 
          // --------------------------------------------------
          // Repetir el valor
          // --------------------------------------------------
 
          newCell.v = value;
 
 
          // --------------------------------------------------
          // Si la celda original tenía fórmula,
          // solamente la primera celda conserva la fórmula.
          //
          // Las demás reciben el valor mostrado.
          // --------------------------------------------------
 
          if (
            row !== startRow ||
            col !== startCol
          ) {
 
            delete newCell.f;
 
          }
 
 
          // --------------------------------------------------
          // Guardar la celda
          // --------------------------------------------------
 
          sheet[address] = newCell;
 
        }
 
      }
 
 
      totalProcessed++;
 
    });
 
 
    // ========================================================
    // ELIMINAR LOS MERGES
    // ========================================================
 
    sheet["!merges"] = [];
 
  });
 
 
  // Guardamos información para mostrarla en la aplicación
  workbook.__gtnProcessedMerges = totalProcessed;
 
  return workbook;
};
 
 
/**
* Descarga el workbook corregido.
*/
export const downloadWorkbook = (
  workbook,
  originalFileName
) => {
 
  const baseName = originalFileName
    .replace(/\.[^/.]+$/, "");
 
  const newFileName =
    `${baseName}_Descombinado.xlsx`;
 
 
  XLSX.writeFile(
    workbook,
    newFileName,
    {
      bookType: "xlsx",
      cellStyles: true,
      compression: true,
    }
  );
};