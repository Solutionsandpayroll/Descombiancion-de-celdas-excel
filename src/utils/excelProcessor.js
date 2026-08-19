import JSZip from "jszip";

/*
==========================================================
CONFIGURACIÓN
==========================================================
*/

// Todas las columnas tendrán este ancho
const COLUMN_WIDTH = 18;


/*
==========================================================
UTILIDADES
==========================================================
*/

function xmlEscape(value) {
  return String(value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}


/*
==========================================================
OBTENER INFORMACIÓN DEL EXCEL
==========================================================
*/

export const analyzeGTNFile = async (file) => {
  const arrayBuffer = await file.arrayBuffer();

  const zip = await JSZip.loadAsync(arrayBuffer);

  const sheetFiles = Object.keys(zip.files).filter(
    (name) =>
      /^xl\/worksheets\/sheet\d+\.xml$/i.test(name)
  );

  let totalMerges = 0;

  const sheetsInfo = [];

  for (let i = 0; i < sheetFiles.length; i++) {
    const fileName = sheetFiles[i];

    const xml = await zip.files[fileName].async(
      "text"
    );

    const mergeMatches =
      xml.match(
        /<mergeCell\b[^>]*ref="[^"]+"[^>]*\/?>/gi
      ) || [];

    totalMerges += mergeMatches.length;

    sheetsInfo.push({
      name: `Hoja ${i + 1}`,
      file: fileName,
      merges: mergeMatches.length,
    });
  }

  return {
    zip,
    sheetFiles,

    sheetNames: sheetsInfo.map(
      (sheet) => sheet.name
    ),

    sheetsInfo,

    mergesCount: totalMerges,
  };
};


/*
==========================================================
PROCESAR EXCEL CON JSZIP
==========================================================

Esta función:

1. Abre el XLSX como ZIP.
2. Busca todas las hojas.
3. Detecta los mergeCell.
4. Obtiene el valor de la celda principal.
5. Crea las celdas faltantes.
6. Copia el estilo de la celda principal.
7. Ordena las nuevas celdas.
8. Elimina las combinaciones.
9. Iguala el ancho de todas las columnas.
==========================================================
*/

export const processExcelWithJSZip = async (file) => {
  const arrayBuffer = await file.arrayBuffer();

  const zip = await JSZip.loadAsync(arrayBuffer);

  const sheetFiles = Object.keys(zip.files).filter(
    (name) =>
      /^xl\/worksheets\/sheet\d+\.xml$/i.test(name)
  );

  let totalProcessed = 0;

  for (const sheetFile of sheetFiles) {
    let xml = await zip.files[sheetFile].async(
      "text"
    );


    /*
    ------------------------------------------------------
    BUSCAR BLOQUE DE MERGES
    ------------------------------------------------------
    */

    const mergeBlockRegex =
      /<mergeCells\b[^>]*>([\s\S]*?)<\/mergeCells>/i;

    const mergeBlockMatch =
      xml.match(mergeBlockRegex);

    if (!mergeBlockMatch) {

      /*
      Aunque la hoja no tenga merges,
      también igualamos el ancho de las columnas.
      */

      xml = normalizeColumnWidths(
        xml,
        COLUMN_WIDTH
      );

      zip.file(
        sheetFile,
        xml
      );

      continue;
    }


    const mergeBlock =
      mergeBlockMatch[1];


    /*
    ------------------------------------------------------
    OBTENER MERGES
    ------------------------------------------------------
    */

    const mergeRegex =
      /<mergeCell\b[^>]*ref="([^"]+)"[^>]*\/?>/gi;

    const merges = [];

    let match;

    while (
      (match = mergeRegex.exec(mergeBlock)) !== null
    ) {
      merges.push(match[1]);
    }


    /*
    ------------------------------------------------------
    PROCESAR CADA MERGE
    ------------------------------------------------------
    */

    for (const mergeRef of merges) {

      const parts =
        mergeRef.split(":");

      if (parts.length !== 2) {
        continue;
      }

      const startCell =
        parts[0];

      const endCell =
        parts[1];

      const start =
        decodeCell(startCell);

      const end =
        decodeCell(endCell);


      /*
      ----------------------------------------------------
      OBTENER CELDA PRINCIPAL
      ----------------------------------------------------
      */

      const sourceRegex =
        createCellRegex(
          startCell
        );

      const sourceMatch =
        xml.match(sourceRegex);

      if (!sourceMatch) {
        continue;
      }

      const sourceCell =
        sourceMatch[0];


      /*
      ----------------------------------------------------
      OBTENER VALOR
      ----------------------------------------------------
      */

      const sourceValue =
        extractCellValue(
          sourceCell
        );


      /*
      ----------------------------------------------------
      OBTENER ESTILO
      ----------------------------------------------------
      */

      const style =
        extractAttribute(
          sourceCell,
          "s"
        );


      /*
      ----------------------------------------------------
      CREAR TODAS LAS CELDAS
      ----------------------------------------------------
      */

      for (
        let row = start.row;
        row <= end.row;
        row++
      ) {

        for (
          let col = start.col;
          col <= end.col;
          col++
        ) {

          const address =
            encodeCell({
              row,
              col,
            });


          /*
          La celda principal ya existe.
          */

          if (
            row === start.row &&
            col === start.col
          ) {
            continue;
          }


          /*
          ------------------------------------------------
          VERIFICAR SI EXISTE
          ------------------------------------------------
          */

          const cellRegex =
            createCellRegex(
              address
            );

          const existingCell =
            xml.match(
              cellRegex
            );


          /*
          ------------------------------------------------
          CREAR NUEVA CELDA
          ------------------------------------------------
          */

          const newCell =
            createCellXML({
              address,
              style,
              value: sourceValue,
            });


          /*
          ------------------------------------------------
          SI EXISTE, REEMPLAZAR
          ------------------------------------------------
          */

          if (existingCell) {

            xml =
              xml.replace(
                cellRegex,
                newCell
              );

          } else {

            /*
            ----------------------------------------------
            SI NO EXISTE, INSERTAR ORDENADA
            ----------------------------------------------
            */

            xml =
              insertCellIntoRow(
                xml,
                row,
                newCell
              );
          }
        }
      }

      totalProcessed++;
    }


    /*
    ------------------------------------------------------
    ELIMINAR TODOS LOS MERGES
    ------------------------------------------------------
    */

    xml =
      xml.replace(
        mergeBlockRegex,
        ""
      );


    /*
    ------------------------------------------------------
    IGUALAR ANCHO DE TODAS LAS COLUMNAS
    ------------------------------------------------------

    Aquí está el cambio nuevo.

    Todas las columnas utilizadas en la hoja
    tendrán un ancho de 18.
    ------------------------------------------------------
    */

    xml =
      normalizeColumnWidths(
        xml,
        COLUMN_WIDTH
      );


    /*
    ------------------------------------------------------
    GUARDAR HOJA MODIFICADA
    ------------------------------------------------------
    */

    zip.file(
      sheetFile,
      xml
    );
  }


  /*
  --------------------------------------------------------
  GUARDAR INFORMACIÓN
  --------------------------------------------------------
  */

  zip.__gtnProcessedMerges =
    totalProcessed;

  return zip;
};


/*
==========================================================
DESCARGAR EXCEL
==========================================================
*/

export const downloadProcessedExcel = async (
  zip,
  originalFileName
) => {

  if (!zip) {
    throw new Error(
      "No existe un archivo procesado."
    );
  }

  const baseName =
    originalFileName.replace(
      /\.[^/.]+$/,
      ""
    );

  const newFileName =
    `${baseName}_Descombinado.xlsx`;

  const blob =
    await zip.generateAsync({
      type: "blob",
      compression: "DEFLATE",
      compressionOptions: {
        level: 6,
      },
    });

  const url =
    window.URL.createObjectURL(
      blob
    );

  const link =
    document.createElement(
      "a"
    );

  link.href = url;

  link.download =
    newFileName;

  document.body.appendChild(
    link
  );

  link.click();

  document.body.removeChild(
    link
  );

  window.URL.revokeObjectURL(
    url
  );
};


/*
==========================================================
CONVERTIR A/B/C -> NÚMERO
==========================================================
*/

function columnToNumber(column) {

  let result = 0;

  for (
    let i = 0;
    i < column.length;
    i++
  ) {

    result =
      result * 26 +
      column.charCodeAt(i) -
      64;
  }

  return result;
}


/*
==========================================================
CONVERTIR NÚMERO -> A/B/C
==========================================================
*/

function numberToColumn(number) {

  let result = "";

  while (number > 0) {

    const remainder =
      (number - 1) % 26;

    result =
      String.fromCharCode(
        65 + remainder
      ) + result;

    number =
      Math.floor(
        (number - 1) / 26
      );
  }

  return result;
}


/*
==========================================================
DECODIFICAR CELDA
==========================================================
*/

function decodeCell(address) {

  const match =
    address.match(
      /^([A-Z]+)(\d+)$/i
    );

  if (!match) {

    return {
      row: 1,
      col: 1,
    };
  }

  const column =
    match[1].toUpperCase();

  const row =
    parseInt(
      match[2],
      10
    );

  return {

    row,

    col:
      columnToNumber(
        column
      ),
  };
}


/*
==========================================================
CODIFICAR CELDA
==========================================================
*/

function encodeCell({
  row,
  col,
}) {

  return (
    numberToColumn(col) +
    row
  );
}


/*
==========================================================
CREAR REGEX DE CELDA
==========================================================
*/

function createCellRegex(
  address
) {

  return new RegExp(
    `<c\\b[^>]*\\br=["']${address}["'][^>]*>[\\s\\S]*?<\\/c>|<c\\b[^>]*\\br=["']${address}["'][^>]*/>`,
    "i"
  );
}


/*
==========================================================
OBTENER ATRIBUTO
==========================================================
*/

function extractAttribute(
  xml,
  attribute
) {

  const regex =
    new RegExp(
      `\\b${attribute}=["']([^"']+)["']`,
      "i"
    );

  const match =
    xml.match(regex);

  return match
    ? match[1]
    : null;
}


/*
==========================================================
OBTENER VALOR DE CELDA
==========================================================
*/

function extractCellValue(
  cellXML
) {

  /*
  --------------------------------------------------------
  CELDA CON STRING INLINE
  --------------------------------------------------------
  */

  const inlineMatch =
    cellXML.match(
      /<is>[\s\S]*?<t[^>]*>([\s\S]*?)<\/t>[\s\S]*?<\/is>/i
    );

  if (inlineMatch) {

    return {
      type: "inline",
      value: inlineMatch[1],
    };
  }


  /*
  --------------------------------------------------------
  CELDA NORMAL
  --------------------------------------------------------
  */

  const valueMatch =
    cellXML.match(
      /<v[^>]*>([\s\S]*?)<\/v>/i
    );

  if (valueMatch) {

    return {
      type: "value",
      value: valueMatch[1],
    };
  }


  /*
  --------------------------------------------------------
  CELDA VACÍA
  --------------------------------------------------------
  */

  return {
    type: "value",
    value: "",
  };
}


/*
==========================================================
CREAR XML DE CELDA
==========================================================
*/

function createCellXML({
  address,
  style,
  value,
}) {

  const styleAttribute =
    style
      ? ` s="${style}"`
      : "";


  /*
  --------------------------------------------------------
  CELDA CON TEXTO INLINE
  --------------------------------------------------------
  */

  if (
    value.type === "inline"
  ) {

    return (
      `<c r="${address}"${styleAttribute} t="inlineStr">` +
      `<is><t>${value.value}</t></is>` +
      `</c>`
    );
  }


  /*
  --------------------------------------------------------
  CELDA NORMAL
  --------------------------------------------------------
  */

  return (
    `<c r="${address}"${styleAttribute}>` +
    `<v>${value.value}</v>` +
    `</c>`
  );
}


/*
==========================================================
INSERTAR CELDA EN SU FILA
==========================================================

Las nuevas celdas se insertan de izquierda a derecha.

Ejemplo:

A1
B1
D1

Si necesitamos crear C1:

A1
B1
C1
D1
==========================================================
*/

function insertCellIntoRow(
  xml,
  rowNumber,
  cellXML
) {

  const rowRegex =
    new RegExp(
      `<row\\b[^>]*\\br=["']${rowNumber}["'][^>]*>[\\s\\S]*?<\\/row>`,
      "i"
    );

  const rowMatch =
    xml.match(
      rowRegex
    );

  if (!rowMatch) {
    return xml;
  }

  const rowXML =
    rowMatch[0];


  /*
  --------------------------------------------------------
  OBTENER COLUMNA DE NUEVA CELDA
  --------------------------------------------------------
  */

  const newCellMatch =
    cellXML.match(
      /\br=["']([A-Z]+)\d+["']/i
    );

  if (!newCellMatch) {
    return xml;
  }

  const newColumn =
    columnToNumber(
      newCellMatch[1]
        .toUpperCase()
    );


  /*
  --------------------------------------------------------
  BUSCAR POSICIÓN CORRECTA
  --------------------------------------------------------
  */

  const cellRegex =
    /<c\b[^>]*\br=["']([A-Z]+)\d+["'][^>]*>/gi;

  let match;

  let insertPosition = -1;

  while (
    (match =
      cellRegex.exec(
        rowXML
      )) !== null
  ) {

    const existingColumn =
      columnToNumber(
        match[1]
          .toUpperCase()
      );


    /*
    Si encontramos una columna mayor,
    insertamos antes de ella.
    */

    if (
      existingColumn >
      newColumn
    ) {

      insertPosition =
        match.index;

      break;
    }
  }


  /*
  --------------------------------------------------------
  SI NO HAY COLUMNA POSTERIOR
  --------------------------------------------------------
  */

  if (
    insertPosition === -1
  ) {

    insertPosition =
      rowXML.lastIndexOf(
        "</row>"
      );

    if (
      insertPosition === -1
    ) {
      return xml;
    }
  }


  /*
  --------------------------------------------------------
  INSERTAR
  --------------------------------------------------------
  */

  const newRowXML =
    rowXML.slice(
      0,
      insertPosition
    ) +
    cellXML +
    rowXML.slice(
      insertPosition
    );


  /*
  --------------------------------------------------------
  REEMPLAZAR FILA
  --------------------------------------------------------
  */

  return xml.replace(
    rowRegex,
    newRowXML
  );
}


/*
==========================================================
OBTENER COLUMNA MÁXIMA UTILIZADA
==========================================================
*/

function getMaxColumnFromXML(
  xml
) {

  const cellRegex =
    /<c\b[^>]*\br=["']([A-Z]+)\d+["']/gi;

  let match;

  let maxColumn = 1;

  while (
    (match =
      cellRegex.exec(
        xml
      )) !== null
  ) {

    const column =
      columnToNumber(
        match[1]
          .toUpperCase()
      );

    if (
      column > maxColumn
    ) {

      maxColumn =
        column;
    }
  }

  return maxColumn;
}


/*
==========================================================
NORMALIZAR ANCHO DE COLUMNAS
==========================================================

Todas las columnas utilizadas tendrán exactamente
el mismo ancho.

Por ejemplo:

A = 18
B = 18
C = 18
D = 18
E = 18
F = 18
...
==========================================================
*/

function normalizeColumnWidths(
  xml,
  width = COLUMN_WIDTH
) {

  const maxColumn =
    getMaxColumnFromXML(
      xml
    );


  /*
  --------------------------------------------------------
  CREAR CONFIGURACIÓN DE COLUMNAS
  --------------------------------------------------------
  */

  const colsXML =
    `<cols>` +
    `<col min="1" max="${maxColumn}" width="${width}" customWidth="1"/>` +
    `</cols>`;


  /*
  --------------------------------------------------------
  SI YA EXISTE <cols>
  --------------------------------------------------------
  */

  const colsRegex =
    /<cols\b[^>]*>[\s\S]*?<\/cols>/i;

  if (
    colsRegex.test(xml)
  ) {

    return xml.replace(
      colsRegex,
      colsXML
    );
  }


  /*
  --------------------------------------------------------
  SI NO EXISTE <cols>
  --------------------------------------------------------

  Lo insertamos antes de <sheetData>.
  --------------------------------------------------------
  */

  const sheetDataPosition =
    xml.search(
      /<sheetData\b/i
    );

  if (
    sheetDataPosition === -1
  ) {

    return xml;
  }


  return (
    xml.slice(
      0,
      sheetDataPosition
    ) +
    colsXML +
    xml.slice(
      sheetDataPosition
    )
  );
}