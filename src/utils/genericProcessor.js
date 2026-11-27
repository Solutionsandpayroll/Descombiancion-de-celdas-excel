/* ============================================================
   genericProcessor.js
   Descombina reportes de formato libre (NOM714, NOM1571, ...).
   No toca nada del flujo GTN: es un camino aparte que
   excelProcessor.js llama cuando el archivo NO es un columnario GTN.

   Qué hace por hoja:
   1. Lee celdas, combinaciones y anchos de columna.
   2. Calcula (genericLayout.js) a qué campo del encabezado pertenece
      cada celda según su posición horizontal real.
   3. Descombina, elimina columnas separadoras/vacías y re-numera.
   4. Reordena el bloque de título (arriba) en un formato fijo:
        [logo] | texto izquierdo | ... | etiqueta derecha | valor derecho
      Todo se detecta por geometría, así que funciona con cualquier
      cantidad de líneas / textos, sin nada estático.
      El bloque izquierdo y el derecho se COMPACTAN por separado
      (sin filas intercaladas) y quedan lado a lado en las mismas filas.
   5. Elimina las filas vacías (el "espacio" entre título/tabla/datos),
      dejando como mucho UNA fila fina de separación antes de la tabla.
   6. Deja los rótulos de grupo (ej. "Causación", "Disfrute") centrados
      sobre sus columnas con "centrar en la selección".
   7. Los encabezados de columnas numéricas/fechas se alinean a la
      derecha, igual que sus datos.
   8. Ajusta alturas, anchos, logo y dimensión de la hoja.
   9. La tabla arranca en la columna A. El bloque de título se corre a la
      derecha lo justo para no quedar tapado por el logo.
   10. NUEVO: el logo queda en la ESQUINA superior izquierda (A1) y el
       título arranca en la misma columna donde termina el logo, con una
       sangría (indent) calculada en píxeles para quedar a LOGO_GAP_PX del
       logo, sin hueco aunque las columnas sean anchas.
   ============================================================ */

import { planGenericLayout, numberToColumn, columnToNumber } from "./genericLayout";

const MAX_COL_WIDTH = 40;
const LOGO_HEIGHT_PX = 43; // alto del logo
const LOGO_LEFT_OFFSET_PX = 10; // separación mínima del logo al borde izquierdo (95250 EMU)
const LOGO_GAP_PX = 8; // aire entre el logo y el primer texto del título
const INDENT_PX = 8; // px aprox. por nivel de sangría de Excel (conservador para no tapar con el logo)
const MAX_INDENT = 60;
const colWidthToPx = (w) => Math.round(w * 7 + 5); // ancho de columna (caracteres) -> píxeles
const XDR_NS = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";

/* ---------- helpers (autocontenidos) ---------- */

function parseXml(xmlText, context) {
  const doc = new DOMParser().parseFromString(xmlText, "application/xml");
  const err = doc.getElementsByTagName("parsererror")[0];
  if (err) throw new Error(`Error al parsear ${context}: ${err.textContent}`);
  return doc;
}

function decodeRef(ref) {
  const m = /^([A-Z]+)(\d+)$/i.exec(ref || "");
  if (!m) return null;
  return { row: parseInt(m[2], 10), col: columnToNumber(m[1].toUpperCase()) };
}

function cellText(cell, sharedStrings) {
  const isNode = cell.getElementsByTagName("is")[0];
  if (isNode) return (isNode.textContent || "").trim();
  const vNode = cell.getElementsByTagName("v")[0];
  if (!vNode) return "";
  const raw = (vNode.textContent || "").trim();
  if (cell.getAttribute("t") === "s") {
    const s = sharedStrings[parseInt(raw, 10)];
    return s !== undefined ? s.trim() : raw;
  }
  return raw;
}

function isStringCell(cell) {
  const t = cell.getAttribute("t");
  return t === "s" || t === "inlineStr" || t === "str";
}

async function loadSharedStrings(zip) {
  const out = [];
  const f = zip.files["xl/sharedStrings.xml"];
  if (!f) return out;
  const doc = parseXml(await f.async("text"), "xl/sharedStrings.xml");
  for (const si of Array.from(doc.getElementsByTagName("si"))) out.push(si.textContent || "");
  return out;
}

/* ---------- detección del tipo de reporte ---------- */

/**
 * "generic" si en las primeras filas aparece un código de reporte numerado
 * tipo NOM714 / NOM1571 (la celda junto a "Reporte:"). Cualquier otro
 * archivo se considera columnario GTN (flujo original).
 */
export async function detectReportType(zip, sharedStrings) {
  const sheetFiles = Object.keys(zip.files).filter((n) => /^xl\/worksheets\/sheet\d+\.xml$/i.test(n));
  if (sheetFiles.length === 0) return { type: "gtn", reportCode: "" };

  const doc = parseXml(await zip.files[sheetFiles[0]].async("text"), sheetFiles[0]);
  const sheetData = doc.getElementsByTagName("sheetData")[0];
  if (!sheetData) return { type: "gtn", reportCode: "" };

  for (const row of Array.from(sheetData.getElementsByTagName("row"))) {
    if (parseInt(row.getAttribute("r"), 10) > 20) break;
    for (const cell of Array.from(row.getElementsByTagName("c"))) {
      const txt = cellText(cell, sharedStrings);
      if (/^NOM\d{2,5}$/i.test(txt)) return { type: "generic", reportCode: txt.toUpperCase() };
    }
  }
  return { type: "gtn", reportCode: "" };
}

/* ---------- lectura de una hoja a "grid" ---------- */

function readGrid(xmlDoc, sharedStrings) {
  const sheetData = xmlDoc.getElementsByTagName("sheetData")[0];
  const cells = [];
  let maxCol = 1;
  let maxRow = 1;

  for (const row of Array.from(sheetData.getElementsByTagName("row"))) {
    for (const cell of Array.from(row.getElementsByTagName("c"))) {
      const pos = decodeRef(cell.getAttribute("r"));
      if (!pos) continue;
      maxCol = Math.max(maxCol, pos.col);
      maxRow = Math.max(maxRow, pos.row);
      const text = cellText(cell, sharedStrings);
      if (text === "") continue;
      cells.push({ r: pos.row, c: pos.col, text, isString: isStringCell(cell) });
    }
  }

  const merges = [];
  const mergeCellsNode = xmlDoc.getElementsByTagName("mergeCells")[0];
  if (mergeCellsNode) {
    for (const mc of Array.from(mergeCellsNode.getElementsByTagName("mergeCell"))) {
      const parts = (mc.getAttribute("ref") || "").split(":");
      if (parts.length !== 2) continue;
      const a = decodeRef(parts[0]);
      const b = decodeRef(parts[1]);
      if (!a || !b) continue;
      merges.push({ r1: a.row, c1: a.col, r2: b.row, c2: b.col });
      maxCol = Math.max(maxCol, b.col);
      maxRow = Math.max(maxRow, b.row);
    }
  }

  const colInfo = [];
  const colsNode = xmlDoc.getElementsByTagName("cols")[0];
  if (colsNode) {
    for (const col of Array.from(colsNode.getElementsByTagName("col"))) {
      const hiddenAttr = col.getAttribute("hidden");
      colInfo.push({
        min: parseInt(col.getAttribute("min"), 10),
        max: parseInt(col.getAttribute("max"), 10),
        width: col.hasAttribute("width") ? parseFloat(col.getAttribute("width")) : undefined,
        hidden: hiddenAttr === "1" || hiddenAttr === "true",
      });
    }
  }

  const fmt = xmlDoc.getElementsByTagName("sheetFormatPr")[0];
  const defaultColWidth =
    fmt && fmt.getAttribute("defaultColWidth") ? parseFloat(fmt.getAttribute("defaultColWidth")) : undefined;

  return { cells, merges, colInfo, maxCol, maxRow, defaultColWidth };
}

/* ---------- estilos: variantes por estilo base ---------- */

async function createStyleVariants(zip, baseStyleIds, mutateXf) {
  const variants = new Map();
  const path = "xl/styles.xml";
  if (!zip.files[path] || baseStyleIds.size === 0) return variants;

  const doc = parseXml(await zip.files[path].async("text"), path);
  const cellXfs = doc.getElementsByTagName("cellXfs")[0];
  if (!cellXfs) return variants;

  const xfList = () => Array.from(cellXfs.childNodes).filter((n) => n.nodeName === "xf");

  for (const base of baseStyleIds) {
    const baseXf = xfList()[base];
    if (!baseXf) continue;
    const clone = baseXf.cloneNode(true);
    mutateXf(clone, doc, cellXfs.namespaceURI);
    cellXfs.appendChild(clone);
    variants.set(base, xfList().length - 1);
  }

  cellXfs.setAttribute("count", String(xfList().length));
  zip.file(path, new XMLSerializer().serializeToString(doc));
  return variants;
}

function getOrCreateAlignment(xf, doc, ns) {
  let align = Array.from(xf.childNodes).find((n) => n.nodeName === "alignment");
  if (!align) {
    align = doc.createElementNS(ns, "alignment");
    xf.appendChild(align);
  }
  xf.setAttribute("applyAlignment", "1");
  return align;
}

// "centrar en la selección": el rótulo se ve centrado sobre las columnas vecinas vacías
const centerContinuousMutator = (xf, doc, ns) => {
  const align = getOrCreateAlignment(xf, doc, ns);
  align.setAttribute("horizontal", "centerContinuous");
  if (!align.getAttribute("vertical")) align.setAttribute("vertical", "center");
};

// títulos y rótulos de sección eran celdas anchas; ya sin combinar no deben "envolver" el texto
const noWrapMutator = (xf, doc, ns) => {
  const align = getOrCreateAlignment(xf, doc, ns);
  align.removeAttribute("wrapText");
};

// encabezados de columnas numéricas / fechas: alineados a la derecha como sus datos
const rightAlignMutator = (xf, doc, ns) => {
  const align = getOrCreateAlignment(xf, doc, ns);
  align.setAttribute("horizontal", "right");
  if (!align.getAttribute("vertical")) align.setAttribute("vertical", "center");
};

// sangría izquierda: separa el texto del título del logo
const indentMutator = (levels) => (xf, doc, ns) => {
  const align = getOrCreateAlignment(xf, doc, ns);
  align.setAttribute("horizontal", "left");
  align.setAttribute("indent", String(levels));
  if (!align.getAttribute("vertical")) align.setAttribute("vertical", "center");
};

// variantes de estilo creadas bajo demanda (síncronas); se guardan una sola vez al final
async function loadStyleBook(zip) {
  const path = "xl/styles.xml";
  if (!zip.files[path]) return null;
  const doc = parseXml(await zip.files[path].async("text"), path);
  const cellXfs = doc.getElementsByTagName("cellXfs")[0];
  if (!cellXfs) return null;
  const xfList = () => Array.from(cellXfs.childNodes).filter((n) => n.nodeName === "xf");
  const cache = new Map();
  return {
    variant(base, key, mutate) {
      const ck = `${base}|${key}`;
      if (cache.has(ck)) return cache.get(ck);
      const baseXf = xfList()[base];
      if (!baseXf) return undefined;
      const clone = baseXf.cloneNode(true);
      mutate(clone, doc, cellXfs.namespaceURI);
      cellXfs.appendChild(clone);
      const idx = xfList().length - 1;
      cache.set(ck, idx);
      return idx;
    },
    save() {
      cellXfs.setAttribute("count", String(xfList().length));
      zip.file(path, new XMLSerializer().serializeToString(doc));
    },
  };
}

/* ---------- creación / acceso a nodos ---------- */

function makeCell(xmlDoc, nsUri, ref, style) {
  const c = xmlDoc.createElementNS(nsUri, "c");
  c.setAttribute("r", ref);
  if (style !== null && style !== undefined && style !== "") c.setAttribute("s", style);
  return c;
}

/* ============================================================
   BLOQUE DE TÍTULO (filas por encima de la tabla)

   Sin nada estático. Se lee la posición horizontal ORIGINAL de cada
   celda del título y se separa en dos grupos:
     - izquierda: título, empresa, NIT, "Fecha de corte" + valor...
     - derecha:   Fecha: / Usuario: / Reporte: / Página: + sus valores
   El corte se hace en el salto horizontal más grande entre celdas
   (si ese salto es significativo respecto al ancho total del reporte).

   En el reporte original los textos de la izquierda y de la derecha
   están en filas intercaladas (uno arriba, otro abajo...). Cada lado
   se compacta por separado en las filas que ya tenían contenido, de
   modo que quedan juntos y lado a lado:
        LIBRO DE VACACIONES   | Fecha:   ...
        EMPRESA               | Usuario: ...
        NIT                   | Reporte: ...
        Fecha Corte: ...      | Página:  ...

   Luego se acomodan en columnas contiguas junto al logo:
     B..(B+nL-1)  -> izquierda (nL = máx. celdas izquierdas en una fila)
     siguientes   -> derecha   (etiqueta, valor, ...)
   y se devuelven "requisitos de ancho" para que ninguna etiqueta
   quede cortada por la celda que tiene al lado, y la lista de
   "moves" (celdas que cambian de fila).
   ============================================================ */

function planTitleBlock(rowNodes, firstHeaderRow, grid, plan, sharedStrings, firstCol, indentChars) {
  const result = { colOf: new Map(), reqs: [], maxCol: 0, moves: [] };

  const mergeByTL = new Map();
  for (const m of grid.merges) mergeByTL.set(`${m.r1},${m.c1}`, m);

  const items = [];
  for (const rowEl of rowNodes) {
    const r = parseInt(rowEl.getAttribute("r"), 10);
    if (r >= firstHeaderRow) continue;
    for (const cell of Array.from(rowEl.getElementsByTagName("c"))) {
      const pos = decodeRef(cell.getAttribute("r"));
      if (!pos || !plan.targets.has(`${pos.row},${pos.col}`)) continue;

      const m = mergeByTL.get(`${pos.row},${pos.col}`);
      const ext = plan.geometry.span(pos.col, m ? m.c2 : pos.col);
      const text = cellText(cell, sharedStrings);
      const isText = isStringCell(cell);
      const num = parseFloat(text);
      items.push({
        r,
        c: pos.col,
        cell,
        key: `${pos.row},${pos.col}`,
        x0: Math.round(ext.x0 * 2) / 2,
        text,
        isText,
        isDate: !isText && !isNaN(num) && num > 30000 && num < 60000,
      });
    }
  }
  if (items.length === 0) return result;

  // corte izquierda / derecha: mayor salto horizontal entre posiciones distintas
  const xs = Array.from(new Set(items.map((i) => i.x0))).sort((a, b) => a - b);
  const totalW = plan.geometry.span(1, grid.maxCol).x1;
  let splitX = Infinity;
  let bestGap = 0;
  for (let i = 1; i < xs.length; i++) {
    const gap = xs[i] - xs[i - 1];
    if (gap > bestGap) {
      bestGap = gap;
      splitX = xs[i];
    }
  }
  if (bestGap < 0.2 * totalW) splitX = Infinity; // no hay bloque derecho real

  for (const it of items) it.side = it.x0 >= splitX ? "right" : "left";

  // compactar cada lado por separado dentro de las filas que ya tenían contenido
  const distinctRows = (list) => Array.from(new Set(list.map((i) => i.r))).sort((a, b) => a - b);
  const titleRows = distinctRows(items);
  const sideRows = {
    left: distinctRows(items.filter((i) => i.side === "left")),
    right: distinctRows(items.filter((i) => i.side === "right")),
  };
  for (const it of items) {
    it.newRow = titleRows[sideRows[it.side].indexOf(it.r)];
    it.newKey = `${it.newRow},${it.c}`;
  }

  const byRow = new Map();
  for (const it of items) {
    if (!byRow.has(it.newRow)) byRow.set(it.newRow, { left: [], right: [] });
    byRow.get(it.newRow)[it.side].push(it);
  }

  let nL = 1;
  let nR = 0;
  for (const g of byRow.values()) {
    g.left.sort((a, b) => a.x0 - b.x0);
    g.right.sort((a, b) => a.x0 - b.x0);
    nL = Math.max(nL, g.left.length);
    nR = Math.max(nR, g.right.length);
  }

  for (const g of byRow.values()) {
    const placed = [];
    g.left.forEach((it, k) => placed.push({ it, col: firstCol + k }));
    g.right.forEach((it, k) => placed.push({ it, col: firstCol + nL + k }));
    placed.sort((a, b) => a.col - b.col);

    placed.forEach(({ it, col }, i) => {
      result.colOf.set(it.newKey, col);
      result.moves.push({ cell: it.cell, oldKey: it.key, newKey: it.newKey, newRow: it.newRow, col: it.c });
      result.maxCol = Math.max(result.maxCol, col);

      const next = placed[i + 1];
      if (!next) return; // nada a la derecha: el texto puede desbordar libremente
      const base = it.isText
        ? Math.ceil(it.text.length * 1.15) + 2
        : it.isDate
        ? 12
        : it.text.length + 2;
      const need = base + (col === firstCol ? indentChars : 0);
      result.reqs.push({ from: col, to: next.col - 1, need });
    });
  }

  return result;
}

/* ---------- aplicar el plan a una hoja ---------- */

function applyPlanToSheet(xmlDoc, grid, plan, sharedStrings, ccVariants, noWrapVariants, rightVariants, logoWidthPx, styleBook) {
  const sheetData = xmlDoc.getElementsByTagName("sheetData")[0];
  const worksheet = xmlDoc.getElementsByTagName("worksheet")[0];
  const nsUri = sheetData.namespaceURI;
  const offset = 0; // la tabla arranca en la columna A
  const outCol = (fieldIdx) => offset + fieldIdx + 1; // 1-based

  const firstHeaderRow = plan.headerRows[0];
  const lastHeaderRow = Math.max(...plan.headerRows);
  const headerRowSet = new Set(plan.headerRows);

  // 1) quitar combinaciones (las referencias ya quedaron en `grid`/`plan`)
  const mergeCellsNode = xmlDoc.getElementsByTagName("mergeCells")[0];
  if (mergeCellsNode) mergeCellsNode.parentNode.removeChild(mergeCellsNode);

  const rowNodes = Array.from(sheetData.getElementsByTagName("row"));

  // anchos mínimos que tendrá la tabla (misma regla que se usa más abajo) para saber
  // cuántas columnas ocupa el logo y empezar el título justo después de él
  const preWidth = new Map();
  for (const rowEl of rowNodes) {
    const r = parseInt(rowEl.getAttribute("r"), 10);
    if (r < firstHeaderRow) continue;
    const tableCells = [];
    for (const cell of Array.from(rowEl.getElementsByTagName("c"))) {
      const pos = decodeRef(cell.getAttribute("r"));
      const target = pos ? plan.targets.get(`${pos.row},${pos.col}`) : undefined;
      if (target !== undefined) tableCells.push({ cell, col: outCol(target) });
    }
    if (!(headerRowSet.has(r) || (r > firstHeaderRow && tableCells.length >= 3))) continue;
    for (const { cell, col } of tableCells) {
      const len = cellText(cell, sharedStrings).length;
      const w = isStringCell(cell) ? len + 3 : Math.max(len + 4, 12);
      if (!preWidth.has(col) || w > preWidth.get(col)) preWidth.set(col, w);
    }
  }
  const logoNeedPx = logoWidthPx > 0 ? LOGO_LEFT_OFFSET_PX + logoWidthPx + LOGO_GAP_PX : 0;
  // columna donde termina el logo (k) y px de esa columna que el logo ya ocupa
  let logoCols = 0;
  let accBefore = 0;
  for (let acc = 0, c = 1; acc < logoNeedPx; c++) {
    accBefore = acc;
    acc += colWidthToPx(Math.min(Math.max(preWidth.get(c) || 12, 10), MAX_COL_WIDTH));
    logoCols = c;
  }
  // el título arranca en esa misma columna, con sangría para quedar pegado al logo
  const titleFirstCol = Math.max(logoCols, 1);
  const indentPx = logoCols > 0 ? Math.max(0, logoNeedPx - accBefore) : 0;
  const indentLevels = Math.min(MAX_INDENT, Math.ceil(indentPx / INDENT_PX));
  const indentChars = Math.ceil((indentLevels * INDENT_PX) / 7);

  // bloque de título reordenado (columnas nuevas + requisitos de ancho + filas compactadas)
  const title = planTitleBlock(rowNodes, firstHeaderRow, grid, plan, sharedStrings, titleFirstCol, indentChars);
  const lastOutCol = Math.max(outCol(plan.fieldCount - 1), title.maxCol);

  // mover las celdas del título a sus filas compactadas (izquierda y derecha juntas)
  if (title.moves.length > 0) {
    const rowEls = new Map(rowNodes.map((e) => [parseInt(e.getAttribute("r"), 10), e]));
    const moved = title.moves.map((mv) => ({ ...mv, target: plan.targets.get(mv.oldKey) }));
    for (const mv of moved) {
      mv.cell.parentNode.removeChild(mv.cell);
      plan.targets.delete(mv.oldKey);
    }
    for (const mv of moved) {
      mv.cell.setAttribute("r", `${numberToColumn(mv.col)}${mv.newRow}`);
      rowEls.get(mv.newRow).appendChild(mv.cell);
      plan.targets.set(mv.newKey, mv.target);
    }
  }

  // columnas de la tabla que son numéricas / fechas (mayoría de celdas no texto bajo el encabezado)
  const numCount = new Map();
  const strCount = new Map();
  for (const rowEl of rowNodes) {
    const r = parseInt(rowEl.getAttribute("r"), 10);
    if (r <= lastHeaderRow) continue;
    for (const cell of Array.from(rowEl.getElementsByTagName("c"))) {
      const pos = decodeRef(cell.getAttribute("r"));
      const target = pos ? plan.targets.get(`${pos.row},${pos.col}`) : undefined;
      if (target === undefined) continue;
      const bucket = isStringCell(cell) ? strCount : numCount;
      bucket.set(target, (bucket.get(target) || 0) + 1);
    }
  }
  const numericFields = new Set();
  for (const [f, n] of numCount) if (n > (strCount.get(f) || 0)) numericFields.add(f);

  // filas con contenido real (según el plan) -> las demás se eliminan
  const rowHasContent = new Set();
  for (const key of plan.targets.keys()) rowHasContent.add(parseInt(key.split(",")[0], 10));

  // una única fila fina de separación entre el título y la tabla
  let lastTitleContentRow = 0;
  for (const r of rowHasContent) if (r < firstHeaderRow && r > lastTitleContentRow) lastTitleContentRow = r;
  let spacerRow = -1;
  for (const rowEl of rowNodes) {
    const r = parseInt(rowEl.getAttribute("r"), 10);
    if (r > lastTitleContentRow && r < firstHeaderRow && !rowHasContent.has(r)) {
      spacerRow = r;
      break;
    }
  }

  // estilo "fuente" por (fila de encabezado, campo): el de la celda original más cercana
  const styleForHeaderField = (rowEl, fieldIdx) => {
    const leaf = plan.leaves[fieldIdx];
    const wanted = (leaf.c + leaf.c2) / 2;
    let best = null;
    let bestDist = Infinity;
    for (const cell of Array.from(rowEl.getElementsByTagName("c"))) {
      if (!cell.hasAttribute("s")) continue;
      const p = decodeRef(cell.getAttribute("r"));
      const d = Math.abs(p.col - wanted);
      if (d < bestDist) {
        bestDist = d;
        best = cell.getAttribute("s");
      }
    }
    return best;
  };

  // 2) reconstruir cada fila
  const contentWidth = new Map(); // col salida -> ancho sugerido
  const bumpWidth = (col, w) => {
    if (!contentWidth.has(col) || w > contentWidth.get(col)) contentWidth.set(col, w);
  };

  let outR = 0; // numeración nueva de filas (sin huecos)

  for (const rowEl of rowNodes) {
    const r = parseInt(rowEl.getAttribute("r"), 10);

    // fila vacía (que no es encabezado ni el único separador): se elimina
    if (!rowHasContent.has(r) && !headerRowSet.has(r) && r !== spacerRow) {
      sheetData.removeChild(rowEl);
      continue;
    }

    outR++;
    rowEl.setAttribute("r", String(outR));

    const originalCells = Array.from(rowEl.getElementsByTagName("c"));

    // estilos de relleno de encabezado antes de vaciar la fila
    const headerFieldStyles = [];
    if (headerRowSet.has(r)) {
      for (let i = 0; i < plan.fieldCount; i++) {
        headerFieldStyles[i] = i < plan.leaves.length ? styleForHeaderField(rowEl, i) : null;
      }
    }

    const kept = new Map(); // col salida -> nodo
    let contentCount = 0;

    for (const cell of originalCells) {
      const pos = decodeRef(cell.getAttribute("r"));
      const key = pos ? `${pos.row},${pos.col}` : "";
      const target = pos ? plan.targets.get(key) : undefined;
      rowEl.removeChild(cell);
      if (target === undefined) continue; // vacía o sin contenido: se descarta

      const col = title.colOf.has(key) ? title.colOf.get(key) : outCol(target);
      cell.setAttribute("r", `${numberToColumn(col)}${outR}`);
      kept.set(col, cell);
      contentCount++;

      cell.__len = cellText(cell, sharedStrings).length;
    }

    // fechas con hora (número con fracción): necesitan ancho amplio aunque estén en el título
    for (const [col, cell] of kept) {
      const v = parseFloat((cell.getElementsByTagName("v")[0] || {}).textContent);
      if (!isStringCell(cell) && !isNaN(v) && v > 30000 && v < 60000 && v % 1 !== 0) bumpWidth(col, 22);
    }

    // filas de tabla: se usan para calcular anchos
    const isTableRow = headerRowSet.has(r) || (r > firstHeaderRow && contentCount >= 3);
    if (isTableRow) {
      for (const [col, cell] of kept) {
        const t = cell.getAttribute("t");
        const isText = t === "s" || t === "inlineStr" || t === "str";
        bumpWidth(col, isText ? cell.__len + 3 : Math.max(cell.__len + 4, 12));
      }
    }

    // relleno del encabezado: una celda con estilo por cada campo
    if (headerRowSet.has(r)) {
      for (let i = 0; i < plan.leaves.length; i++) {
        const col = outCol(i);
        if (!kept.has(col)) {
          kept.set(col, makeCell(xmlDoc, nsUri, `${numberToColumn(col)}${outR}`, headerFieldStyles[i]));
        }
      }

      // rótulos de grupo: centrar en la selección sobre sus columnas
      for (const g of plan.groups) {
        if (g.row !== r) continue;
        const labelCell = kept.get(outCol(g.firstField));
        const baseStyle = labelCell && labelCell.hasAttribute("s") ? parseInt(labelCell.getAttribute("s"), 10) : 0;
        const variant = ccVariants.get(baseStyle);
        if (variant === undefined || g.lastField <= g.firstField) continue;
        for (let f = g.firstField; f <= g.lastField; f++) {
          const col = outCol(f);
          let c = kept.get(col);
          if (!c) {
            c = makeCell(xmlDoc, nsUri, `${numberToColumn(col)}${outR}`, variant);
            kept.set(col, c);
          }
          c.setAttribute("s", String(variant));
        }
      }

      // encabezados de columnas numéricas / fechas: a la derecha, igual que sus datos
      // (los rótulos de grupo con varias columnas se quedan centrados)
      for (const [col, c] of kept) {
        const f = col - 1 - offset;
        if (!numericFields.has(f)) continue;
        const inGroup = plan.groups.some(
          (g) => g.row === r && g.lastField > g.firstField && f >= g.firstField && f <= g.lastField
        );
        if (inGroup) continue;
        const base = c.hasAttribute("s") ? parseInt(c.getAttribute("s"), 10) : 0;
        const rv = rightVariants.get(base);
        if (rv !== undefined) c.setAttribute("s", String(rv));
      }
    }

    // títulos / rótulos de sección: sin ajuste de texto
    if (!headerRowSet.has(r) && (r < firstHeaderRow || contentCount < 3)) {
      for (const cell of kept.values()) {
        if (!cell.hasAttribute("s")) continue;
        const nv = noWrapVariants.get(parseInt(cell.getAttribute("s"), 10));
        if (nv !== undefined) cell.setAttribute("s", String(nv));
      }
    }

    // título: el primer texto de cada fila lleva sangría para separarlo del logo
    if (r < firstHeaderRow && indentLevels > 0 && styleBook) {
      const first = kept.get(titleFirstCol);
      if (first) {
        const base = first.hasAttribute("s") ? parseInt(first.getAttribute("s"), 10) : 0;
        const iv = styleBook.variant(base, `indent${indentLevels}`, indentMutator(indentLevels));
        if (iv !== undefined) first.setAttribute("s", String(iv));
      }
    }

    // volver a insertar en orden de columna
    for (const col of Array.from(kept.keys()).sort((a, b) => a - b)) rowEl.appendChild(kept.get(col));
    rowEl.removeAttribute("spans");

    // alturas: el bloque de título original usa filas diminutas; las que
    // tienen contenido pasan a una altura legible y el separador queda fino.
    if (r < firstHeaderRow) {
      if (contentCount > 0) {
        rowEl.removeAttribute("hidden");
        rowEl.setAttribute("ht", "15");
        rowEl.setAttribute("customHeight", "1");
      } else {
        rowEl.removeAttribute("hidden");
        rowEl.setAttribute("ht", "5");
        rowEl.setAttribute("customHeight", "1");
      }
    } else if (headerRowSet.has(r)) {
      const ht = parseFloat(rowEl.getAttribute("ht") || "0");
      if (ht < 15) {
        rowEl.setAttribute("ht", "15");
        rowEl.setAttribute("customHeight", "1");
      }
    }
  }

  // 3) anchos de columna
  const widthOf = (c) => Math.min(Math.max(contentWidth.get(c) || 12, 10), MAX_COL_WIDTH);

  // que ninguna etiqueta del título quede cortada por la celda de al lado
  for (const rq of title.reqs) {
    let have = 0;
    for (let c = rq.from; c <= rq.to; c++) have += widthOf(c);
    let deficit = rq.need - have;
    for (let c = rq.to; c >= rq.from && deficit > 0; c--) {
      const add = Math.min(MAX_COL_WIDTH - widthOf(c), deficit);
      if (add > 0) {
        contentWidth.set(c, widthOf(c) + add);
        deficit -= add;
      }
    }
  }

  let colsNode = xmlDoc.getElementsByTagName("cols")[0];
  if (!colsNode) {
    colsNode = xmlDoc.createElementNS(nsUri, "cols");
    worksheet.insertBefore(colsNode, sheetData);
  } else {
    while (colsNode.firstChild) colsNode.removeChild(colsNode.firstChild);
  }
  const addCol = (idx, width) => {
    const col = xmlDoc.createElementNS(nsUri, "col");
    col.setAttribute("min", String(idx));
    col.setAttribute("max", String(idx));
    col.setAttribute("width", String(width));
    col.setAttribute("customWidth", "1");
    colsNode.appendChild(col);
  };
  for (let c = offset + 1; c <= lastOutCol; c++) addCol(c, widthOf(c));

  // 4) dimensión de la hoja y elementos que apuntaban a filas/columnas viejas
  const dim = xmlDoc.getElementsByTagName("dimension")[0];
  if (dim) dim.setAttribute("ref", `A1:${numberToColumn(lastOutCol)}${Math.max(outR, 1)}`);
  for (const tag of ["colBreaks", "rowBreaks", "conditionalFormatting", "dataValidations", "hyperlinks"]) {
    for (const node of Array.from(xmlDoc.getElementsByTagName(tag))) node.parentNode.removeChild(node);
  }
}

/* ---------- logo: esquina superior izquierda, sin deformarse ---------- */

async function readLogoAspect(zip) {
  const hasDrawing = Object.keys(zip.files).some((n) => /^xl\/drawings\/drawing\d+\.xml$/i.test(n));
  if (!hasDrawing) return null;

  // proporción real de la imagen (PNG); si no se puede leer, la del logo conocido
  let aspect = 228 / 66;
  const png = Object.keys(zip.files).find((n) => /^xl\/media\/.*\.png$/i.test(n));
  if (png) {
    const bytes = await zip.files[png].async("uint8array");
    if (bytes.length > 24) {
      const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
      const w = dv.getUint32(16);
      const h = dv.getUint32(20);
      if (w > 0 && h > 0) aspect = w / h;
    }
  }
  return aspect;
}

async function repositionLogo(zip, aspect) {
  const drawingFiles = Object.keys(zip.files).filter((n) => /^xl\/drawings\/drawing\d+\.xml$/i.test(n));
  if (drawingFiles.length === 0 || !aspect) return;

  const heightPx = LOGO_HEIGHT_PX;
  const cx = Math.round(heightPx * aspect * 9525);
  const cy = Math.round(heightPx * 9525);

  // el logo va en la esquina superior izquierda (A1)
  const fromCol = 0;
  const fromOff = LOGO_LEFT_OFFSET_PX;

  for (const file of drawingFiles) {
    const doc = parseXml(await zip.files[file].async("text"), file);
    const anchors = Array.from(doc.getElementsByTagNameNS(XDR_NS, "twoCellAnchor"));

    anchors.forEach((anchor, idx) => {
      if (idx > 0) return;

      const root = anchor.parentNode;
      const one = doc.createElementNS(XDR_NS, "xdr:oneCellAnchor");

      const from = doc.createElementNS(XDR_NS, "xdr:from");
      for (const [tag, val] of [
        ["col", String(fromCol)],
        ["colOff", String(Math.round(fromOff * 9525))],
        ["row", "0"],
        ["rowOff", "0"],
      ]) {
        const n = doc.createElementNS(XDR_NS, `xdr:${tag}`);
        n.textContent = val;
        from.appendChild(n);
      }
      one.appendChild(from);

      const ext = doc.createElementNS(XDR_NS, "xdr:ext");
      ext.setAttribute("cx", String(cx));
      ext.setAttribute("cy", String(cy));
      one.appendChild(ext);

      for (const child of Array.from(anchor.childNodes)) {
        if (child.nodeName === "xdr:from" || child.nodeName === "xdr:to") continue;
        one.appendChild(child);
      }

      root.replaceChild(one, anchor);
    });

    zip.file(file, new XMLSerializer().serializeToString(doc));
  }
}

/* ============================================================
   API: procesa un zip ya cargado
   ============================================================ */

export async function processGenericReport(zip, sharedStrings) {
  const sheetFiles = Object.keys(zip.files).filter((n) => /^xl\/worksheets\/sheet\d+\.xml$/i.test(n));

  // pasada 1: leer y planificar todas las hojas
  const parsed = [];
  const labelStyles = new Set();
  const noWrapStyles = new Set();
  const headerStyles = new Set([0]);
  let mergesTotal = 0;

  for (const sheetFile of sheetFiles) {
    const xmlDoc = parseXml(await zip.files[sheetFile].async("text"), sheetFile);
    const grid = readGrid(xmlDoc, sharedStrings);
    mergesTotal += grid.merges.length;

    // hoja sin tabla (ej. vacía): se deja tal cual
    if (grid.cells.length === 0) {
      parsed.push({ sheetFile, xmlDoc, grid, plan: null });
      continue;
    }

    const plan = planGenericLayout(
      { ...grid },
      grid.defaultColWidth ? { defaultColWidth: grid.defaultColWidth } : {}
    );
    if (!plan.ok) {
      throw new Error(`${sheetFile}: ${plan.reason}`);
    }

    // estilos base de los rótulos de grupo
    const sheetData = xmlDoc.getElementsByTagName("sheetData")[0];
    for (const row of Array.from(sheetData.getElementsByTagName("row"))) {
      const r = parseInt(row.getAttribute("r"), 10);
      if (!plan.groups.some((g) => g.row === r)) continue;
      for (const cell of Array.from(row.getElementsByTagName("c"))) {
        if (cell.hasAttribute("s")) labelStyles.add(parseInt(cell.getAttribute("s"), 10));
      }
      labelStyles.add(0);
    }

    // estilos de las filas de encabezado (para las variantes alineadas a la derecha)
    for (const row of Array.from(sheetData.getElementsByTagName("row"))) {
      const r = parseInt(row.getAttribute("r"), 10);
      if (!plan.headerRows.includes(r)) continue;
      for (const cell of Array.from(row.getElementsByTagName("c"))) {
        if (cell.hasAttribute("s")) headerStyles.add(parseInt(cell.getAttribute("s"), 10));
      }
    }

    // estilos de filas "de rótulo" (título o menos de 3 valores) para quitarles el ajuste de texto
    const perRow = new Map();
    for (const key of plan.targets.keys()) {
      const r = parseInt(key.split(",")[0], 10);
      perRow.set(r, (perRow.get(r) || 0) + 1);
    }
    for (const row of Array.from(sheetData.getElementsByTagName("row"))) {
      const r = parseInt(row.getAttribute("r"), 10);
      if (plan.headerRows.includes(r)) continue;
      if (!(r < plan.headerRows[0] || (perRow.get(r) || 0) < 3)) continue;
      for (const cell of Array.from(row.getElementsByTagName("c"))) {
        const pos = decodeRef(cell.getAttribute("r"));
        if (pos && plan.targets.has(`${pos.row},${pos.col}`) && cell.hasAttribute("s")) {
          noWrapStyles.add(parseInt(cell.getAttribute("s"), 10));
        }
      }
    }

    parsed.push({ sheetFile, xmlDoc, grid, plan });
  }

  // variantes de estilo (se leen/escriben en styles.xml una vez cada una)
  const ccVariants = await createStyleVariants(zip, labelStyles, centerContinuousMutator);
  const noWrapVariants = await createStyleVariants(zip, noWrapStyles, noWrapMutator);
  const rightVariants = await createStyleVariants(zip, headerStyles, rightAlignMutator);

  // estilos con sangría (se crean bajo demanda al aplicar cada hoja)
  const styleBook = await loadStyleBook(zip);

  // ancho que ocupa el logo (para que el título no quede debajo de él)
  const logoAspect = await readLogoAspect(zip);
  const logoWidthPx = logoAspect ? Math.ceil(LOGO_HEIGHT_PX * logoAspect) : 0;

  // pasada 2: aplicar
  const serializer = new XMLSerializer();
  const summary = [];
  for (const { sheetFile, xmlDoc, grid, plan } of parsed) {
    if (!plan) continue;
    applyPlanToSheet(
      xmlDoc,
      grid,
      plan,
      sharedStrings,
      ccVariants,
      noWrapVariants,
      rightVariants,
      logoWidthPx,
      styleBook
    );
    zip.file(sheetFile, serializer.serializeToString(xmlDoc));
    summary.push({
      sheetFile,
      headerRows: plan.headerRows,
      fields: plan.leaves.map((l) => l.text),
    });
  }

  if (styleBook) styleBook.save();
  await repositionLogo(zip, logoAspect);

  zip.__gtnProcessedMerges = mergesTotal;
  zip.__genericSummary = summary;
  return zip;
}

export { loadSharedStrings as loadSharedStringsGeneric };