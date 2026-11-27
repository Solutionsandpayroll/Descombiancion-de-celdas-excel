/* ============================================================
   genericLayout.js
   Lógica PURA (sin DOM) para reportes "de formato libre" tipo
   NOM714, NOM1571, etc.: reportes de Siigo/Nova pintados con
   celdas combinadas y columnas separadoras diminutas u ocultas.

   Idea: en vez de depender de letras de columna fijas, se lee la
   GEOMETRÍA (posición horizontal real, usando los anchos de columna)
   de cada campo del encabezado y cada celda con contenido se
   "engancha" al campo del encabezado que queda debajo de ella.
   Así funciona aunque cambie el reporte, el número de columnas, los
   anchos, o aunque filas de totales usen columnas distintas a las
   de los datos (caso de NOM1571).
   ============================================================ */

export const GENERIC_DEFAULTS = {
  minHeaderCells: 5, // mínimo de celdas de texto para considerar una fila como encabezado
  maxSubHeaderLevels: 2, // niveles extra de encabezado (ej. "Causación" -> "Inicio / Final")
  defaultColWidth: 8.43,
  eps: 0.25, // ancho mínimo para columnas ocultas / de ancho cero
};

/* ---------- utilidades de columna ---------- */

export function columnToNumber(column) {
  let result = 0;
  for (let i = 0; i < column.length; i++) {
    result = result * 26 + column.charCodeAt(i) - 64;
  }
  return result;
}

export function numberToColumn(number) {
  let result = "";
  while (number > 0) {
    const remainder = (number - 1) % 26;
    result = String.fromCharCode(65 + remainder) + result;
    number = Math.floor((number - 1) / 26);
  }
  return result;
}

/**
 * colInfo: [{min, max, width, hidden}] tal cual vienen en <cols>.
 * Devuelve getX(col) -> {x0, x1} en "unidades de ancho de carácter".
 */
export function buildGeometry(colInfo, maxCol, opts = {}) {
  const o = { ...GENERIC_DEFAULTS, ...opts };
  const widths = new Array(maxCol + 2).fill(o.defaultColWidth);

  for (const ci of colInfo || []) {
    for (let c = ci.min; c <= Math.min(ci.max, maxCol + 1); c++) {
      if (ci.hidden) widths[c] = 0;
      else if (ci.width !== undefined && !isNaN(ci.width)) widths[c] = ci.width;
    }
  }

  const x = new Array(maxCol + 3).fill(0);
  for (let c = 1; c <= maxCol + 1; c++) {
    x[c + 1] = x[c] + widths[c];
  }

  return {
    widths,
    // extensión horizontal de un rango de columnas [c1..c2]
    span(c1, c2) {
      const x0 = x[c1];
      let x1 = x[c2 + 1];
      if (x1 - x0 < o.eps) x1 = x0 + o.eps;
      return { x0, x1 };
    },
  };
}

function overlap(a, b) {
  return Math.max(0, Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0));
}

function center(a) {
  return (a.x0 + a.x1) / 2;
}

/* ============================================================
   PLAN
   grid = {
     cells:  [{ r, c, text, isString }]   // solo celdas con contenido real
     merges: [{ r1, c1, r2, c2 }],
     colInfo: [{min,max,width,hidden}],
     maxCol, maxRow
   }
   ============================================================ */

export function planGenericLayout(grid, opts = {}) {
  const o = { ...GENERIC_DEFAULTS, ...opts };
  const geo = buildGeometry(grid.colInfo, grid.maxCol, o);

  // ---- índices ----
  const mergeByTopLeft = new Map();
  for (const m of grid.merges) mergeByTopLeft.set(`${m.r1},${m.c1}`, m);

  const rows = new Map(); // r -> cells ordenadas por c
  for (const cell of grid.cells) {
    const m = mergeByTopLeft.get(`${cell.r},${cell.c}`);
    const enriched = {
      ...cell,
      c2: m ? m.c2 : cell.c,
      r2: m ? m.r2 : cell.r,
    };
    enriched.ext = geo.span(enriched.c, enriched.c2);
    if (!rows.has(cell.r)) rows.set(cell.r, []);
    rows.get(cell.r).push(enriched);
  }
  for (const list of rows.values()) list.sort((a, b) => a.c - b.c);

  const rowNumbers = Array.from(rows.keys()).sort((a, b) => a - b);

  // ---- 1) fila de encabezado ----
  let headerRow = opts.headerRow || null;
  if (!headerRow) {
    for (const r of rowNumbers) {
      const strings = rows.get(r).filter((x) => x.isString && x.text.trim() !== "");
      if (strings.length < o.minHeaderCells) continue;

      // debe haber datos numéricos poco después (evita confundir un título largo)
      const hasNumbersBelow = rowNumbers.some(
        (rr) => rr > r && rr <= r + 30 && rows.get(rr).some((x) => !x.isString)
      );
      if (!hasNumbersBelow) continue;

      headerRow = r;
      break;
    }
  }

  if (!headerRow) {
    return { ok: false, reason: "No se encontró una fila de encabezado de tabla." };
  }

  // ---- 2) sub-encabezados (niveles extra bajo etiquetas combinadas) ----
  const headerRows = [headerRow];
  for (let lvl = 0; lvl < o.maxSubHeaderLevels; lvl++) {
    const prev = headerRows[headerRows.length - 1];
    const next = prev + 1;
    const nextCells = rows.get(next);
    if (!nextCells || nextCells.length === 0) break;
    if (nextCells.some((x) => !x.isString)) break;

    const prevGroups = (rows.get(prev) || []).filter((x) => x.c2 > x.c);
    const allInsideGroups = nextCells.every((x) =>
      prevGroups.some((g) => x.c >= g.c && x.c2 <= g.c2)
    );
    if (!allInsideGroups) break;

    headerRows.push(next);
  }

  const headerCells = [];
  for (const r of headerRows) for (const cell of rows.get(r) || []) headerCells.push({ ...cell, hr: r });

  // ---- 3) hojas (campos) y grupos ----
  const isGroup = (cell) =>
    headerCells.some(
      (other) => other.hr > cell.hr && other.c >= cell.c && other.c2 <= cell.c2 && other !== cell
    );

  const leaves = headerCells.filter((x) => !isGroup(x)).sort((a, b) => a.ext.x0 - b.ext.x0 || a.c - b.c);
  const groups = headerCells.filter(isGroup);

  const fieldIndexOfLeaf = new Map(); // "r,c" -> índice
  leaves.forEach((leaf, i) => fieldIndexOfLeaf.set(`${leaf.r},${leaf.c}`, i));

  const targets = new Map(); // "r,c" -> índice de campo (0-based)

  for (const leaf of leaves) targets.set(`${leaf.r},${leaf.c}`, fieldIndexOfLeaf.get(`${leaf.r},${leaf.c}`));

  const resolvedGroups = [];
  for (const g of groups) {
    const under = leaves
      .map((l, i) => ({ l, i }))
      .filter(({ l }) => l.hr > g.hr && l.c >= g.c && l.c2 <= g.c2);
    if (under.length === 0) continue;
    const first = Math.min(...under.map((u) => u.i));
    const last = Math.max(...under.map((u) => u.i));
    targets.set(`${g.r},${g.c}`, first);
    resolvedGroups.push({ row: g.r, firstField: first, lastField: last });
  }

  // ---- 4) engancha TODAS las demás celdas con contenido a un campo ----
  const headerKeys = new Set(headerCells.map((x) => `${x.r},${x.c}`));
  let maxField = leaves.length - 1;

  for (const r of rowNumbers) {
    if (headerRows.includes(r)) continue;

    let last = -1;
    for (const cell of rows.get(r)) {
      if (headerKeys.has(`${cell.r},${cell.c}`)) continue;

      // mejor campo: mayor solapamiento; si no hay, el centro más cercano
      let best = -1;
      let bestOv = 0;
      let bestDist = Infinity;
      leaves.forEach((leaf, i) => {
        const ov = overlap(cell.ext, leaf.ext);
        const dist = Math.abs(center(cell.ext) - center(leaf.ext));
        if (ov > bestOv + 1e-9 || (Math.abs(ov - bestOv) <= 1e-9 && dist < bestDist)) {
          best = i;
          bestOv = ov;
          bestDist = dist;
        }
      });

      let idx = best;
      // preserva el orden izquierda → derecha dentro de la fila
      if (idx <= last) idx = last + 1;
      last = idx;
      if (idx > maxField) maxField = idx;
      targets.set(`${cell.r},${cell.c}`, idx);
    }
  }

  return {
    ok: true,
    headerRow,
    headerRows,
    fieldCount: maxField + 1,
    leaves: leaves.map((l, i) => ({ index: i, r: l.r, c: l.c, c2: l.c2, text: l.text })),
    groups: resolvedGroups,
    targets, // Map "r,c" -> índice de campo 0-based
    geometry: geo,
  };
}