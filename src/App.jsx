import React, { useState, useMemo } from "react";
import * as XLSX from "xlsx";

import {
  UploadCloud,
  CheckCircle2,
  Download,
  ArrowRight,
  RefreshCw,
  AlertCircle,
  Layers,
  FileSpreadsheet,
  X,
  User,
  Info,
  ChevronDown,
  Table,
} from "lucide-react";

import {
  analyzeGTNFile,
  processExcelWithJSZip,
  downloadProcessedExcel,
} from "./utils/excelProcessor";

import logoImage from "./assets/logo.jpeg";

import "./App.css";

/* Etiquetas legibles del tipo de reporte detectado */
const REPORT_TYPE_LABELS = {
  gtn: "Columnario GTN",
  generic: "Reporte NOM (formato libre)",
};

function App() {
  /* =========================================================
      ESTADOS
  ========================================================= */

  const [file, setFile] = useState(null);
  const [fileInfo, setFileInfo] = useState(null);
  const [status, setStatus] = useState("idle");
  const [processedZip, setProcessedZip] = useState(null);
  const [errorMessage, setErrorMessage] = useState("");
  const [isDragging, setIsDragging] = useState(false);
  const [showHelp, setShowHelp] = useState(false);
  const [previewWorkbook, setPreviewWorkbook] = useState(null);
  // "auto" = detecta el tipo; "gtn" = fuerza columnario GTN; "generic" = fuerza reporte NOM
  const [reportMode, setReportMode] = useState("auto");

  /* =========================================================
      VALIDAR ARCHIVO
  ========================================================= */

  const isExcelFile = (selectedFile) => {
    if (!selectedFile) {
      return false;
    }

    const name = selectedFile.name.toLowerCase();

    return name.endsWith(".xlsx") || name.endsWith(".xls");
  };

  /* =========================================================
      CARGAR ARCHIVO
  ========================================================= */

  const handleFileDrop = async (selectedFile) => {
    if (!selectedFile) {
      return;
    }

    if (!isExcelFile(selectedFile)) {
      setStatus("error");
      setErrorMessage(
        "Formato no válido. Selecciona un archivo Excel (.xlsx o .xls)."
      );
      return;
    }

    setFile(selectedFile);
    setStatus("analyzing");
    setErrorMessage("");
    setFileInfo(null);
    setProcessedZip(null);
    setPreviewWorkbook(null);
    setReportMode("auto");

    try {
      const info = await analyzeGTNFile(selectedFile);
      setFileInfo(info);

      const data = await selectedFile.arrayBuffer();
      const workbook = XLSX.read(data, {
        type: "array",
        cellStyles: true,
        cellDates: true,
        cellFormula: true,
      });

      setPreviewWorkbook(workbook);
      setStatus("ready");
    } catch (error) {
      console.error(error);
      setStatus("error");
      setErrorMessage(
        "No se pudo leer el archivo Excel. Verifica que el archivo no esté dañado."
      );
    }
  };

  /* =========================================================
      INPUT
  ========================================================= */

  const handleFileChange = (event) => {
    const selectedFile = event.target.files?.[0];

    if (selectedFile) {
      handleFileDrop(selectedFile);
    }
  };

  /* =========================================================
      DRAG OVER
  ========================================================= */

  const handleDragOver = (event) => {
    event.preventDefault();
    event.stopPropagation();
    setIsDragging(true);
  };

  /* =========================================================
      DRAG LEAVE
  ========================================================= */

  const handleDragLeave = (event) => {
    event.preventDefault();
    event.stopPropagation();
    setIsDragging(false);
  };

  /* =========================================================
      DROP
  ========================================================= */

  const handleDrop = (event) => {
    event.preventDefault();
    event.stopPropagation();
    setIsDragging(false);

    const droppedFile = event.dataTransfer.files?.[0];

    if (droppedFile) {
      handleFileDrop(droppedFile);
    }
  };

  /* =========================================================
      PROCESAR
  ========================================================= */

  const handleProcess = async () => {
    if (!file) {
      return;
    }

    setStatus("processing");
    setErrorMessage("");

    try {
      await new Promise((resolve) => setTimeout(resolve, 400));

      const result = await processExcelWithJSZip(file, { mode: reportMode });
      setProcessedZip(result);

      const processedArrayBuffer = await result.generateAsync({
        type: "arraybuffer",
      });

      const workbook = XLSX.read(processedArrayBuffer, {
        type: "array",
        cellStyles: true,
        cellDates: true,
        cellFormula: true,
      });

      setPreviewWorkbook(workbook);
      setStatus("success");
    } catch (error) {
      console.error("ERROR PROCESANDO:", error);
      setStatus("error");
      setErrorMessage(
        error?.message ||
          "Ocurrió un error al descombinar las celdas del archivo."
      );
    }
  };

  /* =========================================================
      DESCARGAR
  ========================================================= */

  const handleDownload = async () => {
    if (!processedZip || !file) {
      return;
    }

    try {
      await downloadProcessedExcel(processedZip, file.name);
    } catch (error) {
      console.error("ERROR DESCARGANDO:", error);
      setStatus("error");
      setErrorMessage("No fue posible generar el archivo corregido.");
    }
  };

  /* =========================================================
      REINICIAR
  ========================================================= */

  const resetAll = () => {
    setFile(null);
    setFileInfo(null);
    setProcessedZip(null);
    setPreviewWorkbook(null);
    setStatus("idle");
    setErrorMessage("");
    setIsDragging(false);
    setReportMode("auto");
  };

  /* =========================================================
      FORMATO TAMAÑO
  ========================================================= */

  const formatFileSize = (bytes) => {
    if (!bytes) {
      return "0 KB";
    }

    const kb = bytes / 1024;

    if (kb < 1024) {
      return `${kb.toFixed(1)} KB`;
    }

    const mb = kb / 1024;

    return `${mb.toFixed(2)} MB`;
  };

  /* =========================================================
      RENDER
  ========================================================= */

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900">
      {/* HEADER */}
      <header className="bg-white border-b border-slate-200">
        <div className="max-w-6xl mx-auto px-6 py-5">
          <div className="flex items-center justify-between">
            {/* LOGO */}
            <div className="flex items-center">
              <img
                src={logoImage}
                alt="Solutions & Payroll"
                className="h-16 w-auto object-contain"
              />
            </div>

            {/* USUARIO */}
            <div className="flex items-center gap-3 px-5 py-3 rounded-xl bg-blue-50 border border-blue-200 text-slate-800">
              <User className="w-6 h-6 text-blue-700" />
              <span className="font-semibold">Bienvenido, Usuario</span>
            </div>
          </div>
        </div>
      </header>

      {/* CONTENIDO */}
      <main className="max-w-6xl mx-auto px-6 py-8">
        {/* TITULO */}
        <div className="text-center mb-6">
          <h2 className="text-3xl md:text-4xl font-bold">
            Descombinador de celdas Excel 
          </h2>
          <p className="mt-3 text-slate-500 max-w-2xl mx-auto">
            Carga tus archivos de Costos y Provisiones, Consolidado,
            Columnarios o reportes NOM (libro de vacaciones, consolidado de
            prestaciones, etc.) para descombinar automáticamente las celdas.
          </p>
        </div>

        {/* COMO USAR */}
        <div className="mb-8">
          <button
            type="button"
            onClick={() => setShowHelp(!showHelp)}
            className="w-full flex items-center justify-between px-5 py-4 rounded-2xl bg-blue-50 border border-blue-200 hover:bg-blue-100 transition-colors cursor-pointer"
          >
            <div className="flex items-center gap-3">
              <Info className="w-6 h-6 text-blue-700" />
              <span className="font-semibold">¿Cómo usar esta aplicación?</span>
            </div>
            <ChevronDown
              className={`w-5 h-5 text-blue-700 transition-transform ${
                showHelp ? "rotate-180" : ""
              }`}
            />
          </button>

          {showHelp && (
            <div className="mt-2 bg-white border border-blue-100 rounded-xl p-5 text-sm text-slate-600">
              <p className="mb-2">
                <strong>1.</strong> Carga el archivo Excel.
              </p>
              <p className="mb-2">
                <strong>2.</strong> La aplicación detectará las celdas
                combinadas y el tipo de archivo (columnario GTN o reporte NOM).
              </p>
              <p className="mb-2">
                <strong>3.</strong> Si el tipo detectado no es el correcto,
                cámbialo en "Tipo de archivo". Luego presiona "Procesar y
                descombinar Excel".
              </p>
              <p>
                <strong>4.</strong> Revisa la vista previa y descarga el Excel corregido.
              </p>
            </div>
          )}
        </div>

        {/* CARD */}
        <div className="bg-white border border-slate-200 rounded-2xl shadow-sm overflow-hidden">
          {/* INICIAL */}
          {status === "idle" && (
            <div className="p-8">
              <div className="flex items-center gap-3 mb-5">
                <FileSpreadsheet className="w-6 h-6 text-blue-700" />
                <h3 className="text-lg font-semibold">Archivo Excel</h3>
              </div>

              <label
                onDragOver={handleDragOver}
                onDragLeave={handleDragLeave}
                onDrop={handleDrop}
                className={`flex flex-col items-center justify-center w-full min-h-[280px] rounded-2xl border-2 border-dashed cursor-pointer transition-all ${
                  isDragging
                    ? "border-blue-600 bg-blue-50"
                    : "border-slate-300 bg-slate-50 hover:border-blue-500 hover:bg-blue-50/50"
                }`}
              >
                <div className="flex flex-col items-center text-center">
                  <div
                    className={`w-16 h-16 rounded-full flex items-center justify-center mb-5 ${
                      isDragging
                        ? "bg-blue-600 text-white"
                        : "bg-blue-100 text-blue-700"
                    }`}
                  >
                    <UploadCloud className="w-8 h-8" />
                  </div>

                  <p className="text-lg font-semibold">
                    {isDragging
                      ? "Suelta el archivo aquí"
                      : "Arrastra tu archivo Excel aquí"}
                  </p>

                  <p className="text-sm text-slate-500 mt-2">
                    o haz clic para seleccionarlo
                  </p>

                  <span className="mt-5 px-4 py-2 rounded-full bg-white border border-slate-200 text-xs text-slate-500">
                    Formatos aceptados: .xlsx, .xls
                  </span>
                </div>

                <input
                  type="file"
                  className="hidden"
                  accept=".xlsx,.xls"
                  onChange={handleFileChange}
                />
              </label>
            </div>
          )}

          {/* ANALIZANDO */}
          {status === "analyzing" && (
            <div className="p-16 text-center">
              <RefreshCw className="w-12 h-12 text-blue-600 animate-spin mx-auto" />
              <h3 className="text-xl font-bold mt-5">Analizando archivo...</h3>
              <p className="text-sm text-slate-500 mt-2">
                Revisando hojas y celdas combinadas.
              </p>
            </div>
          )}

          {/* LISTO */}
          {status === "ready" && fileInfo && (
            <div className="p-8">
              <div className="flex items-start justify-between mb-6">
                <div>
                  <p className="text-sm text-blue-600 font-semibold">
                    Archivo detectado
                  </p>
                  <h3 className="text-xl font-bold mt-1 break-all">
                    {file?.name}
                  </h3>
                  <p className="text-sm text-slate-500 mt-1">
                    {formatFileSize(file?.size)}
                  </p>
                </div>

                <button
                  onClick={resetAll}
                  className="p-2 rounded-lg hover:bg-slate-100 text-slate-500 cursor-pointer"
                >
                  <X className="w-5 h-5" />
                </button>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-3 gap-4 mb-6">
                <StatCard
                  label="Tamaño"
                  value={formatFileSize(file?.size)}
                />
                <StatCard
                  label="Hojas"
                  value={fileInfo.sheetNames.length}
                />
                <StatCard
                  label="Celdas combinadas"
                  value={fileInfo.mergesCount}
                />
              </div>

              <div className="bg-slate-50 border border-slate-200 rounded-xl p-5 mb-6">
                <div className="flex items-center gap-2 mb-3">
                  <Layers className="w-5 h-5 text-blue-700" />
                  <span className="font-semibold text-slate-800">
                    Resumen del análisis
                  </span>
                </div>
                <p className="text-sm text-slate-600">
                  Se identificaron {fileInfo.mergesCount} celdas combinadas en{" "}
                  {fileInfo.sheetNames.length} hoja(s). Haz clic en procesar
                  para descombinarlas.
                </p>
                <p className="text-sm text-slate-600 mt-2">
                  Tipo detectado:{" "}
                  <strong>
                    {REPORT_TYPE_LABELS[fileInfo.reportType] ||
                      fileInfo.reportType}
                  </strong>
                  {fileInfo.reportCode ? ` (${fileInfo.reportCode})` : ""}
                </p>
              </div>

              {/* TIPO DE ARCHIVO */}
              <div className="mb-6">
                <label
                  htmlFor="report-mode"
                  className="block text-sm font-semibold text-slate-700 mb-2"
                >
                  Tipo de archivo
                </label>
                <select
                  id="report-mode"
                  value={reportMode}
                  onChange={(e) => setReportMode(e.target.value)}
                  className="w-full px-4 py-3 rounded-xl border border-slate-300 bg-white text-slate-800 focus:outline-none focus:border-blue-500 cursor-pointer"
                >
                  <option value="auto">
                    Automático (detectado:{" "}
                    {REPORT_TYPE_LABELS[fileInfo.reportType] ||
                      fileInfo.reportType}
                    )
                  </option>
                  <option value="gtn">Columnario GTN (flujo original)</option>
                  <option value="generic">
                    Reporte NOM / formato libre (NOM714, NOM1571, ...)
                  </option>
                </select>
              </div>

              <button
                type="button"
                onClick={handleProcess}
                className="w-full py-4 px-6 rounded-xl bg-blue-600 hover:bg-blue-700 text-white font-semibold flex items-center justify-center gap-2 transition-colors cursor-pointer"
              >
                <span>Procesar y descombinar Excel</span>
                <ArrowRight className="w-5 h-5" />
              </button>
            </div>
          )}

          {/* PROCESANDO */}
          {status === "processing" && (
            <div className="p-16 text-center">
              <RefreshCw className="w-12 h-12 text-blue-600 animate-spin mx-auto" />
              <h3 className="text-xl font-bold mt-5">Procesando Excel...</h3>
              <p className="text-sm text-slate-500 mt-2">
                Descombinando celdas y manteniendo la estructura del contenido.
              </p>
            </div>
          )}

          {/* ÉXITO */}
          {status === "success" && (
            <div className="p-8">
              <div className="flex items-center gap-3 mb-6 text-emerald-600">
                <CheckCircle2 className="w-8 h-8" />
                <div>
                  <h3 className="text-xl font-bold text-slate-900">
                    ¡Archivo procesado con éxito!
                  </h3>
                  <p className="text-sm text-slate-500">
                    Las celdas combinadas se han separado correctamente.
                  </p>
                </div>
              </div>

              {/* VISTA PREVIA TABLA DE RESULTADOS */}
              {previewWorkbook && previewWorkbook.SheetNames.length > 0 && (
                <SheetPreview workbook={previewWorkbook} />
              )}

              <div className="flex flex-col sm:flex-row gap-4 mb-6">
                <button
                  type="button"
                  onClick={handleDownload}
                  className="flex-1 py-4 px-6 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white font-semibold flex items-center justify-center gap-2 transition-colors cursor-pointer"
                >
                  <Download className="w-5 h-5" />
                  <span>Descargar Excel Procesado</span>
                </button>

                <button
                  type="button"
                  onClick={resetAll}
                  className="py-4 px-6 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 font-semibold transition-colors cursor-pointer"
                >
                  Cargar otro archivo
                </button>
              </div>
            </div>
          )}

          {/* ERROR */}
          {status === "error" && (
            <div className="p-8 text-center">
              <AlertCircle className="w-12 h-12 text-red-500 mx-auto mb-4" />
              <h3 className="text-xl font-bold text-slate-900 mb-2">
                Ocurrió un error
              </h3>
              <p className="text-slate-600 mb-6 max-w-md mx-auto">
                {errorMessage}
              </p>
              <button
                type="button"
                onClick={resetAll}
                className="py-3 px-6 rounded-xl bg-blue-600 text-white font-semibold hover:bg-blue-700 transition-colors cursor-pointer"
              >
                Intentar nuevamente
              </button>
            </div>
          )}
        </div>
      </main>
    </div>
  );
}

function StatCard({ label, value }) {
  return (
    <div className="bg-slate-50 border border-slate-200 rounded-xl p-4 text-center">
      <span className="text-xs text-slate-500 font-medium block">{label}</span>
      <span className="text-lg font-bold text-slate-800 mt-1 block">
        {value}
      </span>
    </div>
  );
}

/* =========================================================
    VISTA PREVIA (GTN y reportes NOM)
========================================================= */

function formatCell(cell) {
  if (!cell || cell.v === undefined || cell.v === null) return "";
  // Texto tal como se vería en Excel (fechas, moneda, %, etc.)
  if (cell.w !== undefined && cell.w !== "") return String(cell.w);
  if (cell.v instanceof Date) return cell.v.toLocaleDateString("es-CO");
  if (typeof cell.v === "number") {
    return cell.v.toLocaleString("es-CO", { maximumFractionDigits: 2 });
  }
  return String(cell.v);
}

function buildPreviewGrid(worksheet, maxRows) {
  if (!worksheet || !worksheet["!ref"]) {
    return { rows: [], total: 0, headerIdx: -1 };
  }

  const range = XLSX.utils.decode_range(worksheet["!ref"]);
  const grid = [];

  for (let r = range.s.r; r <= range.e.r; r++) {
    const row = [];
    for (let c = range.s.c; c <= range.e.c; c++) {
      const cell = worksheet[XLSX.utils.encode_cell({ r, c })];
      row.push(formatCell(cell).trim());
    }
    grid.push(row);
  }

  // Quitar filas completamente vacías
  const nonEmptyRows = grid.filter((row) => row.some((v) => v !== ""));
  if (nonEmptyRows.length === 0) return { rows: [], total: 0, headerIdx: -1 };

  // Quitar columnas completamente vacías
  const colCount = nonEmptyRows[0].length;
  const keepCols = [];
  for (let c = 0; c < colCount; c++) {
    if (nonEmptyRows.some((row) => row[c] !== "")) keepCols.push(c);
  }
  const compact = nonEmptyRows.map((row) => keepCols.map((c) => row[c]));

  // Fila de encabezado: primera fila (de las 12 primeras) que tenga
  // al menos 60% de las columnas llenas. Si no hay, la primera.
  const filled = compact.map((row) => row.filter((v) => v !== "").length);
  const maxFilled = Math.max(...filled.slice(0, 12));
  let headerIdx = filled
    .slice(0, 12)
    .findIndex((n) => n >= Math.max(2, Math.ceil(maxFilled * 0.6)));
  if (headerIdx < 0) headerIdx = 0;

  return { rows: compact.slice(0, maxRows), total: compact.length, headerIdx };
}

function SheetPreview({ workbook, maxRows = 40 }) {
  const [activeSheet, setActiveSheet] = useState(workbook.SheetNames[0]);
  const sheetName = workbook.SheetNames.includes(activeSheet)
    ? activeSheet
    : workbook.SheetNames[0];

  const { rows, total, headerIdx } = useMemo(
    () => buildPreviewGrid(workbook.Sheets[sheetName], maxRows),
    [workbook, sheetName, maxRows]
  );

  const isNumeric = (v) => /^-?[\d.,$%\s()-]+$/.test(v) && /\d/.test(v);

  return (
    <div className="mb-6 border border-slate-200 rounded-xl overflow-hidden bg-white">
      <div className="p-4 bg-slate-100 font-semibold border-b border-slate-200 text-slate-700 flex items-center gap-2">
        <Table className="w-5 h-5 text-blue-600" />
        <span>Vista previa de datos procesados</span>
      </div>

      {/* PESTAÑAS DE HOJAS */}
      {workbook.SheetNames.length > 1 && (
        <div className="flex gap-1 px-3 pt-3 overflow-x-auto border-b border-slate-200 bg-white">
          {workbook.SheetNames.map((name) => (
            <button
              key={name}
              type="button"
              onClick={() => setActiveSheet(name)}
              className={`px-3 py-2 text-xs font-semibold rounded-t-lg whitespace-nowrap cursor-pointer border border-b-0 ${
                name === sheetName
                  ? "bg-blue-600 text-white border-blue-600"
                  : "bg-slate-50 text-slate-600 border-slate-200 hover:bg-slate-100"
              }`}
            >
              {name}
            </button>
          ))}
        </div>
      )}

      {rows.length === 0 ? (
        <p className="p-6 text-sm text-slate-500 text-center">
          Esta hoja no tiene datos para mostrar.
        </p>
      ) : (
        <div className="overflow-auto max-h-96">
          <table className="w-full text-left text-xs text-slate-700 border-collapse">
            <tbody>
              {rows.map((row, rowIndex) => {
                const isHeader = rowIndex === headerIdx;
                const isTitle = rowIndex < headerIdx;
                return (
                  <tr
                    key={rowIndex}
                    className={`border-b border-slate-100 ${
                      isHeader
                        ? "bg-blue-50 font-bold text-slate-900 sticky top-0"
                        : isTitle
                        ? "bg-slate-50 font-semibold text-slate-800"
                        : "hover:bg-slate-50"
                    }`}
                  >
                    {row.map((cell, colIndex) => (
                      <td
                        key={colIndex}
                        className={`px-3 py-2 border-r border-slate-100 whitespace-nowrap min-w-[90px] ${
                          !isHeader && !isTitle && isNumeric(cell)
                            ? "text-right tabular-nums"
                            : ""
                        }`}
                      >
                        {cell}
                      </td>
                    ))}
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}

      {total > rows.length && (
        <p className="px-4 py-2 text-xs text-slate-500 bg-slate-50 border-t border-slate-200">
          Mostrando {rows.length} de {total} filas. Descarga el Excel para ver todo.
        </p>
      )}
    </div>
  );
}

export default App;