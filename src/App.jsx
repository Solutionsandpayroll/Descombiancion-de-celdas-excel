import React, { useState } from "react";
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
} from "lucide-react";

import {
  analyzeGTNFile,
  processExcelWithJSZip,
  downloadProcessedExcel,
} from "./utils/excelProcessor";

import logoImage from "./assets/logo.jpeg";

import "./App.css";


function App() {
  /* =========================================================
     ESTADOS
  ========================================================= */

  const [file, setFile] = useState(null);

  const [fileInfo, setFileInfo] = useState(null);

  const [status, setStatus] = useState("idle");

  const [processedZip, setProcessedZip] =
    useState(null);

  const [errorMessage, setErrorMessage] =
    useState("");

  const [isDragging, setIsDragging] =
    useState(false);

  const [showHelp, setShowHelp] =
    useState(false);

  /*
   * Workbook utilizado solamente para la
   * vista previa.
   */
  const [previewWorkbook, setPreviewWorkbook] =
    useState(null);


  /* =========================================================
     VALIDAR ARCHIVO
  ========================================================= */

  const isExcelFile = (selectedFile) => {
    if (!selectedFile) {
      return false;
    }

    const name =
      selectedFile.name.toLowerCase();

    return (
      name.endsWith(".xlsx") ||
      name.endsWith(".xls")
    );
  };


  /* =========================================================
     CARGAR ARCHIVO
  ========================================================= */

  const handleFileDrop = async (
    selectedFile
  ) => {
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

    try {
      /*
       * Analizar con JSZip.
       */
      const info =
        await analyzeGTNFile(
          selectedFile
        );

      setFileInfo(info);

      /*
       * Para la vista previa usamos XLSX.
       */
      const data =
        await selectedFile.arrayBuffer();

      const workbook =
        XLSX.read(data, {
          type: "array",
          cellStyles: true,
          cellDates: true,
          cellFormula: true,
        });

      setPreviewWorkbook(
        workbook
      );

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

  const handleFileChange = (
    event
  ) => {
    const selectedFile =
      event.target.files?.[0];

    if (selectedFile) {
      handleFileDrop(
        selectedFile
      );
    }
  };


  /* =========================================================
     DRAG OVER
  ========================================================= */

  const handleDragOver = (
    event
  ) => {
    event.preventDefault();

    event.stopPropagation();

    setIsDragging(true);
  };


  /* =========================================================
     DRAG LEAVE
  ========================================================= */

  const handleDragLeave = (
    event
  ) => {
    event.preventDefault();

    event.stopPropagation();

    setIsDragging(false);
  };


  /* =========================================================
     DROP
  ========================================================= */

  const handleDrop = (
    event
  ) => {
    event.preventDefault();

    event.stopPropagation();

    setIsDragging(false);

    const droppedFile =
      event.dataTransfer.files?.[0];

    if (droppedFile) {
      handleFileDrop(
        droppedFile
      );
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
      await new Promise(
        (resolve) =>
          setTimeout(
            resolve,
            400
          )
      );

      /*
       * Procesar el archivo ORIGINAL
       * utilizando JSZip.
       */
      const result =
        await processExcelWithJSZip(
          file
        );

      setProcessedZip(
        result
      );

      /*
       * Crear vista previa del archivo
       * procesado utilizando XLSX.
       */
      const processedArrayBuffer =
        await result.generateAsync({
          type: "arraybuffer",
        });

      const workbook =
        XLSX.read(
          processedArrayBuffer,
          {
            type: "array",
            cellStyles: true,
            cellDates: true,
            cellFormula: true,
          }
        );

      setPreviewWorkbook(
        workbook
      );

      setStatus("success");

    } catch (error) {
      console.error(
        "ERROR PROCESANDO:",
        error
      );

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
      await downloadProcessedExcel(
        processedZip,
        file.name
      );

    } catch (error) {
      console.error(
        "ERROR DESCARGANDO:",
        error
      );

      setStatus("error");

      setErrorMessage(
        "No fue posible generar el archivo corregido."
      );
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
  };


  /* =========================================================
     FORMATO TAMAÑO
  ========================================================= */

  const formatFileSize = (
    bytes
  ) => {
    if (!bytes) {
      return "0 KB";
    }

    const kb =
      bytes / 1024;

    if (kb < 1024) {
      return `${kb.toFixed(1)} KB`;
    }

    const mb =
      kb / 1024;

    return `${mb.toFixed(2)} MB`;
  };


  /* =========================================================
     RENDER
  ========================================================= */

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900">

      {/* =====================================================
          HEADER
      ===================================================== */}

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

            <div
              className="
                flex
                items-center
                gap-3
                px-5
                py-3
                rounded-xl
                bg-blue-50
                border
                border-blue-200
                text-slate-800
              "
            >

              <User
                className="w-6 h-6 text-blue-700"
              />

              <span className="font-semibold">
                Bienvenido, Usuario
              </span>

            </div>

          </div>

        </div>

      </header>


      {/* =====================================================
          CONTENIDO
      ===================================================== */}

      <main className="max-w-6xl mx-auto px-6 py-8">


        {/* ===================================================
            COMO USAR
        =================================================== */}

        <div className="mb-6">

          <button
            type="button"
            onClick={() =>
              setShowHelp(
                !showHelp
              )
            }
            className="
              w-full
              flex
              items-center
              justify-between
              px-5
              py-4
              rounded-2xl
              bg-blue-50
              border
              border-blue-200
              hover:bg-blue-100
              transition-colors
            "
          >

            <div className="flex items-center gap-3">

              <Info
                className="w-6 h-6 text-blue-700"
              />

              <span className="font-semibold">
                ¿Cómo usar esta aplicación?
              </span>

            </div>

            <ChevronDown
              className={`
                w-5
                h-5
                text-blue-700
                transition-transform
                ${
                  showHelp
                    ? "rotate-180"
                    : ""
                }
              `}
            />

          </button>


          {showHelp && (

            <div
              className="
                mt-2
                bg-white
                border
                border-blue-100
                rounded-xl
                p-5
                text-sm
                text-slate-600
              "
            >

              <p className="mb-2">
                <strong>1.</strong>{" "}
                Carga el archivo Excel.
              </p>

              <p className="mb-2">
                <strong>2.</strong>{" "}
                La aplicación detectará las celdas combinadas.
              </p>

              <p className="mb-2">
                <strong>3.</strong>{" "}
                Presiona "Procesar y descombinar Excel".
              </p>

              <p>
                <strong>4.</strong>{" "}
                Revisa la vista previa y descarga el Excel corregido.
              </p>

            </div>

          )}

        </div>


        {/* ===================================================
            TITULO
        =================================================== */}

        <div className="text-center mb-8">

          <h2 className="text-3xl md:text-4xl font-bold">
            Automatizador de Excel GTN
          </h2>

          <p className="mt-3 text-slate-500 max-w-2xl mx-auto">
            Carga tus archivos de Costos y Provisiones,
            Consolidado o Columnarios para descombinar
            automáticamente las celdas.
          </p>

        </div>


        {/* ===================================================
            CARD
        =================================================== */}

        <div
          className="
            bg-white
            border
            border-slate-200
            rounded-2xl
            shadow-sm
            overflow-hidden
          "
        >

          {/* =================================================
              INICIAL
          ================================================= */}

          {status === "idle" && (

            <div className="p-8">

              <div className="flex items-center gap-3 mb-5">

                <FileSpreadsheet
                  className="w-6 h-6 text-blue-700"
                />

                <h3 className="text-lg font-semibold">
                  Archivo Excel
                </h3>

              </div>


              <label
                onDragOver={handleDragOver}
                onDragLeave={handleDragLeave}
                onDrop={handleDrop}
                className={`
                  flex
                  flex-col
                  items-center
                  justify-center
                  w-full
                  min-h-[280px]
                  rounded-2xl
                  border-2
                  border-dashed
                  cursor-pointer
                  transition-all
                  ${
                    isDragging
                      ? "border-blue-600 bg-blue-50"
                      : "border-slate-300 bg-slate-50 hover:border-blue-500 hover:bg-blue-50/50"
                  }
                `}
              >

                <div className="flex flex-col items-center text-center">

                  <div
                    className={`
                      w-16
                      h-16
                      rounded-full
                      flex
                      items-center
                      justify-center
                      mb-5
                      ${
                        isDragging
                          ? "bg-blue-600 text-white"
                          : "bg-blue-100 text-blue-700"
                      }
                    `}
                  >

                    <UploadCloud className="w-8 h-8" />

                  </div>

                  <p className="text-lg font-semibold">

                    {isDragging
                      ? "Suelta el archivo aquí"
                      : "Arrastra tu archivo Excel aquí"
                    }

                  </p>

                  <p className="text-sm text-slate-500 mt-2">
                    o haz clic para seleccionarlo
                  </p>

                  <span
                    className="
                      mt-5
                      px-4
                      py-2
                      rounded-full
                      bg-white
                      border
                      border-slate-200
                      text-xs
                      text-slate-500
                    "
                  >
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


          {/* =================================================
              ANALIZANDO
          ================================================= */}

          {status === "analyzing" && (

            <div className="p-16 text-center">

              <RefreshCw
                className="w-12 h-12 text-blue-600 animate-spin mx-auto"
              />

              <h3 className="text-xl font-bold mt-5">
                Analizando archivo...
              </h3>

              <p className="text-sm text-slate-500 mt-2">
                Revisando hojas y celdas combinadas.
              </p>

            </div>

          )}


          {/* =================================================
              LISTO
          ================================================= */}

          {status === "ready" &&
            fileInfo && (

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
                    className="
                      p-2
                      rounded-lg
                      hover:bg-slate-100
                      text-slate-500
                    "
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


                <div
                  className="
                    bg-slate-50
                    border
                    border-slate-200
                    rounded-xl
                    p-5
                    mb-6
                  "
                >

                  <div className="flex items-center gap-2 mb-3">

                    <Layers
                      className="w-5 h-5 text-blue-700"
                    />

                    <h4 className="font-semibold">
                      Hojas detectadas
                    </h4>

                  </div>


                  <div className="flex flex-wrap gap-2">

                    {fileInfo.sheetNames.map(
                      (sheetName) => (

                        <span
                          key={sheetName}
                          className="
                            px-3
                            py-1.5
                            bg-white
                            border
                            border-slate-200
                            rounded-lg
                            text-sm
                          "
                        >
                          {sheetName}
                        </span>

                      )
                    )}

                  </div>

                </div>


                <div
                  className="
                    bg-blue-50
                    border
                    border-blue-100
                    rounded-xl
                    p-5
                    mb-6
                  "
                >

                  <div className="flex gap-3">

                    <Info
                      className="
                        w-5
                        h-5
                        text-blue-600
                        flex-shrink-0
                      "
                    />

                    <p
                      className="
                        text-sm
                        text-blue-900
                        leading-6
                      "
                    >

                      <strong>
                        ¿Qué hará la aplicación?
                      </strong>

                      <br />

                      El archivo será procesado
                      manteniendo su estructura original.
                      Las celdas combinadas serán
                      descombinadas y el valor de la
                      celda principal será colocado en
                      las celdas correspondientes.

                    </p>

                  </div>

                </div>


                <button
                  onClick={handleProcess}
                  className="
                    w-full
                    flex
                    items-center
                    justify-center
                    gap-3
                    bg-blue-700
                    hover:bg-blue-800
                    text-white
                    font-semibold
                    py-4
                    px-6
                    rounded-xl
                    transition-colors
                  "
                >

                  Procesar y descombinar Excel

                  <ArrowRight className="w-5 h-5" />

                </button>

              </div>

            )}


          {/* =================================================
              PROCESANDO
          ================================================= */}

          {status === "processing" && (

            <div className="p-16 text-center">

              <RefreshCw
                className="w-12 h-12 text-blue-600 animate-spin mx-auto"
              />

              <h3 className="text-xl font-bold mt-5">
                Descombinando celdas...
              </h3>

              <p className="text-sm text-slate-500 mt-2">
                Procesando todas las hojas del archivo.
              </p>

            </div>

          )}


          {/* =================================================
              ÉXITO
          ================================================= */}

          {status === "success" && (

            <div className="p-8">

              <div className="text-center">

                <div
                  className="
                    w-20
                    h-20
                    rounded-full
                    bg-green-100
                    flex
                    items-center
                    justify-center
                    mx-auto
                  "
                >

                  <CheckCircle2
                    className="w-12 h-12 text-green-600"
                  />

                </div>

                <h3 className="text-2xl font-bold mt-6">
                  ¡Archivo procesado correctamente!
                </h3>

                <p className="text-slate-500 mt-2 max-w-xl mx-auto">
                  Las celdas combinadas fueron
                  descombinadas. El archivo conserva
                  la estructura original tanto como
                  sea posible.
                </p>

              </div>


              <div
                className="
                  max-w-md
                  mx-auto
                  mt-7
                  bg-slate-50
                  border
                  border-slate-200
                  rounded-xl
                  p-5
                "
              >

                <div className="flex justify-between py-2 gap-4">

                  <span className="text-slate-500">
                    Archivo
                  </span>

                  <span className="font-medium truncate">
                    {file?.name}
                  </span>

                </div>


                <div className="flex justify-between py-2">

                  <span className="text-slate-500">
                    Rangos procesados
                  </span>

                  <span className="font-bold text-blue-700">
                    {processedZip?.__gtnProcessedMerges ??
                      fileInfo?.mergesCount ??
                      0}
                  </span>

                </div>

              </div>


              {/* VISTA PREVIA */}

              <div className="mt-8">

                <PreviewTable
                  workbook={
                    previewWorkbook
                  }
                />

              </div>


              {/* BOTONES */}

              <div
                className="
                  max-w-md
                  mx-auto
                  mt-8
                  space-y-3
                "
              >

                <button
                  onClick={handleDownload}
                  className="
                    w-full
                    flex
                    items-center
                    justify-center
                    gap-2
                    bg-green-600
                    hover:bg-green-700
                    text-white
                    font-bold
                    py-4
                    rounded-xl
                    transition-colors
                  "
                >

                  <Download className="w-5 h-5" />

                  Descargar Excel corregido

                </button>


                <button
                  onClick={resetAll}
                  className="
                    w-full
                    flex
                    items-center
                    justify-center
                    gap-2
                    bg-white
                    hover:bg-slate-50
                    text-slate-700
                    font-medium
                    py-3
                    rounded-xl
                    border
                    border-slate-300
                  "
                >

                  <RefreshCw className="w-4 h-4" />

                  Procesar otro archivo

                </button>

              </div>

            </div>

          )}


          {/* =================================================
              ERROR
          ================================================= */}

          {status === "error" && (

            <div className="p-12 text-center">

              <div
                className="
                  w-16
                  h-16
                  rounded-full
                  bg-red-100
                  flex
                  items-center
                  justify-center
                  mx-auto
                "
              >

                <AlertCircle
                  className="w-10 h-10 text-red-600"
                />

              </div>

              <h3 className="text-xl font-bold mt-5">
                Ocurrió un error
              </h3>

              <p
                className="
                  text-red-600
                  text-sm
                  mt-2
                  max-w-lg
                  mx-auto
                "
              >
                {errorMessage}
              </p>

              <button
                onClick={resetAll}
                className="
                  mt-6
                  px-6
                  py-3
                  bg-blue-700
                  hover:bg-blue-800
                  text-white
                  rounded-xl
                  font-semibold
                "
              >
                Intentar nuevamente
              </button>

            </div>

          )}

        </div>


        {/* FOOTER */}

        <div className="text-center mt-8">

          <p className="text-xs text-slate-400">
            Solutions & Payroll • Automatizador GTN
          </p>

        </div>

      </main>

    </div>
  );
}


/* =========================================================
   STAT CARD
========================================================= */

function StatCard({
  label,
  value,
}) {
  return (
    <div
      className="
        bg-slate-50
        border
        border-slate-200
        rounded-xl
        p-4
      "
    >

      <p className="text-xs text-slate-500">
        {label}
      </p>

      <p
        className="
          text-xl
          font-bold
          text-slate-900
          mt-1
        "
      >
        {value}
      </p>

    </div>
  );
}


/* =========================================================
   VISTA PREVIA
========================================================= */

function PreviewTable({
  workbook,
}) {
  const [selectedSheet, setSelectedSheet] =
    useState(
      workbook?.SheetNames?.[0] || ""
    );

  if (
    !workbook ||
    !workbook.SheetNames ||
    workbook.SheetNames.length === 0
  ) {
    return null;
  }

  const sheetName =
    selectedSheet ||
    workbook.SheetNames[0];

  const sheet =
    workbook.Sheets[sheetName];

  if (!sheet || !sheet["!ref"]) {
    return (
      <div
        className="
          border
          border-slate-200
          rounded-xl
          p-8
          text-center
          text-slate-500
        "
      >
        Esta hoja no contiene datos para mostrar.
      </div>
    );
  }

  const range =
    XLSX.utils.decode_range(
      sheet["!ref"]
    );

  const maxRows =
    Math.min(
      range.e.r,
      19
    );

  const maxCols =
    range.e.c;

  const rows = [];

  for (
    let row = 0;
    row <= maxRows;
    row++
  ) {
    const currentRow = [];

    for (
      let col = 0;
      col <= maxCols;
      col++
    ) {
      const address =
        XLSX.utils.encode_cell({
          r: row,
          c: col,
        });

      const cell =
        sheet[address];

      let value = "";

      if (cell) {
        if (
          cell.w !== undefined &&
          cell.w !== null
        ) {
          value = cell.w;
        } else if (
          cell.v !== undefined &&
          cell.v !== null
        ) {
          value = cell.v;
        }
      }

      currentRow.push(value);
    }

    rows.push(currentRow);
  }

  return (
    <div className="w-full">

      {/* ENCABEZADO */}

      <div
        className="
          flex
          flex-col
          md:flex-row
          md:items-end
          md:justify-between
          gap-4
          mb-5
        "
      >

        <div>

          <div className="flex items-center gap-2">

            <div
              className="
                w-10
                h-10
                rounded-lg
                bg-blue-100
                flex
                items-center
                justify-center
              "
            >

              <FileSpreadsheet
                className="w-5 h-5 text-blue-700"
              />

            </div>

            <h3 className="text-xl font-bold">
              Vista previa
            </h3>

          </div>

          <p className="text-sm text-slate-500 mt-2">
            Revisa cómo quedaron los datos después
            de descombinar las celdas.
          </p>

        </div>


        {/* SELECTOR */}

        <div className="flex items-center gap-2">

          <span className="text-sm text-slate-500">
            Hoja:
          </span>

          <select
            value={sheetName}
            onChange={(e) =>
              setSelectedSheet(
                e.target.value
              )
            }
            className="
              border
              border-slate-300
              rounded-lg
              px-3
              py-2
              bg-white
              text-sm
              font-medium
              text-slate-700
              outline-none
              focus:ring-2
              focus:ring-blue-500
            "
          >

            {workbook.SheetNames.map(
              (name) => (
                <option
                  key={name}
                  value={name}
                >
                  {name}
                </option>
              )
            )}

          </select>

        </div>

      </div>


      {/* TABLA */}

      <div
        className="
          border
          border-slate-300
          rounded-xl
          overflow-hidden
          shadow-sm
          bg-white
        "
      >

        <div
          className="
            flex
            items-center
            justify-between
            bg-slate-100
            border-b
            border-slate-300
            px-4
            py-3
          "
        >

          <div className="flex items-center gap-2">

            <div className="w-3 h-3 rounded-full bg-green-500"></div>

            <span className="text-sm font-semibold">
              {sheetName}
            </span>

          </div>

          <span className="text-xs text-slate-500">
            Vista previa del archivo procesado
          </span>

        </div>


        <div
          className="
            overflow-auto
            max-h-[550px]
            relative
          "
        >

          <table
            className="border-collapse text-sm"
            style={{
              minWidth: `${Math.max(
                (maxCols + 1) * 140,
                900
              )}px`,
            }}
          >

            <thead>

              <tr>

                <th
                  className="
                    sticky
                    left-0
                    top-0
                    z-40
                    bg-slate-100
                    border
                    border-slate-300
                    px-3
                    py-3
                    w-[55px]
                    min-w-[55px]
                    text-center
                    text-xs
                    font-bold
                    text-slate-500
                  "
                >
                  #
                </th>

                {rows[0]?.map(
                  (_, colIndex) => {

                    const columnName =
                      XLSX.utils.encode_col(
                        colIndex
                      );

                    return (
                      <th
                        key={colIndex}
                        className="
                          sticky
                          top-0
                          z-30
                          bg-slate-100
                          border
                          border-slate-300
                          px-4
                          py-3
                          min-w-[140px]
                          max-w-[240px]
                          text-left
                          text-xs
                          font-bold
                          text-slate-700
                        "
                      >

                        <div className="flex flex-col">

                          <span
                            className="
                              text-[10px]
                              text-slate-400
                              mb-1
                            "
                          >
                            {columnName}
                          </span>

                          <span className="truncate">
                            {String(
                              rows[0][colIndex] ||
                              ""
                            )}
                          </span>

                        </div>

                      </th>
                    );
                  }
                )}

              </tr>

            </thead>


            <tbody>

              {rows
                .slice(1)
                .map(
                  (row, rowIndex) => {

                    const realRowNumber =
                      rowIndex + 2;

                    return (
                      <tr
                        key={rowIndex}
                        className="hover:bg-blue-50"
                      >

                        <td
                          className="
                            sticky
                            left-0
                            z-10
                            bg-slate-50
                            border
                            border-slate-300
                            px-3
                            py-3
                            text-center
                            text-xs
                            font-semibold
                            text-slate-400
                          "
                        >
                          {realRowNumber}
                        </td>

                        {row.map(
                          (
                            value,
                            colIndex
                          ) => (
                            <td
                              key={colIndex}
                              className="
                                border
                                border-slate-200
                                px-4
                                py-3
                                min-w-[140px]
                                max-w-[240px]
                                text-slate-700
                                whitespace-nowrap
                                overflow-hidden
                                text-ellipsis
                              "
                              title={String(value)}
                            >
                              {String(value)}
                            </td>
                          )
                        )}

                      </tr>
                    );
                  }
                )}

            </tbody>

          </table>

        </div>


        <div
          className="
            flex
            flex-col
            md:flex-row
            md:items-center
            md:justify-between
            gap-2
            bg-slate-50
            border-t
            border-slate-300
            px-4
            py-3
          "
        >

          <span className="text-xs text-slate-500">
            Mostrando las primeras{" "}
            {rows.length} filas
          </span>

          <span className="text-xs text-slate-500">
            {maxCols + 1} columnas disponibles
          </span>

        </div>

      </div>


      {/* MENSAJE */}

      <div
        className="
          mt-4
          flex
          items-start
          gap-3
          bg-blue-50
          border
          border-blue-100
          rounded-xl
          p-4
        "
      >

        <CheckCircle2
          className="
            w-5
            h-5
            text-blue-600
            flex-shrink-0
            mt-0.5
          "
        />

        <div>

          <p className="text-sm font-semibold text-blue-900">
            Archivo listo para descargar
          </p>

          <p className="text-xs text-blue-700 mt-1">
            Las celdas combinadas fueron
            descombinadas. Puedes desplazarte
            horizontalmente para revisar las demás
            columnas.
          </p>

        </div>

      </div>

    </div>
  );
}


export default App;