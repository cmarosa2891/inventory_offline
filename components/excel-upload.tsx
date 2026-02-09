"use client"

import { useState, useRef, useEffect, type ChangeEvent, type DragEvent } from "react"
import {
  FileSpreadsheet,
  Upload,
  AlertCircle,
  Building2,
  ArrowRight,
  Clock,
  Trash2,
  Download,
} from "lucide-react"
import {
  getFromStorage,
  removeFromStorage,
  type SavedFileData,
  type SavedResultsData,
} from "@/lib/storage"

export interface SheetData {
  name: string
  rows: string[][]
}

interface ExcelUploadProps {
  onFileLoaded: (
    sheets: SheetData[],
    fileName: string,
    warehouseName: string,
    rawBuffer: ArrayBuffer
  ) => void
}

export function ExcelUpload({ onFileLoaded }: ExcelUploadProps) {
  const [isDragging, setIsDragging] = useState(false)
  const [isLoading, setIsLoading] = useState(false)
  const [error, setError] = useState("")
  const [warehouseName, setWarehouseName] = useState("")
  const [pendingFile, setPendingFile] = useState<File | null>(null)
  const [fileSelected, setFileSelected] = useState(false)
  const fileInputRef = useRef<HTMLInputElement>(null)

  const [savedFile, setSavedFile] = useState<SavedFileData | null>(null)
  const [savedResults, setSavedResults] = useState<SavedResultsData | null>(null)
  const [isLoadingSaved, setIsLoadingSaved] = useState(true)
  const [isDeletingSaved, setIsDeletingSaved] = useState(false)
  const [isDownloadingResults, setIsDownloadingResults] = useState(false)

  useEffect(() => {
    async function loadSaved() {
      try {
        const [file, results] = await Promise.all([
          getFromStorage<SavedFileData>("last-file"),
          getFromStorage<SavedResultsData>("last-results"),
        ])
        setSavedFile(file)
        setSavedResults(results)
        if (file) {
          setWarehouseName(file.warehouseName)
        }
      } catch {
        // IndexedDB not available
      } finally {
        setIsLoadingSaved(false)
      }
    }
    loadSaved()
  }, [])

  async function processFile(file: File) {
    if (
      !file.name.endsWith(".xlsx") &&
      !file.name.endsWith(".xls") &&
      !file.name.endsWith(".csv")
    ) {
      setError("Formato no soportado. Use archivos .xlsx, .xls o .csv")
      return
    }
    setPendingFile(file)
    setFileSelected(true)
    setError("")
  }

  async function loadBuffer(buffer: ArrayBuffer, name: string, warehouse: string) {
    setIsLoading(true)
    setError("")
    try {
      const XLSX = await import("xlsx")
      const workbook = XLSX.read(buffer, { type: "array" })
      const allSheets: SheetData[] = []
      for (const sheetName of workbook.SheetNames) {
        const worksheet = workbook.Sheets[sheetName]
        const jsonData: string[][] = XLSX.utils.sheet_to_json(worksheet, {
          header: 1,
          defval: "",
          raw: false,
        })
        allSheets.push({ name: sheetName, rows: jsonData })
      }
      const totalRows = allSheets.reduce((sum, s) => sum + s.rows.length, 0)
      if (totalRows === 0) {
        setError("El archivo esta vacio")
        setIsLoading(false)
        return
      }
      onFileLoaded(allSheets, name, warehouse, buffer)
    } catch {
      setError("Error al leer el archivo. Verifique que sea un archivo Excel valido.")
    } finally {
      setIsLoading(false)
    }
  }

  async function handleContinue() {
    if (!pendingFile) return
    if (!warehouseName.trim()) {
      setError("Ingrese el nombre del almacen")
      return
    }
    const buffer = await pendingFile.arrayBuffer()
    await loadBuffer(buffer, pendingFile.name, warehouseName.trim())
  }

  async function handleUseSavedFile() {
    if (!savedFile) return
    if (!warehouseName.trim()) {
      setError("Ingrese el nombre del almacen")
      return
    }
    await loadBuffer(savedFile.buffer, savedFile.fileName, warehouseName.trim())
  }

  async function handleDeleteSaved() {
    setIsDeletingSaved(true)
    try {
      await removeFromStorage("last-file")
      setSavedFile(null)
      setWarehouseName("")
    } catch {
      // ignore
    } finally {
      setIsDeletingSaved(false)
    }
  }

  async function handleDownloadLastResults() {
    if (!savedResults || !savedFile) return
    setIsDownloadingResults(true)
    try {
      const XLSX = await import("xlsx")
      // Read with cellFormula: false to prevent formula corruption
      const workbook = XLSX.read(savedFile.buffer, {
        type: "array",
        cellFormula: false,
        cellStyles: false,
      })

      const checkedBySheet: Record<string, Set<number>> = {}
      for (const result of savedResults.results) {
        if (result.checked) {
          if (!checkedBySheet[result.sheetName]) {
            checkedBySheet[result.sheetName] = new Set()
          }
          checkedBySheet[result.sheetName].add(result.rowNumber - 1)
        }
      }

      // Add "ESTADO" marker column at the end of each sheet
      for (const sheetName of workbook.SheetNames) {
        const ws = workbook.Sheets[sheetName]
        if (!ws || !ws["!ref"]) continue

        const range = XLSX.utils.decode_range(ws["!ref"])
        const statusCol = range.e.c + 1

        // Header
        const headerRef = XLSX.utils.encode_cell({ r: 0, c: statusCol })
        ws[headerRef] = { v: "ESTADO INVENTARIO", t: "s" }

        // Mark checked rows
        const sheetChecked = checkedBySheet[sheetName]
        if (sheetChecked) {
          for (const rowIdx of sheetChecked) {
            const cellRef = XLSX.utils.encode_cell({ r: rowIdx, c: statusCol })
            ws[cellRef] = { v: "CHEQUEADO", t: "s" }
          }
        }

        range.e.c = statusCol
        ws["!ref"] = XLSX.utils.encode_range(range)
      }

      function getColumnLetter(colIndex: number): string {
        let letter = ""
        let idx = colIndex
        while (idx > 0) {
          idx--
          letter = String.fromCharCode(65 + (idx % 26)) + letter
          idx = Math.floor(idx / 26)
        }
        return letter
      }

      const checkedCount = savedResults.results.filter((r) => r.checked).length
      const summaryData = [
        ["REPORTE DE INVENTARIO"],
        [""],
        ["Almacen:", savedResults.warehouseName],
        ["Archivo original:", savedResults.fileName],
        ["Fecha:", savedResults.savedAt],
        ["Total encontrados:", String(savedResults.results.length)],
        ["Total chequeados:", String(checkedCount)],
        [""],
        ["RESULTADOS DETALLADOS"],
        ["Estado", "Fila", "Columna", "Hoja", "Valor encontrado"],
      ]
      for (const result of savedResults.results) {
        summaryData.push([
          result.checked ? "CHEQUEADO" : "PENDIENTE",
          String(result.rowNumber),
          `${getColumnLetter(result.columnIndex)} (${result.columnIndex})`,
          result.sheetName,
          result.matchedCell,
        ])
      }
      const summaryWs = XLSX.utils.aoa_to_sheet(summaryData)
      summaryWs["!cols"] = [
        { wch: 14 },
        { wch: 8 },
        { wch: 12 },
        { wch: 20 },
        { wch: 40 },
      ]
      // Remove existing summary sheet if present
      const summaryIdx = workbook.SheetNames.indexOf("Resumen Inventario")
      if (summaryIdx !== -1) {
        workbook.SheetNames.splice(summaryIdx, 1)
        delete workbook.Sheets["Resumen Inventario"]
      }
      XLSX.utils.book_append_sheet(workbook, summaryWs, "Resumen Inventario")

      const wbout = XLSX.write(workbook, {
        bookType: "xlsx",
        type: "array",
      })
      const blob = new Blob([wbout], {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      })
      const url = URL.createObjectURL(blob)
      const a = document.createElement("a")
      a.href = url
      const dateStr = new Date().toISOString().slice(0, 10)
      a.download = `Inventario_${savedResults.warehouseName.replace(/\s+/g, "_")}_${dateStr}.xlsx`
      document.body.appendChild(a)
      a.click()
      document.body.removeChild(a)
      URL.revokeObjectURL(url)
    } catch {
      setError("Error al generar el archivo de resultados")
    } finally {
      setIsDownloadingResults(false)
    }
  }

  function handleFileChange(e: ChangeEvent<HTMLInputElement>) {
    const file = e.target.files?.[0]
    if (file) processFile(file)
  }

  function handleDragOver(e: DragEvent) {
    e.preventDefault()
    setIsDragging(true)
  }

  function handleDragLeave(e: DragEvent) {
    e.preventDefault()
    setIsDragging(false)
  }

  function handleDrop(e: DragEvent) {
    e.preventDefault()
    setIsDragging(false)
    const file = e.dataTransfer.files?.[0]
    if (file) processFile(file)
  }

  const showNewFileUpload = !savedFile || fileSelected

  return (
    <div className="flex min-h-screen items-center justify-center bg-background px-4">
      <div className="w-full max-w-md">
        <div className="mb-8 text-center">
          <div className="mx-auto mb-4 flex h-16 w-16 items-center justify-center rounded-2xl bg-primary">
            <FileSpreadsheet className="h-8 w-8 text-primary-foreground" />
          </div>
          <h2 className="text-2xl font-bold tracking-tight text-foreground">
            Cargar archivo Excel
          </h2>
          <p className="mt-1 text-sm text-muted-foreground">
            Suba el archivo base de inventario para comenzar el escaneo
          </p>
        </div>

        {/* Saved file card */}
        {!isLoadingSaved && savedFile && !fileSelected && (
          <div className="mb-4 rounded-xl border border-primary/30 bg-primary/5 p-4">
            <div className="mb-3 flex items-center gap-2">
              <Clock className="h-4 w-4 text-primary" />
              <span className="text-sm font-semibold text-foreground">
                Ultimo archivo utilizado
              </span>
            </div>
            <div className="mb-3 flex items-center gap-3 rounded-lg bg-card p-3 border border-border">
              <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-lg bg-primary/10">
                <FileSpreadsheet className="h-5 w-5 text-primary" />
              </div>
              <div className="min-w-0 flex-1">
                <p className="truncate text-sm font-medium text-foreground">
                  {savedFile.fileName}
                </p>
                <p className="text-xs text-muted-foreground">
                  Almacen: {savedFile.warehouseName} - {new Date(savedFile.savedAt).toLocaleDateString("es-ES")}
                </p>
              </div>
            </div>

            <div className="flex gap-2">
              <button
                onClick={handleUseSavedFile}
                disabled={isLoading || !warehouseName.trim()}
                className="flex flex-1 items-center justify-center gap-1.5 rounded-lg bg-primary px-3 py-2.5 text-sm font-semibold text-primary-foreground transition-colors hover:bg-primary/90 disabled:cursor-not-allowed disabled:opacity-50"
              >
                {isLoading ? (
                  <div className="h-4 w-4 animate-spin rounded-full border-2 border-primary-foreground border-t-transparent" />
                ) : (
                  <>
                    <ArrowRight className="h-4 w-4" />
                    Usar este archivo
                  </>
                )}
              </button>
              <button
                onClick={handleDeleteSaved}
                disabled={isDeletingSaved}
                className="flex items-center justify-center gap-1.5 rounded-lg border border-destructive/30 bg-destructive/5 px-3 py-2.5 text-sm font-medium text-destructive transition-colors hover:bg-destructive/10 disabled:opacity-50"
                title="Eliminar archivo guardado"
              >
                {isDeletingSaved ? (
                  <div className="h-4 w-4 animate-spin rounded-full border-2 border-destructive border-t-transparent" />
                ) : (
                  <Trash2 className="h-4 w-4" />
                )}
              </button>
            </div>

            {/* Download last results */}
            {savedResults && (
              <button
                onClick={handleDownloadLastResults}
                disabled={isDownloadingResults}
                className="mt-2 flex w-full items-center justify-center gap-1.5 rounded-lg border border-border bg-card px-3 py-2.5 text-sm font-medium text-foreground transition-colors hover:bg-muted disabled:opacity-50"
              >
                {isDownloadingResults ? (
                  <div className="h-4 w-4 animate-spin rounded-full border-2 border-foreground border-t-transparent" />
                ) : (
                  <>
                    <Download className="h-4 w-4" />
                    Descargar ultimo resultado ({savedResults.results.filter((r) => r.checked).length}/{savedResults.results.length} chequeados)
                  </>
                )}
              </button>
            )}

            <div className="mt-3 flex items-center gap-2">
              <div className="h-px flex-1 bg-border" />
              <span className="text-xs text-muted-foreground">o cargar uno nuevo</span>
              <div className="h-px flex-1 bg-border" />
            </div>
          </div>
        )}

        {/* Warehouse name input */}
        <div className="mb-4 space-y-2">
          <label
            htmlFor="warehouse"
            className="text-sm font-medium text-foreground"
          >
            Nombre del Almacen
          </label>
          <div className="relative">
            <Building2 className="absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-muted-foreground" />
            <input
              id="warehouse"
              type="text"
              value={warehouseName}
              onChange={(e) => setWarehouseName(e.target.value)}
              placeholder="Ej: Almacen Central, Bodega Norte..."
              className="h-11 w-full rounded-lg border border-input bg-card pl-10 pr-4 text-sm text-card-foreground placeholder:text-muted-foreground focus:border-primary focus:outline-none focus:ring-2 focus:ring-ring/20"
            />
          </div>
        </div>

        {/* Drop zone - always shown when no saved file, or when user wants new file */}
        {showNewFileUpload && (
          <>
            <div
              onDragOver={handleDragOver}
              onDragLeave={handleDragLeave}
              onDrop={handleDrop}
              onClick={() => fileInputRef.current?.click()}
              role="button"
              tabIndex={0}
              onKeyDown={(e) => {
                if (e.key === "Enter" || e.key === " ") fileInputRef.current?.click()
              }}
              className={`flex cursor-pointer flex-col items-center gap-4 rounded-xl border-2 border-dashed p-8 transition-colors ${
                isDragging
                  ? "border-primary bg-primary/5"
                  : fileSelected
                    ? "border-primary/50 bg-primary/5"
                    : "border-border bg-card hover:border-primary/50 hover:bg-card/80"
              }`}
            >
              {fileSelected && pendingFile ? (
                <>
                  <div className="flex h-14 w-14 items-center justify-center rounded-full bg-primary/10">
                    <FileSpreadsheet className="h-6 w-6 text-primary" />
                  </div>
                  <div className="text-center">
                    <p className="text-sm font-medium text-foreground">
                      {pendingFile.name}
                    </p>
                    <p className="mt-1 text-xs text-muted-foreground">
                      {(pendingFile.size / 1024).toFixed(1)} KB - Toque para cambiar
                    </p>
                  </div>
                </>
              ) : (
                <>
                  <div className="flex h-14 w-14 items-center justify-center rounded-full bg-muted">
                    <Upload className="h-6 w-6 text-muted-foreground" />
                  </div>
                  <div className="text-center">
                    <p className="text-sm font-medium text-foreground">
                      Toque para seleccionar o arrastre un archivo
                    </p>
                    <p className="mt-1 text-xs text-muted-foreground">
                      Formatos: .xlsx, .xls, .csv
                    </p>
                  </div>
                </>
              )}
            </div>

            <input
              ref={fileInputRef}
              type="file"
              accept=".xlsx,.xls,.csv"
              onChange={handleFileChange}
              className="hidden"
              aria-label="Seleccionar archivo Excel"
            />

            {/* Continue button for new file */}
            {fileSelected && (
              <button
                onClick={handleContinue}
                disabled={isLoading || !fileSelected || !warehouseName.trim()}
                className="mt-6 flex h-11 w-full items-center justify-center gap-2 rounded-lg bg-primary text-sm font-semibold text-primary-foreground transition-colors hover:bg-primary/90 disabled:cursor-not-allowed disabled:opacity-50"
              >
                {isLoading ? (
                  <div className="h-5 w-5 animate-spin rounded-full border-2 border-primary-foreground border-t-transparent" />
                ) : (
                  <>
                    Continuar
                    <ArrowRight className="h-4 w-4" />
                  </>
                )}
              </button>
            )}
          </>
        )}

        {error && (
          <div className="mt-4 flex items-center gap-2 rounded-lg bg-destructive/10 px-3 py-2 text-sm text-destructive">
            <AlertCircle className="h-4 w-4 shrink-0" />
            {error}
          </div>
        )}
      </div>
    </div>
  )
}
