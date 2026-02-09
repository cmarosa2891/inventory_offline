"use client"

import { useState, useRef, useEffect, useCallback } from "react"
import {
  Camera,
  X,
  Search,
  FileSpreadsheet,
  LogOut,
  ScanLine,
  RotateCcw,
  Loader2,
  CheckCircle2,
  AlertTriangle,
  Zap,
  Download,
  Square,
  CheckSquare,
  Building2,
} from "lucide-react"
import type { SheetData } from "@/components/excel-upload"
import { saveToStorage, type SavedFileData, type SavedResultsData, saveResultFile, hashBuffer } from "@/lib/storage"
import { generateResultsWorkbook, getColumnLetter, type ResultEntry } from "@/lib/excel-writer"

interface CameraScannerProps {
  sheets: SheetData[]
  fileName: string
  warehouseName: string
  rawBuffer: ArrayBuffer | null
  onChangeFile: () => void
  onLogout: () => void
}

interface SearchResult {
  id: string
  rowNumber: number
  columnIndex: number
  sheetName: string
  matchedCell: string
  rowData: string[]
  checked: boolean
  quantity: number
  variant: string
}

export function CameraScanner({
  sheets,
  fileName,
  warehouseName,
  rawBuffer,
  onChangeFile,
  onLogout,
}: CameraScannerProps) {
  const videoRef = useRef<HTMLVideoElement>(null)
  const canvasRef = useRef<HTMLCanvasElement>(null)
  const streamRef = useRef<MediaStream | null>(null)
  const [cameraActive, setCameraActive] = useState(false)
  const [cameraError, setCameraError] = useState("")
  const [scannedText, setScannedText] = useState("")
  const [isProcessing, setIsProcessing] = useState(false)
  const [allResults, setAllResults] = useState<SearchResult[]>([])
  const [currentResults, setCurrentResults] = useState<SearchResult[]>([])
  const [noMatch, setNoMatch] = useState(false)
  const [manualSearch, setManualSearch] = useState("")
  const [ocrReady, setOcrReady] = useState(false)
  const [ocrLoading, setOcrLoading] = useState(false)
  const [isDownloading, setIsDownloading] = useState(false)
  const workerRef = useRef<import("tesseract.js").Worker | null>(null)

  const checkedCount = allResults.filter((r) => r.checked).length
  const totalResults = allResults.length

  // Save file to IndexedDB on mount
  useEffect(() => {
    if (rawBuffer) {
      const savedFile: SavedFileData = {
        fileName,
        warehouseName,
        buffer: rawBuffer,
        savedAt: new Date().toISOString(),
      }
      saveToStorage("last-file", savedFile).catch(() => {})
    }
  }, [rawBuffer, fileName, warehouseName])

  // Save results to IndexedDB whenever they change
  useEffect(() => {
    if (allResults.length > 0) {
      const savedResults: SavedResultsData = {
        results: allResults.map((r) => ({
          id: r.id,
          rowNumber: r.rowNumber,
          columnIndex: r.columnIndex,
          sheetName: r.sheetName,
          matchedCell: r.matchedCell,
          rowData: r.rowData,
          checked: r.checked,
        })),
        fileName,
        warehouseName,
        savedAt: new Date().toLocaleString("es-ES"),
      }
      saveToStorage("last-results", savedResults).catch(() => {})
    }
  }, [allResults, fileName, warehouseName])

  const initOCR = useCallback(async () => {
    if (workerRef.current) return
    setOcrLoading(true)
    try {
      const Tesseract = await import("tesseract.js")
      const worker = await Tesseract.createWorker("spa+eng", undefined, {
        logger: () => {},
      })
      workerRef.current = worker
      setOcrReady(true)
    } catch (err) {
      console.error("OCR init error:", err)
      setCameraError("Error al inicializar el motor OCR")
    } finally {
      setOcrLoading(false)
    }
  }, [])

  useEffect(() => {
    initOCR()
    return () => {
      if (workerRef.current) {
        workerRef.current.terminate()
        workerRef.current = null
      }
    }
  }, [initOCR])

  async function startCamera() {
    setCameraError("")
    try {
      const stream = await navigator.mediaDevices.getUserMedia({
        video: {
          facingMode: "environment",
          width: { ideal: 1280 },
          height: { ideal: 720 },
        },
      })
      streamRef.current = stream
      if (videoRef.current) {
        videoRef.current.srcObject = stream
        await videoRef.current.play()
      }
      setCameraActive(true)
    } catch (err: unknown) {
      const message =
        err instanceof DOMException && err.name === "NotAllowedError"
          ? "Permiso de camara denegado. Active los permisos en la configuracion del navegador."
          : "No se pudo acceder a la camara. Verifique los permisos."
      setCameraError(message)
    }
  }

  function stopCamera() {
    if (streamRef.current) {
      for (const track of streamRef.current.getTracks()) {
        track.stop()
      }
      streamRef.current = null
    }
    if (videoRef.current) {
      videoRef.current.srcObject = null
    }
    setCameraActive(false)
  }

  async function captureAndScan() {
    if (!videoRef.current || !canvasRef.current || !workerRef.current) return

    setIsProcessing(true)
    setCurrentResults([])
    setNoMatch(false)
    setScannedText("")

    const video = videoRef.current
    const canvas = canvasRef.current
    canvas.width = video.videoWidth
    canvas.height = video.videoHeight

    const ctx = canvas.getContext("2d")
    if (!ctx) return

    ctx.drawImage(video, 0, 0)

    try {
      const {
        data: { text },
      } = await workerRef.current.recognize(canvas)

      const cleaned = text.trim()
      setScannedText(cleaned)

      if (cleaned) {
        searchInSheets(cleaned)
      } else {
        setNoMatch(true)
      }
    } catch (err) {
      console.error("OCR scan error:", err)
      setCameraError("Error durante el escaneo OCR")
    } finally {
      setIsProcessing(false)
    }
  }

  function searchInSheets(query: string) {
    const normalizedQuery = query.toLowerCase().replace(/\s+/g, " ").trim()
    const queryWords = normalizedQuery
      .split(/[\s\n]+/)
      .filter((w) => w.length > 2)

    const found: SearchResult[] = []

    for (const sheet of sheets) {
      for (let rowIdx = 0; rowIdx < sheet.rows.length; rowIdx++) {
        const row = sheet.rows[rowIdx]
        for (let colIdx = 0; colIdx < row.length; colIdx++) {
          const cellValue = String(row[colIdx] ?? "")
          if (!cellValue) continue
          const normalizedCell = cellValue.toLowerCase()

          let matched = false

          if (normalizedCell.includes(normalizedQuery)) {
            matched = true
          } else if (queryWords.length > 0) {
            const matchCount = queryWords.filter((w) =>
              normalizedCell.includes(w)
            ).length
            if (matchCount >= Math.max(1, Math.ceil(queryWords.length * 0.6))) {
              matched = true
            }
          }

          if (matched) {
            const resultId = `${sheet.name}-${rowIdx + 1}-${colIdx}`
            const existsInAll = allResults.find((r) => r.id === resultId)
            found.push({
              id: resultId,
              rowNumber: rowIdx + 1,
              columnIndex: colIdx + 1,
              sheetName: sheet.name,
              matchedCell: cellValue,
              rowData: row,
              checked: existsInAll?.checked ?? false,
              quantity: existsInAll?.quantity ?? 0,
              variant: existsInAll?.variant ?? "",
            })
            break
          }
        }
      }
    }

    if (found.length > 0) {
      setCurrentResults(found.slice(0, 20))
      setNoMatch(false)
      setAllResults((prev) => {
        const merged = [...prev]
        for (const item of found) {
          if (!merged.find((m) => m.id === item.id)) {
            merged.push(item)
          }
        }
        return merged
      })
    } else {
      setCurrentResults([])
      setNoMatch(true)
    }
  }

  function toggleCheck(resultId: string) {
    setAllResults((prev) =>
      prev.map((r) => (r.id === resultId ? { ...r, checked: !r.checked } : r))
    )
    setCurrentResults((prev) =>
      prev.map((r) => (r.id === resultId ? { ...r, checked: !r.checked } : r))
    )
  }

  function updateQuantity(resultId: string, quantity: number) {
    setAllResults((prev) =>
      prev.map((r) => (r.id === resultId ? { ...r, quantity: Math.max(0, quantity) } : r))
    )
    setCurrentResults((prev) =>
      prev.map((r) => (r.id === resultId ? { ...r, quantity: Math.max(0, quantity) } : r))
    )
  }

  function updateVariant(resultId: string, variant: string) {
    setAllResults((prev) =>
      prev.map((r) => (r.id === resultId ? { ...r, variant } : r))
    )
    setCurrentResults((prev) =>
      prev.map((r) => (r.id === resultId ? { ...r, variant } : r))
    )
  }

  function handleManualSearch() {
    if (!manualSearch.trim()) return
    setScannedText(manualSearch.trim())
    searchInSheets(manualSearch.trim())
  }

  async function downloadResults() {
    if (allResults.length === 0 || !rawBuffer) return

    setIsDownloading(true)
    try {
      const entries: ResultEntry[] = allResults.map((r) => ({
        rowNumber: r.rowNumber,
        columnIndex: r.columnIndex,
        sheetName: r.sheetName,
        matchedCell: r.matchedCell,
        checked: r.checked,
        quantity: r.quantity > 0 ? r.quantity : undefined,
        variant: r.variant ? r.variant : undefined,
      }))

      const blob = await generateResultsWorkbook({
        rawBuffer,
        results: entries,
        warehouseName,
        fileName,
        dateLabel: new Date().toLocaleString("es-ES"),
      })

      // generate a unique session id and filename, then save the result file
      const sessionId = typeof crypto !== "undefined" && (crypto as any).randomUUID ? (crypto as any).randomUUID() : `${Date.now()}`
      const timestamp = new Date().toISOString().replace(/[:]/g, "-")
      const safeWarehouse = warehouseName.replace(/\s+/g, "_")
      const outFileName = `Inventario_${safeWarehouse}_${timestamp}_${sessionId}.xlsx`

      try {
        const arrayBuffer = await blob.arrayBuffer()
        // compute source hash to index this result
        const sourceHash = await hashBuffer(rawBuffer)
        await saveResultFile({
          id: sessionId,
          fileName: outFileName,
          sourceHash,
          buffer: arrayBuffer,
          savedAt: new Date().toISOString(),
        })
      } catch (e) {
        // saving is best-effort; ignore errors but continue with download
        console.warn("Could not persist result file:", e)
      }

      const url = URL.createObjectURL(blob)
      const a = document.createElement("a")
      a.href = url
      a.download = outFileName
      document.body.appendChild(a)
      a.click()
      document.body.removeChild(a)
      URL.revokeObjectURL(url)
    } catch (err) {
      console.error("Download error:", err)
      setCameraError("Error al generar el archivo de resultados")
    } finally {
      setIsDownloading(false)
    }
  }

  const totalSheetRows = sheets.reduce((sum, s) => sum + s.rows.length, 0)

  return (
    <div className="flex min-h-screen flex-col bg-background">
      {/* Header */}
      <header className="sticky top-0 z-10 border-b border-border bg-card px-4 py-3">
        <div className="mx-auto flex max-w-lg items-center justify-between">
          <div className="flex items-center gap-2">
            <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-primary">
              <ScanLine className="h-4 w-4 text-primary-foreground" />
            </div>
            <h1 className="text-lg font-bold text-foreground">Inventario</h1>
          </div>
          <div className="flex items-center gap-2">
            <button
              onClick={onChangeFile}
              className="flex items-center gap-1.5 rounded-lg bg-muted px-3 py-1.5 text-xs font-medium text-muted-foreground transition-colors hover:bg-secondary hover:text-secondary-foreground"
              title="Cambiar archivo"
            >
              <FileSpreadsheet className="h-3.5 w-3.5" />
              <span className="hidden sm:inline">Cambiar</span>
            </button>
            <button
              onClick={() => {
                stopCamera()
                onLogout()
              }}
              className="flex items-center gap-1.5 rounded-lg bg-muted px-3 py-1.5 text-xs font-medium text-muted-foreground transition-colors hover:bg-destructive/10 hover:text-destructive"
              title="Cerrar sesion"
            >
              <LogOut className="h-3.5 w-3.5" />
              <span className="hidden sm:inline">Salir</span>
            </button>
          </div>
        </div>
      </header>

      <main className="mx-auto flex w-full max-w-lg flex-1 flex-col gap-4 p-4">
        {/* File & warehouse info */}
        <div className="flex flex-col gap-2 rounded-lg border border-border bg-card p-3">
          <div className="flex items-center gap-3">
            <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-lg bg-primary/10">
              <FileSpreadsheet className="h-5 w-5 text-primary" />
            </div>
            <div className="min-w-0 flex-1">
              <p className="truncate text-sm font-medium text-foreground">
                {fileName}
              </p>
              <p className="text-xs text-muted-foreground">
                {sheets.length} hoja{sheets.length !== 1 ? "s" : ""} -{" "}
                {totalSheetRows} filas totales
              </p>
            </div>
            <div className="flex items-center gap-1.5">
              <div
                className={`h-2 w-2 rounded-full ${ocrReady ? "bg-green-500" : ocrLoading ? "animate-pulse bg-amber-500" : "bg-muted-foreground"}`}
              />
              <span className="text-xs text-muted-foreground">
                {ocrReady ? "OCR listo" : ocrLoading ? "Cargando..." : "OCR"}
              </span>
            </div>
          </div>
          <div className="flex items-center gap-2 border-t border-border pt-2">
            <Building2 className="h-3.5 w-3.5 text-muted-foreground" />
            <span className="text-xs font-medium text-muted-foreground">
              Almacen: <span className="text-foreground">{warehouseName}</span>
            </span>
          </div>
        </div>

        {/* Counter bar */}
        <div className="flex items-center justify-between rounded-lg border border-border bg-card p-3">
          <div className="flex items-center gap-2">
            <CheckSquare className="h-4 w-4 text-primary" />
            <span className="text-sm font-medium text-foreground">
              Equipos chequeados
            </span>
          </div>
          <div className="flex items-center gap-2">
            <span className="text-2xl font-bold tabular-nums text-primary">
              {checkedCount}
            </span>
            <span className="text-sm text-muted-foreground">
              / {totalResults}
            </span>
          </div>
        </div>

        {/* Camera Section */}
        <div className="overflow-hidden rounded-xl border border-border bg-card">
          {!cameraActive ? (
            <div className="flex flex-col items-center gap-4 p-8">
              <div className="flex h-16 w-16 items-center justify-center rounded-full bg-muted">
                <Camera className="h-8 w-8 text-muted-foreground" />
              </div>
              <div className="text-center">
                <p className="text-sm font-medium text-foreground">
                  Camara de escaneo
                </p>
                <p className="mt-1 text-xs text-muted-foreground">
                  Active la camara para escanear texto con OCR
                </p>
              </div>
              <button
                onClick={startCamera}
                disabled={!ocrReady}
                className="flex items-center gap-2 rounded-lg bg-primary px-6 py-2.5 text-sm font-semibold text-primary-foreground transition-colors hover:bg-primary/90 disabled:cursor-not-allowed disabled:opacity-50"
              >
                <Camera className="h-4 w-4" />
                {ocrReady ? "Activar camara" : "Cargando OCR..."}
              </button>
            </div>
          ) : (
            <div className="relative">
              <video
                ref={videoRef}
                playsInline
                muted
                className="aspect-[4/3] w-full object-cover"
              />
              {/* Scan overlay */}
              <div className="pointer-events-none absolute inset-0 flex items-center justify-center">
                <div className="h-24 w-4/5 rounded-lg border-2 border-accent/70 bg-accent/5" />
              </div>
              {/* Camera controls */}
              <div className="absolute bottom-0 left-0 right-0 flex items-center justify-center gap-4 bg-gradient-to-t from-black/60 to-transparent p-4">
                <button
                  onClick={stopCamera}
                  className="flex h-10 w-10 items-center justify-center rounded-full bg-card/90 text-foreground transition-colors hover:bg-card"
                  aria-label="Detener camara"
                >
                  <X className="h-5 w-5" />
                </button>
                <button
                  onClick={captureAndScan}
                  disabled={isProcessing}
                  className="flex h-16 w-16 items-center justify-center rounded-full border-4 border-card bg-accent text-accent-foreground shadow-lg transition-transform active:scale-95 disabled:opacity-50"
                  aria-label="Escanear"
                >
                  {isProcessing ? (
                    <Loader2 className="h-7 w-7 animate-spin" />
                  ) : (
                    <Zap className="h-7 w-7" />
                  )}
                </button>
                <button
                  onClick={() => {
                    setCurrentResults([])
                    setNoMatch(false)
                    setScannedText("")
                  }}
                  className="flex h-10 w-10 items-center justify-center rounded-full bg-card/90 text-foreground transition-colors hover:bg-card"
                  aria-label="Limpiar resultados"
                >
                  <RotateCcw className="h-5 w-5" />
                </button>
              </div>
            </div>
          )}
          <canvas ref={canvasRef} className="hidden" />
        </div>

        {cameraError && (
          <div className="flex items-center gap-2 rounded-lg bg-destructive/10 px-3 py-2 text-sm text-destructive">
            <AlertTriangle className="h-4 w-4 shrink-0" />
            {cameraError}
          </div>
        )}

        {/* Manual search */}
        <div className="flex gap-2">
          <div className="relative flex-1">
            <Search className="absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-muted-foreground" />
            <input
              type="text"
              value={manualSearch}
              onChange={(e) => setManualSearch(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === "Enter") handleManualSearch()
              }}
              placeholder="Busqueda manual..."
              className="h-10 w-full rounded-lg border border-input bg-card pl-9 pr-4 text-sm text-card-foreground placeholder:text-muted-foreground focus:border-primary focus:outline-none focus:ring-2 focus:ring-ring/20"
            />
          </div>
          <button
            onClick={handleManualSearch}
            disabled={!manualSearch.trim()}
            className="flex h-10 items-center gap-1.5 rounded-lg bg-primary px-4 text-sm font-medium text-primary-foreground transition-colors hover:bg-primary/90 disabled:cursor-not-allowed disabled:opacity-50"
          >
            <Search className="h-4 w-4" />
            Buscar
          </button>
        </div>

        {/* Scanned text preview */}
        {scannedText && (
          <div className="rounded-lg border border-border bg-card p-3">
            <p className="mb-1 text-xs font-medium uppercase tracking-wider text-muted-foreground">
              Texto detectado
            </p>
            <p className="break-all font-mono text-sm leading-relaxed text-foreground">
              {scannedText}
            </p>
          </div>
        )}

        {/* Current scan results */}
        {currentResults.length > 0 && (
          <div className="space-y-2">
            <p className="text-xs font-medium uppercase tracking-wider text-muted-foreground">
              {currentResults.length} resultado
              {currentResults.length !== 1 ? "s" : ""} encontrado
              {currentResults.length !== 1 ? "s" : ""}
            </p>
            {currentResults.map((result) => {
              const isChecked =
                allResults.find((r) => r.id === result.id)?.checked ??
                result.checked
              return (
                <div
                  key={result.id}
                  className={`rounded-lg border p-3 transition-colors ${
                    isChecked
                      ? "border-green-500/30 bg-green-500/5"
                      : "border-border bg-card"
                  }`}
                >
                  <div className="flex items-center gap-3">
                    <button
                      onClick={() => toggleCheck(result.id)}
                      className={`flex h-10 w-10 shrink-0 items-center justify-center rounded-lg transition-colors ${
                        isChecked
                          ? "bg-green-500 text-white"
                          : "bg-muted text-muted-foreground hover:bg-muted/80"
                      }`}
                      aria-label={
                        isChecked ? "Desmarcar" : "Marcar como chequeado"
                      }
                    >
                      {isChecked ? (
                        <CheckSquare className="h-5 w-5" />
                      ) : (
                        <Square className="h-5 w-5" />
                      )}
                    </button>
                    <div className="flex shrink-0 gap-2">
                      <input
                        type="number"
                        min="0"
                        inputMode="numeric"
                        value={allResults.find((r) => r.id === result.id)?.quantity ?? result.quantity}
                        onChange={(e) => updateQuantity(result.id, parseInt(e.target.value) || 0)}
                        placeholder="Qty"
                        className="h-10 w-16 rounded-lg border border-input bg-card px-2 text-center text-sm text-foreground placeholder:text-muted-foreground focus:border-primary focus:outline-none focus:ring-2 focus:ring-ring/20"
                      />
                      <select
                        value={allResults.find((r) => r.id === result.id)?.variant ?? result.variant}
                        onChange={(e) => updateVariant(result.id, e.target.value)}
                        className="h-10 rounded-lg border border-input bg-card px-2 text-sm text-foreground focus:border-primary focus:outline-none focus:ring-2 focus:ring-ring/20"
                      >
                        <option value="">Var</option>
                        <option value="A">A</option>
                        <option value="B">B</option>
                      </select>
                    </div>
                    <div className="min-w-0 flex-1">
                      <div className="flex flex-wrap items-center gap-1.5 text-xs font-medium text-muted-foreground">
                        <span className="rounded bg-primary/10 px-1.5 py-0.5 text-primary">
                          Fila {result.rowNumber}
                        </span>
                        <span className="text-muted-foreground">-</span>
                        <span className="rounded bg-muted px-1.5 py-0.5">
                          Columna {getColumnLetter(result.columnIndex)} (
                          {result.columnIndex})
                        </span>
                        <span className="text-muted-foreground">-</span>
                        <span className="rounded bg-accent/20 px-1.5 py-0.5 text-accent-foreground">
                          Hoja {result.sheetName}
                        </span>
                      </div>
                      <p className="mt-1 truncate text-sm font-medium text-foreground">
                        {result.matchedCell}
                      </p>
                    </div>
                  </div>
                  {result.rowData.length > 1 && (
                    <div className="mt-2 flex flex-wrap gap-1.5 border-t border-border pt-2">
                      {result.rowData
                        .filter((cell) => cell)
                        .slice(0, 5)
                        .map((cell, cellIdx) => (
                          <span
                            key={cellIdx}
                            className="inline-block max-w-[200px] truncate rounded bg-muted px-2 py-0.5 text-xs text-muted-foreground"
                          >
                            {cell}
                          </span>
                        ))}
                      {result.rowData.filter((c) => c).length > 5 && (
                        <span className="inline-block rounded bg-muted px-2 py-0.5 text-xs text-muted-foreground">
                          +{result.rowData.filter((c) => c).length - 5} mas
                        </span>
                      )}
                    </div>
                  )}
                </div>
              )
            })}
          </div>
        )}

        {noMatch && (
          <div className="flex flex-col items-center gap-2 rounded-lg border border-border bg-card p-6 text-center">
            <AlertTriangle className="h-8 w-8 text-accent" />
            <p className="text-sm font-medium text-foreground">
              Sin coincidencias
            </p>
            <p className="text-xs text-muted-foreground">
              No se encontro el texto en el archivo Excel. Intente escanear
              nuevamente o use la busqueda manual.
            </p>
          </div>
        )}

        {/* All accumulated results */}
        {allResults.length > 0 && (
          <div className="space-y-3 border-t border-border pt-4">
            <div className="flex items-center justify-between">
              <p className="text-xs font-medium uppercase tracking-wider text-muted-foreground">
                Historial ({allResults.length} item
                {allResults.length !== 1 ? "s" : ""})
              </p>
              <button
                onClick={downloadResults}
                disabled={isDownloading}
                className="flex items-center gap-1.5 rounded-lg bg-primary px-4 py-2 text-xs font-semibold text-primary-foreground transition-colors hover:bg-primary/90 disabled:cursor-not-allowed disabled:opacity-50"
              >
                {isDownloading ? (
                  <Loader2 className="h-3.5 w-3.5 animate-spin" />
                ) : (
                  <Download className="h-3.5 w-3.5" />
                )}
                Descargar resultados
              </button>
            </div>

            {allResults.map((result) => (
              <div
                key={result.id}
                className={`flex items-center gap-2 rounded-lg border p-2.5 transition-colors ${
                  result.checked
                    ? "border-green-500/30 bg-green-500/5"
                    : "border-border bg-card"
                }`}
              >
                <button
                  onClick={() => toggleCheck(result.id)}
                  className={`flex h-8 w-8 shrink-0 items-center justify-center rounded-md transition-colors ${
                    result.checked
                      ? "bg-green-500 text-white"
                      : "bg-muted text-muted-foreground hover:bg-muted/80"
                  }`}
                  aria-label={result.checked ? "Desmarcar" : "Marcar"}
                >
                  {result.checked ? (
                    <CheckCircle2 className="h-4 w-4" />
                  ) : (
                    <Square className="h-4 w-4" />
                  )}
                </button>
                <input
                  type="number"
                  min="0"
                  inputMode="numeric"
                  value={result.quantity}
                  onChange={(e) => updateQuantity(result.id, parseInt(e.target.value) || 0)}
                  className="h-7 w-12 shrink-0 rounded border border-input bg-card px-1 text-center text-xs text-foreground placeholder:text-muted-foreground focus:border-primary focus:outline-none focus:ring-2 focus:ring-ring/20"
                />
                <select
                  value={result.variant}
                  onChange={(e) => updateVariant(result.id, e.target.value)}
                  className="h-7 shrink-0 rounded border border-input bg-card px-1.5 text-xs text-foreground focus:border-primary focus:outline-none focus:ring-2 focus:ring-ring/20"
                >
                  <option value="">Var</option>
                  <option value="A">A</option>
                  <option value="B">B</option>
                </select>
                <div className="min-w-0 flex-1">
                  <div className="flex flex-wrap items-center gap-1 text-[10px] font-medium text-muted-foreground">
                    <span>Fila {result.rowNumber}</span>
                    <span>-</span>
                    <span>Col {getColumnLetter(result.columnIndex)}</span>
                    <span>-</span>
                    <span>Hoja {result.sheetName}</span>
                  </div>
                  <p className="truncate text-xs font-medium text-foreground">
                    {result.matchedCell}
                  </p>
                </div>
              </div>
            ))}
          </div>
        )}

        {/* Bottom spacer for mobile */}
        <div className="h-4" />
      </main>
    </div>
  )
}
