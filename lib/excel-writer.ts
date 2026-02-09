/**
 * Excel result writer using ExcelJS (MIT, free, supports cell styles).
 * SheetJS CE is used for reading; ExcelJS is used for writing output files
 * to support green fill on checked rows, which is a Pro-only feature in SheetJS.
 * Output is Excel 2016+ compatible (.xlsx / Office Open XML).
 */

export interface ResultEntry {
  rowNumber: number
  columnIndex: number
  sheetName: string
  matchedCell: string
  checked: boolean
  quantity?: number
  variant?: string
}

export function getColumnLetter(colIndex: number): string {
  let letter = ""
  let idx = colIndex
  while (idx > 0) {
    idx--
    letter = String.fromCharCode(65 + (idx % 26)) + letter
    idx = Math.floor(idx / 26)
  }
  return letter
}

export async function generateResultsWorkbook({
  rawBuffer,
  results,
  warehouseName,
  fileName,
  dateLabel,
}: {
  rawBuffer: ArrayBuffer
  results: ResultEntry[]
  warehouseName: string
  fileName: string
  dateLabel: string
}): Promise<Blob> {
  const now = new Date()
  const pad = (n: number) => String(n).padStart(2, "0")
  const ts = `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())} ${pad(now.getHours())}:${pad(now.getMinutes())}:${pad(now.getSeconds())}`
  // Use SheetJS to read & parse the original file (fast, reliable for reading)
  const XLSX = await import("xlsx")
  const srcWorkbook = XLSX.read(rawBuffer, {
    type: "array",
    cellFormula: false,
  })

  // Use ExcelJS to build the output workbook (free, supports cell styles)
  const ExcelJS = await import("exceljs")
  const outWorkbook = new ExcelJS.Workbook()

  // Build checked-rows lookup per sheet
  const checkedBySheet: Record<string, Set<number>> = {}
  for (const r of results) {
    if (r.checked) {
      if (!checkedBySheet[r.sheetName]) {
        checkedBySheet[r.sheetName] = new Set()
      }
      checkedBySheet[r.sheetName].add(r.rowNumber) // 1-based
    }
  }

  // Copy each sheet from original workbook into ExcelJS workbook
  for (const sheetName of srcWorkbook.SheetNames) {
    const srcSheet = srcWorkbook.Sheets[sheetName]
    if (!srcSheet) continue

    const jsonRows: (string | number | boolean | null)[][] = XLSX.utils.sheet_to_json(srcSheet, {
      header: 1,
      defval: "",
      raw: true,
    })

    // Avoid adding a worksheet with a name that already exists in the
    // outWorkbook. If a worksheet with the same name exists, generate
    // a unique name to prevent ExcelJS from throwing an error. This
    // protects against unexpected duplicate names in source workbooks
    // or in concurrent runs.
    let outSheetName = sheetName
    if (outWorkbook.getWorksheet(outSheetName)) {
      let idx = 1
      while (outWorkbook.getWorksheet(`${outSheetName} (${idx})`)) {
        idx++
      }
      outSheetName = `${outSheetName} (${idx})`
    }
    const outSheet = outWorkbook.addWorksheet(outSheetName)

    // Write all original data (no formatting changes to original rows).
    for (let rowIdx = 0; rowIdx < jsonRows.length; rowIdx++) {
      const srcRow = jsonRows[rowIdx]
      outSheet.addRow(srcRow)
    }
  }

  // Create or reuse a cumulative "Resumen Inventario" sheet. This
  // sheet accumulates session entries (appended) and keeps an
  // accumulated total of checked equipment across sessions. If the
  // input workbook already had a `Resumen Inventario` sheet it was
  // copied into `outWorkbook` above and will be reused here.
  let summarySheet = outWorkbook.getWorksheet("Resumen Inventario")
  const checkedCount = results.filter((r) => r.checked).length

  if (!summarySheet) {
    summarySheet = outWorkbook.addWorksheet("Resumen Inventario")
    // If creating a fresh summary sheet, add a title at the top.
    const titleRow = summarySheet.addRow(["REPORTE DE INVENTARIO"])
    titleRow.font = { bold: true, size: 14 }
  }

  // Determine previous accumulated total (if present)
  let prevAccum = 0
  summarySheet.eachRow((row) => {
    const first = row.getCell(1).value
    if (typeof first === "string" && first.trim() === "Total chequeados acumulado") {
      const v = row.getCell(2).value
      prevAccum = typeof v === "number" ? v : Number(v) || 0
    }
  })

  const newAccum = prevAccum + checkedCount

  // Append session block
  summarySheet.addRow([""])
  const sessionTitle = summarySheet.addRow([`SESIÓN: ${ts}`])
  sessionTitle.font = { bold: true }
  summarySheet.addRow(["Almacen", warehouseName])
  summarySheet.addRow(["Archivo original", fileName])
  summarySheet.addRow(["Fecha de inventario", dateLabel])
  summarySheet.addRow(["Total encontrados", results.length])
  summarySheet.addRow(["Total chequeados sesión", checkedCount])

  // Update or append the accumulated total
  let updatedAccum = false
  summarySheet.eachRow((row) => {
    const first = row.getCell(1).value
    if (typeof first === "string" && first.trim() === "Total chequeados acumulado") {
      row.getCell(2).value = newAccum
      updatedAccum = true
    }
  })
  if (!updatedAccum) {
    summarySheet.addRow(["Total chequeados acumulado", newAccum])
  }

  // Add detailed results header and rows (no formatting on original rows)
  summarySheet.addRow([""])
  summarySheet.addRow(["RESULTADOS DETALLADOS"])
  summarySheet.addRow(["FechaHora", "Estado", "Fila", "Columna", "Hoja", "Valor encontrado", "Cantidad", "Variante"])
  for (const r of results) {
    summarySheet.addRow([
      ts,
      r.checked ? "CHEQUEADO" : "PENDIENTE",
      r.rowNumber,
      `${getColumnLetter(r.columnIndex)} (${r.columnIndex})`,
      r.sheetName,
      r.matchedCell,
      r.quantity ?? "",
      r.variant ?? "",
    ])
  }

  // Set column widths for the summary sheet
  summarySheet.columns = [
    { width: 20 },
    { width: 12 },
    { width: 10 },
    { width: 14 },
    { width: 22 },
    { width: 42 },
    { width: 10 },
    { width: 10 },
  ]

  // Generate buffer
  const buffer = await outWorkbook.xlsx.writeBuffer()
  return new Blob([buffer], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  })
}
