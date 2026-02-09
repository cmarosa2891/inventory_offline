"use client"

import { useState } from "react"
import { removeResultsForLastFile } from "@/lib/storage"
import { LoginScreen } from "@/components/login-screen"
import { ExcelUpload, type SheetData } from "@/components/excel-upload"
import { CameraScanner } from "@/components/camera-scanner"

type AppView = "login" | "upload" | "scanner"

export default function Page() {
  const [view, setView] = useState<AppView>("login")
  const [sheets, setSheets] = useState<SheetData[]>([])
  const [fileName, setFileName] = useState("")
  const [warehouseName, setWarehouseName] = useState("")
  const [rawBuffer, setRawBuffer] = useState<ArrayBuffer | null>(null)

  function handleLogin() {
    setView("upload")
  }

  function handleFileLoaded(
    sheetsData: SheetData[],
    name: string,
    warehouse: string,
    buffer: ArrayBuffer
  ) {
    setSheets(sheetsData)
    setFileName(name)
    setWarehouseName(warehouse)
    setRawBuffer(buffer)
    setView("scanner")
  }

  function handleChangeFile() {
    // remove saved result files associated with the currently loaded workbook
    removeResultsForLastFile().catch(() => {})
    setSheets([])
    setFileName("")
    setWarehouseName("")
    setRawBuffer(null)
    setView("upload")
  }

  function handleLogout() {
    setSheets([])
    setFileName("")
    setWarehouseName("")
    setRawBuffer(null)
    setView("login")
  }

  if (view === "login") {
    return <LoginScreen onLogin={handleLogin} />
  }

  if (view === "upload") {
    return <ExcelUpload onFileLoaded={handleFileLoaded} />
  }

  return (
    <CameraScanner
      sheets={sheets}
      fileName={fileName}
      warehouseName={warehouseName}
      rawBuffer={rawBuffer}
      onChangeFile={handleChangeFile}
      onLogout={handleLogout}
    />
  )
}
