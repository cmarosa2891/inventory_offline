const DB_NAME = "inventario-db"
const DB_VERSION = 1
const STORE_NAME = "app-data"

function openDB(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, DB_VERSION)
    request.onupgradeneeded = () => {
      const db = request.result
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME)
      }
    }
    request.onsuccess = () => resolve(request.result)
    request.onerror = () => reject(request.error)
  })
}

export async function saveToStorage(key: string, value: unknown): Promise<void> {
  const db = await openDB()
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, "readwrite")
    const store = tx.objectStore(STORE_NAME)
    store.put(value, key)
    tx.oncomplete = () => resolve()
    tx.onerror = () => reject(tx.error)
  })
}

export async function getFromStorage<T>(key: string): Promise<T | null> {
  const db = await openDB()
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, "readonly")
    const store = tx.objectStore(STORE_NAME)
    const request = store.get(key)
    request.onsuccess = () => resolve(request.result ?? null)
    request.onerror = () => reject(request.error)
  })
}

export async function removeFromStorage(key: string): Promise<void> {
  const db = await openDB()
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, "readwrite")
    const store = tx.objectStore(STORE_NAME)
    store.delete(key)
    tx.oncomplete = () => resolve()
    tx.onerror = () => reject(tx.error)
  })
}

export interface SavedFileData {
  fileName: string
  warehouseName: string
  buffer: ArrayBuffer
  savedAt: string
}

export interface SavedResultsData {
  results: Array<{
    id: string
    rowNumber: number
    columnIndex: number
    sheetName: string
    matchedCell: string
    rowData: string[]
    checked: boolean
  }>
  fileName: string
  warehouseName: string
  savedAt: string
}

export interface SavedResultFile {
  id: string
  fileName: string
  sourceHash: string
  buffer: ArrayBuffer
  savedAt: string
}

// compute SHA-256 hex hash of an ArrayBuffer
export async function hashBuffer(buf: ArrayBuffer): Promise<string> {
  const hash = await crypto.subtle.digest("SHA-256", buf)
  const bytes = new Uint8Array(hash)
  return Array.from(bytes)
    .map((b) => b.toString(16).padStart(2, "0"))
    .join("")
}

// Save a result file blob/arraybuffer and index it by the source file hash
export async function saveResultFile(entry: SavedResultFile): Promise<void> {
  // store the file under key `result:${id}` and maintain an index `results-index`
  await saveToStorage(`result:${entry.id}`, {
    id: entry.id,
    fileName: entry.fileName,
    sourceHash: entry.sourceHash,
    buffer: entry.buffer,
    savedAt: entry.savedAt,
  })

  // update index mapping
  const idx: Record<string, string[]> = (await getFromStorage("results-index")) || {}
  if (!idx[entry.sourceHash]) idx[entry.sourceHash] = []
  if (!idx[entry.sourceHash].includes(entry.id)) idx[entry.sourceHash].push(entry.id)
  await saveToStorage("results-index", idx)
}

export async function listResultsForSource(sourceHash: string): Promise<SavedResultFile[]> {
  const idx: Record<string, string[]> = (await getFromStorage("results-index")) || {}
  const ids = idx[sourceHash] || []
  const out: SavedResultFile[] = []
  for (const id of ids) {
    const v = await getFromStorage<any>(`result:${id}`)
    if (v) out.push({ id: v.id, fileName: v.fileName, sourceHash: v.sourceHash, buffer: v.buffer, savedAt: v.savedAt })
  }
  return out
}

export async function removeResultsForSource(sourceHash: string): Promise<void> {
  const idx: Record<string, string[]> = (await getFromStorage("results-index")) || {}
  const ids = idx[sourceHash] || []
  for (const id of ids) {
    try {
      await removeFromStorage(`result:${id}`)
    } catch (e) {
      // ignore individual errors
    }
  }
  // remove index entry
  delete idx[sourceHash]
  await saveToStorage("results-index", idx)
}

// Convenience: remove results related to the currently saved `last-file`.
export async function removeResultsForLastFile(): Promise<void> {
  const last = await getFromStorage<SavedFileData>("last-file")
  if (!last || !last.buffer) return
  try {
    const h = await hashBuffer(last.buffer)
    await removeResultsForSource(h)
  } catch (e) {
    // ignore
  }
}
