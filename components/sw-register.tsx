"use client"

import { useEffect } from "react"

export function ServiceWorkerRegister() {
  useEffect(() => {
    if ("serviceWorker" in navigator) {
      navigator.serviceWorker
        .register("/sw.js")
        .then((reg) => {
          console.log("[v0] SW registered:", reg.scope)
        })
        .catch((err) => {
          console.error("[v0] SW registration failed:", err)
        })
    }
  }, [])

  return null
}
