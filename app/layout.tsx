import React from "react"
import type { Metadata, Viewport } from 'next'
// Removed next/font/google to avoid remote font fetching during build
import { ServiceWorkerRegister } from '@/components/sw-register'

import './globals.css'

// Using local / system fonts defined in globals.css instead

export const metadata: Metadata = {
  title: 'Inventario - Sistema de Escaneo',
  description: 'Sistema de inventario con escaneo OCR y busqueda en Excel',
  manifest: '/manifest.json',
}

export const viewport: Viewport = {
  themeColor: '#1a56db',
  width: 'device-width',
  initialScale: 1,
  maximumScale: 1,
  userScalable: false,
}

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode
}>) {
  return (
    <html lang="es">
      <body className="font-sans antialiased">
        <ServiceWorkerRegister />
        {children}
      </body>
    </html>
  )
}
