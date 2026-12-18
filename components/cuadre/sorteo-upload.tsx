"use client"

import { RiErrorWarningLine } from "@remixicon/react"

import { Alert, AlertDescription, AlertTitle } from "@/components/ui/alert"

import { FileDropzone, SORTEO_ACCEPT } from "./file-dropzone"
import { ThemeToggle } from "./top-bar"

const STEPS = [
  { title: "Sube el Sorteo crudo", detail: "El .xlsx tal como lo exporta el sistema." },
  {
    title: "Suelta los desgloses",
    detail: "Los .xls descargados de cada guía, uno o todos a la vez.",
  },
  {
    title: "Revisa y descarga",
    detail: "Diferencias por tracking y .xlsx cuadrados listos.",
  },
]

export function SorteoUpload({
  onFile,
  busy,
  error,
}: {
  onFile: (file: File) => void
  busy: boolean
  error: string | null
}) {
  return (
    <div className="flex min-h-svh flex-col bg-background">
      <header className="flex h-14 items-center justify-between border-b border-border px-6">
        <span className="text-sm font-semibold tracking-wide">Cuadre de Guías</span>
        <ThemeToggle />
      </header>

      <main className="flex flex-1 items-center justify-center px-6 py-12">
        <div className="flex w-full max-w-xl flex-col gap-8">
          <div className="flex flex-col gap-2">
            <h1 className="text-2xl font-semibold tracking-tight">Archivo de Sorteo</h1>
            <p className="text-sm text-muted-foreground">
              Carga el Sorteo para ver las guías (AWB) que hay que cuadrar contra
              sus desgloses.
            </p>
          </div>

          <FileDropzone
            variant="hero"
            accept={SORTEO_ACCEPT}
            busy={busy}
            onFiles={(files) => files[0] && onFile(files[0])}
            title={busy ? "Leyendo Sorteo…" : "Arrastra el Sorteo aquí o haz clic para elegirlo"}
            hint={<span className="font-mono">.xlsx</span>}
          />

          {error ? (
            <Alert variant="destructive">
              <RiErrorWarningLine />
              <AlertTitle>No se pudo leer el Sorteo</AlertTitle>
              <AlertDescription>{error}</AlertDescription>
            </Alert>
          ) : null}

          <ol className="grid gap-px border border-border bg-border sm:grid-cols-3">
            {STEPS.map((step, index) => (
              <li key={step.title} className="flex flex-col gap-1 bg-background p-4">
                <span className="font-mono text-xs text-muted-foreground tabular-nums">
                  {String(index + 1).padStart(2, "0")}
                </span>
                <span className="text-sm font-medium">{step.title}</span>
                <span className="text-xs leading-relaxed text-muted-foreground">
                  {step.detail}
                </span>
              </li>
            ))}
          </ol>
        </div>
      </main>
    </div>
  )
}
