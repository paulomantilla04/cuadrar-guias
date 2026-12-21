"use client"

import * as React from "react"
import {
  RiDownload2Line,
  RiFileCopyLine,
  RiLoader4Line,
} from "@remixicon/react"
import { useTheme } from "next-themes"
import { toast } from "sonner"

import { summaryImageFileName, type SummaryCardData } from "@/lib/reconciler"
import { Badge } from "@/components/ui/badge"
import { Button } from "@/components/ui/button"
import {
  Dialog,
  DialogContent,
  DialogDescription,
  DialogFooter,
  DialogHeader,
  DialogTitle,
} from "@/components/ui/dialog"
import { ScrollArea } from "@/components/ui/scroll-area"
import { Tabs, TabsList, TabsTrigger } from "@/components/ui/tabs"

import { errorMessage, saveBlob } from "./engine"
import {
  canvasToPngBlob,
  renderSummaryCardToCanvas,
  type SummaryCardTheme,
} from "./render-summary-card"
import { StatusDot, tone } from "./status"

const STATUS_BADGE: Record<
  SummaryCardData["status"],
  { label: string; kind: "ok" | "warn" | "bad" }
> = {
  "cuadrado-100": { label: "100% cuadrado", kind: "ok" },
  "con-diferencias": { label: "Con diferencias", kind: "bad" },
  parcial: { label: "Cuadre parcial", kind: "warn" },
}

function canCopyImage() {
  return (
    typeof window !== "undefined" &&
    typeof window.ClipboardItem !== "undefined" &&
    typeof navigator.clipboard?.write === "function"
  )
}

function SummaryCardBody({ data }: { data: SummaryCardData }) {
  const { resolvedTheme } = useTheme()
  const [theme, setTheme] = React.useState<SummaryCardTheme>(
    resolvedTheme === "light" ? "light" : "dark"
  )
  const canvasRef = React.useRef<HTMLCanvasElement>(null)
  const [renderedKey, setRenderedKey] = React.useState<string | null>(null)
  const [busy, setBusy] = React.useState<"copy" | "download" | null>(null)
  const renderKey = `${theme}:${data.generatedAt.getTime()}`
  const ready = renderedKey === renderKey

  React.useEffect(() => {
    const canvas = canvasRef.current
    if (!canvas) return
    let cancelled = false
    renderSummaryCardToCanvas(canvas, data, theme)
      .then(() => {
        if (!cancelled) setRenderedKey(`${theme}:${data.generatedAt.getTime()}`)
      })
      .catch((error: unknown) => {
        if (!cancelled)
          toast.error(`No se pudo generar el resumen: ${errorMessage(error)}`)
      })
    return () => {
      cancelled = true
    }
  }, [data, theme])

  const fileName = summaryImageFileName(data.fileName)
  const badge = STATUS_BADGE[data.status]

  const handleCopy = async () => {
    const canvas = canvasRef.current
    if (!canvas || !ready) return
    if (!canCopyImage()) {
      toast.info("Tu navegador no permite copiar imágenes", {
        description: "Usa Descargar .png y comparte el archivo.",
      })
      return
    }
    setBusy("copy")
    try {
      await navigator.clipboard.write([
        new ClipboardItem({ "image/png": canvasToPngBlob(canvas) }),
      ])
      toast.success("Imagen copiada", {
        description: "Pégala en WhatsApp, Teams o correo.",
      })
    } catch {
      toast.info("No se pudo copiar la imagen", {
        description: "Usa Descargar .png y comparte el archivo.",
      })
    } finally {
      setBusy(null)
    }
  }

  const handleDownload = async () => {
    const canvas = canvasRef.current
    if (!canvas || !ready) return
    setBusy("download")
    try {
      const blob = await canvasToPngBlob(canvas)
      saveBlob(blob, fileName)
      toast.success(`Descargado ${fileName}`)
    } catch (error) {
      toast.error(`No se pudo descargar: ${errorMessage(error)}`)
    } finally {
      setBusy(null)
    }
  }

  return (
    <>
      <DialogHeader className="pr-10">
        <DialogTitle>Resumen del cuadre</DialogTitle>
        <DialogDescription className="flex flex-wrap items-center gap-x-3 gap-y-1">
          <Badge className={tone[badge.kind]}>
            <StatusDot kind={badge.kind} />
            {badge.label}
          </Badge>
          <span className="font-mono text-xs">{fileName}</span>
        </DialogDescription>
      </DialogHeader>

      <div className="flex items-center justify-between gap-3">
        <Tabs
          value={theme}
          onValueChange={(value) => setTheme(value as SummaryCardTheme)}
        >
          <TabsList>
            <TabsTrigger value="dark">Oscuro</TabsTrigger>
            <TabsTrigger value="light">Claro</TabsTrigger>
          </TabsList>
        </Tabs>
        <span className="text-xs text-muted-foreground tabular-nums">
          PNG · 2x
        </span>
      </div>

      <ScrollArea className="max-h-[58svh] border border-border bg-muted/30">
        <div className="flex justify-center p-3">
          <canvas
            ref={canvasRef}
            aria-label="Vista previa del resumen del cuadre"
            className="block h-auto w-full max-w-[640px] transition-opacity duration-150 data-[ready=false]:opacity-40"
            data-ready={ready}
          />
        </div>
      </ScrollArea>

      <DialogFooter>
        <Button
          variant="outline"
          disabled={!ready || busy !== null}
          onClick={handleDownload}
        >
          {busy === "download" ? (
            <RiLoader4Line data-icon="inline-start" className="animate-spin" />
          ) : (
            <RiDownload2Line data-icon="inline-start" />
          )}
          Descargar .png
        </Button>
        <Button disabled={!ready || busy !== null} onClick={handleCopy}>
          {busy === "copy" ? (
            <RiLoader4Line data-icon="inline-start" className="animate-spin" />
          ) : (
            <RiFileCopyLine data-icon="inline-start" />
          )}
          Copiar imagen
        </Button>
      </DialogFooter>
    </>
  )
}

export function SummaryCardDialog({
  open,
  onOpenChange,
  data,
}: {
  open: boolean
  onOpenChange: (open: boolean) => void
  data: SummaryCardData | null
}) {
  return (
    <Dialog open={open && data !== null} onOpenChange={onOpenChange}>
      <DialogContent className="gap-4 sm:max-w-2xl">
        {data ? <SummaryCardBody data={data} /> : null}
      </DialogContent>
    </Dialog>
  )
}
