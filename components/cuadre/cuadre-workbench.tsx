"use client"

import * as React from "react"
import { RiCloseLine, RiErrorWarningLine } from "@remixicon/react"
import { toast } from "sonner"

import type {
  DesgloseDataset,
  ReconciliationResult,
  SorteoDataset,
} from "@/lib/reconciler"
import { Alert, AlertDescription, AlertTitle } from "@/components/ui/alert"
import { Button } from "@/components/ui/button"
import { ScrollArea } from "@/components/ui/scroll-area"
import {
  Sheet,
  SheetContent,
  SheetDescription,
  SheetHeader,
  SheetTitle,
} from "@/components/ui/sheet"

import {
  checkAgainstSorteo,
  checkForAwb,
  errorMessage,
  exportAll,
  exportGuide,
  isSpreadsheet,
  readDesglose,
  readSorteo,
  reconcile,
  resolveMatchedAwb,
  saveBlob,
} from "./engine"
import { DESGLOSE_ACCEPT, FileDropzone } from "./file-dropzone"
import { GuideDetail } from "./guide-detail"
import {
  GuideList,
  PendingFileBanner,
  type GuideActions,
  type PendingFile,
} from "./guide-list"
import { SorteoUpload } from "./sorteo-upload"
import { plural } from "./status"
import { TopBar } from "./top-bar"

interface BulkRejection {
  id: string
  fileName: string
  reason: string
  detectedAwbs: string[]
}

export function CuadreWorkbench() {
  const [sorteo, setSorteo] = React.useState<SorteoDataset | null>(null)
  const [loadingSorteo, setLoadingSorteo] = React.useState(false)
  const [sorteoError, setSorteoError] = React.useState<string | null>(null)

  const [results, setResults] = React.useState<Record<string, ReconciliationResult>>({})
  const [pending, setPending] = React.useState<Record<string, PendingFile>>({})
  const [selectedAwb, setSelectedAwb] = React.useState<string | null>(null)
  const [mobileDetailOpen, setMobileDetailOpen] = React.useState(false)

  const [busyAwbs, setBusyAwbs] = React.useState<Set<string>>(() => new Set())
  const [bulkBusy, setBulkBusy] = React.useState(false)
  const [bulkRejections, setBulkRejections] = React.useState<BulkRejection[]>([])
  const [downloadingAwb, setDownloadingAwb] = React.useState<string | null>(null)
  const [exportingAll, setExportingAll] = React.useState(false)

  const setAwbBusy = React.useCallback((awb: string, busy: boolean) => {
    setBusyAwbs((prev) => {
      const next = new Set(prev)
      if (busy) next.add(awb)
      else next.delete(awb)
      return next
    })
  }, [])

  const applyGuideResult = React.useCallback(
    (dataset: SorteoDataset, desglose: DesgloseDataset, awb: string) => {
      const reconciled = reconcile(dataset, desglose, awb)
      setResults((prev) => ({ ...prev, [awb]: reconciled }))
      setPending((prev) => {
        if (!(awb in prev)) return prev
        const next = { ...prev }
        delete next[awb]
        return next
      })
      return reconciled
    },
    []
  )

  const handleSorteoFile = React.useCallback(async (file: File) => {
    if (!isSpreadsheet(file)) {
      setSorteoError("Selecciona un archivo de Excel (.xlsx o .xls).")
      return
    }
    setLoadingSorteo(true)
    setSorteoError(null)
    try {
      const dataset = await readSorteo(file)
      setSorteo(dataset)
      setResults({})
      setPending({})
      setBulkRejections([])
      setSelectedAwb(dataset.awbGroups[0]?.awb ?? null)
      setMobileDetailOpen(false)
      toast.success(
        `Sorteo cargado · ${plural(dataset.awbGroups.length, "guía", "guías")}`
      )
    } catch (error) {
      setSorteoError(errorMessage(error))
    } finally {
      setLoadingSorteo(false)
    }
  }, [])

  const handleReset = React.useCallback(() => {
    setSorteo(null)
    setSorteoError(null)
    setResults({})
    setPending({})
    setBulkRejections([])
    setSelectedAwb(null)
    setMobileDetailOpen(false)
  }, [])

  const handleGuideFiles = React.useCallback(
    async (awb: string, files: File[]) => {
      if (!sorteo || files.length === 0) return
      const file = files[0]
      if (!isSpreadsheet(file)) {
        toast.error(`"${file.name}" no es un archivo .xls o .xlsx.`)
        return
      }

      setAwbBusy(awb, true)
      try {
        const desglose = await readDesglose(file)
        const check = checkForAwb(desglose, awb, sorteo)

        if (check.status === "matched") {
          const reconciled = applyGuideResult(sorteo, desglose, awb)
          setSelectedAwb(awb)
          if (reconciled.status === "cuadrada") {
            toast.success(`Guía ${awb} cuadrada al 100%`)
          } else {
            toast.warning(`Guía ${awb} cargada con diferencias`)
          }
        } else {
          setPending((prev) => ({
            ...prev,
            [awb]: { fileName: file.name, desglose, check },
          }))
          setSelectedAwb(awb)
          toast.warning(check.message)
        }
      } catch (error) {
        toast.error(`No se pudo leer ${file.name}: ${errorMessage(error)}`)
      } finally {
        setAwbBusy(awb, false)
      }
    },
    [sorteo, setAwbBusy, applyGuideResult]
  )

  const handleBulkFiles = React.useCallback(
    async (files: File[]) => {
      if (!sorteo || files.length === 0) return
      setBulkBusy(true)

      const matchedAwbs: string[] = []
      let squaredCount = 0
      const rejected: BulkRejection[] = []

      for (const file of files) {
        if (!isSpreadsheet(file)) {
          rejected.push({
            id: `${file.name}-${Math.random().toString(36).slice(2)}`,
            fileName: file.name,
            reason: "No es un archivo .xls o .xlsx.",
            detectedAwbs: [],
          })
          continue
        }

        try {
          const desglose = await readDesglose(file)
          const check = checkAgainstSorteo(desglose, sorteo)
          const targetAwb = resolveMatchedAwb(check, desglose)

          if (check.status === "matched" && targetAwb) {
            const reconciled = applyGuideResult(sorteo, desglose, targetAwb)
            matchedAwbs.push(targetAwb)
            if (reconciled.status === "cuadrada") squaredCount += 1
          } else {
            rejected.push({
              id: `${file.name}-${Math.random().toString(36).slice(2)}`,
              fileName: file.name,
              reason: check.message,
              detectedAwbs: check.detectedAwbs,
            })
          }
        } catch (error) {
          rejected.push({
            id: `${file.name}-${Math.random().toString(36).slice(2)}`,
            fileName: file.name,
            reason: errorMessage(error),
            detectedAwbs: [],
          })
        }
      }

      if (matchedAwbs.length > 0) {
        setSelectedAwb(matchedAwbs[matchedAwbs.length - 1])
        if (matchedAwbs.length === 1) {
          const awb = matchedAwbs[0]
          if (squaredCount === 1) {
            toast.success(`Guía ${awb} cuadrada al 100%`)
          } else {
            toast.warning(`Guía ${awb} asignada con diferencias`)
          }
        } else {
          toast.success(
            `${plural(matchedAwbs.length, "guía asignada", "guías asignadas")} (${squaredCount} ${squaredCount === 1 ? "cuadrada" : "cuadradas"})`
          )
        }
      }

      if (rejected.length > 0) {
        setBulkRejections((prev) => [...rejected, ...prev])
        toast.warning(
          `${plural(rejected.length, "archivo no pudo asignarse", "archivos no pudieron asignarse")}`
        )
      }

      setBulkBusy(false)
    },
    [sorteo, applyGuideResult]
  )

  const handleAssignPending = React.useCallback(
    (fromAwb: string, toAwb: string) => {
      if (!sorteo) return
      const item = pending[fromAwb]
      if (!item) return
      const reconciled = applyGuideResult(sorteo, item.desglose, toAwb)
      setPending((prev) => {
        const next = { ...prev }
        delete next[fromAwb]
        return next
      })
      setSelectedAwb(toAwb)
      if (reconciled.status === "cuadrada") {
        toast.success(`Archivo reasignado a ${toAwb} · Cuadrada al 100%`)
      } else {
        toast.warning(`Archivo reasignado a ${toAwb} con diferencias`)
      }
    },
    [sorteo, pending, applyGuideResult]
  )

  const handleForceLoad = React.useCallback(
    (awb: string) => {
      if (!sorteo) return
      const item = pending[awb]
      if (!item) return
      applyGuideResult(sorteo, item.desglose, awb)
      setSelectedAwb(awb)
      toast.warning(`Archivo cargado en ${awb} para revisar diferencias`)
    },
    [sorteo, pending, applyGuideResult]
  )

  const handleDiscardPending = React.useCallback((awb: string) => {
    setPending((prev) => {
      if (!(awb in prev)) return prev
      const next = { ...prev }
      delete next[awb]
      return next
    })
  }, [])

  const handleRemoveGuide = React.useCallback((awb: string) => {
    setResults((prev) => {
      if (!(awb in prev)) return prev
      const next = { ...prev }
      delete next[awb]
      return next
    })
    toast.success(`Desglose quitado de ${awb}`)
  }, [])

  const handleDownloadGuide = React.useCallback(
    async (awb: string) => {
      if (!sorteo) return
      const result = results[awb]
      if (!result) return
      setDownloadingAwb(awb)
      try {
        const { blob, fileName } = await exportGuide(result)
        saveBlob(blob, fileName)
        toast.success(`Descargado ${fileName}`)
      } catch (error) {
        toast.error(`Error al exportar ${awb}: ${errorMessage(error)}`)
      } finally {
        setDownloadingAwb(null)
      }
    },
    [sorteo, results]
  )

  const handleDownloadAll = React.useCallback(async () => {
    if (!sorteo) return
    const loaded = sorteo.awbGroups
      .map((g) => results[g.awb])
      .filter((r): r is ReconciliationResult => Boolean(r))
    if (loaded.length === 0) return

    setExportingAll(true)
    try {
      const { blob, fileName } = await exportAll(loaded, sorteo)
      saveBlob(blob, fileName)
      toast.success(
        `ZIP descargado con ${plural(loaded.length, "guía", "guías")}`
      )
    } catch (error) {
      toast.error(`Error al generar el ZIP: ${errorMessage(error)}`)
    } finally {
      setExportingAll(false)
    }
  }, [sorteo, results])

  const handleSelectGuide = React.useCallback((awb: string) => {
    setSelectedAwb(awb)
    if (typeof window !== "undefined" && window.innerWidth < 1024) {
      setMobileDetailOpen(true)
    }
  }, [])

  const actions = React.useMemo<GuideActions>(
    () => ({
      onSelect: handleSelectGuide,
      onGuideFiles: handleGuideFiles,
      onDownload: handleDownloadGuide,
      onRemove: handleRemoveGuide,
      onAssign: handleAssignPending,
      onForceLoad: handleForceLoad,
      onDiscard: handleDiscardPending,
    }),
    [
      handleSelectGuide,
      handleGuideFiles,
      handleDownloadGuide,
      handleRemoveGuide,
      handleAssignPending,
      handleForceLoad,
      handleDiscardPending,
    ]
  )

  if (!sorteo) {
    return (
      <SorteoUpload
        onFile={handleSorteoFile}
        busy={loadingSorteo}
        error={sorteoError}
      />
    )
  }

  const totalGuides = sorteo.awbGroups.length
  const loadedResults = Object.values(results)
  const loadedGuides = loadedResults.length
  const squaredGuides = loadedResults.filter((r) => r.status === "cuadrada").length

  const selectedGroup =
    sorteo.awbGroups.find((g) => g.awb === selectedAwb) ??
    sorteo.awbGroups[0] ??
    null
  const selectedResult = selectedGroup ? results[selectedGroup.awb] : undefined
  const selectedPending = selectedGroup ? pending[selectedGroup.awb] : undefined

  const detailContent = selectedGroup ? (
    <GuideDetail
      group={selectedGroup}
      result={selectedResult}
      busy={busyAwbs.has(selectedGroup.awb)}
      downloading={downloadingAwb === selectedGroup.awb}
      banner={
        selectedPending ? (
          <PendingFileBanner
            awb={selectedGroup.awb}
            pending={selectedPending}
            actions={actions}
          />
        ) : undefined
      }
      onFiles={(files) => handleGuideFiles(selectedGroup.awb, files)}
      onDownload={() => handleDownloadGuide(selectedGroup.awb)}
      onRemove={() => handleRemoveGuide(selectedGroup.awb)}
    />
  ) : null

  return (
    <div className="flex h-svh flex-col overflow-hidden bg-background">
      <TopBar
        sorteo={sorteo}
        totalGuides={totalGuides}
        loadedGuides={loadedGuides}
        squaredGuides={squaredGuides}
        exportingAll={exportingAll}
        onDownloadAll={handleDownloadAll}
        onReset={handleReset}
      />

      <div className="border-b border-border bg-muted/20 px-4 py-2.5 lg:px-6">
        <FileDropzone
          variant="strip"
          multiple
          accept={DESGLOSE_ACCEPT}
          busy={bulkBusy}
          onFiles={handleBulkFiles}
          title={
            bulkBusy
              ? "Procesando desgloses…"
              : "Arrastra uno o varios desgloses (.xls / .xlsx) aquí — se asignan automáticamente a su guía"
          }
          hint="También puedes soltar un archivo directo sobre una guía específica de la lista"
        />

        {bulkRejections.length > 0 ? (
          <Alert variant="destructive" className="mt-2.5">
            <RiErrorWarningLine />
            <AlertTitle className="flex items-center justify-between gap-2">
              <span>
                {plural(
                  bulkRejections.length,
                  "archivo no asignado",
                  "archivos no asignados"
                )}
              </span>
              <Button
                size="xs"
                variant="ghost"
                onClick={() => setBulkRejections([])}
                className="h-6 px-2 text-xs"
              >
                <RiCloseLine data-icon="inline-start" />
                Cerrar
              </Button>
            </AlertTitle>
            <AlertDescription>
              <ul className="mt-1 flex flex-col gap-1.5">
                {bulkRejections.map((item) => (
                  <li
                    key={item.id}
                    className="flex flex-wrap items-baseline justify-between gap-x-3 gap-y-0.5 text-xs"
                  >
                    <span className="font-mono font-medium break-all text-foreground">
                      {item.fileName}
                    </span>
                    <span className="text-muted-foreground">{item.reason}</span>
                  </li>
                ))}
              </ul>
            </AlertDescription>
          </Alert>
        ) : null}
      </div>

      <main className="grid min-h-0 flex-1 grid-cols-1 lg:grid-cols-[400px_1fr] xl:grid-cols-[440px_1fr]">
        <aside className="min-h-0 border-r border-border">
          <GuideList
            groups={sorteo.awbGroups}
            results={results}
            pending={pending}
            busyAwbs={busyAwbs}
            selectedAwb={selectedGroup?.awb ?? null}
            actions={actions}
          />
        </aside>

        <section className="hidden min-h-0 lg:block">
          <ScrollArea className="h-full">{detailContent}</ScrollArea>
        </section>
      </main>

      <Sheet open={mobileDetailOpen} onOpenChange={setMobileDetailOpen}>
        <SheetContent side="right" className="w-full p-0 sm:max-w-2xl">
          <SheetHeader className="sr-only">
            <SheetTitle>
              {selectedGroup ? `Guía ${selectedGroup.awb}` : "Detalle de guía"}
            </SheetTitle>
            <SheetDescription>
              Resultado del cuadre de trackings contra el archivo de Sorteo.
            </SheetDescription>
          </SheetHeader>
          <ScrollArea className="h-full">{detailContent}</ScrollArea>
        </SheetContent>
      </Sheet>
    </div>
  )
}
