"use client"

import * as React from "react"
import {
  RiArrowGoBackLine,
  RiDownload2Line,
  RiFileExcel2Line,
  RiImageLine,
  RiLoader4Line,
  RiMoonLine,
  RiSunLine,
} from "@remixicon/react"
import { useTheme } from "next-themes"

import type { SorteoDataset } from "@/lib/reconciler"
import { Badge } from "@/components/ui/badge"
import { Button } from "@/components/ui/button"
import {
  Dialog,
  DialogClose,
  DialogContent,
  DialogDescription,
  DialogFooter,
  DialogHeader,
  DialogTitle,
} from "@/components/ui/dialog"
import { Progress } from "@/components/ui/progress"
import { Separator } from "@/components/ui/separator"
import {
  Tooltip,
  TooltipContent,
  TooltipTrigger,
} from "@/components/ui/tooltip"

import { fmt } from "./status"

const emptySubscribe = () => () => {}

export function ThemeToggle() {
  const { resolvedTheme, setTheme } = useTheme()
  const mounted = React.useSyncExternalStore(
    emptySubscribe,
    () => true,
    () => false
  )
  const isDark = mounted && resolvedTheme === "dark"

  return (
    <Tooltip>
      <TooltipTrigger
        render={
          <Button
            variant="ghost"
            size="icon-sm"
            aria-label="Cambiar tema"
            onClick={() => setTheme(isDark ? "light" : "dark")}
          />
        }
      >
        {isDark ? <RiSunLine /> : <RiMoonLine />}
      </TooltipTrigger>
      <TooltipContent>
        {isDark ? "Tema claro" : "Tema oscuro"}
        <kbd className="ml-1 font-mono text-[0.625rem] opacity-70">D</kbd>
      </TooltipContent>
    </Tooltip>
  )
}

export function TopBar({
  sorteo,
  totalGuides,
  loadedGuides,
  squaredGuides,
  exportingAll,
  onDownloadAll,
  onOpenSummary,
  onReset,
}: {
  sorteo: SorteoDataset
  totalGuides: number
  loadedGuides: number
  squaredGuides: number
  exportingAll: boolean
  onDownloadAll: () => void
  onOpenSummary: () => void
  onReset: () => void
}) {
  const [confirmOpen, setConfirmOpen] = React.useState(false)
  const allSquared = totalGuides > 0 && squaredGuides === totalGuides
  const percent = totalGuides > 0 ? (squaredGuides / totalGuides) * 100 : 0

  return (
    <header className="flex flex-col border-b border-border bg-background">
      <div className="flex flex-wrap items-center gap-x-5 gap-y-3 px-4 py-3 lg:px-6">
        <div className="flex min-w-0 items-center gap-3">
          <span className="text-sm font-semibold tracking-wide whitespace-nowrap">
            Cuadre de Guías
          </span>
          <Separator orientation="vertical" className="h-4" />
          <Badge
            variant="secondary"
            className="min-w-0 tracking-normal normal-case"
          >
            <RiFileExcel2Line />
            <span
              className="truncate font-mono text-xs font-normal"
              title={sorteo.fileName}
            >
              {sorteo.fileName}
            </span>
          </Badge>
        </div>

        <dl className="flex items-center gap-5 text-xs">
          <div className="flex items-baseline gap-1.5">
            <dt className="text-muted-foreground">Cuadradas</dt>
            <dd className="font-mono font-medium tabular-nums">
              {squaredGuides}/{totalGuides}
            </dd>
          </div>
          <div className="flex items-baseline gap-1.5">
            <dt className="text-muted-foreground">Cargadas</dt>
            <dd className="font-mono font-medium tabular-nums">
              {loadedGuides}/{totalGuides}
            </dd>
          </div>
          <div className="hidden items-baseline gap-1.5 sm:flex">
            <dt className="text-muted-foreground">Trackings</dt>
            <dd className="font-mono font-medium tabular-nums">
              {fmt(sorteo.totalRows)}
            </dd>
          </div>
        </dl>

        <div className="ml-auto flex items-center gap-2">
          <Button
            size="sm"
            variant="outline"
            disabled={loadedGuides === 0}
            onClick={onOpenSummary}
            data-ready={allSquared}
            className="relative data-[ready=true]:border-emerald-600/60 dark:data-[ready=true]:border-emerald-400/50"
          >
            <RiImageLine data-icon="inline-start" />
            Resumen (.png)
            {allSquared ? (
              <span
                aria-hidden
                className="absolute -top-1 -right-1 size-2 bg-emerald-600 ring-2 ring-background dark:bg-emerald-400"
              />
            ) : null}
            {allSquared ? (
              <span className="sr-only">
                Sorteo 100% cuadrado, listo para compartir
              </span>
            ) : null}
          </Button>
          <Button
            size="sm"
            disabled={loadedGuides === 0 || exportingAll}
            onClick={onDownloadAll}
          >
            {exportingAll ? (
              <RiLoader4Line
                data-icon="inline-start"
                className="animate-spin"
              />
            ) : (
              <RiDownload2Line data-icon="inline-start" />
            )}
            Descargar todas (.zip)
          </Button>
          <Button
            size="sm"
            variant="outline"
            onClick={() =>
              loadedGuides > 0 ? setConfirmOpen(true) : onReset()
            }
          >
            <RiArrowGoBackLine data-icon="inline-start" />
            Cambiar sorteo
          </Button>
          <ThemeToggle />
        </div>
      </div>

      <Progress
        value={percent}
        aria-label={`${squaredGuides} de ${totalGuides} guías cuadradas`}
        className="gap-0 [&_[data-slot=progress-indicator]]:bg-emerald-600 dark:[&_[data-slot=progress-indicator]]:bg-emerald-400"
      />

      <Dialog open={confirmOpen} onOpenChange={setConfirmOpen}>
        <DialogContent>
          <DialogHeader>
            <DialogTitle>¿Cambiar el Sorteo?</DialogTitle>
            <DialogDescription>
              Se descartarán{" "}
              {loadedGuides === 1
                ? "la guía cargada"
                : `las ${loadedGuides} guías cargadas`}{" "}
              y sus resultados. Descarga antes lo que necesites.
            </DialogDescription>
          </DialogHeader>
          <DialogFooter>
            <DialogClose render={<Button variant="outline" />}>
              Cancelar
            </DialogClose>
            <Button
              variant="destructive"
              onClick={() => {
                setConfirmOpen(false)
                onReset()
              }}
            >
              Descartar y cambiar
            </Button>
          </DialogFooter>
        </DialogContent>
      </Dialog>
    </header>
  )
}
