"use client"

import * as React from "react"
import {
  RiCloseLine,
  RiDeleteBinLine,
  RiDownload2Line,
  RiErrorWarningLine,
  RiLoader4Line,
  RiMore2Line,
  RiRefreshLine,
  RiSearchLine,
  RiUpload2Line,
} from "@remixicon/react"

import type {
  DesgloseDataset,
  FileMatchCheck,
  ReconciliationResult,
  SorteoAwbGroup,
} from "@/lib/reconciler"
import { Alert, AlertDescription, AlertTitle } from "@/components/ui/alert"
import { Button } from "@/components/ui/button"
import {
  DropdownMenu,
  DropdownMenuContent,
  DropdownMenuItem,
  DropdownMenuSeparator,
  DropdownMenuTrigger,
} from "@/components/ui/dropdown-menu"
import { Input } from "@/components/ui/input"
import { ScrollArea } from "@/components/ui/scroll-area"
import {
  Tooltip,
  TooltipContent,
  TooltipTrigger,
} from "@/components/ui/tooltip"
import { cn } from "@/lib/utils"

import { DESGLOSE_ACCEPT, useFileDrop } from "./file-dropzone"
import {
  CopyButton,
  destinationsSummary,
  fmt,
  GuideStatusBadge,
  guideState,
  type StatusFilter,
} from "./status"

export interface PendingFile {
  fileName: string
  desglose: DesgloseDataset
  check: FileMatchCheck
}

export interface GuideActions {
  onSelect: (awb: string) => void
  onGuideFiles: (awb: string, files: File[]) => void
  onDownload: (awb: string) => void
  onRemove: (awb: string) => void
  onAssign: (fromAwb: string, toAwb: string) => void
  onForceLoad: (awb: string) => void
  onDiscard: (awb: string) => void
}

const FILTERS: { value: StatusFilter; label: string }[] = [
  { value: "todas", label: "Todas" },
  { value: "pendiente", label: "Pendientes" },
  { value: "cuadrada", label: "Cuadradas" },
  { value: "con-diferencias", label: "Con diferencias" },
]

export function GuideList({
  groups,
  results,
  pending,
  busyAwbs,
  selectedAwb,
  actions,
}: {
  groups: SorteoAwbGroup[]
  results: Record<string, ReconciliationResult>
  pending: Record<string, PendingFile>
  busyAwbs: ReadonlySet<string>
  selectedAwb: string | null
  actions: GuideActions
}) {
  const [query, setQuery] = React.useState("")
  const [filter, setFilter] = React.useState<StatusFilter>("todas")

  const counts = React.useMemo(() => {
    const base: Record<StatusFilter, number> = {
      todas: groups.length,
      pendiente: 0,
      cuadrada: 0,
      "con-diferencias": 0,
    }
    for (const group of groups) base[guideState(results[group.awb])] += 1
    return base
  }, [groups, results])

  const visible = React.useMemo(() => {
    const q = query.trim().toLowerCase().replace(/[\s-]/g, "")
    return groups.filter((group) => {
      if (filter !== "todas" && guideState(results[group.awb]) !== filter) return false
      if (!q) return true
      if (group.awb.toLowerCase().replace(/[\s-]/g, "").includes(q)) return true
      return Object.keys(group.destinations).some((d) => d.toLowerCase().includes(q))
    })
  }, [groups, results, filter, query])

  return (
    <div className="flex h-full min-h-0 flex-col">
      <div className="flex flex-col gap-2 border-b border-border px-4 pt-3 pb-2">
        <div className="flex items-center justify-between">
          <span className="text-xs font-semibold tracking-widest text-muted-foreground uppercase">
            Guías (AWB)
          </span>
          <span className="font-mono text-xs text-muted-foreground tabular-nums">
            {visible.length}/{groups.length}
          </span>
        </div>
        {groups.length > 5 ? (
          <div className="relative">
            <RiSearchLine className="pointer-events-none absolute top-1/2 left-0 size-3.5 -translate-y-1/2 text-muted-foreground" />
            <Input
              value={query}
              onChange={(event) => setQuery(event.target.value)}
              placeholder="Buscar AWB o destino"
              className="h-8 pl-5 font-mono text-xs"
            />
          </div>
        ) : null}
        <div className="-mx-1 flex flex-wrap gap-1">
          {FILTERS.map((item) => (
            <Button
              key={item.value}
              size="xs"
              variant={filter === item.value ? "secondary" : "ghost"}
              aria-pressed={filter === item.value}
              onClick={() => setFilter(item.value)}
              className={cn(
                "px-2 tracking-wider",
                filter !== item.value && "text-muted-foreground"
              )}
            >
              {item.label}
              <span className="font-mono tabular-nums opacity-60">{counts[item.value]}</span>
            </Button>
          ))}
        </div>
      </div>

      <ScrollArea className="min-h-0 flex-1">
        {visible.length === 0 ? (
          <p className="px-4 py-10 text-center text-sm text-muted-foreground">
            Ninguna guía coincide con el filtro.
          </p>
        ) : (
          <ul className="divide-y divide-border">
            {visible.map((group) => (
              <GuideRow
                key={group.awb}
                group={group}
                result={results[group.awb]}
                pending={pending[group.awb]}
                busy={busyAwbs.has(group.awb)}
                selected={group.awb === selectedAwb}
                actions={actions}
              />
            ))}
          </ul>
        )}
      </ScrollArea>
    </div>
  )
}

function GuideRow({
  group,
  result,
  pending,
  busy,
  selected,
  actions,
}: {
  group: SorteoAwbGroup
  result: ReconciliationResult | undefined
  pending: PendingFile | undefined
  busy: boolean
  selected: boolean
  actions: GuideActions
}) {
  const { isDragging, dropProps, openPicker, input } = useFileDrop({
    onFiles: (files) => actions.onGuideFiles(group.awb, files),
    multiple: true,
    accept: DESGLOSE_ACCEPT,
    disabled: busy,
  })

  const loaded = result?.summary.totalInDesglose

  return (
    <li
      {...dropProps}
      data-selected={selected || undefined}
      data-dragging={isDragging || undefined}
      className={cn(
        "group/row relative transition-colors",
        "hover:bg-muted/40 data-selected:bg-muted/70",
        "data-dragging:bg-muted data-dragging:outline data-dragging:outline-1 data-dragging:-outline-offset-1 data-dragging:outline-dashed data-dragging:outline-foreground"
      )}
    >
      {input}
      {selected ? (
        <span aria-hidden className="absolute inset-y-0 left-0 w-0.5 bg-foreground" />
      ) : null}
      <div
        role="button"
        tabIndex={0}
        aria-current={selected || undefined}
        onClick={() => actions.onSelect(group.awb)}
        onKeyDown={(event) => {
          if (event.target !== event.currentTarget) return
          if (event.key === "Enter" || event.key === " ") {
            event.preventDefault()
            actions.onSelect(group.awb)
          }
        }}
        className="flex cursor-pointer flex-col gap-1.5 px-4 py-3 outline-none focus-visible:bg-muted/60"
      >
        <div className="flex items-center gap-1">
          <span className="font-mono text-sm font-medium tabular-nums">{group.awb}</span>
          <CopyButton
            value={group.awb}
            label="Copiar AWB"
            className="opacity-60 group-hover/row:opacity-100"
          />
          <div className="ml-auto flex items-center gap-2">
            {isDragging ? (
              <span className="text-[0.625rem] font-semibold tracking-widest uppercase">
                Soltar aquí
              </span>
            ) : (
              <GuideStatusBadge result={result} />
            )}
          </div>
        </div>

        <div className="flex items-center gap-3">
          <div className="flex min-w-0 flex-1 flex-col gap-0.5">
            <span className="font-mono text-xs tabular-nums">
              {loaded !== undefined ? (
                <>
                  <span
                    className={cn(
                      loaded !== group.expectedCount &&
                        "text-amber-700 dark:text-amber-400"
                    )}
                  >
                    {fmt(loaded)}
                  </span>
                  <span className="text-muted-foreground"> / {fmt(group.expectedCount)}</span>
                </>
              ) : (
                <span className="text-muted-foreground">
                  {fmt(group.expectedCount)} esperados
                </span>
              )}
            </span>
            <span className="truncate text-xs text-muted-foreground">
              {destinationsSummary(group)}
            </span>
          </div>

          <div
            className="flex shrink-0 items-center"
            onClick={(event) => event.stopPropagation()}
            onKeyDown={(event) => event.stopPropagation()}
          >
            {busy ? (
              <RiLoader4Line className="size-4 animate-spin text-muted-foreground" />
            ) : result ? (
              <>
                <Tooltip>
                  <TooltipTrigger
                    render={
                      <Button
                        variant="ghost"
                        size="icon-xs"
                        aria-label="Descargar .xlsx cuadrado"
                        onClick={() => actions.onDownload(group.awb)}
                      />
                    }
                  >
                    <RiDownload2Line />
                  </TooltipTrigger>
                  <TooltipContent>Descargar .xlsx</TooltipContent>
                </Tooltip>
                <DropdownMenu>
                  <DropdownMenuTrigger
                    render={
                      <Button variant="ghost" size="icon-xs" aria-label="Más acciones" />
                    }
                  >
                    <RiMore2Line />
                  </DropdownMenuTrigger>
                  <DropdownMenuContent align="end" className="w-52">
                    <DropdownMenuItem onClick={openPicker}>
                      <RiRefreshLine />
                      Reemplazar archivo
                    </DropdownMenuItem>
                    <DropdownMenuSeparator />
                    <DropdownMenuItem
                      variant="destructive"
                      onClick={() => actions.onRemove(group.awb)}
                    >
                      <RiDeleteBinLine />
                      Quitar desglose
                    </DropdownMenuItem>
                  </DropdownMenuContent>
                </DropdownMenu>
              </>
            ) : (
              <Tooltip>
                <TooltipTrigger
                  render={
                    <Button
                      variant="outline"
                      size="icon-xs"
                      aria-label="Subir desglose"
                      onClick={openPicker}
                    />
                  }
                >
                  <RiUpload2Line />
                </TooltipTrigger>
                <TooltipContent>Subir desglose de esta guía</TooltipContent>
              </Tooltip>
            )}
          </div>
        </div>
      </div>

      {pending ? (
        <div className="px-4 pb-3">
          <PendingFileBanner awb={group.awb} pending={pending} actions={actions} compact />
        </div>
      ) : null}
    </li>
  )
}

export function PendingFileBanner({
  awb,
  pending,
  actions,
  compact = false,
}: {
  awb: string
  pending: PendingFile
  actions: Pick<GuideActions, "onAssign" | "onForceLoad" | "onDiscard">
  compact?: boolean
}) {
  const { check, fileName } = pending
  const detected = check.detectedAwbs

  let title: React.ReactNode
  let body: React.ReactNode
  let destructive = false

  switch (check.status) {
    case "wrong-awb":
      title = "El archivo es de otra guía"
      body = (
        <>
          Este archivo corresponde a la guía{" "}
          <Mono>{check.suggestedAwb ?? detected[0] ?? "—"}</Mono>, no a <Mono>{awb}</Mono>.
        </>
      )
      break
    case "mixed-awbs":
      title = "El archivo mezcla varias guías"
      body = (
        <>
          Se encontraron {detected.length} AWB:{" "}
          {detected.map((item, index) => (
            <React.Fragment key={item}>
              {index > 0 ? ", " : null}
              <Mono>{item}</Mono>
            </React.Fragment>
          ))}
          . Puedes cargarlo de todos modos para revisar las diferencias.
        </>
      )
      break
    case "unknown-awb":
      destructive = true
      title = "El archivo no pertenece a este Sorteo"
      body = (
        <>
          {detected.length > 0 ? (
            <>
              Trae la guía <Mono>{detected.join(", ")}</Mono>, que no está en el Sorteo
              cargado.
            </>
          ) : (
            "No se detectó ninguna guía que exista en el Sorteo cargado."
          )}
        </>
      )
      break
    case "empty-file":
      destructive = true
      title = "El archivo no trae trackings"
      body = "No se encontraron filas de datos. Revisa que sea el desglose correcto."
      break
    default:
      title = "Archivo no asignado"
      body = check.message
  }

  return (
    <Alert
      variant={destructive ? "destructive" : "default"}
      className={cn(
        !destructive &&
          "text-amber-800 after:bg-amber-500 dark:text-amber-300 dark:after:bg-amber-400",
        compact && "px-3 py-2.5"
      )}
    >
      <RiErrorWarningLine />
      <AlertTitle className={cn(compact && "text-xs")}>{title}</AlertTitle>
      <AlertDescription className={cn("flex flex-col gap-2", compact && "text-xs")}>
        <span className="font-mono text-[0.6875rem] break-all text-muted-foreground">
          {fileName}
        </span>
        <span className="text-foreground/80">{body}</span>
        <span className="flex flex-wrap gap-1.5">
          {check.status === "wrong-awb" && check.suggestedAwb ? (
            <Button
              size="xs"
              onClick={(event) => {
                event.stopPropagation()
                actions.onAssign(awb, check.suggestedAwb!)
              }}
            >
              Asignar a <span className="font-mono tracking-normal">{check.suggestedAwb}</span>
            </Button>
          ) : null}
          {check.status === "mixed-awbs" ? (
            <Button
              size="xs"
              variant="outline"
              onClick={(event) => {
                event.stopPropagation()
                actions.onForceLoad(awb)
              }}
            >
              Cargar de todos modos
            </Button>
          ) : null}
          <Button
            size="xs"
            variant="ghost"
            onClick={(event) => {
              event.stopPropagation()
              actions.onDiscard(awb)
            }}
          >
            <RiCloseLine data-icon="inline-start" />
            Descartar
          </Button>
        </span>
      </AlertDescription>
    </Alert>
  )
}

function Mono({ children }: { children: React.ReactNode }) {
  return <span className="font-mono font-medium text-foreground tabular-nums">{children}</span>
}
