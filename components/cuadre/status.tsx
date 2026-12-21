"use client"

import * as React from "react"
import { RiCheckLine, RiFileCopyLine } from "@remixicon/react"
import { toast } from "sonner"

import type {
  ReconciliationResult,
  SorteoAwbGroup,
} from "@/lib/reconciler"
import { Badge } from "@/components/ui/badge"
import { Button } from "@/components/ui/button"
import {
  Tooltip,
  TooltipContent,
  TooltipTrigger,
} from "@/components/ui/tooltip"
import { cn } from "@/lib/utils"

import { copyText } from "./engine"

export type GuideState = "pendiente" | "cuadrada" | "con-diferencias"
export type StatusFilter = "todas" | GuideState

export function guideState(result: ReconciliationResult | undefined): GuideState {
  if (!result) return "pendiente"
  return result.status
}

export function incidentCount(result: ReconciliationResult) {
  return result.issueRows.length + result.summary.missingFromDesgloseCount
}

const numberFormat = new Intl.NumberFormat("es-MX")
export const fmt = (value: number) => numberFormat.format(value)

export function plural(count: number, one: string, many: string) {
  return `${fmt(count)} ${count === 1 ? one : many}`
}

export function sortedDestinations(group: SorteoAwbGroup) {
  return Object.entries(group.destinations).sort((a, b) => b[1] - a[1])
}

export function destinationsSummary(group: SorteoAwbGroup, max = 3) {
  const entries = sortedDestinations(group)
  const head = entries
    .slice(0, max)
    .map(([name, count]) => `${name || "Sin destino"} ${fmt(count)}`)
  const rest = entries.length - max
  return rest > 0 ? `${head.join(" · ")} · +${rest}` : head.join(" · ")
}

export const tone = {
  ok: "text-emerald-700 dark:text-emerald-400",
  warn: "text-amber-700 dark:text-amber-400",
  bad: "text-rose-700 dark:text-rose-400",
  muted: "text-muted-foreground",
} as const

const dotTone = {
  ok: "bg-emerald-600 dark:bg-emerald-400",
  warn: "bg-amber-500 dark:bg-amber-400",
  bad: "bg-rose-600 dark:bg-rose-400",
  muted: "bg-muted-foreground/50",
} as const

export function StatusDot({
  kind,
  className,
}: {
  kind: keyof typeof dotTone
  className?: string
}) {
  return (
    <span
      aria-hidden
      className={cn("inline-block size-1.5 shrink-0", dotTone[kind], className)}
    />
  )
}

export function GuideStatusBadge({
  result,
  long = false,
  className,
}: {
  result: ReconciliationResult | undefined
  long?: boolean
  className?: string
}) {
  const state = guideState(result)
  if (state === "pendiente" || !result) {
    return (
      <Badge variant="secondary" className={className}>
        <StatusDot kind="muted" />
        Pendiente
      </Badge>
    )
  }
  if (state === "cuadrada") {
    return (
      <Badge className={cn(tone.ok, className)}>
        <StatusDot kind="ok" />
        {long ? "Cuadrada 100%" : "Cuadrada"}
      </Badge>
    )
  }
  const count = incidentCount(result)
  return (
    <Badge className={cn(tone.bad, "tabular-nums", className)}>
      <StatusDot kind="bad" />
      {long ? "Con diferencias" : plural(count, "incidencia", "incidencias")}
    </Badge>
  )
}

export function CheckValue({
  match,
  whitespace,
  className,
}: {
  match: boolean | null
  whitespace?: boolean
  className?: string
}) {
  const label = match === null ? "#N/A" : match ? "VERDADERO" : "FALSO"
  return (
    <span
      title={whitespace ? "Diferencia solo por espacios" : undefined}
      className={cn(
        "font-mono text-[0.6875rem] font-medium tabular-nums",
        match === null ? tone.warn : match ? tone.ok : tone.bad,
        match === true && "opacity-70",
        className
      )}
    >
      {label}
      {whitespace && match === false ? "*" : ""}
    </span>
  )
}

export function CopyButton({
  value,
  label,
  toastMessage,
  size = "icon-xs",
  className,
}: {
  value: string
  label: string
  toastMessage?: string
  size?: "icon-xs" | "icon-sm"
  className?: string
}) {
  const [copied, setCopied] = React.useState(false)

  React.useEffect(() => {
    if (!copied) return
    const id = setTimeout(() => setCopied(false), 1400)
    return () => clearTimeout(id)
  }, [copied])

  return (
    <Tooltip>
      <TooltipTrigger
        render={
          <Button
            variant="ghost"
            size={size}
            aria-label={label}
            className={cn("text-muted-foreground hover:text-foreground", className)}
            onClick={async (event) => {
              event.stopPropagation()
              const ok = await copyText(value)
              if (ok) {
                setCopied(true)
                toast.success(toastMessage ?? `Copiado: ${value}`)
              } else {
                toast.error("No se pudo copiar al portapapeles")
              }
            }}
          />
        }
      >
        {copied ? <RiCheckLine className={tone.ok} /> : <RiFileCopyLine />}
      </TooltipTrigger>
      <TooltipContent>{copied ? "Copiado" : label}</TooltipContent>
    </Tooltip>
  )
}

export function FieldLabel({
  children,
  className,
}: {
  children: React.ReactNode
  className?: string
}) {
  return (
    <span
      className={cn(
        "text-[0.625rem] font-semibold tracking-widest text-muted-foreground uppercase",
        className
      )}
    >
      {children}
    </span>
  )
}
