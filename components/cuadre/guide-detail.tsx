"use client"

import * as React from "react"
import {
  RiArrowLeftSLine,
  RiArrowRightSLine,
  RiClipboardLine,
  RiDeleteBinLine,
  RiDownload2Line,
  RiErrorWarningLine,
  RiFileList3Line,
  RiLoader4Line,
  RiMore2Line,
  RiRefreshLine,
  RiSearchLine,
} from "@remixicon/react"
import { toast } from "sonner"

import type {
  FieldKey,
  ReconciledRow,
  ReconciliationResult,
  SorteoAwbGroup,
  SorteoRow,
} from "@/lib/reconciler"
import { Alert, AlertDescription, AlertTitle } from "@/components/ui/alert"
import { Badge } from "@/components/ui/badge"
import { Button } from "@/components/ui/button"
import {
  DropdownMenu,
  DropdownMenuContent,
  DropdownMenuItem,
  DropdownMenuSeparator,
  DropdownMenuTrigger,
} from "@/components/ui/dropdown-menu"
import { Input } from "@/components/ui/input"
import { Progress } from "@/components/ui/progress"
import {
  Table,
  TableBody,
  TableCell,
  TableHead,
  TableHeader,
  TableRow,
} from "@/components/ui/table"
import { Tabs, TabsContent, TabsList, TabsTrigger } from "@/components/ui/tabs"
import { cn } from "@/lib/utils"

import { copyText, errorTrackings, incidentReport } from "./engine"
import { DESGLOSE_ACCEPT, FileDropzone, useFileDrop } from "./file-dropzone"
import {
  CheckValue,
  CopyButton,
  FieldLabel,
  fmt,
  GuideStatusBadge,
  plural,
  sortedDestinations,
  tone,
} from "./status"

const FIELDS: { key: FieldKey; label: string; short: string }[] = [
  { key: "destino", label: "Destino", short: "Destino" },
  { key: "caja", label: "Estatus caja", short: "Caja" },
  { key: "cn35", label: "CN35", short: "CN35" },
  { key: "awb", label: "AWB", short: "AWB" },
]

const PAGE_SIZE = 100

interface GuideDetailProps {
  group: SorteoAwbGroup
  result: ReconciliationResult | undefined
  busy: boolean
  downloading: boolean
  banner?: React.ReactNode
  onFiles: (files: File[]) => void
  onDownload: () => void
  onRemove: () => void
}

export function GuideDetail(props: GuideDetailProps) {
  return (
    <div className="flex flex-col gap-6 p-4 lg:p-6">
      {props.banner}
      {props.result ? (
        <LoadedGuide {...props} result={props.result} />
      ) : (
        <PendingGuide {...props} />
      )}
    </div>
  )
}

function PendingGuide({ group, busy, onFiles }: GuideDetailProps) {
  const destinations = sortedDestinations(group)
  return (
    <>
      <div className="flex flex-col gap-1">
        <FieldLabel>Guía (AWB)</FieldLabel>
        <div className="flex items-center gap-2">
          <h2 className="font-mono text-2xl font-semibold tracking-tight tabular-nums">
            {group.awb}
          </h2>
          <CopyButton value={group.awb} label="Copiar AWB" size="icon-sm" />
          <GuideStatusBadge result={undefined} className="ml-2" />
        </div>
      </div>

      <div className="grid grid-cols-3 border border-border">
        <Metric label="Trackings esperados" value={fmt(group.expectedCount)} />
        <Metric label="Únicos" value={fmt(group.uniqueTrackingCount)} className="border-l" />
        <Metric label="CN35" value={fmt(group.cn35Count)} className="border-l" />
      </div>

      {group.duplicateTrackingsInSorteo.length > 0 ? (
        <Alert className="text-amber-800 after:bg-amber-500 dark:text-amber-300 dark:after:bg-amber-400">
          <RiErrorWarningLine />
          <AlertTitle>
            {plural(group.duplicateTrackingsInSorteo.length, "tracking repetido", "trackings repetidos")}{" "}
            en el Sorteo
          </AlertTitle>
          <AlertDescription className="font-mono text-xs break-all">
            {group.duplicateTrackingsInSorteo.slice(0, 12).join(", ")}
            {group.duplicateTrackingsInSorteo.length > 12 ? " …" : ""}
          </AlertDescription>
        </Alert>
      ) : null}

      <FileDropzone
        variant="panel"
        accept={DESGLOSE_ACCEPT}
        busy={busy}
        onFiles={onFiles}
        title={
          busy ? (
            "Leyendo desglose…"
          ) : (
            <>
              Suelta el desglose de <span className="font-mono">{group.awb}</span>
            </>
          )
        }
        hint="o haz clic para elegir el .xls / .xlsx · se verifica que corresponda a esta guía"
      />

      <section className="flex flex-col gap-3">
        <FieldLabel>Destinos en Sorteo</FieldLabel>
        <ul className="flex flex-col gap-2.5">
          {destinations.map(([name, count]) => (
            <li key={name} className="grid grid-cols-[minmax(0,1fr)_auto] items-center gap-x-4 gap-y-1">
              <span className="truncate text-sm">{name || "Sin destino"}</span>
              <span className="font-mono text-xs text-muted-foreground tabular-nums">
                {fmt(count)}
                <span className="ml-2 inline-block w-10 text-right">
                  {((count / Math.max(1, group.expectedCount)) * 100).toFixed(1)}%
                </span>
              </span>
              <Progress
                value={(count / Math.max(1, group.expectedCount)) * 100}
                aria-label={`${name}: ${count}`}
                className="col-span-2"
              />
            </li>
          ))}
        </ul>
      </section>
    </>
  )
}

function Metric({
  label,
  value,
  className,
}: {
  label: string
  value: React.ReactNode
  className?: string
}) {
  return (
    <div className={cn("flex flex-col gap-1 border-border px-4 py-3", className)}>
      <FieldLabel>{label}</FieldLabel>
      <span className="font-mono text-lg font-medium tabular-nums">{value}</span>
    </div>
  )
}

function LoadedGuide({
  group,
  result,
  busy,
  downloading,
  onFiles,
  onDownload,
  onRemove,
}: GuideDetailProps & { result: ReconciliationResult }) {
  const { summary } = result
  const replace = useFileDrop({ onFiles, accept: DESGLOSE_ACCEPT, disabled: busy })
  const format = result.desglose.sourceFormat === "xlsx" ? "XLSX" : "XLS"
  const hasIssues = result.status === "con-diferencias"

  const defaultTab =
    result.issueRows.length > 0
      ? "incidencias"
      : summary.missingFromDesgloseCount > 0
        ? "faltantes"
        : "todos"

  return (
    <div {...replace.dropProps} className="relative flex flex-col gap-6">
      {replace.input}
      {replace.isDragging ? (
        <div className="pointer-events-none absolute -inset-2 z-10 flex items-start justify-center border border-dashed border-foreground bg-background/85 pt-24 text-sm font-medium">
          Suelta para reemplazar el desglose de&nbsp;
          <span className="font-mono">{group.awb}</span>
        </div>
      ) : null}

      <div className="flex flex-wrap items-start justify-between gap-4">
        <div className="flex min-w-0 flex-col gap-1.5">
          <FieldLabel>Guía (AWB)</FieldLabel>
          <div className="flex flex-wrap items-center gap-x-3 gap-y-1">
            <div className="flex items-center gap-1">
              <h2 className="font-mono text-2xl font-semibold tracking-tight tabular-nums">
                {result.awb}
              </h2>
              <CopyButton value={result.awb} label="Copiar AWB" size="icon-sm" />
            </div>
            <GuideStatusBadge result={result} long className="text-xs" />
          </div>
          <div className="flex min-w-0 items-center gap-2 text-xs text-muted-foreground">
            <Badge variant="outline" className="border border-border px-1.5 py-0.5 font-mono">
              {format}
            </Badge>
            <span className="truncate font-mono" title={result.desglose.fileName}>
              {result.desglose.fileName}
            </span>
          </div>
        </div>

        <div className="flex items-center gap-2">
          <Button onClick={onDownload} disabled={downloading || busy}>
            {downloading ? (
              <RiLoader4Line data-icon="inline-start" className="animate-spin" />
            ) : (
              <RiDownload2Line data-icon="inline-start" />
            )}
            Descargar .xlsx cuadrado
          </Button>
          <DropdownMenu>
            <DropdownMenuTrigger
              render={<Button variant="outline" size="icon" aria-label="Más acciones" />}
            >
              {busy ? <RiLoader4Line className="animate-spin" /> : <RiMore2Line />}
            </DropdownMenuTrigger>
            <DropdownMenuContent align="end" className="w-56">
              <DropdownMenuItem onClick={replace.openPicker}>
                <RiRefreshLine />
                Reemplazar archivo
              </DropdownMenuItem>
              <DropdownMenuSeparator />
              <DropdownMenuItem variant="destructive" onClick={onRemove}>
                <RiDeleteBinLine />
                Quitar desglose
              </DropdownMenuItem>
            </DropdownMenuContent>
          </DropdownMenu>
        </div>
      </div>

      <VerificationStrip result={result} />
      <CountCallouts result={result} />
      {hasIssues ? <DiscrepancyBar result={result} /> : null}

      <Tabs key={`${result.awb}:${result.desglose.fileName}`} defaultValue={defaultTab}>
        <TabsList variant="line" className="w-full justify-start gap-4 border-b border-border p-0">
          <TabsTrigger value="incidencias" className="flex-none px-0">
            Incidencias
            <Count value={result.issueRows.length} bad={result.issueRows.length > 0} />
          </TabsTrigger>
          {summary.missingFromDesgloseCount > 0 ? (
            <TabsTrigger value="faltantes" className="flex-none px-0">
              Faltantes en desglose
              <Count value={summary.missingFromDesgloseCount} bad />
            </TabsTrigger>
          ) : null}
          <TabsTrigger value="todos" className="flex-none px-0">
            Todos
            <Count value={result.rows.length} />
          </TabsTrigger>
        </TabsList>

        <TabsContent value="incidencias" className="pt-2">
          <IncidentsTable rows={result.issueRows} />
        </TabsContent>
        {summary.missingFromDesgloseCount > 0 ? (
          <TabsContent value="faltantes" className="pt-2">
            <MissingTable rows={result.missingFromDesglose.map((item) => item.sorteoRow)} />
          </TabsContent>
        ) : null}
        <TabsContent value="todos" className="pt-2">
          <AllRowsTable rows={result.rows} />
        </TabsContent>
      </Tabs>
    </div>
  )
}

function Count({ value, bad }: { value: number; bad?: boolean }) {
  return (
    <span
      className={cn(
        "font-mono tabular-nums",
        bad && value > 0 ? tone.bad : "text-muted-foreground"
      )}
    >
      {fmt(value)}
    </span>
  )
}

function VerificationStrip({ result }: { result: ReconciliationResult }) {
  return (
    <div className="grid grid-cols-2 border border-border md:grid-cols-4">
      {FIELDS.map((field, index) => {
        const stat = result.summary.fieldStats[field.key]
        const total = stat.ok + stat.mismatch + stat.na
        const clean = stat.mismatch === 0 && stat.na === 0
        return (
          <div
            key={field.key}
            className={cn(
              "flex flex-col gap-1 border-border px-4 py-3",
              index % 2 === 1 && "border-l",
              index >= 2 && "border-t md:border-t-0",
              index === 2 && "md:border-l"
            )}
          >
            <FieldLabel>{field.label}</FieldLabel>
            <span
              className={cn(
                "font-mono text-lg font-medium tabular-nums",
                clean ? tone.ok : tone.bad
              )}
            >
              {fmt(stat.ok)}
              <span className="text-sm text-muted-foreground">/{fmt(total)}</span>
            </span>
            <span className="font-mono text-[0.6875rem] text-muted-foreground tabular-nums">
              {clean ? (
                "Todo coincide"
              ) : (
                <>
                  {stat.mismatch > 0 ? (
                    <span className={tone.bad}>{fmt(stat.mismatch)} FALSO</span>
                  ) : null}
                  {stat.mismatch > 0 && stat.na > 0 ? " · " : null}
                  {stat.na > 0 ? <span className={tone.warn}>{fmt(stat.na)} #N/A</span> : null}
                </>
              )}
            </span>
          </div>
        )
      })}
    </div>
  )
}

function CountCallouts({ result }: { result: ReconciliationResult }) {
  const { summary } = result
  const items: React.ReactNode[] = []
  if (summary.totalInDesglose !== summary.expectedInSorteo) {
    items.push(
      <span key="count">
        Desglose trae <Num>{fmt(summary.totalInDesglose)}</Num> trackings; el Sorteo espera{" "}
        <Num>{fmt(summary.expectedInSorteo)}</Num>
      </span>
    )
  }
  if (summary.missingFromDesgloseCount > 0)
    items.push(
      <span key="missing">
        <Num>{fmt(summary.missingFromDesgloseCount)}</Num> del Sorteo no vienen en el desglose
      </span>
    )
  if (summary.notInSorteoRows > 0)
    items.push(
      <span key="notin">
        <Num>{fmt(summary.notInSorteoRows)}</Num> del desglose no existen en el Sorteo
      </span>
    )
  if (summary.duplicateInDesgloseCount > 0)
    items.push(
      <span key="dup">
        <Num>{fmt(summary.duplicateInDesgloseCount)}</Num> repetidos dentro del desglose
      </span>
    )
  if (result.hasMixedAwbsWarning)
    items.push(
      <span key="mixed">
        El archivo trae varias guías: <Num>{result.desglose.awbsFound.join(", ")}</Num>
      </span>
    )

  if (items.length === 0) return null
  return (
    <Alert className="text-amber-800 after:bg-amber-500 dark:text-amber-300 dark:after:bg-amber-400">
      <RiErrorWarningLine />
      <AlertTitle>Revisa los conteos</AlertTitle>
      <AlertDescription>
        <ul className="flex flex-col gap-0.5 text-foreground/80">
          {items.map((item, index) => (
            <li key={index}>{item}</li>
          ))}
        </ul>
      </AlertDescription>
    </Alert>
  )
}

function Num({ children }: { children: React.ReactNode }) {
  return <span className="font-mono font-medium text-foreground tabular-nums">{children}</span>
}

function DiscrepancyBar({ result }: { result: ReconciliationResult }) {
  const { summary } = result
  const parts = [
    summary.mismatchRows > 0 &&
      plural(summary.mismatchRows, "diferencia de dato", "diferencias de dato"),
    summary.notInSorteoRows > 0 &&
      `${fmt(summary.notInSorteoRows)} no ${summary.notInSorteoRows === 1 ? "existe" : "existen"} en Sorteo`,
    summary.missingFromDesgloseCount > 0 &&
      `${fmt(summary.missingFromDesgloseCount)} ${summary.missingFromDesgloseCount === 1 ? "falta" : "faltan"} en Desglose`,
    summary.duplicateInDesgloseCount > 0 &&
      plural(summary.duplicateInDesgloseCount, "duplicado en Desglose", "duplicados en Desglose"),
  ].filter(Boolean) as string[]

  const copy = async (text: string, message: string) => {
    if (!text.trim()) {
      toast.info("No hay nada que copiar")
      return
    }
    if (await copyText(text)) toast.success(message)
    else toast.error("No se pudo copiar al portapapeles")
  }

  return (
    <div className="flex flex-wrap items-center gap-x-4 gap-y-3 border border-rose-600/25 bg-rose-600/[0.04] px-4 py-3 dark:border-rose-400/25 dark:bg-rose-400/[0.06]">
      <div className="flex min-w-0 flex-1 flex-col gap-0.5">
        <span className={cn("text-sm font-semibold", tone.bad)}>Con diferencias</span>
        <span className="font-mono text-xs text-foreground/80 tabular-nums">
          {parts.join(" · ")}
        </span>
      </div>
      <div className="flex flex-wrap gap-2">
        <Button
          size="sm"
          variant="outline"
          onClick={() => copy(incidentReport(result), "Reporte copiado")}
        >
          <RiFileList3Line data-icon="inline-start" />
          Copiar reporte
        </Button>
        <Button
          size="sm"
          variant="outline"
          onClick={() => copy(errorTrackings(result), "Trackings con error copiados")}
        >
          <RiClipboardLine data-icon="inline-start" />
          Copiar trackings con error
        </Button>
      </div>
    </div>
  )
}

function usePage<T>(items: T[], resetKey: unknown) {
  const [page, setPage] = React.useState(0)
  const [lastKey, setLastKey] = React.useState(resetKey)
  if (lastKey !== resetKey) {
    setLastKey(resetKey)
    setPage(0)
  }
  const pageCount = Math.max(1, Math.ceil(items.length / PAGE_SIZE))
  const current = Math.min(page, pageCount - 1)
  const start = current * PAGE_SIZE
  return {
    slice: items.slice(start, start + PAGE_SIZE),
    start,
    page: current,
    pageCount,
    total: items.length,
    setPage,
  }
}

function Pager({
  page,
  pageCount,
  start,
  shown,
  total,
  setPage,
}: {
  page: number
  pageCount: number
  start: number
  shown: number
  total: number
  setPage: (page: number) => void
}) {
  if (total <= PAGE_SIZE) return null
  return (
    <div className="flex items-center justify-between gap-3 border-t border-border pt-3">
      <span className="font-mono text-xs text-muted-foreground tabular-nums">
        {fmt(start + 1)}–{fmt(start + shown)} de {fmt(total)}
      </span>
      <div className="flex items-center gap-1">
        <Button
          size="xs"
          variant="outline"
          disabled={page === 0}
          onClick={() => setPage(page - 1)}
        >
          <RiArrowLeftSLine data-icon="inline-start" />
          Anterior
        </Button>
        <span className="px-2 font-mono text-xs tabular-nums">
          {page + 1}/{pageCount}
        </span>
        <Button
          size="xs"
          variant="outline"
          disabled={page >= pageCount - 1}
          onClick={() => setPage(page + 1)}
        >
          Siguiente
          <RiArrowRightSLine data-icon="inline-end" />
        </Button>
      </div>
    </div>
  )
}

function EmptyTable({ children }: { children: React.ReactNode }) {
  return (
    <p className="border border-dashed border-border px-4 py-10 text-center text-sm text-muted-foreground">
      {children}
    </p>
  )
}

function ChecksCells({ row }: { row: ReconciledRow }) {
  return (
    <>
      {FIELDS.map((field) => {
        const check = row.checks[field.key]
        return (
          <TableCell key={field.key} className="px-2 text-center">
            <CheckValue match={check.match} whitespace={check.whitespaceWarning} />
          </TableCell>
        )
      })}
    </>
  )
}

function ChecksHead() {
  return (
    <>
      {FIELDS.map((field) => (
        <TableHead key={field.key} className="px-2 text-center">
          {field.short}
        </TableHead>
      ))}
    </>
  )
}

function rowReason(row: ReconciledRow): React.ReactNode {
  if (row.status === "not-in-sorteo" || !row.foundInSorteo) {
    return <span className={tone.warn}>No existe en Sorteo (#N/A)</span>
  }
  const diffs = row.mismatchFields.map((key) => {
    const check = row.checks[key]
    return (
      <span key={key} className="flex flex-wrap items-baseline gap-x-1.5">
        <span className="text-[0.625rem] font-semibold tracking-widest text-muted-foreground uppercase">
          {check.label}
        </span>
        <span className="font-mono text-xs">
          <span className="text-muted-foreground">Sistema </span>
          <span className={tone.bad}>{check.sistemaValue || "∅"}</span>
          <span className="text-muted-foreground"> · Sorteo </span>
          <span>{check.sorteoValue ?? "#N/A"}</span>
        </span>
        {check.whitespaceWarning ? (
          <span className={cn("text-[0.6875rem]", tone.warn)}>solo espacios</span>
        ) : null}
      </span>
    )
  })
  return (
    <span className="flex flex-col gap-1">
      {row.isDuplicateInDesglose ? (
        <span className={tone.warn}>Duplicado en desglose</span>
      ) : null}
      {diffs}
      {diffs.length === 0 && !row.isDuplicateInDesglose ? (
        <span className="text-muted-foreground">{row.reasonSummary}</span>
      ) : null}
    </span>
  )
}

function IncidentsTable({ rows }: { rows: ReconciledRow[] }) {
  const pager = usePage(rows, rows)
  if (rows.length === 0) {
    return <EmptyTable>Sin incidencias: todos los trackings del desglose coinciden con el Sorteo.</EmptyTable>
  }
  return (
    <div className="flex flex-col">
      <Table>
        <TableHeader>
          <TableRow className="hover:bg-transparent">
            <TableHead className="w-12 text-right">#</TableHead>
            <TableHead>Tracking</TableHead>
            <TableHead>Motivo / Diferencia</TableHead>
            <ChecksHead />
          </TableRow>
        </TableHeader>
        <TableBody>
          {pager.slice.map((row, index) => (
            <TableRow key={`${row.row.rowNumber}-${index}`} className="align-top">
              <TableCell className="text-right font-mono text-xs text-muted-foreground tabular-nums">
                {row.row.rowNumber}
              </TableCell>
              <TableCell className="font-mono text-xs font-medium tabular-nums">
                <span className="flex items-center gap-0.5">
                  {row.row.tracking || "—"}
                  {row.row.tracking ? (
                    <CopyButton value={row.row.tracking} label="Copiar tracking" />
                  ) : null}
                </span>
              </TableCell>
              <TableCell className="min-w-64 text-xs whitespace-normal">{rowReason(row)}</TableCell>
              <ChecksCells row={row} />
            </TableRow>
          ))}
        </TableBody>
      </Table>
      <Pager {...pager} shown={pager.slice.length} />
    </div>
  )
}

function MissingTable({ rows }: { rows: SorteoRow[] }) {
  const pager = usePage(rows, rows)
  return (
    <div className="flex flex-col">
      <p className="pb-2 text-xs text-muted-foreground">
        Trackings que el Sorteo asigna a esta guía y no aparecen en el desglose descargado.
      </p>
      <Table>
        <TableHeader>
          <TableRow className="hover:bg-transparent">
            <TableHead className="w-12 text-right">Fila</TableHead>
            <TableHead>Tracking</TableHead>
            <TableHead>CN35</TableHead>
            <TableHead>Destino</TableHead>
            <TableHead>Caja</TableHead>
          </TableRow>
        </TableHeader>
        <TableBody>
          {pager.slice.map((row) => (
            <TableRow key={`${row.rowNumber}-${row.tracking}`}>
              <TableCell className="text-right font-mono text-xs text-muted-foreground tabular-nums">
                {row.rowNumber}
              </TableCell>
              <TableCell className="font-mono text-xs font-medium tabular-nums">
                {row.tracking}
              </TableCell>
              <TableCell className="font-mono text-xs tabular-nums">{row.cn35}</TableCell>
              <TableCell className="text-xs">{row.destino}</TableCell>
              <TableCell className="text-xs">{row.caja}</TableCell>
            </TableRow>
          ))}
        </TableBody>
      </Table>
      <Pager {...pager} shown={pager.slice.length} />
    </div>
  )
}

function AllRowsTable({ rows }: { rows: ReconciledRow[] }) {
  const [query, setQuery] = React.useState("")
  const deferred = React.useDeferredValue(query)

  const filtered = React.useMemo(() => {
    const q = deferred.trim().toLowerCase()
    if (!q) return rows
    return rows.filter(
      ({ row }) =>
        row.tracking.toLowerCase().includes(q) ||
        row.cn35.toLowerCase().includes(q) ||
        row.destino.toLowerCase().includes(q)
    )
  }, [rows, deferred])

  const pager = usePage(filtered, filtered)

  return (
    <div className="flex flex-col gap-2">
      <div className="relative max-w-sm">
        <RiSearchLine className="pointer-events-none absolute top-1/2 left-0 size-3.5 -translate-y-1/2 text-muted-foreground" />
        <Input
          value={query}
          onChange={(event) => setQuery(event.target.value)}
          placeholder="Buscar tracking, CN35 o destino"
          className="h-8 pl-5 font-mono text-xs"
        />
      </div>
      {filtered.length === 0 ? (
        <EmptyTable>Ningún tracking coincide con la búsqueda.</EmptyTable>
      ) : (
        <>
          <Table>
            <TableHeader>
              <TableRow className="hover:bg-transparent">
                <TableHead className="w-12 text-right">#</TableHead>
                <TableHead>Tracking</TableHead>
                <TableHead>CN35</TableHead>
                <TableHead>Destino</TableHead>
                <TableHead>Estatus caja</TableHead>
                <ChecksHead />
              </TableRow>
            </TableHeader>
            <TableBody>
              {pager.slice.map((item, index) => (
                <TableRow
                  key={`${item.row.rowNumber}-${index}`}
                  className={cn(item.status !== "ok" && "bg-rose-600/[0.03] dark:bg-rose-400/[0.05]")}
                >
                  <TableCell className="text-right font-mono text-xs text-muted-foreground tabular-nums">
                    {item.row.rowNumber}
                  </TableCell>
                  <TableCell className="font-mono text-xs font-medium tabular-nums">
                    {item.row.tracking}
                  </TableCell>
                  <TableCell className="font-mono text-xs tabular-nums">{item.row.cn35}</TableCell>
                  <TableCell className="text-xs">{item.row.destino}</TableCell>
                  <TableCell className="text-xs">{item.row.estatusCaja}</TableCell>
                  <ChecksCells row={item} />
                </TableRow>
              ))}
            </TableBody>
          </Table>
          <Pager {...pager} shown={pager.slice.length} />
        </>
      )}
    </div>
  )
}
