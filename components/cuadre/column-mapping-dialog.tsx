"use client"

import * as React from "react"
import { RiErrorWarningLine, RiTableLine } from "@remixicon/react"

import type {
  ColumnMappingContext,
  MappableColumnField,
} from "@/lib/reconciler"
import { Badge } from "@/components/ui/badge"
import { Button } from "@/components/ui/button"
import { Checkbox } from "@/components/ui/checkbox"
import {
  Dialog,
  DialogContent,
  DialogDescription,
  DialogFooter,
  DialogHeader,
  DialogTitle,
} from "@/components/ui/dialog"
import { Label } from "@/components/ui/label"
import { ScrollArea } from "@/components/ui/scroll-area"
import {
  Select,
  SelectContent,
  SelectItem,
  SelectTrigger,
  SelectValue,
} from "@/components/ui/select"
import {
  Table,
  TableBody,
  TableCell,
  TableHead,
  TableHeader,
  TableRow,
} from "@/components/ui/table"
import { cn } from "@/lib/utils"

interface FieldMeta {
  field: MappableColumnField
  label: string
  required: boolean
}

const SORTEO_FIELDS: FieldMeta[] = [
  { field: "awb", label: "AWB (Guía)", required: true },
  { field: "cn35", label: "CN35", required: true },
  { field: "tracking", label: "Tracking", required: true },
  { field: "destino", label: "Destino", required: true },
  { field: "caja", label: "Caja / Estatus", required: true },
]

const DESGLOSE_FIELDS: FieldMeta[] = [
  { field: "awb", label: "AWB (Guía)", required: true },
  { field: "cn35", label: "CN35", required: true },
  { field: "tracking", label: "Tracking", required: true },
  { field: "destino", label: "Destino", required: false },
  { field: "caja", label: "Estatus caja", required: false },
  { field: "index", label: "# (opcional)", required: false },
]

const NONE_VALUE = "__none__"

function colLetter(index: number): string {
  let n = index
  let out = ""
  while (n >= 0) {
    out = String.fromCharCode(65 + (n % 26)) + out
    n = Math.floor(n / 26) - 1
  }
  return out
}

function columnLabel(headers: string[], index: number): string {
  const name = headers[index]?.trim()
  return name ? `${colLetter(index)} · ${name}` : `Columna ${colLetter(index)}`
}

export function ColumnMappingDialog({
  context,
  onConfirm,
  onCancel,
}: {
  context: ColumnMappingContext
  onConfirm: (
    overrides: Partial<Record<MappableColumnField, number>>,
    remember: boolean
  ) => void
  onCancel: () => void
}) {
  const [selection, setSelection] = React.useState<
    Partial<Record<MappableColumnField, number>>
  >(() => ({ ...context.detectedColumns }))
  const [remember, setRemember] = React.useState(true)

  const fields = context.kind === "sorteo" ? SORTEO_FIELDS : DESGLOSE_FIELDS
  const missingSet = new Set(context.missingFields)
  const canSubmit = fields
    .filter((f) => f.required)
    .every((f) => selection[f.field] !== undefined)

  return (
    <Dialog open onOpenChange={(open) => !open && onCancel()}>
      <DialogContent className="sm:max-w-2xl">
        <DialogHeader>
          <div className="flex items-center gap-2">
            <Badge variant="outline" className="font-mono text-[0.6875rem]">
              {context.kind === "sorteo" ? "Sorteo" : "Desglose"}
            </Badge>
            <span className="truncate font-mono text-xs text-muted-foreground">
              {context.fileName}
            </span>
          </div>
          <DialogTitle>Asignar columnas del archivo</DialogTitle>
          <DialogDescription>
            Algunas columnas tienen un encabezado distinto al esperado. Elige qué
            columna corresponde a cada campo para continuar sin editar el Excel.
          </DialogDescription>
        </DialogHeader>

        <div className="flex flex-col gap-5 py-1">
          <div className="grid gap-4 sm:grid-cols-2">
            {fields.map(({ field, label, required }) => {
              const current = selection[field]
              const isMissing = missingSet.has(field) && current === undefined
              const selectValue = current !== undefined ? String(current) : NONE_VALUE

              return (
                <div key={field} className="flex flex-col gap-1.5">
                  <div className="flex items-center justify-between gap-2">
                    <Label
                      className={cn(
                        isMissing && "text-amber-700 dark:text-amber-400"
                      )}
                    >
                      {label}
                      {required ? " *" : ""}
                    </Label>
                    {isMissing ? (
                      <span className="inline-flex items-center gap-1 text-[0.6875rem] text-amber-700 dark:text-amber-400">
                        <RiErrorWarningLine className="size-3" />
                        Falta asignar
                      </span>
                    ) : null}
                  </div>
                  <Select
                    value={selectValue}
                    onValueChange={(val) => {
                      setSelection((prev) => {
                        const next = { ...prev }
                        if (!val || val === NONE_VALUE) {
                          delete next[field]
                        } else {
                          next[field] = Number(val)
                        }
                        return next
                      })
                    }}
                  >
                    <SelectTrigger
                      size="sm"
                      className={cn(
                        "w-full",
                        isMissing && "border-b-amber-500"
                      )}
                    >
                      <SelectValue placeholder="Seleccionar columna">
                        {current !== undefined
                          ? columnLabel(context.headers, current)
                          : "Sin asignar"}
                      </SelectValue>
                    </SelectTrigger>
                    <SelectContent>
                      {!required ? (
                        <SelectItem value={NONE_VALUE}>Sin asignar</SelectItem>
                      ) : null}
                      {context.headers.map((_, idx) => (
                        <SelectItem key={idx} value={String(idx)}>
                          {columnLabel(context.headers, idx)}
                        </SelectItem>
                      ))}
                    </SelectContent>
                  </Select>
                </div>
              )
            })}
          </div>

          <div className="flex flex-col gap-2">
            <div className="flex items-center gap-1.5 text-xs font-medium text-muted-foreground">
              <RiTableLine className="size-3.5" />
              Vista previa (primeras {context.previewRows.length} filas)
            </div>
            <ScrollArea className="max-h-40 border border-border">
              <Table>
                <TableHeader>
                  <TableRow>
                    {context.headers.map((header, idx) => (
                      <TableHead
                        key={idx}
                        className="font-mono text-[0.6875rem] whitespace-nowrap"
                      >
                        {columnLabel(context.headers, idx)}
                        {!header && ""}
                      </TableHead>
                    ))}
                  </TableRow>
                </TableHeader>
                <TableBody>
                  {context.previewRows.map((row, rIdx) => (
                    <TableRow key={rIdx}>
                      {context.headers.map((_, cIdx) => (
                        <TableCell
                          key={cIdx}
                          className="max-w-44 truncate font-mono text-xs"
                          title={row[cIdx] ?? ""}
                        >
                          {row[cIdx] || "—"}
                        </TableCell>
                      ))}
                    </TableRow>
                  ))}
                </TableBody>
              </Table>
            </ScrollArea>
          </div>

          <label className="flex cursor-pointer items-center gap-2.5 text-sm">
            <Checkbox
              checked={remember}
              onCheckedChange={(checked) => setRemember(Boolean(checked))}
            />
            <span className="text-xs text-muted-foreground">
              Recordar estos nombres de columna en este navegador para futuros archivos
            </span>
          </label>
        </div>

        <DialogFooter>
          <Button variant="outline" onClick={onCancel}>
            Cancelar
          </Button>
          <Button
            disabled={!canSubmit}
            onClick={() => onConfirm(selection, remember)}
          >
            Aplicar y cargar
          </Button>
        </DialogFooter>
      </DialogContent>
    </Dialog>
  )
}
