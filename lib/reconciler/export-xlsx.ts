import ExcelJS from "exceljs"
import JSZip from "jszip"

import { stripExcelExtension } from "./cell-utils"
import type { FieldKey, ReconciledRow, ReconciliationResult, SorteoDataset } from "./types"

const XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

const HEADER_FILL = "FF1E5B36"
const ERROR_FILL = "FFFEE2E2"
const ERROR_FONT = "FF991B1B"
const BORDER_COLOR = "FFCCCCCC"

const thinBorder = (argb: string): Partial<ExcelJS.Borders> => ({
  top: { style: "thin", color: { argb } },
  left: { style: "thin", color: { argb } },
  bottom: { style: "thin", color: { argb } },
  right: { style: "thin", color: { argb } },
})

const FIELD_COLUMNS: Record<FieldKey, { value: string; compare: string; source: string; text: boolean }> = {
  destino: { value: "G", compare: "H", source: "E", text: false },
  caja: { value: "I", compare: "J", source: "F", text: false },
  cn35: { value: "K", compare: "L", source: "B", text: true },
  awb: { value: "M", compare: "N", source: "C", text: true },
}
const FIELDS: FieldKey[] = ["destino", "caja", "cn35", "awb"]

const COLUMN_WIDTHS = [7, 24, 15, 20, 16, 15, 16, 8, 15, 8, 24, 8, 15, 8]

export function squaredFileName(desgloseFileName: string): string {
  return `${stripExcelExtension(desgloseFileName)}_cuadrado.xlsx`
}

export function sanitizeSheetName(result: ReconciliationResult): string {
  const clean = (s: string) => s.replace(/[\\/?*[\]:]/g, "_").replace(/^'+|'+$/g, "").trim()
  const stem = clean(stripExcelExtension(result.desglose.fileName))
  if (stem && stem.length <= 31) return stem
  const fallback = clean(`Desglose_${result.awb}`)
  return (fallback || stem || "Desglose").slice(0, 31)
}

function styleError(cell: ExcelJS.Cell) {
  cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: ERROR_FILL } }
  cell.font = { color: { argb: ERROR_FONT }, bold: cell.font?.bold }
}

function normalizeAwbFormula(ref: string): string {
  return `SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(${ref},"-","")," ",""),CHAR(160),"")`
}

function buildCompareFormula(
  field: FieldKey,
  valueRef: string,
  sourceRef: string,
  sorteoValue: string | null,
  sistemaValue: string,
  match: boolean | null,
): string {
  if (
    field === "awb" &&
    match === true &&
    sorteoValue !== null &&
    sorteoValue.toLowerCase() !== sistemaValue.toLowerCase()
  ) {
    return `${normalizeAwbFormula(valueRef)}=${normalizeAwbFormula(sourceRef)}`
  }
  return `${valueRef}=${sourceRef}`
}

function writeRow(ws: ExcelJS.Worksheet, item: ReconciledRow, r: number) {
  const { row } = item
  const idx = row.index.trim()
  ws.getCell(`A${r}`).value = /^-?\d+$/.test(idx) ? Number(idx) : row.index
  for (const [col, val] of [
    ["B", row.cn35],
    ["C", row.awb],
    ["D", row.tracking],
  ] as const) {
    const cell = ws.getCell(`${col}${r}`)
    cell.value = val
    cell.numFmt = "@"
  }
  ws.getCell(`E${r}`).value = row.destino
  ws.getCell(`F${r}`).value = row.estatusCaja

  for (const col of ["A", "B", "C", "D", "E", "F"]) ws.getCell(`${col}${r}`).border = thinBorder(BORDER_COLOR)

  for (const field of FIELDS) {
    const cols = FIELD_COLUMNS[field]
    const check = item.checks[field]
    const valueCell = ws.getCell(`${cols.value}${r}`)
    const compareCell = ws.getCell(`${cols.compare}${r}`)
    const formula = buildCompareFormula(
      field,
      `${cols.value}${r}`,
      `${cols.source}${r}`,
      check.sorteoValue,
      check.sistemaValue,
      check.match,
    )

    if (item.foundInSorteo) {
      valueCell.value = check.sorteoValue ?? ""
      if (cols.text) valueCell.numFmt = "@"
      compareCell.value = { formula, result: check.match === true } as ExcelJS.CellFormulaValue
    } else {
      valueCell.value = { formula: "NA()", result: { error: "#N/A" } } as ExcelJS.CellFormulaValue
      compareCell.value = { formula, result: { error: "#N/A" } } as ExcelJS.CellFormulaValue
    }
    compareCell.alignment = { horizontal: "center" }

    if (check.match !== true) {
      styleError(valueCell)
      styleError(compareCell)
    }
  }
}

function buildWorkbook(result: ReconciliationResult): ExcelJS.Workbook {
  const wb = new ExcelJS.Workbook()
  wb.creator = "Cuadre de guías"
  wb.created = new Date()
  const ws = wb.addWorksheet(sanitizeSheetName(result))

  ws.mergeCells("A1:F1")
  const title = ws.getCell("A1")
  title.value = result.desglose.titleRow || `Desglose trackings × CN35 — ${result.awb}`
  title.font = { bold: true, size: 12 }

  result.desglose.headers.forEach((h, i) => {
    const cell = ws.getRow(2).getCell(i + 1)
    cell.value = h
    cell.font = { bold: true, color: { argb: "FFFFFFFF" } }
    cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: HEADER_FILL } }
    cell.border = thinBorder("FF999999")
    cell.alignment = { vertical: "middle" }
  })

  result.rows.forEach((item, idx) => writeRow(ws, item, idx + 3))

  const lastRow = Math.max(2, result.rows.length + 2)
  COLUMN_WIDTHS.forEach((w, i) => {
    ws.getColumn(i + 1).width = w
  })
  ws.autoFilter = { from: "A2", to: `N${lastRow}` }
  ws.views = [{ state: "frozen", ySplit: 2 }]
  return wb
}

function toArrayBuffer(data: ArrayBuffer | Uint8Array): ArrayBuffer {
  if (data instanceof ArrayBuffer) return data
  const copy = new Uint8Array(data.byteLength)
  copy.set(data)
  return copy.buffer
}

export async function buildSquaredGuideBuffer(
  result: ReconciliationResult,
): Promise<{ buffer: ArrayBuffer; fileName: string }> {
  const wb = buildWorkbook(result)
  const raw = (await wb.xlsx.writeBuffer()) as ArrayBuffer | Uint8Array
  return { buffer: toArrayBuffer(raw), fileName: squaredFileName(result.desglose.fileName) }
}

export async function exportSquaredGuideXlsx(
  result: ReconciliationResult,
): Promise<{ blob: Blob; fileName: string }> {
  const { buffer, fileName } = await buildSquaredGuideBuffer(result)
  return { blob: new Blob([buffer], { type: XLSX_MIME }), fileName }
}

export async function exportAllSquaredZip(
  results: ReconciliationResult[],
  sorteo?: string | SorteoDataset,
): Promise<{ blob: Blob; fileName: string }> {
  const sorteoFileName = typeof sorteo === "string" ? sorteo : sorteo?.fileName
  const zip = new JSZip()
  const used = new Set<string>()
  for (const result of results) {
    const { buffer, fileName } = await buildSquaredGuideBuffer(result)
    let name = fileName
    let n = 2
    while (used.has(name.toLowerCase())) {
      name = fileName.replace(/_cuadrado\.xlsx$/, `_cuadrado (${n++}).xlsx`)
    }
    used.add(name.toLowerCase())
    zip.file(name, buffer)
  }
  const blob = await zip.generateAsync({ type: "blob", mimeType: "application/zip" })
  const stem = sorteoFileName ? stripExcelExtension(sorteoFileName).replace(/[\\/:*?"<>|]/g, "_").trim() : ""
  return { blob, fileName: stem ? `${stem}_guias_cuadradas.zip` : "guias_cuadradas.zip" }
}
