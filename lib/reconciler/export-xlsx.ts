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

const FIELD_COLUMNS: Record<
  FieldKey,
  { value: string; compare: string; source: string; text: boolean; sorteoColIndex: number }
> = {
  destino: { value: "G", compare: "H", source: "E", text: false, sorteoColIndex: 6 },
  caja: { value: "I", compare: "J", source: "F", text: false, sorteoColIndex: 5 },
  cn35: { value: "K", compare: "L", source: "B", text: true, sorteoColIndex: 3 },
  awb: { value: "M", compare: "N", source: "C", text: true, sorteoColIndex: 2 },
}
const FIELDS: FieldKey[] = ["destino", "caja", "cn35", "awb"]

const COLUMN_WIDTHS = [7, 24, 15, 20, 16, 15, 16, 8, 15, 8, 24, 8, 15, 8]
const SORTEO_HEADERS = ["TRACKING NUMBER", "AWB", "CN35", "TRACKING NUMBER", "CAJA", "DESTINO"]
const SORTEO_COLUMN_WIDTHS = [20, 15, 24, 20, 15, 16]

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

function writeRow(
  ws: ExcelJS.Worksheet,
  item: ReconciledRow,
  r: number,
  sorteoSheetName: string | null,
) {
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
    const compareFormula = buildCompareFormula(
      field,
      `${cols.value}${r}`,
      `${cols.source}${r}`,
      check.sorteoValue,
      check.sistemaValue,
      check.match,
    )
    const lookupFormula = sorteoSheetName
      ? `VLOOKUP(D${r},${sorteoSheetName}!$A:$F,${cols.sorteoColIndex},0)`
      : null

    if (item.foundInSorteo) {
      if (lookupFormula) {
        valueCell.value = {
          formula: lookupFormula,
          result: check.sorteoValue ?? "",
        } as ExcelJS.CellFormulaValue
      } else {
        valueCell.value = check.sorteoValue ?? ""
      }
      if (cols.text) valueCell.numFmt = "@"
      compareCell.value = {
        formula: compareFormula,
        result: check.match === true,
      } as ExcelJS.CellFormulaValue
    } else {
      valueCell.value = {
        formula: lookupFormula ?? "NA()",
        result: { error: "#N/A" },
      } as ExcelJS.CellFormulaValue
      compareCell.value = {
        formula: compareFormula,
        result: { error: "#N/A" },
      } as ExcelJS.CellFormulaValue
    }
    compareCell.alignment = { horizontal: "center" }

    if (check.match !== true) {
      styleError(valueCell)
      styleError(compareCell)
    }
  }
}

function addSorteoSheet(wb: ExcelJS.Workbook, sorteo: SorteoDataset, sheetName: string) {
  const ws = wb.addWorksheet(sheetName)
  SORTEO_HEADERS.forEach((h, i) => {
    const cell = ws.getRow(1).getCell(i + 1)
    cell.value = h
    cell.font = { bold: true, color: { argb: "FFFFFFFF" } }
    cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: HEADER_FILL } }
    cell.border = thinBorder("FF999999")
    cell.alignment = { vertical: "middle" }
  })

  const allRows = [...sorteo.rowsByAwb.values()]
    .flat()
    .sort((a, b) => a.rowNumber - b.rowNumber)

  for (const row of allRows) {
    ws.addRow([row.tracking, row.awb, row.cn35, row.tracking, row.caja, row.destino])
  }

  SORTEO_COLUMN_WIDTHS.forEach((w, i) => {
    const col = ws.getColumn(i + 1)
    col.width = w
    if (i < 4) col.numFmt = "@"
  })
  ws.views = [{ state: "frozen", ySplit: 1 }]
}

function buildWorkbook(result: ReconciliationResult, sorteo?: SorteoDataset): ExcelJS.Workbook {
  const wb = new ExcelJS.Workbook()
  wb.creator = "Cuadre de guías"
  wb.created = new Date()
  const mainSheetName = sanitizeSheetName(result)
  const ws = wb.addWorksheet(mainSheetName)
  const sorteoSheetName = sorteo
    ? mainSheetName.toLowerCase() === "sorteo"
      ? "Sorteo_Base"
      : "Sorteo"
    : null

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

  result.rows.forEach((item, idx) => writeRow(ws, item, idx + 3, sorteoSheetName))

  const lastRow = Math.max(2, result.rows.length + 2)
  COLUMN_WIDTHS.forEach((w, i) => {
    ws.getColumn(i + 1).width = w
  })
  ws.autoFilter = { from: "A2", to: `N${lastRow}` }
  ws.views = [{ state: "frozen", ySplit: 2 }]

  if (sorteo && sorteoSheetName) {
    addSorteoSheet(wb, sorteo, sorteoSheetName)
  }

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
  sorteo?: SorteoDataset,
): Promise<{ buffer: ArrayBuffer; fileName: string }> {
  const wb = buildWorkbook(result, sorteo)
  const raw = (await wb.xlsx.writeBuffer()) as ArrayBuffer | Uint8Array
  return { buffer: toArrayBuffer(raw), fileName: squaredFileName(result.desglose.fileName) }
}

export async function exportSquaredGuideXlsx(
  result: ReconciliationResult,
  sorteo?: SorteoDataset,
): Promise<{ blob: Blob; fileName: string }> {
  const { buffer, fileName } = await buildSquaredGuideBuffer(result, sorteo)
  return { blob: new Blob([buffer], { type: XLSX_MIME }), fileName }
}

export async function exportAllSquaredZip(
  results: ReconciliationResult[],
  sorteo?: string | SorteoDataset,
): Promise<{ blob: Blob; fileName: string }> {
  const sorteoDataset = typeof sorteo === "object" ? sorteo : undefined
  const sorteoFileName = typeof sorteo === "string" ? sorteo : sorteo?.fileName
  const zip = new JSZip()
  const used = new Set<string>()
  for (const result of results) {
    const { buffer, fileName } = await buildSquaredGuideBuffer(result, sorteoDataset)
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
