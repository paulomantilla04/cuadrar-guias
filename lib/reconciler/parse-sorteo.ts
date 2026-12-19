import ExcelJS from "exceljs"

import { awbKey, cellToString, isProbablyLegacyXls, isProbablyZip, normalizeHeader } from "./cell-utils"
import {
  MissingColumnsError,
  type ColumnMappingContext,
  type ColumnParseOptions,
  type CustomColumnAliases,
  type MappableColumnField,
  type SorteoAwbGroup,
  type SorteoDataset,
  type SorteoRow,
} from "./types"

type SorteoField = "awb" | "cn35" | "tracking" | "caja" | "destino"

const SORTEO_FIELDS: SorteoField[] = ["awb", "cn35", "tracking", "caja", "destino"]

const REQUIRED_LABELS: Record<SorteoField, string> = {
  awb: "AWB",
  cn35: "CN35",
  tracking: "TRACKING NUMBER",
  caja: "CAJA",
  destino: "DESTINO",
}

function classifyHeader(raw: string, customAliases?: CustomColumnAliases): SorteoField | null {
  const h = normalizeHeader(raw)
  if (!h) return null
  const custom = customAliases?.sorteo?.[h]
  if (custom && custom !== "index") return custom
  if (h === "awb" || h === "mawb" || h === "guia" || /\b(m?awb|guia)\b/.test(h)) return "awb"
  if (h === "cn35" || h === "cn 35" || h === "cn-35" || h === "saca" || h === "contenedor" || /\bcn\s*-?\s*35\b/.test(h)) {
    return "cn35"
  }
  if (h === "tracking number" || h === "tracking" || h === "rastreo" || /\b(tracking|rastreo)\b/.test(h)) {
    return "tracking"
  }
  if (h === "caja" || h === "estatus caja" || h === "status caja" || h === "estado caja" || /\b(caja|estatus|status)\b/.test(h)) {
    return "caja"
  }
  if (h === "destino" || h === "paqueteria" || h === "carrier" || /\b(destino|paqueteria|carrier)\b/.test(h)) {
    return "destino"
  }
  return null
}

interface HeaderMatch {
  rowNumber: number
  columns: Record<SorteoField, number>
  hadDuplicatedTrackingCol: boolean
  score: number
}

const HEADER_SCAN_ROWS = 15

function findHeader(ws: ExcelJS.Worksheet, customAliases?: CustomColumnAliases): HeaderMatch | null {
  let best: HeaderMatch | null = null
  const maxRow = Math.min(ws.rowCount, HEADER_SCAN_ROWS)
  for (let r = 1; r <= maxRow; r++) {
    const row = ws.getRow(r)
    const found: Partial<Record<SorteoField, number[]>> = {}
    row.eachCell({ includeEmpty: false }, (cell, col) => {
      const field = classifyHeader(cellToString(cell.value), customAliases)
      if (field) (found[field] ??= []).push(col)
    })
    const fields = Object.keys(found) as SorteoField[]
    const score = fields.length
    if (score === 0) continue
    if (!best || score > best.score) {
      const trackingCols = found.tracking ?? []
      const awbCol = found.awb?.[0] ?? 0
      const trackingCol =
        trackingCols.find((c) => c > awbCol) ?? trackingCols[trackingCols.length - 1] ?? 0
      best = {
        rowNumber: r,
        score,
        hadDuplicatedTrackingCol: trackingCols.length > 1,
        columns: {
          awb: awbCol,
          cn35: found.cn35?.[0] ?? 0,
          tracking: trackingCol,
          caja: found.caja?.[0] ?? 0,
          destino: found.destino?.[0] ?? 0,
        },
      }
    }
  }
  return best
}

function pickCandidateRowNumber(ws: ExcelJS.Worksheet, header: HeaderMatch | null): number {
  if (header) return header.rowNumber
  const maxRow = Math.min(ws.rowCount, HEADER_SCAN_ROWS)
  let bestRow = 1
  let bestCount = 0
  for (let r = 1; r <= maxRow; r++) {
    let count = 0
    ws.getRow(r).eachCell({ includeEmpty: false }, (cell) => {
      if (cellToString(cell.value).trim() !== "") count += 1
    })
    if (count > bestCount) {
      bestCount = count
      bestRow = r
    }
  }
  return bestRow
}

function buildSorteoMappingContext(
  ws: ExcelJS.Worksheet,
  fileName: string,
  rowNumber: number,
  columns: Partial<Record<SorteoField, number>>,
  missingFields: MappableColumnField[],
): ColumnMappingContext | null {
  const maxCols = ws.columnCount
  if (maxCols < 2 || ws.rowCount < 2) return null

  const headerRow = ws.getRow(rowNumber)
  const headers = Array.from({ length: maxCols }, (_, i) => cellToString(headerRow.getCell(i + 1).value).trim())
  if (headers.filter((h) => h !== "").length < 2) return null

  const previewRows: string[][] = []
  for (let r = rowNumber + 1; r <= ws.rowCount && previewRows.length < 3; r++) {
    const row = ws.getRow(r)
    if (!row.hasValues) continue
    const cells = Array.from({ length: maxCols }, (_, i) => cellToString(row.getCell(i + 1).value))
    if (cells.some((c) => c.trim() !== "")) previewRows.push(cells)
  }
  if (previewRows.length === 0) return null

  const detectedColumns: Partial<Record<MappableColumnField, number>> = {}
  for (const field of SORTEO_FIELDS) {
    const col = columns[field]
    if (col && col > 0) detectedColumns[field] = col - 1
  }

  return {
    kind: "sorteo",
    fileName,
    headerRowIndex: rowNumber - 1,
    headers,
    previewRows,
    detectedColumns,
    missingFields,
  }
}

async function loadWorkbook(buffer: ArrayBuffer, fileName: string): Promise<ExcelJS.Workbook> {
  if (isProbablyLegacyXls(buffer)) {
    throw new Error(
      `"${fileName}" es un Excel antiguo (.xls binario). Ábrelo en Excel y guárdalo como .xlsx para poder cargarlo.`,
    )
  }
  if (!isProbablyZip(buffer)) {
    throw new Error(`"${fileName}" no es un archivo Excel válido (.xlsx).`)
  }
  const wb = new ExcelJS.Workbook()
  try {
    await wb.xlsx.load(buffer)
  } catch {
    throw new Error(`No se pudo leer "${fileName}". El archivo parece dañado o no es un Excel válido.`)
  }
  return wb
}

export async function parseSorteoBuffer(
  buffer: ArrayBuffer,
  fileName: string,
  options?: ColumnParseOptions,
): Promise<SorteoDataset> {
  const wb = await loadWorkbook(buffer, fileName)

  let chosen: { ws: ExcelJS.Worksheet; header: HeaderMatch | null } | null = null
  for (const ws of wb.worksheets) {
    const header = findHeader(ws, options?.customAliases)
    if (!chosen || (header?.score ?? 0) > (chosen.header?.score ?? -1)) {
      chosen = { ws, header }
    }
    if (header?.score === 5) break
  }

  if (!chosen) {
    throw new Error(
      `"${fileName}" no parece un Sorteo: no se encontraron las columnas AWB, CN35, TRACKING NUMBER, CAJA y DESTINO.`,
    )
  }

  const { ws } = chosen
  let header = chosen.header

  if (options?.columnOverrides) {
    const rowNumber = options.headerRowIndex !== undefined ? options.headerRowIndex + 1 : pickCandidateRowNumber(ws, header)
    const columns: Record<SorteoField, number> = {
      awb: header?.columns.awb ?? 0,
      cn35: header?.columns.cn35 ?? 0,
      tracking: header?.columns.tracking ?? 0,
      caja: header?.columns.caja ?? 0,
      destino: header?.columns.destino ?? 0,
    }
    for (const field of SORTEO_FIELDS) {
      const override = options.columnOverrides[field]
      if (override !== undefined && override >= 0) columns[field] = override + 1
    }
    header = {
      rowNumber,
      columns,
      hadDuplicatedTrackingCol: header?.hadDuplicatedTrackingCol ?? false,
      score: SORTEO_FIELDS.filter((f) => columns[f] > 0).length,
    }
  }

  if (!header) {
    const message = `"${fileName}" no parece un Sorteo: no se encontraron las columnas AWB, CN35, TRACKING NUMBER, CAJA y DESTINO.`
    const rowNumber = pickCandidateRowNumber(ws, null)
    const context = buildSorteoMappingContext(ws, fileName, rowNumber, {}, [...SORTEO_FIELDS])
    if (context) throw new MissingColumnsError(message, context)
    throw new Error(message)
  }

  const missing = SORTEO_FIELDS.filter((f) => !header.columns[f])
  if (missing.length > 0) {
    const message = `Al Sorteo "${fileName}" le faltan columnas obligatorias: ${missing
      .map((f) => REQUIRED_LABELS[f])
      .join(", ")}.`
    const context = buildSorteoMappingContext(ws, fileName, header.rowNumber, header.columns, missing)
    if (context) throw new MissingColumnsError(message, context)
    throw new Error(message)
  }

  const rows: SorteoRow[] = []
  const cols = header.columns
  for (let r = header.rowNumber + 1; r <= ws.rowCount; r++) {
    const row = ws.getRow(r)
    if (!row.hasValues) continue
    const tracking = cellToString(row.getCell(cols.tracking).value)
    const awb = cellToString(row.getCell(cols.awb).value)
    if (tracking.trim() === "" && awb.trim() === "") continue
    rows.push({
      rowNumber: r,
      awb,
      cn35: cellToString(row.getCell(cols.cn35).value),
      tracking,
      caja: cellToString(row.getCell(cols.caja).value),
      destino: cellToString(row.getCell(cols.destino).value),
    })
  }

  if (rows.length === 0) {
    throw new Error(`El Sorteo "${fileName}" no contiene filas con datos.`)
  }

  return buildSorteoDataset(rows, fileName, ws.name, header.hadDuplicatedTrackingCol)
}

export function buildSorteoDataset(
  rows: SorteoRow[],
  fileName: string,
  sheetName: string,
  hadDuplicatedTrackingCol: boolean,
): SorteoDataset {
  const byTracking = new Map<string, SorteoRow>()
  const byTrackingLower = new Map<string, SorteoRow>()
  const rowsByAwb = new Map<string, SorteoRow[]>()
  const awbCanonicalByKey = new Map<string, string>()
  const seenLower = new Map<string, number>()
  const duplicateTrackings: string[] = []

  for (const row of rows) {
    if (!byTracking.has(row.tracking)) byTracking.set(row.tracking, row)
    const lower = row.tracking.toLowerCase()
    if (!byTrackingLower.has(lower)) byTrackingLower.set(lower, row)

    const count = (seenLower.get(lower) ?? 0) + 1
    seenLower.set(lower, count)
    if (count === 2 && row.tracking.trim() !== "") duplicateTrackings.push(row.tracking)

    const trimmedAwb = row.awb.trim()
    const normAwb = awbKey(trimmedAwb)
    let key = normAwb ? awbCanonicalByKey.get(normAwb) : undefined
    if (!key) {
      key = trimmedAwb
      if (normAwb) awbCanonicalByKey.set(normAwb, key)
    }
    let list = rowsByAwb.get(key)
    if (!list) {
      list = []
      rowsByAwb.set(key, list)
    }
    list.push(row)
  }

  const awbGroups: SorteoAwbGroup[] = []
  for (const [awb, list] of rowsByAwb) {
    const destinations: Record<string, number> = {}
    const cn35s = new Set<string>()
    const seen = new Map<string, number>()
    const dups: string[] = []
    for (const row of list) {
      const dest = row.destino.trim() || "(vacío)"
      destinations[dest] = (destinations[dest] ?? 0) + 1
      if (row.cn35.trim()) cn35s.add(row.cn35.trim().toLowerCase())
      const lower = row.tracking.toLowerCase()
      const c = (seen.get(lower) ?? 0) + 1
      seen.set(lower, c)
      if (c === 2 && row.tracking.trim() !== "") dups.push(row.tracking)
    }
    awbGroups.push({
      awb,
      expectedCount: list.length,
      uniqueTrackingCount: seen.size,
      destinations,
      cn35Count: cn35s.size,
      duplicateTrackingsInSorteo: dups,
    })
  }

  return {
    fileName,
    sheetName,
    hadDuplicatedTrackingCol,
    totalRows: rows.length,
    uniqueTrackingCount: seenLower.size,
    duplicateTrackings,
    awbGroups,
    byTracking,
    byTrackingLower,
    rowsByAwb,
  }
}

export function findSorteoAwb(sorteo: SorteoDataset, awb: string | null | undefined): string | null {
  if (!awb) return null
  const target = awbKey(awb)
  if (!target) return null
  for (const key of sorteo.rowsByAwb.keys()) {
    if (awbKey(key) === target) return key
  }
  return null
}
