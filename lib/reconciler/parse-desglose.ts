import ExcelJS from "exceljs"

import {
  awbKey,
  cellToString,
  isProbablyLegacyXls,
  isProbablyZip,
  normalizeHeader,
} from "./cell-utils"
import {
  MissingColumnsError,
  type ColumnMappingContext,
  type ColumnParseOptions,
  type CustomColumnAliases,
  type DesgloseDataset,
  type DesgloseRow,
  type DesgloseSourceFormat,
  type MappableColumnField,
} from "./types"

type DesgloseField = "index" | "cn35" | "awb" | "tracking" | "destino" | "estatusCaja"

const FIELD_ORDER: DesgloseField[] = ["index", "cn35", "awb", "tracking", "destino", "estatusCaja"]

const STANDARD_HEADERS: [string, string, string, string, string, string] = [
  "#",
  "CN35",
  "AWB (Guía)",
  "Tracking",
  "Destino",
  "Estatus caja",
]

function toDesgloseField(field: MappableColumnField): DesgloseField {
  return field === "caja" ? "estatusCaja" : field
}

function toMappableField(field: DesgloseField): MappableColumnField {
  return field === "estatusCaja" ? "caja" : field
}

function classifyHeader(raw: string, customAliases?: CustomColumnAliases): DesgloseField | null {
  const h = normalizeHeader(raw)
  if (!h) return null
  const custom = customAliases?.desglose?.[h]
  if (custom) return toDesgloseField(custom)
  if (h === "#" || h === "no" || h === "no." || h === "n°" || h === "num" || h === "numero" || h === "item") {
    return "index"
  }
  if (h === "cn35" || h === "cn 35" || h === "cn-35" || h === "saca" || h === "contenedor" || h === "bag" || /\bcn\s*-?\s*35\b/.test(h)) {
    return "cn35"
  }
  if (h === "awb" || h === "mawb" || h === "guia" || /\b(m?awb|guia)\b/.test(h)) {
    return "awb"
  }
  if (h === "tracking" || h === "tracking number" || h === "rastreo" || /\b(tracking|rastreo)\b/.test(h)) {
    return "tracking"
  }
  if (h === "destino" || h === "paqueteria" || h === "carrier" || h === "courier" || /\b(destino|paqueteria|carrier)\b/.test(h)) {
    return "destino"
  }
  if (
    h === "estatus caja" ||
    h === "estatus" ||
    h === "status caja" ||
    h === "estado caja" ||
    h === "caja" ||
    h === "status" ||
    /\b(caja|estatus|status)\b/.test(h)
  ) {
    return "estatusCaja"
  }
  return null
}

type Grid = string[][]

interface HeaderInfo {
  rowIdx: number
  columns: Partial<Record<DesgloseField, number>>
  headers: [string, string, string, string, string, string]
  score: number
}

function buildHeaderInfo(
  grid: Grid,
  rowIdx: number,
  columns: Partial<Record<DesgloseField, number>>,
): HeaderInfo {
  const cells = grid[rowIdx] ?? []
  const headers = FIELD_ORDER.map((f, idx) => {
    const col = columns[f]
    const raw = col !== undefined ? (cells[col] ?? "").trim() : ""
    return raw || STANDARD_HEADERS[idx]
  }) as [string, string, string, string, string, string]
  return {
    rowIdx,
    columns,
    headers,
    score: Object.keys(columns).length,
  }
}

function findHeaderRow(grid: Grid, customAliases?: CustomColumnAliases): HeaderInfo | null {
  const max = Math.min(grid.length, 15)
  let best: HeaderInfo | null = null
  for (let i = 0; i < max; i++) {
    const cells = grid[i]
    const columns: Partial<Record<DesgloseField, number>> = {}
    cells.forEach((text, col) => {
      const field = classifyHeader(text, customAliases)
      if (field && columns[field] === undefined) {
        columns[field] = col
      }
    })
    const score = Object.keys(columns).length
    if (score === 0) continue
    const info = buildHeaderInfo(grid, i, columns)
    const hasCore = columns.tracking !== undefined && columns.cn35 !== undefined
    if (hasCore && columns.awb !== undefined) return info
    if (!best || score > best.score) best = info
  }
  return best
}

function pickCandidateHeaderRow(grid: Grid, detected: HeaderInfo | null): number {
  if (detected) return detected.rowIdx
  const max = Math.min(grid.length, 15)
  let bestRow = 0
  let bestNonEmpty = 0
  for (let i = 0; i < max; i++) {
    const nonEmpty = grid[i].filter((c) => c.trim() !== "").length
    if (nonEmpty > bestNonEmpty) {
      bestNonEmpty = nonEmpty
      bestRow = i
    }
  }
  return bestRow
}

function buildMappingContext(
  grid: Grid,
  fileName: string,
  headerRowIndex: number,
  columns: Partial<Record<DesgloseField, number>>,
  missingFields: MappableColumnField[],
): ColumnMappingContext | null {
  const row = grid[headerRowIndex] ?? []
  const maxCols = Math.max(
    row.length,
    ...grid.slice(headerRowIndex + 1, headerRowIndex + 4).map((r) => r.length),
  )
  const nonEmptyCols = row.filter((c) => c.trim() !== "").length
  if (maxCols < 2 || grid.length < 2 || nonEmptyCols < 2) return null

  const headers = Array.from({ length: maxCols }, (_, col) => (row[col] ?? "").trim())
  const previewRows = grid
    .slice(headerRowIndex + 1)
    .filter((r) => r.some((c) => c.trim() !== ""))
    .slice(0, 3)
    .map((r) => Array.from({ length: maxCols }, (_, col) => r[col] ?? ""))

  if (previewRows.length === 0) return null

  const detectedColumns: Partial<Record<MappableColumnField, number>> = {}
  for (const field of FIELD_ORDER) {
    const col = columns[field]
    if (col !== undefined) detectedColumns[toMappableField(field)] = col
  }

  return {
    kind: "desglose",
    fileName,
    headerRowIndex,
    headers,
    previewRows,
    detectedColumns,
    missingFields,
  }
}

function buildDataset(
  grid: Grid,
  fileName: string,
  sourceFormat: DesgloseSourceFormat,
  options?: ColumnParseOptions,
): DesgloseDataset {
  const autoHeader = findHeaderRow(grid, options?.customAliases)
  let header: HeaderInfo | null = autoHeader

  if (options?.columnOverrides) {
    const rowIdx = options.headerRowIndex ?? pickCandidateHeaderRow(grid, autoHeader)
    const merged: Partial<Record<DesgloseField, number>> = { ...(autoHeader?.columns ?? {}) }
    for (const [k, col] of Object.entries(options.columnOverrides)) {
      if (col !== undefined && col >= 0) {
        merged[toDesgloseField(k as MappableColumnField)] = col
      }
    }
    header = buildHeaderInfo(grid, rowIdx, merged)
  }

  const columns = header?.columns ?? {}
  const missingFields: MappableColumnField[] = []
  if (columns.tracking === undefined) missingFields.push("tracking")
  if (columns.cn35 === undefined) missingFields.push("cn35")
  if (columns.awb === undefined) missingFields.push("awb")

  if (!header || missingFields.length > 0) {
    const message =
      columns.tracking === undefined || columns.cn35 === undefined
        ? `"${fileName}" no parece un Desglose: no se encontraron las columnas "Tracking" y "CN35".`
        : `El Desglose "${fileName}" no tiene la columna "AWB (Guía)".`
    const rowIdx = pickCandidateHeaderRow(grid, header)
    const context = buildMappingContext(grid, fileName, rowIdx, columns, missingFields)
    if (context) throw new MissingColumnsError(message, context)
    throw new Error(message)
  }

  let titleRow = ""
  for (let i = 0; i < header.rowIdx && !titleRow; i++) {
    titleRow = (grid[i].find((t) => t.trim() !== "") ?? "").trim()
  }

  const get = (cells: string[], field: DesgloseField): string => {
    const col = header.columns[field]
    return col === undefined ? "" : (cells[col] ?? "")
  }

  const rows: DesgloseRow[] = []
  const awbCounts: Record<string, number> = {}
  const awbsFound: string[] = []
  const awbKeys = new Map<string, string>()

  for (let i = header.rowIdx + 1; i < grid.length; i++) {
    const cells = grid[i]
    const tracking = get(cells, "tracking")
    const awb = get(cells, "awb")
    const cn35 = get(cells, "cn35")
    if (tracking.trim() === "" && awb.trim() === "" && cn35.trim() === "") continue
    rows.push({
      rowNumber: i + 1,
      index: get(cells, "index").trim(),
      cn35,
      awb,
      tracking,
      destino: get(cells, "destino"),
      estatusCaja: get(cells, "estatusCaja"),
    })
    const trimmed = awb.trim()
    if (trimmed) {
      const k = awbKey(trimmed)
      let canonical = awbKeys.get(k)
      if (!canonical) {
        canonical = trimmed
        awbKeys.set(k, canonical)
        awbsFound.push(canonical)
      }
      awbCounts[canonical] = (awbCounts[canonical] ?? 0) + 1
    }
  }

  let primaryAwb: string | null = null
  for (const awb of awbsFound) {
    if (primaryAwb === null || awbCounts[awb] > awbCounts[primaryAwb]) primaryAwb = awb
  }

  return {
    fileName,
    sourceFormat,
    titleRow,
    headers: header.headers,
    awbsFound,
    awbCounts,
    primaryAwb,
    hasMixedAwbs: awbsFound.length > 1,
    rows,
  }
}

function decodeHtml(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer)
  if (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) return new TextDecoder("utf-8").decode(bytes)
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder("utf-16le").decode(bytes)
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder("utf-16be").decode(bytes)
  const head = new TextDecoder("latin1").decode(bytes.subarray(0, Math.min(4096, bytes.length)))
  const charset = /charset\s*=\s*["']?([\w-]+)/i.exec(head)?.[1]?.toLowerCase()
  if (charset && charset !== "utf-8" && charset !== "utf8") {
    try {
      return new TextDecoder(charset).decode(bytes)
    } catch {
      return new TextDecoder("utf-8").decode(bytes)
    }
  }
  return new TextDecoder("utf-8").decode(bytes)
}

function looksLikeHtml(buffer: ArrayBuffer): boolean {
  const head = new TextDecoder("utf-8").decode(new Uint8Array(buffer, 0, Math.min(512, buffer.byteLength)))
  const lower = head.toLowerCase()
  return lower.includes("<html") || lower.includes("<table") || lower.includes("<!doctype html")
}

function excelFramesetSheetPath(html: string): string | null {
  const head = html.slice(0, 20000).toLowerCase()
  const isFrameset =
    head.includes("excel workbook frameset") ||
    head.includes("x:worksheetsource") ||
    (head.includes("<frameset") && !head.includes("<td"))
  if (!isFrameset) return null
  const src =
    /<x:WorksheetSource\s+HRef="([^"]+)"/i.exec(html)?.[1] ??
    /<frame\s+[^>]*src="([^"]+)"[^>]*name="frSheet"/i.exec(html)?.[1] ??
    /<link\s+id="shLink"\s+href="([^"]+)"/i.exec(html)?.[1]
  return src ?? ""
}

function framesetError(fileName: string, sheetPath: string): Error {
  const folder = sheetPath.includes("/") ? sheetPath.slice(0, sheetPath.lastIndexOf("/")) : ""
  const where = sheetPath
    ? ` Los datos están en el archivo aparte "${sheetPath}"${folder ? `, dentro de la carpeta "${folder}"` : ""}, que no se incluyó.`
    : ""
  return new Error(
    `"${fileName}" es solo la portada de un Excel guardado como "Página web" y no contiene trackings.${where} Vuelve a descargar el desglose desde el sistema, o ábrelo en Excel y guárdalo como .xlsx, o sube directamente ese archivo .htm.`,
  )
}

function decodeEntities(text: string): string {
  return text
    .replace(/&nbsp;/g, "\u00a0")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&#39;|&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, d: string) => String.fromCodePoint(Number(d)))
    .replace(/&#x([0-9a-f]+);/gi, (_, h: string) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&amp;/g, "&")
}

function htmlToGrid(html: string): Grid {
  if (typeof DOMParser !== "undefined") {
    const doc = new DOMParser().parseFromString(html, "text/html")
    const table = doc.querySelector("table")
    if (!table) return []
    return Array.from(table.querySelectorAll("tr")).map((tr) =>
      Array.from(tr.querySelectorAll("th,td")).flatMap((cell) => {
        const text = cell.textContent ?? ""
        const span = Number(cell.getAttribute("colspan") ?? "1")
        return [text, ...Array.from({ length: Math.max(0, span - 1) }, () => "")]
      }),
    )
  }
  const grid: Grid = []
  const rowRe = /<tr\b[^>]*>([\s\S]*?)<\/tr>/gi
  const cellRe = /<(td|th)\b([^>]*)>([\s\S]*?)<\/\1>/gi
  let rm: RegExpExecArray | null
  while ((rm = rowRe.exec(html))) {
    const cells: string[] = []
    let cm: RegExpExecArray | null
    cellRe.lastIndex = 0
    while ((cm = cellRe.exec(rm[1]))) {
      const span = Number(/colspan\s*=\s*"?(\d+)/i.exec(cm[2])?.[1] ?? "1")
      cells.push(decodeEntities(cm[3].replace(/<[^>]+>/g, "")))
      for (let s = 1; s < span; s++) cells.push("")
    }
    grid.push(cells)
  }
  return grid
}

async function xlsxToGrid(
  buffer: ArrayBuffer,
  fileName: string,
  customAliases?: CustomColumnAliases,
): Promise<Grid> {
  const wb = new ExcelJS.Workbook()
  try {
    await wb.xlsx.load(buffer)
  } catch {
    throw new Error(`No se pudo leer "${fileName}". El archivo parece dañado o no es un Excel válido.`)
  }
  let bestGrid: Grid | null = null
  let bestScore = -1
  for (const ws of wb.worksheets) {
    const grid: Grid = []
    const colCount = ws.columnCount
    for (let r = 1; r <= ws.rowCount; r++) {
      const row = ws.getRow(r)
      const cells: string[] = []
      for (let c = 1; c <= colCount; c++) cells.push(cellToString(row.getCell(c).value))
      grid.push(cells)
    }
    const header = findHeaderRow(grid, customAliases)
    const score = header?.score ?? 0
    if (header && header.columns.tracking !== undefined && header.columns.cn35 !== undefined && header.columns.awb !== undefined) {
      return grid
    }
    if (score > bestScore || bestGrid === null) {
      bestScore = score
      bestGrid = grid
    }
  }
  return bestGrid ?? []
}

export async function parseDesgloseBuffer(
  buffer: ArrayBuffer,
  fileName: string,
  options?: ColumnParseOptions,
): Promise<DesgloseDataset> {
  if (!buffer || buffer.byteLength === 0) {
    throw new Error(`El archivo "${fileName}" está vacío.`)
  }
  if (isProbablyZip(buffer)) {
    const grid = await xlsxToGrid(buffer, fileName, options?.customAliases)
    return buildDataset(grid, fileName, "xlsx", options)
  }
  if (looksLikeHtml(buffer)) {
    const html = decodeHtml(buffer)
    const framesetSheet = excelFramesetSheetPath(html)
    if (framesetSheet !== null) throw framesetError(fileName, framesetSheet)
    return buildDataset(htmlToGrid(html), fileName, "html-xls", options)
  }
  if (isProbablyLegacyXls(buffer)) {
    throw new Error(
      `"${fileName}" es un Excel antiguo (.xls binario) que no se puede leer. Ábrelo en Excel y guárdalo como .xlsx.`,
    )
  }
  throw new Error(`"${fileName}" no parece un archivo de Desglose (.xls, .xlsx o .htm).`)
}
