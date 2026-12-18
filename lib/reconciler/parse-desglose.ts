import ExcelJS from "exceljs"

import {
  awbKey,
  cellToString,
  isProbablyLegacyXls,
  isProbablyZip,
  normalizeHeader,
} from "./cell-utils"
import type { DesgloseDataset, DesgloseRow, DesgloseSourceFormat } from "./types"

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

function classifyHeader(raw: string): DesgloseField | null {
  const h = normalizeHeader(raw)
  if (!h) return null
  if (h === "#" || h === "no" || h === "no." || h === "n°" || h === "num") return "index"
  if (h === "cn35" || h === "cn 35") return "cn35"
  if (h === "awb" || h.startsWith("awb ") || h.startsWith("awb(") || h === "guia") return "awb"
  if (h === "tracking" || h === "tracking number" || h.startsWith("tracking ")) return "tracking"
  if (h === "destino") return "destino"
  if (h === "estatus caja" || h === "estatus" || h === "status caja" || h === "caja") return "estatusCaja"
  return null
}

type Grid = string[][]

interface HeaderInfo {
  rowIdx: number
  columns: Partial<Record<DesgloseField, number>>
  headers: [string, string, string, string, string, string]
}

function findHeaderRow(grid: Grid): HeaderInfo | null {
  const max = Math.min(grid.length, 15)
  for (let i = 0; i < max; i++) {
    const cells = grid[i]
    const columns: Partial<Record<DesgloseField, number>> = {}
    const texts: Partial<Record<DesgloseField, string>> = {}
    cells.forEach((text, col) => {
      const field = classifyHeader(text)
      if (field && columns[field] === undefined) {
        columns[field] = col
        texts[field] = text.trim()
      }
    })
    if (columns.tracking !== undefined && columns.cn35 !== undefined) {
      const headers = FIELD_ORDER.map((f, idx) => texts[f] ?? STANDARD_HEADERS[idx]) as [
        string,
        string,
        string,
        string,
        string,
        string,
      ]
      return { rowIdx: i, columns, headers }
    }
  }
  return null
}

function buildDataset(
  grid: Grid,
  fileName: string,
  sourceFormat: DesgloseSourceFormat,
): DesgloseDataset {
  const header = findHeaderRow(grid)
  if (!header) {
    throw new Error(
      `"${fileName}" no parece un Desglose: no se encontraron las columnas "Tracking" y "CN35".`,
    )
  }
  if (header.columns.awb === undefined) {
    throw new Error(`El Desglose "${fileName}" no tiene la columna "AWB (Guía)".`)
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

function looksLikeHtml(buffer: ArrayBuffer): boolean {
  const head = new TextDecoder("utf-8").decode(new Uint8Array(buffer, 0, Math.min(512, buffer.byteLength)))
  const lower = head.toLowerCase()
  return lower.includes("<html") || lower.includes("<table") || lower.includes("<!doctype html")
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

async function xlsxToGrid(buffer: ArrayBuffer, fileName: string): Promise<Grid> {
  const wb = new ExcelJS.Workbook()
  try {
    await wb.xlsx.load(buffer)
  } catch {
    throw new Error(`No se pudo leer "${fileName}". El archivo parece dañado o no es un Excel válido.`)
  }
  let fallback: Grid | null = null
  for (const ws of wb.worksheets) {
    const grid: Grid = []
    const colCount = ws.columnCount
    for (let r = 1; r <= ws.rowCount; r++) {
      const row = ws.getRow(r)
      const cells: string[] = []
      for (let c = 1; c <= colCount; c++) cells.push(cellToString(row.getCell(c).value))
      grid.push(cells)
    }
    if (findHeaderRow(grid)) return grid
    fallback ??= grid
  }
  return fallback ?? []
}

export async function parseDesgloseBuffer(buffer: ArrayBuffer, fileName: string): Promise<DesgloseDataset> {
  if (!buffer || buffer.byteLength === 0) {
    throw new Error(`El archivo "${fileName}" está vacío.`)
  }
  if (isProbablyZip(buffer)) {
    const grid = await xlsxToGrid(buffer, fileName)
    return buildDataset(grid, fileName, "xlsx")
  }
  if (looksLikeHtml(buffer)) {
    const html = new TextDecoder("utf-8").decode(buffer)
    return buildDataset(htmlToGrid(html), fileName, "html-xls")
  }
  if (isProbablyLegacyXls(buffer)) {
    throw new Error(
      `"${fileName}" es un Excel antiguo (.xls binario) que no se puede leer. Ábrelo en Excel y guárdalo como .xlsx.`,
    )
  }
  throw new Error(`"${fileName}" no parece un archivo de Desglose (.xls o .xlsx).`)
}
