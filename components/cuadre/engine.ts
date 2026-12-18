import {
  buildErrorTrackingsList,
  buildIncidentReportText,
  exportAllSquaredZip,
  exportSquaredGuideXlsx,
  matchDesgloseToSorteo,
  parseDesgloseBuffer,
  parseSorteoBuffer,
  reconcileGuide,
  verifyDesgloseForAwb,
  type DesgloseDataset,
  type FileMatchCheck,
  type FileMatchStatus,
  type ReconciliationResult,
  type SorteoDataset,
} from "@/lib/reconciler"

export async function readSorteo(file: File): Promise<SorteoDataset> {
  return parseSorteoBuffer(await file.arrayBuffer(), file.name)
}

export async function readDesglose(file: File): Promise<DesgloseDataset> {
  return parseDesgloseBuffer(await file.arrayBuffer(), file.name)
}

export function checkForAwb(
  desglose: DesgloseDataset,
  awb: string,
  sorteo: SorteoDataset
): FileMatchCheck {
  return verifyDesgloseForAwb(desglose, awb, sorteo)
}

export function checkAgainstSorteo(
  desglose: DesgloseDataset,
  sorteo: SorteoDataset
): FileMatchCheck {
  return matchDesgloseToSorteo(desglose, sorteo)
}

export function resolveMatchedAwb(
  check: FileMatchCheck,
  desglose: DesgloseDataset
): string | null {
  return check.suggestedAwb ?? check.expectedAwb ?? desglose.primaryAwb
}

export function reconcile(
  sorteo: SorteoDataset,
  desglose: DesgloseDataset,
  awb: string
): ReconciliationResult {
  return reconcileGuide(sorteo, desglose, awb)
}

export function incidentReport(result: ReconciliationResult): string {
  return buildIncidentReportText(result)
}

export function errorTrackings(result: ReconciliationResult): string {
  const list: unknown = buildErrorTrackingsList(result)
  return Array.isArray(list) ? list.join("\n") : String(list ?? "")
}

export async function exportGuide(
  result: ReconciliationResult
): Promise<{ blob: Blob; fileName: string }> {
  const exported = await exportSquaredGuideXlsx(result)
  return {
    blob: toBlob(exported, XLSX_MIME),
    fileName: exported.fileName || squaredFileName(result),
  }
}

export async function exportAll(
  results: ReconciliationResult[],
  sorteo: SorteoDataset
): Promise<{ blob: Blob; fileName: string }> {
  const exported = await exportAllSquaredZip(results, sorteo)
  return {
    blob: toBlob(exported, "application/zip"),
    fileName: exported.fileName || `${baseName(sorteo.fileName) || "guias"}_guias_cuadradas.zip`,
  }
}

const XLSX_MIME =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

function toBlob(value: unknown, type: string): Blob {
  if (value instanceof Blob) return value
  if (value instanceof ArrayBuffer) return new Blob([value], { type })
  if (ArrayBuffer.isView(value)) {
    const view = value as ArrayBufferView
    const copy = new Uint8Array(view.byteLength)
    copy.set(new Uint8Array(view.buffer, view.byteOffset, view.byteLength))
    return new Blob([copy], { type })
  }
  if (value && typeof value === "object") {
    const inner =
      (value as { blob?: unknown }).blob ??
      (value as { buffer?: unknown }).buffer ??
      (value as { data?: unknown }).data
    if (inner !== undefined) return toBlob(inner, type)
  }
  throw new Error("El motor de exportación devolvió un formato inesperado.")
}

export function saveBlob(blob: Blob, fileName: string) {
  const url = URL.createObjectURL(blob)
  const anchor = document.createElement("a")
  anchor.href = url
  anchor.download = fileName
  document.body.appendChild(anchor)
  anchor.click()
  anchor.remove()
  setTimeout(() => URL.revokeObjectURL(url), 1000)
}

export function baseName(fileName: string) {
  return fileName.replace(/\.(xlsx|xlsm|xls|html?)$/i, "")
}

export function squaredFileName(result: ReconciliationResult) {
  return `${baseName(result.desglose.fileName) || result.awb}.xlsx`
}

export function isSpreadsheet(file: File) {
  return /\.(xlsx|xlsm|xls)$/i.test(file.name)
}

export const MATCH_STATUS_LABEL: Record<FileMatchStatus, string> = {
  matched: "Corresponde",
  "wrong-awb": "Pertenece a otra guía",
  "mixed-awbs": "Contiene varias guías",
  "unknown-awb": "Guía no está en el Sorteo",
  "empty-file": "Archivo sin trackings",
}

export function errorMessage(error: unknown) {
  if (error instanceof Error && error.message) return error.message
  return "Error desconocido al leer el archivo."
}

export async function copyText(text: string) {
  try {
    await navigator.clipboard.writeText(text)
    return true
  } catch {
    return false
  }
}
