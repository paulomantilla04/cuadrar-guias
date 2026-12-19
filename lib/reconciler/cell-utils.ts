export function cellToString(value: unknown): string {
  if (value === null || value === undefined) return ""
  if (typeof value === "string") return value
  if (typeof value === "number") return Number.isFinite(value) ? String(value) : ""
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE"
  if (value instanceof Date) {
    return Number.isNaN(value.getTime()) ? "" : value.toISOString().slice(0, 10)
  }
  if (typeof value === "object") {
    const v = value as Record<string, unknown>
    if (Array.isArray(v.richText)) {
      return (v.richText as Array<{ text?: unknown }>)
        .map((part) => (typeof part?.text === "string" ? part.text : ""))
        .join("")
    }
    if ("formula" in v || "sharedFormula" in v || "result" in v) {
      return cellToString(v.result)
    }
    if ("text" in v) return cellToString(v.text)
    if (typeof v.error === "string") return v.error
  }
  return ""
}

export function normalizeHeader(value: string): string {
  return value
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/\u00a0/g, " ")
    .toLowerCase()
    .replace(/\s+/g, " ")
    .trim()
}

export function awbKey(value: string): string {
  return value.replace(/[\s\u00a0\-–—]+/g, "").toLowerCase()
}

export function stripExcelExtension(fileName: string): string {
  const base = fileName.split(/[\\/]/).pop() ?? fileName
  return base.replace(/\.(xlsx|xlsm|xls|html|htm)$/i, "")
}

export function isProbablyZip(buffer: ArrayBuffer): boolean {
  if (buffer.byteLength < 4) return false
  const b = new Uint8Array(buffer, 0, 4)
  return b[0] === 0x50 && b[1] === 0x4b && b[2] === 0x03 && b[3] === 0x04
}

export function isProbablyLegacyXls(buffer: ArrayBuffer): boolean {
  if (buffer.byteLength < 8) return false
  const b = new Uint8Array(buffer, 0, 8)
  const sig = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]
  return sig.every((x, i) => b[i] === x)
}
