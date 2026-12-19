import { awbKey } from "./cell-utils"
import { findSorteoAwb } from "./parse-sorteo"
import type {
  DesgloseDataset,
  DesgloseRow,
  FieldCheck,
  FieldKey,
  FieldStat,
  FileMatchCheck,
  MissingFromDesgloseItem,
  ReconciledRow,
  ReconciliationResult,
  RowReconciliationStatus,
  SorteoDataset,
  SorteoRow,
} from "./types"

const FIELD_ORDER: FieldKey[] = ["destino", "caja", "cn35", "awb"]

const FIELD_LABELS: Record<FieldKey, string> = {
  destino: "Destino",
  caja: "Caja",
  cn35: "CN35",
  awb: "AWB",
}

function formatAwbList(desglose: DesgloseDataset): string {
  return desglose.awbsFound.map((a) => `${a} (${desglose.awbCounts[a] ?? 0})`).join(", ")
}

export function verifyDesgloseForAwb(
  desglose: DesgloseDataset,
  targetAwb: string,
  sorteo: SorteoDataset,
): FileMatchCheck {
  const expectedAwb = targetAwb.trim()
  const detectedAwbs = [...desglose.awbsFound]

  if (desglose.rows.length === 0 || detectedAwbs.length === 0) {
    return {
      status: "empty-file",
      expectedAwb,
      detectedAwbs,
      suggestedAwb: null,
      message: `El archivo "${desglose.fileName}" no contiene trackings.`,
    }
  }

  if (desglose.hasMixedAwbs) {
    const containsTarget = detectedAwbs.some((a) => awbKey(a) === awbKey(expectedAwb))
    const primaryInSorteo = findSorteoAwb(sorteo, desglose.primaryAwb)
    return {
      status: "mixed-awbs",
      expectedAwb,
      detectedAwbs,
      suggestedAwb: containsTarget ? null : primaryInSorteo,
      message: `El archivo mezcla varias guías: ${formatAwbList(desglose)}. Revisa que sea el desglose correcto de ${expectedAwb}.`,
    }
  }

  const detected = desglose.primaryAwb ?? detectedAwbs[0]
  if (awbKey(detected) === awbKey(expectedAwb)) {
    return {
      status: "matched",
      expectedAwb,
      detectedAwbs,
      suggestedAwb: null,
      message: `El archivo corresponde a la guía ${expectedAwb}.`,
    }
  }

  const inSorteo = findSorteoAwb(sorteo, detected)
  if (inSorteo) {
    return {
      status: "wrong-awb",
      expectedAwb,
      detectedAwbs,
      suggestedAwb: inSorteo,
      message: `Este archivo es de la guía ${inSorteo}, no de ${expectedAwb}. ¿Quieres asignarlo a ${inSorteo}?`,
    }
  }

  return {
    status: "unknown-awb",
    expectedAwb,
    detectedAwbs,
    suggestedAwb: null,
    message: `Este archivo es de la guía ${detected}, que no existe en el Sorteo cargado (se esperaba ${expectedAwb}).`,
  }
}

export function matchDesgloseToSorteo(desglose: DesgloseDataset, sorteo: SorteoDataset): FileMatchCheck {
  const detectedAwbs = [...desglose.awbsFound]

  if (desglose.rows.length === 0 || detectedAwbs.length === 0) {
    return {
      status: "empty-file",
      expectedAwb: null,
      detectedAwbs,
      suggestedAwb: null,
      message: `El archivo "${desglose.fileName}" no contiene trackings.`,
    }
  }

  if (desglose.hasMixedAwbs) {
    const primaryInSorteo = findSorteoAwb(sorteo, desglose.primaryAwb)
    return {
      status: "mixed-awbs",
      expectedAwb: null,
      detectedAwbs,
      suggestedAwb: primaryInSorteo,
      message: `El archivo "${desglose.fileName}" mezcla varias guías: ${formatAwbList(desglose)}.`,
    }
  }

  const detected = desglose.primaryAwb ?? detectedAwbs[0]
  const matched = findSorteoAwb(sorteo, detected)
  if (matched) {
    return {
      status: "matched",
      expectedAwb: matched,
      detectedAwbs,
      suggestedAwb: matched,
      message: `"${desglose.fileName}" asignado a la guía ${matched}.`,
    }
  }

  return {
    status: "unknown-awb",
    expectedAwb: null,
    detectedAwbs,
    suggestedAwb: null,
    message: `"${desglose.fileName}" es de la guía ${detected}, que no existe en el Sorteo cargado.`,
  }
}

export function excelTextEquals(a: string, b: string): boolean {
  return a.toLowerCase() === b.toLowerCase()
}

function lookupTracking(sorteo: SorteoDataset, tracking: string): SorteoRow | null {
  return sorteo.byTracking.get(tracking) ?? sorteo.byTrackingLower.get(tracking.toLowerCase()) ?? null
}

function sistemaValue(row: DesgloseRow, field: FieldKey): string {
  switch (field) {
    case "destino":
      return row.destino
    case "caja":
      return row.estatusCaja
    case "cn35":
      return row.cn35
    case "awb":
      return row.awb
  }
}

function buildCheck(field: FieldKey, row: DesgloseRow, sorteoRow: SorteoRow | null): FieldCheck {
  const sistema = sistemaValue(row, field)
  if (!sorteoRow) {
    return {
      field,
      label: FIELD_LABELS[field],
      sistemaValue: sistema,
      sorteoValue: null,
      match: null,
      whitespaceWarning: false,
    }
  }
  const sorteoValue = sorteoRow[field]
  const match = excelTextEquals(sorteoValue, sistema)
  const whitespaceWarning =
    !match && sorteoValue.trim().toLowerCase() === sistema.trim().toLowerCase()
  return { field, label: FIELD_LABELS[field], sistemaValue: sistema, sorteoValue, match, whitespaceWarning }
}

function describeCheck(check: FieldCheck): string {
  const base = `${check.label}: sistema "${check.sistemaValue}" vs sorteo "${check.sorteoValue ?? ""}"`
  if (check.whitespaceWarning) return `${base} (solo difieren espacios)`
  if (
    check.field === "awb" &&
    check.match === false &&
    check.sorteoValue !== null &&
    awbKey(check.sorteoValue) === awbKey(check.sistemaValue)
  ) {
    return `${base} (misma guía, difiere el guion o espacios)`
  }
  return base
}

function emptyStats(): Record<FieldKey, FieldStat> {
  return {
    destino: { ok: 0, mismatch: 0, na: 0 },
    caja: { ok: 0, mismatch: 0, na: 0 },
    cn35: { ok: 0, mismatch: 0, na: 0 },
    awb: { ok: 0, mismatch: 0, na: 0 },
  }
}

export function reconcileGuide(
  sorteo: SorteoDataset,
  desglose: DesgloseDataset,
  targetAwb: string,
): ReconciliationResult {
  const awb = findSorteoAwb(sorteo, targetAwb) ?? targetAwb.trim()
  const expectedRows = sorteo.rowsByAwb.get(awb) ?? []
  const fieldStats = emptyStats()

  const seen = new Set<string>()
  const duplicateSet = new Set<string>()
  const duplicateTrackingsInDesglose: string[] = []

  const rows: ReconciledRow[] = desglose.rows.map((row) => {
    const sorteoRow = lookupTracking(sorteo, row.tracking)
    const foundInSorteo = sorteoRow !== null

    const key = row.tracking.toLowerCase()
    const isDuplicateInDesglose = seen.has(key)
    seen.add(key)
    if (isDuplicateInDesglose && !duplicateSet.has(key)) {
      duplicateSet.add(key)
      duplicateTrackingsInDesglose.push(row.tracking)
    }

    const checks = {
      destino: buildCheck("destino", row, sorteoRow),
      caja: buildCheck("caja", row, sorteoRow),
      cn35: buildCheck("cn35", row, sorteoRow),
      awb: buildCheck("awb", row, sorteoRow),
    }

    const mismatchFields: FieldKey[] = []
    for (const field of FIELD_ORDER) {
      const c = checks[field]
      if (c.match === null) fieldStats[field].na++
      else if (c.match) fieldStats[field].ok++
      else {
        fieldStats[field].mismatch++
        mismatchFields.push(field)
      }
    }

    let status: RowReconciliationStatus = "ok"
    if (!foundInSorteo) status = "not-in-sorteo"
    else if (mismatchFields.length > 0) status = "mismatch"
    else if (isDuplicateInDesglose) status = "duplicate-in-desglose"

    const reasons: string[] = []
    if (!foundInSorteo) reasons.push("Tracking no encontrado en Sorteo (#N/A)")
    for (const field of mismatchFields) reasons.push(describeCheck(checks[field]))
    if (isDuplicateInDesglose) reasons.push("Tracking duplicado en el desglose")

    return {
      row,
      foundInSorteo,
      isDuplicateInDesglose,
      status,
      checks,
      mismatchFields,
      reasonSummary: reasons.join("; "),
    }
  })

  const missingFromDesglose: MissingFromDesgloseItem[] = []
  const missingSeen = new Set<string>()
  for (const sorteoRow of expectedRows) {
    const key = sorteoRow.tracking.toLowerCase()
    if (!seen.has(key) && !missingSeen.has(key)) {
      missingSeen.add(key)
      missingFromDesglose.push({ sorteoRow })
    }
  }

  const issueRows = rows.filter((r) => r.status !== "ok")
  const okRows = rows.length - issueRows.length
  const mismatchRows = rows.filter((r) => r.foundInSorteo && r.mismatchFields.length > 0).length
  const notInSorteoRows = rows.filter((r) => !r.foundInSorteo).length
  const duplicateInDesgloseCount = rows.filter((r) => r.isDuplicateInDesglose).length
  const hasMixedAwbsWarning = desglose.hasMixedAwbs

  const summary = {
    expectedInSorteo: expectedRows.length,
    totalInDesglose: rows.length,
    okRows,
    mismatchRows,
    notInSorteoRows,
    missingFromDesgloseCount: missingFromDesglose.length,
    duplicateInDesgloseCount,
    fieldStats,
  }

  const cuadrada =
    mismatchRows === 0 &&
    notInSorteoRows === 0 &&
    missingFromDesglose.length === 0 &&
    duplicateInDesgloseCount === 0 &&
    !hasMixedAwbsWarning &&
    rows.length > 0

  return {
    awb,
    status: cuadrada ? "cuadrada" : "con-diferencias",
    desglose,
    summary,
    rows,
    issueRows,
    missingFromDesglose,
    duplicateTrackingsInDesglose,
    hasMixedAwbsWarning,
  }
}

export function buildIncidentReportText(result: ReconciliationResult): string {
  const s = result.summary
  const lines: string[] = []
  const statusText = result.status === "cuadrada" ? "✅ CUADRADA" : "⚠️ CON DIFERENCIAS"
  lines.push(`Guía ${result.awb} — ${statusText}`)
  lines.push(`Archivo: ${result.desglose.fileName}`)
  lines.push("")
  lines.push(`Esperados en Sorteo: ${s.expectedInSorteo}`)
  lines.push(`En desglose: ${s.totalInDesglose}`)
  lines.push(`Correctos: ${s.okRows}`)
  if (s.mismatchRows) lines.push(`Con diferencias: ${s.mismatchRows}`)
  if (s.notInSorteoRows) lines.push(`No encontrados en Sorteo (#N/A): ${s.notInSorteoRows}`)
  if (s.missingFromDesgloseCount) lines.push(`Faltan en desglose: ${s.missingFromDesgloseCount}`)
  if (s.duplicateInDesgloseCount) lines.push(`Duplicados en desglose: ${s.duplicateInDesgloseCount}`)
  if (result.hasMixedAwbsWarning) {
    lines.push(`Atención: el desglose mezcla guías (${formatAwbList(result.desglose)})`)
  }

  if (result.status === "cuadrada") return lines.join("\n")

  const mismatches = result.rows.filter((r) => r.foundInSorteo && r.mismatchFields.length > 0)
  if (mismatches.length) {
    lines.push("", `DIFERENCIAS (${mismatches.length}):`)
    for (const r of mismatches) {
      const parts = r.mismatchFields.map((f) => describeCheck(r.checks[f]))
      lines.push(`• ${r.row.tracking} — ${parts.join("; ")}`)
    }
  }

  const notFound = result.rows.filter((r) => !r.foundInSorteo)
  if (notFound.length) {
    lines.push("", `NO ENCONTRADOS EN SORTEO (#N/A) (${notFound.length}):`)
    for (const r of notFound) lines.push(`• ${r.row.tracking}`)
  }

  if (result.missingFromDesglose.length) {
    lines.push("", `FALTAN EN DESGLOSE (${result.missingFromDesglose.length}):`)
    for (const m of result.missingFromDesglose) {
      const extra = [m.sorteoRow.cn35, m.sorteoRow.destino].filter((x) => x.trim()).join(" · ")
      lines.push(`• ${m.sorteoRow.tracking}${extra ? ` (${extra})` : ""}`)
    }
  }

  if (result.duplicateTrackingsInDesglose.length) {
    lines.push("", `DUPLICADOS EN DESGLOSE (${result.duplicateTrackingsInDesglose.length}):`)
    for (const t of result.duplicateTrackingsInDesglose) lines.push(`• ${t}`)
  }

  return lines.join("\n")
}

export function buildErrorTrackingsList(result: ReconciliationResult): string {
  const seen = new Set<string>()
  const out: string[] = []
  const add = (t: string) => {
    const k = t.toLowerCase()
    if (t.trim() && !seen.has(k)) {
      seen.add(k)
      out.push(t)
    }
  }
  for (const r of result.issueRows) add(r.row.tracking)
  for (const m of result.missingFromDesglose) add(m.sorteoRow.tracking)
  return out.join("\n")
}
