import { stripExcelExtension } from "./cell-utils"
import type { ReconciliationResult, SorteoDataset } from "./types"

export type SummaryCardGuideState = "cuadrada" | "con-diferencias" | "pendiente"

export type SummaryCardStatus = "cuadrado-100" | "con-diferencias" | "parcial"

export interface SummaryCardGuideItem {
  awb: string
  expectedCount: number
  loadedCount: number
  okRows: number
  issueCount: number
  missingCount: number
  state: SummaryCardGuideState
  percent: number
}

export interface SummaryCardDestination {
  name: string
  count: number
  share: number
}

export interface SummaryCardData {
  fileName: string
  generatedAt: Date
  allSquared: boolean
  status: SummaryCardStatus
  totalGuides: number
  loadedGuides: number
  squaredGuides: number
  guidesWithIssues: number
  pendingGuides: number
  totalExpectedTrackings: number
  validatedTrackings: number
  totalLoadedTrackings: number
  totalTrueChecks: number
  totalPossibleChecks: number
  totalDiscrepancies: number
  overallPercent: number
  guides: SummaryCardGuideItem[]
  destinations: SummaryCardDestination[]
}

const PARTIAL_CAP = 99.9

function roundOne(value: number) {
  return Math.round(value * 10) / 10
}

function partialPercent(part: number, whole: number) {
  if (whole <= 0 || part <= 0) return 0
  return Math.min(PARTIAL_CAP, roundOne((part / whole) * 100))
}

function buildGuideItem(
  awb: string,
  expectedCount: number,
  result: ReconciliationResult | undefined
): SummaryCardGuideItem {
  if (!result) {
    return {
      awb,
      expectedCount,
      loadedCount: 0,
      okRows: 0,
      issueCount: 0,
      missingCount: 0,
      state: "pendiente",
      percent: 0,
    }
  }
  const loadedCount = result.summary.totalInDesglose
  const okRows = result.summary.okRows
  const state = result.status
  return {
    awb,
    expectedCount,
    loadedCount,
    okRows,
    issueCount: result.issueRows.length,
    missingCount: result.missingFromDesglose.length,
    state,
    percent:
      state === "cuadrada"
        ? 100
        : partialPercent(okRows, Math.max(expectedCount, loadedCount)),
  }
}

export function buildSummaryCardData(
  sorteo: SorteoDataset,
  results: Record<string, ReconciliationResult>,
  generatedAt: Date = new Date()
): SummaryCardData {
  const guides = sorteo.awbGroups.map((group) =>
    buildGuideItem(group.awb, group.expectedCount, results[group.awb])
  )

  let validatedTrackings = 0
  let totalLoadedTrackings = 0
  let totalTrueChecks = 0
  let totalPossibleChecks = 0
  let totalDiscrepancies = 0

  for (const group of sorteo.awbGroups) {
    const result = results[group.awb]
    if (!result) continue
    const { summary } = result
    const stats = summary.fieldStats
    validatedTrackings += summary.okRows
    totalLoadedTrackings += summary.totalInDesglose
    totalTrueChecks +=
      stats.destino.ok + stats.caja.ok + stats.cn35.ok + stats.awb.ok
    totalPossibleChecks += summary.totalInDesglose * 4
    totalDiscrepancies +=
      result.issueRows.length + result.missingFromDesglose.length
  }

  const totalGuides = guides.length
  const loadedGuides = guides.filter((g) => g.state !== "pendiente").length
  const squaredGuides = guides.filter((g) => g.state === "cuadrada").length
  const guidesWithIssues = guides.filter(
    (g) => g.state === "con-diferencias"
  ).length
  const pendingGuides = totalGuides - loadedGuides
  const allSquared = totalGuides > 0 && squaredGuides === totalGuides

  const status: SummaryCardStatus = allSquared
    ? "cuadrado-100"
    : guidesWithIssues > 0
      ? "con-diferencias"
      : "parcial"

  const totalExpectedTrackings = sorteo.totalRows
  const overallPercent = allSquared
    ? 100
    : partialPercent(
        validatedTrackings,
        Math.max(totalExpectedTrackings, totalLoadedTrackings)
      )

  const destinationTotals = new Map<string, number>()
  for (const group of sorteo.awbGroups) {
    for (const [name, count] of Object.entries(group.destinations)) {
      const key = name.trim() || "Sin destino"
      destinationTotals.set(key, (destinationTotals.get(key) ?? 0) + count)
    }
  }
  const destinationSum = [...destinationTotals.values()].reduce(
    (acc, n) => acc + n,
    0
  )
  const destinations: SummaryCardDestination[] = [
    ...destinationTotals.entries(),
  ]
    .sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]))
    .map(([name, count]) => ({
      name,
      count,
      share: destinationSum > 0 ? roundOne((count / destinationSum) * 100) : 0,
    }))

  return {
    fileName: sorteo.fileName,
    generatedAt,
    allSquared,
    status,
    totalGuides,
    loadedGuides,
    squaredGuides,
    guidesWithIssues,
    pendingGuides,
    totalExpectedTrackings,
    validatedTrackings,
    totalLoadedTrackings,
    totalTrueChecks,
    totalPossibleChecks,
    totalDiscrepancies,
    overallPercent,
    guides,
    destinations,
  }
}

export function summaryImageFileName(sorteoFileName: string): string {
  const stem = stripExcelExtension(sorteoFileName).trim() || "sorteo"
  return `${stem}_resumen.png`
}
