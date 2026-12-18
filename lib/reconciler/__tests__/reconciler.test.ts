import { readFileSync } from "node:fs"

import ExcelJS from "exceljs"
import JSZip from "jszip"
import { beforeAll, describe, expect, it } from "vitest"

import {
  buildErrorTrackingsList,
  buildIncidentReportText,
  buildSquaredGuideBuffer,
  exportAllSquaredZip,
  matchDesgloseToSorteo,
  parseDesgloseBuffer,
  parseSorteoBuffer,
  reconcileGuide,
  verifyDesgloseForAwb,
  type DesgloseDataset,
  type DesgloseRow,
  type SorteoDataset,
} from "../index"

const ATT = "/Users/paulo/.t3/userdata/attachments/5cb285a6-a68f-4892-940f-29ec63031e49"
const SORTEO_PATH = `${ATT}-b5b60d0e-d08d-4312-baaf-81c59cd5280c-xlsx.xlsx`
const OP351_PATH = `${ATT}-19b4b711-71cb-48ce-914c-05172db61a67-xlsx.xlsx`
const OP362_PATH = `${ATT}-32e17c10-f6c8-4810-8eca-5acfcf87879e-xls.xls`

const SORTEO_NAME = "LY SORTEO 16 dic.xlsx"
const OP351_NAME = "Desglose_trackings_CN35_op351_2026-12-17_1840.xlsx"
const OP362_NAME = "Desglose_trackings_CN35_op362_2026-12-18_1329.xls"

const AWB_A = "873-20720033"
const AWB_B = "729-96188503"

function readAb(path: string): ArrayBuffer {
  const buf = readFileSync(path)
  return buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength) as ArrayBuffer
}

function toAb(data: ArrayBuffer | Uint8Array): ArrayBuffer {
  if (data instanceof ArrayBuffer) return data
  const c = new Uint8Array(data.byteLength)
  c.set(data)
  return c.buffer
}

function desgloseFromSorteo(sorteo: SorteoDataset, awb: string, fileName = "Desglose_test.xlsx"): DesgloseDataset {
  const rows: DesgloseRow[] = (sorteo.rowsByAwb.get(awb) ?? []).map((r, i) => ({
    rowNumber: i + 3,
    index: String(i + 1),
    cn35: r.cn35,
    awb: r.awb,
    tracking: r.tracking,
    destino: r.destino,
    estatusCaja: r.caja,
  }))
  return withRows(
    {
      fileName,
      sourceFormat: "xlsx",
      titleRow: "Desglose de prueba",
      headers: ["#", "CN35", "AWB (Guía)", "Tracking", "Destino", "Estatus caja"],
      awbsFound: [],
      awbCounts: {},
      primaryAwb: null,
      hasMixedAwbs: false,
      rows: [],
    },
    rows,
  )
}

function withRows(base: DesgloseDataset, rows: DesgloseRow[]): DesgloseDataset {
  const awbCounts: Record<string, number> = {}
  const awbsFound: string[] = []
  for (const r of rows) {
    const a = r.awb.trim()
    if (!a) continue
    if (!(a in awbCounts)) awbsFound.push(a)
    awbCounts[a] = (awbCounts[a] ?? 0) + 1
  }
  const primaryAwb = awbsFound.reduce<string | null>(
    (best, a) => (best === null || awbCounts[a] > awbCounts[best] ? a : best),
    null,
  )
  return { ...base, rows, awbCounts, awbsFound, primaryAwb, hasMixedAwbs: awbsFound.length > 1 }
}

let sorteo: SorteoDataset
let op351: DesgloseDataset
let op362: DesgloseDataset

beforeAll(async () => {
  sorteo = await parseSorteoBuffer(readAb(SORTEO_PATH), SORTEO_NAME)
  op351 = await parseDesgloseBuffer(readAb(OP351_PATH), OP351_NAME)
  op362 = await parseDesgloseBuffer(readAb(OP362_PATH), OP362_NAME)
}, 60_000)

describe("parseSorteoBuffer", () => {
  it("parses the prepared LY SORTEO file (duplicated tracking column, trailing formula rows)", () => {
    expect(sorteo.sheetName).toBe("Hoja1")
    expect(sorteo.hadDuplicatedTrackingCol).toBe(true)
    expect(sorteo.totalRows).toBe(956)
    expect(sorteo.awbGroups.map((g) => [g.awb, g.expectedCount])).toEqual([
      [AWB_A, 434],
      [AWB_B, 522],
    ])
    expect(sorteo.rowsByAwb.get(AWB_A)).toHaveLength(434)
    expect(sorteo.rowsByAwb.get(AWB_B)).toHaveLength(522)
    const all = [...sorteo.rowsByAwb.values()].flat()
    expect(Math.max(...all.map((r) => r.rowNumber))).toBe(957)
    expect(all[0]).toMatchObject({
      rowNumber: 2,
      tracking: "MMXQP053205615E",
      awb: AWB_A,
      cn35: "CSC394317297179",
      caja: "CAJA ABIERTA",
      destino: "qualitypost",
    })
    expect(sorteo.byTracking.get("MMXQP053205615E")?.awb).toBe(AWB_A)
    expect(sorteo.byTrackingLower.get("mmxqp053205615e")?.awb).toBe(AWB_A)
    const gB = sorteo.awbGroups[1]
    expect(gB.destinations["Cainiao MX"]).toBeGreaterThan(0)
    expect(gB.cn35Count).toBeGreaterThan(0)
  })

  it("parses a raw Sorteo (no duplicated column A) identically", async () => {
    const wb = new ExcelJS.Workbook()
    const ws = wb.addWorksheet("Sorteo")
    ws.addRow(["AWB", "CN35", "TRACKING NUMBER", "CAJA", "DESTINO"])
    const all = [...sorteo.rowsByAwb.values()].flat().sort((a, b) => a.rowNumber - b.rowNumber)
    for (const r of all) ws.addRow([r.awb, r.cn35, r.tracking, r.caja, r.destino])
    for (let i = 0; i < 20; i++) ws.addRow([null, null, null, { formula: 'IF(A1="","","x")', result: "" }, null])
    const raw = await parseSorteoBuffer(toAb(await wb.xlsx.writeBuffer()), "raw.xlsx")

    expect(raw.hadDuplicatedTrackingCol).toBe(false)
    expect(raw.totalRows).toBe(sorteo.totalRows)
    expect(raw.uniqueTrackingCount).toBe(sorteo.uniqueTrackingCount)
    expect(raw.awbGroups).toEqual(sorteo.awbGroups)
    const strip = (rows: typeof all) =>
      rows.map(({ awb, cn35, tracking, caja, destino }) => ({ awb, cn35, tracking, caja, destino }))
    const rawAll = [...raw.rowsByAwb.values()].flat().sort((a, b) => a.rowNumber - b.rowNumber)
    expect(strip(rawAll)).toEqual(strip(all))
  })

  it("throws Spanish errors for invalid files and missing columns", async () => {
    await expect(parseSorteoBuffer(new TextEncoder().encode("hola").buffer as ArrayBuffer, "x.xlsx")).rejects.toThrow(
      /no es un archivo Excel válido/,
    )
    const wb = new ExcelJS.Workbook()
    wb.addWorksheet("S").addRow(["AWB", "CN35", "TRACKING NUMBER"])
    await expect(parseSorteoBuffer(toAb(await wb.xlsx.writeBuffer()), "s.xlsx")).rejects.toThrow(
      /faltan columnas obligatorias: CAJA, DESTINO/,
    )
  })
})

describe("parseDesgloseBuffer", () => {
  it("parses the standard .xlsx desglose (op351)", () => {
    expect(op351.sourceFormat).toBe("xlsx")
    expect(op351.titleRow).toContain("434 trackings")
    expect(op351.headers).toEqual(["#", "CN35", "AWB (Guía)", "Tracking", "Destino", "Estatus caja"])
    expect(op351.rows).toHaveLength(434)
    expect(op351.rows[0]).toMatchObject({
      rowNumber: 3,
      index: "1",
      cn35: "CSC000470062218",
      awb: AWB_A,
      tracking: "MMXQP053245760E",
      destino: "qualitypost",
      estatusCaja: "CAJA ABIERTA",
    })
    expect(op351.awbsFound).toEqual([AWB_A])
    expect(op351.primaryAwb).toBe(AWB_A)
    expect(op351.hasMixedAwbs).toBe(false)
  })

  it("parses the HTML-disguised .xls desglose (op362)", () => {
    expect(op362.sourceFormat).toBe("html-xls")
    expect(op362.rows).toHaveLength(1254)
    expect(op362.titleRow).toContain("1254 trackings")
    expect(op362.headers).toEqual(["#", "CN35", "AWB (Guía)", "Tracking", "Destino", "Estatus caja"])
    expect(op362.primaryAwb).toBe("992-20924433")
    expect(op362.rows[0]).toMatchObject({
      index: "1",
      cn35: "CTRLAX20261215158041",
      tracking: "MMXQP053399810E",
      destino: "Cainiao MX",
    })
    expect(op362.rows[1253].tracking).toBe("MMXQP053543984E")
  })

  it("rejects files that are not a desglose", async () => {
    const html = "<html><body><table><tr><td>Hola</td></tr></table></body></html>"
    await expect(parseDesgloseBuffer(new TextEncoder().encode(html).buffer as ArrayBuffer, "x.xls")).rejects.toThrow(
      /no parece un Desglose/,
    )
    await expect(
      parseDesgloseBuffer(new TextEncoder().encode("plain text").buffer as ArrayBuffer, "x.xls"),
    ).rejects.toThrow(/no parece un archivo de Desglose/)
  })

  it("preserves exact strings (leading zeros, trailing spaces) from HTML", async () => {
    const html =
      "\ufeff<html><body><table><tr><td colspan=\"6\">Titulo</td></tr>" +
      "<tr><th>#</th><th>CN35</th><th>AWB (Guía)</th><th>Tracking</th><th>Destino</th><th>Estatus caja</th></tr>" +
      "<tr><td>1</td><td>000123</td><td>001-0001</td><td>00987654321</td><td>qualitypost </td><td>CAJA ABIERTA</td></tr>" +
      "</table></body></html>"
    const d = await parseDesgloseBuffer(new TextEncoder().encode(html).buffer as ArrayBuffer, "t.xls")
    expect(d.titleRow).toBe("Titulo")
    expect(d.rows[0]).toMatchObject({ cn35: "000123", awb: "001-0001", tracking: "00987654321", destino: "qualitypost " })
  })
})

describe("file ↔ AWB matching", () => {
  it("matches op351 to 873-20720033", () => {
    expect(verifyDesgloseForAwb(op351, AWB_A, sorteo).status).toBe("matched")
    const m = matchDesgloseToSorteo(op351, sorteo)
    expect(m).toMatchObject({ status: "matched", expectedAwb: AWB_A, suggestedAwb: AWB_A })
  })

  it("flags op362 as unknown-awb against LY SORTEO", () => {
    const v = verifyDesgloseForAwb(op362, AWB_A, sorteo)
    expect(v.status).toBe("unknown-awb")
    expect(v.detectedAwbs).toEqual(["992-20924433"])
    expect(v.message).toMatch(/no existe en el Sorteo/)
    expect(matchDesgloseToSorteo(op362, sorteo).status).toBe("unknown-awb")
  })

  it("detects wrong-awb with a suggestion", () => {
    const v = verifyDesgloseForAwb(op351, AWB_B, sorteo)
    expect(v).toMatchObject({ status: "wrong-awb", expectedAwb: AWB_B, suggestedAwb: AWB_A })
    expect(v.message).toContain(AWB_A)
  })

  it("is case-insensitive and trims AWBs", () => {
    expect(verifyDesgloseForAwb(op351, ` ${AWB_A} `, sorteo).status).toBe("matched")
  })

  it("detects mixed AWBs and empty files", () => {
    const mixed = withRows(op351, [
      ...op351.rows.slice(0, 5),
      { ...op351.rows[5], awb: AWB_B },
    ])
    expect(mixed.hasMixedAwbs).toBe(true)
    const v = verifyDesgloseForAwb(mixed, AWB_A, sorteo)
    expect(v.status).toBe("mixed-awbs")
    expect(v.detectedAwbs).toEqual([AWB_A, AWB_B])
    expect(matchDesgloseToSorteo(mixed, sorteo).status).toBe("mixed-awbs")

    const empty = withRows(op351, [])
    expect(verifyDesgloseForAwb(empty, AWB_A, sorteo).status).toBe("empty-file")
    expect(matchDesgloseToSorteo(empty, sorteo).status).toBe("empty-file")
  })
})

describe("reconcileGuide", () => {
  it("reconciles op351 against 873-20720033 as cuadrada (434/434)", () => {
    const r = reconcileGuide(sorteo, op351, AWB_A)
    expect(r.status).toBe("cuadrada")
    expect(r.summary).toMatchObject({
      expectedInSorteo: 434,
      totalInDesglose: 434,
      okRows: 434,
      mismatchRows: 0,
      notInSorteoRows: 0,
      missingFromDesgloseCount: 0,
      duplicateInDesgloseCount: 0,
    })
    expect(r.issueRows).toHaveLength(0)
    expect(r.summary.fieldStats.destino).toEqual({ ok: 434, mismatch: 0, na: 0 })
    expect(buildErrorTrackingsList(r)).toBe("")
    expect(buildIncidentReportText(r)).toContain("CUADRADA")
  })

  it("uses Excel semantics: case-insensitive TRUE, trailing-space FALSE + whitespaceWarning", () => {
    const base = desgloseFromSorteo(sorteo, AWB_A)
    const rows = base.rows.map((r) => ({ ...r }))
    rows[0].destino = rows[0].destino.toUpperCase()
    rows[0].tracking = rows[0].tracking.toLowerCase()
    rows[1].destino = `${rows[1].destino} `
    const d = withRows(base, rows)
    const r = reconcileGuide(sorteo, d, AWB_A)

    const first = r.rows[0]
    expect(first.foundInSorteo).toBe(true)
    expect(first.checks.destino.match).toBe(true)
    expect(first.status).toBe("ok")

    const second = r.rows[1]
    expect(second.checks.destino).toMatchObject({ match: false, whitespaceWarning: true })
    expect(second.status).toBe("mismatch")
    expect(second.mismatchFields).toEqual(["destino"])
    expect(second.reasonSummary).toBe(
      `Destino: sistema "${rows[1].destino}" vs sorteo "${rows[1].destino.trim()}" (solo difieren espacios)`,
    )
    expect(r.summary.mismatchRows).toBe(1)
    expect(r.status).toBe("con-diferencias")
  })

  it("detects not-in-sorteo, missing-from-desglose, duplicates and builds reports", async () => {
    const base = desgloseFromSorteo(sorteo, AWB_A, "Desglose_x.xlsx")
    const rows = base.rows.map((r) => ({ ...r }))
    const removed = rows.splice(10, 2)
    rows[3] = { ...rows[3], tracking: "NOEXISTE123" }
    rows.push({ ...rows[0], rowNumber: 999, index: "999" })
    rows[5] = { ...rows[5], destino: "Cainiao MX", cn35: "OTRO" }
    const d = withRows(base, rows)
    const r = reconcileGuide(sorteo, d, AWB_A)

    expect(r.summary.notInSorteoRows).toBe(1)
    expect(r.summary.mismatchRows).toBe(1)
    expect(r.summary.duplicateInDesgloseCount).toBe(1)
    expect(r.summary.missingFromDesgloseCount).toBe(3)
    expect(r.duplicateTrackingsInDesglose).toEqual([rows[0].tracking])
    expect(r.missingFromDesglose.map((m) => m.sorteoRow.tracking)).toEqual(
      expect.arrayContaining(removed.map((x) => x.tracking)),
    )
    expect(r.status).toBe("con-diferencias")

    const na = r.rows[3]
    expect(na.status).toBe("not-in-sorteo")
    expect(na.checks.cn35).toMatchObject({ match: null, sorteoValue: null })
    expect(na.reasonSummary).toBe("Tracking no encontrado en Sorteo (#N/A)")
    expect(r.rows[rows.length - 1]).toMatchObject({ isDuplicateInDesglose: true, status: "duplicate-in-desglose" })
    expect(r.rows[rows.length - 1].reasonSummary).toBe("Tracking duplicado en el desglose")
    expect(r.rows[0].isDuplicateInDesglose).toBe(false)
    expect(r.rows[5].mismatchFields).toEqual(["destino", "cn35"])
    expect(r.rows[5].reasonSummary).toContain('Destino: sistema "Cainiao MX" vs sorteo "qualitypost"')
    expect(r.summary.fieldStats.cn35.na).toBe(1)

    const report = buildIncidentReportText(r)
    expect(report).toContain(`Guía ${AWB_A} — ⚠️ CON DIFERENCIAS`)
    expect(report).toContain("DIFERENCIAS (1):")
    expect(report).toContain("NO ENCONTRADOS EN SORTEO (#N/A) (1):")
    expect(report).toContain("• NOEXISTE123")
    expect(report).toContain("FALTAN EN DESGLOSE (3):")
    expect(report).toContain("DUPLICADOS EN DESGLOSE (1):")

    const list = buildErrorTrackingsList(r).split("\n")
    expect(new Set(list).size).toBe(list.length)
    expect(list).toHaveLength(3 + 3)
    expect(list).toContain("NOEXISTE123")
  })

  it("mixed-AWB desglose is never cuadrada", () => {
    const base = desgloseFromSorteo(sorteo, AWB_A)
    const extra = desgloseFromSorteo(sorteo, AWB_B).rows.slice(0, 1)
    const r = reconcileGuide(sorteo, withRows(base, [...base.rows, ...extra]), AWB_A)
    expect(r.hasMixedAwbsWarning).toBe(true)
    expect(r.status).toBe("con-diferencias")
  })
})

describe("export xlsx", () => {
  it("round-trips the squared guide (Option A layout)", async () => {
    const rows = op351.rows.map((r) => ({ ...r }))
    rows[1] = { ...rows[1], tracking: "NOEXISTE999" }
    rows[2] = { ...rows[2], destino: "Cainiao MX" }
    const d = withRows(op351, rows)
    const result = reconcileGuide(sorteo, d, AWB_A)
    const { buffer, fileName } = await buildSquaredGuideBuffer(result)
    expect(fileName).toBe("Desglose_trackings_CN35_op351_2026-12-17_1840_cuadrado.xlsx")

    const wb = new ExcelJS.Workbook()
    await wb.xlsx.load(buffer)
    const ws = wb.worksheets[0]
    expect(ws.name).toBe(`Desglose_${AWB_A}`)
    expect(ws.name.length).toBeLessThanOrEqual(31)

    expect(ws.getCell("A1").value).toBe(op351.titleRow)
    expect(ws.model.merges).toContain("A1:F1")
    expect(ws.getCell("A1").font?.bold).toBe(true)

    expect(["A", "B", "C", "D", "E", "F"].map((c) => ws.getCell(`${c}2`).value)).toEqual(op351.headers)
    expect((ws.getCell("A2").fill as ExcelJS.FillPattern).fgColor?.argb).toBe("FF1E5B36")
    for (const c of ["G", "H", "I", "J", "K", "L", "M", "N"]) expect(ws.getCell(`${c}2`).value ?? null).toBeNull()

    const lastRow = rows.length + 2
    expect(ws.autoFilter).toEqual(`A2:N${lastRow}`)

    expect(ws.getCell("A3").value).toBe(1)
    expect(ws.getCell("B3").value).toBe("CSC000470062218")
    expect(ws.getCell("B3").numFmt).toBe("@")
    expect(ws.getCell("D3").numFmt).toBe("@")
    expect(ws.getCell("G3").value).toBe("qualitypost")
    expect(ws.getCell("H3").value).toMatchObject({ formula: "G3=E3", result: true })
    expect(ws.getCell("J3").value).toMatchObject({ formula: "I3=F3", result: true })
    expect(ws.getCell("L3").value).toMatchObject({ formula: "K3=B3", result: true })
    expect(ws.getCell("N3").value).toMatchObject({ formula: "M3=C3", result: true })
    expect(ws.getCell("K3").numFmt).toBe("@")
    expect(ws.getCell("M3").numFmt).toBe("@")

    expect(ws.getCell("D4").value).toBe("NOEXISTE999")
    for (const c of ["G", "I", "K", "M"]) {
      expect(ws.getCell(`${c}4`).value).toMatchObject({ formula: "NA()", result: { error: "#N/A" } })
    }
    expect(ws.getCell("H4").value).toMatchObject({ formula: "G4=E4", result: { error: "#N/A" } })
    expect(ws.getCell("N4").value).toMatchObject({ formula: "M4=C4", result: { error: "#N/A" } })
    expect((ws.getCell("H4").fill as ExcelJS.FillPattern).fgColor?.argb).toBe("FFFEE2E2")

    expect(ws.getCell("H5").value).toMatchObject({ formula: "G5=E5" })
    const rawZip = await JSZip.loadAsync(buffer)
    const sheetXml = await rawZip.file("xl/worksheets/sheet1.xml")!.async("string")
    expect(sheetXml).toMatch(/<c r="H5"[^>]*t="b"[^>]*><f>G5=E5<\/f><v>0<\/v><\/c>/)
    expect((ws.getCell("H5").fill as ExcelJS.FillPattern).fgColor?.argb).toBe("FFFEE2E2")
    expect((ws.getCell("G5").fill as ExcelJS.FillPattern).fgColor?.argb).toBe("FFFEE2E2")
    expect(ws.getCell("H5").font?.color?.argb).toBe("FF991B1B")
    expect(ws.getCell("J5").fill?.type === "pattern" && (ws.getCell("J5").fill as ExcelJS.FillPattern).fgColor?.argb).not.toBe(
      "FFFEE2E2",
    )
  })

  it("zips all squared guides", async () => {
    const r1 = reconcileGuide(sorteo, op351, AWB_A)
    const r2 = reconcileGuide(sorteo, desgloseFromSorteo(sorteo, AWB_B, "Desglose_B.xls"), AWB_B)
    const { blob, fileName } = await exportAllSquaredZip([r1, r2], SORTEO_NAME)
    expect(fileName).toBe("LY SORTEO 16 dic_guias_cuadradas.zip")
    const zip = await JSZip.loadAsync(await blob.arrayBuffer())
    expect(Object.keys(zip.files).sort()).toEqual([
      "Desglose_B_cuadrado.xlsx",
      "Desglose_trackings_CN35_op351_2026-12-17_1840_cuadrado.xlsx",
    ])
  })
})
