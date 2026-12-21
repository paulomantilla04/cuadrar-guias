import { readFileSync } from "node:fs"

import ExcelJS from "exceljs"
import JSZip from "jszip"
import { beforeAll, describe, expect, it } from "vitest"

import {
  MissingColumnsError,
  buildErrorTrackingsList,
  buildIncidentReportText,
  buildSquaredGuideBuffer,
  buildSummaryCardData,
  exportAllSquaredZip,
  matchDesgloseToSorteo,
  parseDesgloseBuffer,
  parseSorteoBuffer,
  reconcileGuide,
  summaryImageFileName,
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

  it("embeds the full Sorteo sheet and live VLOOKUP formulas when sorteo is provided", async () => {
    const rows = op351.rows.slice(0, 3).map((r) => ({ ...r }))
    rows[1] = { ...rows[1], tracking: "NOEXISTE999" }
    const result = reconcileGuide(sorteo, withRows(op351, rows), AWB_A)

    const { buffer } = await buildSquaredGuideBuffer(result, sorteo)
    const wb = new ExcelJS.Workbook()
    await wb.xlsx.load(buffer)

    expect(wb.worksheets.map((s) => s.name)).toEqual([`Desglose_${AWB_A}`, "Sorteo"])
    const mainWs = wb.worksheets[0]
    const sorteoWs = wb.worksheets[1]

    expect(["A", "B", "C", "D", "E", "F"].map((c) => sorteoWs.getCell(`${c}1`).value)).toEqual([
      "TRACKING NUMBER",
      "AWB",
      "CN35",
      "TRACKING NUMBER",
      "CAJA",
      "DESTINO",
    ])
    expect(sorteoWs.rowCount).toBe(sorteo.totalRows + 1)

    expect(mainWs.getCell("G3").value).toMatchObject({
      formula: "VLOOKUP(D3,Sorteo!$A:$F,6,0)",
      result: "qualitypost",
    })
    expect(mainWs.getCell("I3").value).toMatchObject({
      formula: "VLOOKUP(D3,Sorteo!$A:$F,5,0)",
      result: "CAJA ABIERTA",
    })
    expect(mainWs.getCell("K3").value).toMatchObject({
      formula: "VLOOKUP(D3,Sorteo!$A:$F,3,0)",
      result: "CSC000470062218",
    })
    expect(mainWs.getCell("M3").value).toMatchObject({
      formula: "VLOOKUP(D3,Sorteo!$A:$F,2,0)",
      result: AWB_A,
    })
    expect(mainWs.getCell("G4").value).toMatchObject({
      formula: "VLOOKUP(D4,Sorteo!$A:$F,6,0)",
      result: { error: "#N/A" },
    })

    const { blob } = await exportAllSquaredZip([result], sorteo)
    const zip = await JSZip.loadAsync(await blob.arrayBuffer())
    const innerBuf = await zip.file("Desglose_trackings_CN35_op351_2026-12-17_1840_cuadrado.xlsx")!.async("arraybuffer")
    const innerWb = new ExcelJS.Workbook()
    await innerWb.xlsx.load(innerBuf)
    expect(innerWb.worksheets.map((s) => s.name)).toEqual([`Desglose_${AWB_A}`, "Sorteo"])
    expect(innerWb.worksheets[0].getCell("G3").value).toMatchObject({
      formula: "VLOOKUP(D3,Sorteo!$A:$F,6,0)",
      result: "qualitypost",
    })
  })
})

describe("LY SORTEO 16 dic (raw) + 873-20720033.xls", () => {
  const SORTEO16_PATH = `${ATT}-c9f24736-d6fe-4938-b576-f9b1d4b7fe86-xlsx.xlsx`
  const FRAMESET_PATH = `${ATT}-6720ef56-b7d5-433e-b261-b5f0ba7fb962-xls.xls`
  const FRAMESET_NAME = "873-20720033.xls"

  let sorteo16: SorteoDataset

  function excelWebSheet(rows: DesgloseRow[], encoding: "utf-8" | "windows-1252"): ArrayBuffer {
    const td = (v: string, cls = "xl65") => `<td class=${cls}\r\n  style='mso-number-format:"\\@"' x:str>${v.replace(/&/g, "&amp;")}</td>`
    const body = rows
      .map((r) => `<tr height=20 style='height:15.0pt'>\r\n  <td height=20 class=xl66 align=right style='height:15.0pt' x:num>${r.index}</td>\r\n  ${td(r.cn35)}\r\n  ${td(r.awb)}\r\n  ${td(r.tracking)}\r\n  ${td(r.destino)}\r\n  ${td(r.estatusCaja)}\r\n </tr>`)
      .join("\r\n")
    const html =
      `<html xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel">\r\n<head>\r\n` +
      `<meta http-equiv=Content-Type content="text/html; charset=${encoding}">\r\n<meta name=ProgId content=Excel.Sheet>\r\n` +
      `<link id=Main-File rel=Main-File href="../873-20720033.xls">\r\n</head>\r\n<body link="#0563C1" vlink="#954F72">\r\n` +
      `<table border=0 cellpadding=0 cellspacing=0 width=600 style='border-collapse:collapse;table-layout:fixed'>\r\n` +
      ` <col width=40><col width=120 span=5>\r\n` +
      ` <tr height=20><td colspan=6 height=20 class=xl67>Desglose de trackings — ${rows.length} trackings</td></tr>\r\n` +
      ` <tr height=20><td>#</td><td>CN35</td><td>AWB (Guía)</td><td>Tracking</td><td>Destino</td><td>Estatus caja</td></tr>\r\n` +
      body +
      `\r\n <![if supportMisalignedColumns]><tr height=0 style='display:none'><td width=40></td></tr><![endif]>\r\n</table>\r\n</body>\r\n</html>\r\n`
    if (encoding === "utf-8") return toAb(new TextEncoder().encode("﻿" + html))
    const bytes = new Uint8Array(html.length)
    for (let i = 0; i < html.length; i++) {
      const code = html.charCodeAt(i)
      bytes[i] = code === 0x2014 ? 0x97 : code
    }
    return bytes.buffer
  }

  beforeAll(async () => {
    sorteo16 = await parseSorteoBuffer(readAb(SORTEO16_PATH), SORTEO_NAME)
  }, 60_000)

  it("parses the raw LY SORTEO 16 dic.xlsx (no duplicated tracking column)", () => {
    expect(sorteo16.sheetName).toBe("Hoja1")
    expect(sorteo16.hadDuplicatedTrackingCol).toBe(false)
    expect(sorteo16.totalRows).toBe(956)
    expect(sorteo16.uniqueTrackingCount).toBe(956)
    expect(sorteo16.duplicateTrackings).toEqual([])
    expect(sorteo16.awbGroups.map((g) => [g.awb, g.expectedCount, g.cn35Count])).toEqual([
      [AWB_A, 434, 4],
      [AWB_B, 522, 4],
    ])
    expect(sorteo16.awbGroups[0].destinations).toEqual({ qualitypost: 434 })
    expect(sorteo16.awbGroups[1].destinations).toEqual({ "Cainiao MX": 466, qualitypost: 5, "J&T": 51 })
    const all = [...sorteo16.rowsByAwb.values()].flat()
    expect(all[0]).toMatchObject({
      rowNumber: 2,
      awb: AWB_A,
      cn35: "CSC394317297179",
      tracking: "MMXQP053205615E",
      caja: "CAJA ABIERTA",
      destino: "qualitypost",
    })
    expect(all[all.length - 1]).toMatchObject({ rowNumber: 957, awb: AWB_B, tracking: "ZH171910245MX" })
  })

  it("contains exactly the same rows as the prepared Sorteo", () => {
    const strip = (s: SorteoDataset) =>
      [...s.rowsByAwb.values()]
        .flat()
        .sort((a, b) => a.rowNumber - b.rowNumber)
        .map(({ rowNumber, awb, cn35, tracking, caja, destino }) => ({ rowNumber, awb, cn35, tracking, caja, destino }))
    expect(strip(sorteo16)).toEqual(strip(sorteo))
    expect(sorteo16.awbGroups).toEqual(sorteo.awbGroups)
  })

  it("explains that 873-20720033.xls is an empty Excel 'Página web' frameset", async () => {
    const bytes = readFileSync(FRAMESET_PATH)
    const text = bytes.toString("utf8")
    expect(text).toContain('<meta name="Excel Workbook Frameset">')
    expect(text).not.toMatch(/MMXQP|CSC\d|Tracking/)
    const outcome: unknown = await parseDesgloseBuffer(readAb(FRAMESET_PATH), FRAMESET_NAME).catch((e: unknown) => e)
    expect(outcome).toBeInstanceOf(Error)
    const err = outcome as Error
    expect(err.message).toContain(`"${FRAMESET_NAME}" es solo la portada de un Excel guardado como "Página web"`)
    expect(err.message).toContain('"873-20720033_archivos/sheet001.htm"')
    expect(err.message).toContain('carpeta "873-20720033_archivos"')
    expect(err.message).not.toMatch(/no parece un Desglose/)
  })

  it("matches, reconciles and exports op351 (873-20720033) against the new Sorteo", async () => {
    const m = matchDesgloseToSorteo(op351, sorteo16)
    expect(m).toMatchObject({ status: "matched", expectedAwb: AWB_A })
    expect(verifyDesgloseForAwb(op351, AWB_A, sorteo16).status).toBe("matched")
    expect(matchDesgloseToSorteo(op362, sorteo16).status).toBe("unknown-awb")
    const r = reconcileGuide(sorteo16, op351, AWB_A)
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
    const { buffer } = await buildSquaredGuideBuffer(r)
    const wb = new ExcelJS.Workbook()
    await wb.xlsx.load(buffer)
    const ws = wb.worksheets[0]
    expect(ws.name).toBe(`Desglose_${AWB_A}`)
    expect(ws.getCell("C3").value).toBe(AWB_A)
    expect(ws.getCell(`D${434 + 2}`).value).toBe(op351.rows[433].tracking)
  })

  it.each(["utf-8", "windows-1252"] as const)(
    "reads the companion sheet001.htm (%s) and reconciles it as cuadrada",
    async (encoding) => {
      const src = desgloseFromSorteo(sorteo16, AWB_A).rows
      src[0] = { ...src[0], cn35: "000470062218" }
      const d = await parseDesgloseBuffer(excelWebSheet(src, encoding), "sheet001.htm")
      expect(d.sourceFormat).toBe("html-xls")
      expect(d.titleRow).toBe("Desglose de trackings — 434 trackings")
      expect(d.headers).toEqual(["#", "CN35", "AWB (Guía)", "Tracking", "Destino", "Estatus caja"])
      expect(d.rows).toHaveLength(434)
      expect(d.rows[0]).toMatchObject({ index: "1", cn35: "000470062218", awb: AWB_A, tracking: "MMXQP053205615E" })
      expect(d.primaryAwb).toBe(AWB_A)
      expect(matchDesgloseToSorteo(d, sorteo16).status).toBe("matched")

      const fixed = withRows(d, d.rows.map((r, i) => (i === 0 ? { ...r, cn35: "CSC394317297179" } : r)))
      const r = reconcileGuide(sorteo16, fixed, AWB_A)
      expect(r.status).toBe("cuadrada")
      expect(r.summary.okRows).toBe(434)

      const withDiff = reconcileGuide(sorteo16, d, AWB_A)
      expect(withDiff.status).toBe("con-diferencias")
      expect(withDiff.issueRows.map((x) => x.mismatchFields)).toEqual([["cn35"]])

      const { buffer, fileName } = await buildSquaredGuideBuffer(r)
      expect(fileName).toBe("sheet001_cuadrado.xlsx")
      const wb = new ExcelJS.Workbook()
      await wb.xlsx.load(buffer)
      expect(wb.worksheets[0].getCell("A1").value).toBe("Desglose de trackings — 434 trackings")
    },
  )
})

describe("flexible headers and manual column mapping", () => {
  const AWB_A_XLSX_PATH = `${ATT}-7397f4a4-2ad6-42bd-8ad3-8c7cebfa4930-xlsx.xlsx`

  it('recognizes "Guía (AWB)" and other column variations automatically', async () => {
    const wb = new ExcelJS.Workbook()
    const ws = wb.addWorksheet("Desglose")
    ws.addRow(["excel_importado"])
    ws.addRow(["#", "Guía (AWB)", "CN35", "Tracking", "Estatus caja", "Destino"])
    ws.addRow([1, AWB_A, "CSC394317297179", "MMXQP053205615E", "CAJA ABIERTA", "qualitypost"])
    const buf = toAb(await wb.xlsx.writeBuffer())

    const parsed = await parseDesgloseBuffer(buf, "873-20720033.xlsx")
    expect(parsed.primaryAwb).toBe(AWB_A)
    expect(parsed.rows).toHaveLength(1)
    expect(parsed.rows[0]).toMatchObject({
      awb: AWB_A,
      cn35: "CSC394317297179",
      tracking: "MMXQP053205615E",
      estatusCaja: "CAJA ABIERTA",
      destino: "qualitypost",
    })
  })

  it("parses and reconciles the real reordered 873-20720033.xlsx as cuadrada", async () => {
    const d = await parseDesgloseBuffer(readAb(AWB_A_XLSX_PATH), "873-20720033.xlsx")
    expect(d.rows).toHaveLength(434)
    expect(d.primaryAwb).toBe(AWB_A)
    const r = reconcileGuide(sorteo, d, AWB_A)
    expect(r.status).toBe("cuadrada")
    expect(r.summary.okRows).toBe(434)
  })

  it("throws MissingColumnsError with preview context and recovers via overrides or custom aliases", async () => {
    const wb = new ExcelJS.Workbook()
    const ws = wb.addWorksheet("Hoja1")
    ws.addRow(["#", "CodigoReferencia", "Bolsa", "CodigoPaquete", "EstadoFinal", "Mensajeria"])
    ws.addRow([1, AWB_A, "CSC394317297179", "MMXQP053205615E", "CAJA ABIERTA", "qualitypost"])
    const buf = toAb(await wb.xlsx.writeBuffer())

    let caught: unknown = null
    try {
      await parseDesgloseBuffer(buf, "custom.xlsx")
    } catch (err) {
      caught = err
    }
    expect(caught).toBeInstanceOf(MissingColumnsError)
    const ctx = (caught as MissingColumnsError).context
    expect(ctx.kind).toBe("desglose")
    expect(ctx.headers).toEqual(["#", "CodigoReferencia", "Bolsa", "CodigoPaquete", "EstadoFinal", "Mensajeria"])
    expect(ctx.previewRows).toHaveLength(1)
    expect(ctx.missingFields).toEqual(["tracking", "cn35", "awb"])

    const withOverrides = await parseDesgloseBuffer(buf, "custom.xlsx", {
      headerRowIndex: ctx.headerRowIndex,
      columnOverrides: {
        index: 0,
        awb: 1,
        cn35: 2,
        tracking: 3,
        caja: 4,
        destino: 5,
      },
    })
    expect(withOverrides.primaryAwb).toBe(AWB_A)
    expect(withOverrides.rows[0].tracking).toBe("MMXQP053205615E")

    const withAliases = await parseDesgloseBuffer(buf, "custom.xlsx", {
      customAliases: {
        desglose: {
          codigoreferencia: "awb",
          bolsa: "cn35",
          codigopaquete: "tracking",
          estadofinal: "caja",
          mensajeria: "destino",
        },
      },
    })
    expect(withAliases.primaryAwb).toBe(AWB_A)
    expect(withAliases.rows[0].destino).toBe("qualitypost")
  })
})

describe("AWB hyphen and spacing tolerance", () => {
  const SORTEO_18_PATH = `${ATT}-eb934c29-183a-4da6-a3ad-a767ccebf5b6-xlsx.xlsx`

  it("matches desglose AWB with spaces instead of hyphen against LY SORTEO 18 dic", async () => {
    const sorteo18 = await parseSorteoBuffer(readAb(SORTEO_18_PATH), "LY SORTEO 18 dic.xlsx")
    expect(sorteo18.totalRows).toBe(4848)
    expect(sorteo18.awbGroups.find((g) => g.awb === "417-12847870")?.expectedCount).toBe(681)

    const base = desgloseFromSorteo(sorteo18, "417-12847870", "417-12847870.xls")
    const spaced = withRows(
      base,
      base.rows.map((r) => ({ ...r, awb: r.awb.replace("-", "  ") })),
    )

    expect(verifyDesgloseForAwb(spaced, "417-12847870", sorteo18).status).toBe("matched")
    const bulkMatch = matchDesgloseToSorteo(spaced, sorteo18)
    expect(bulkMatch.status).toBe("matched")
    expect(bulkMatch.expectedAwb).toBe("417-12847870")

    const reconciled = reconcileGuide(sorteo18, spaced, "417-12847870")
    expect(reconciled.status).toBe("cuadrada")
    expect(reconciled.summary.okRows).toBe(681)
    expect(reconciled.summary.fieldStats.destino.ok).toBe(681)
    expect(reconciled.summary.fieldStats.caja.ok).toBe(681)
    expect(reconciled.summary.fieldStats.cn35.ok).toBe(681)
    expect(reconciled.summary.fieldStats.awb.ok).toBe(681)
    expect(reconciled.issueRows).toHaveLength(0)

    const { buffer } = await buildSquaredGuideBuffer(reconciled)
    const wb = new ExcelJS.Workbook()
    await wb.xlsx.load(buffer)
    const ws = wb.worksheets[0]
    expect(ws.getCell("N3").value).toMatchObject({
      formula:
        'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(M3,"-","")," ",""),CHAR(160),"")=SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(C3,"-","")," ",""),CHAR(160),"")',
      result: true,
    })

    const wrongDigit = withRows(
      spaced,
      spaced.rows.map((r, i) => (i === 0 ? { ...r, awb: "417  12847879" } : r)),
    )
    const diff = reconcileGuide(sorteo18, wrongDigit, "417-12847870")
    expect(diff.status).toBe("con-diferencias")
    expect(diff.summary.fieldStats.awb.mismatch).toBe(1)
    expect(diff.issueRows[0].mismatchFields).toEqual(["awb"])
  })
})

describe("summary card", () => {
  const at = new Date("2026-12-18T18:30:00Z")

  function destinationTotals(s: SorteoDataset) {
    const totals: Record<string, number> = {}
    for (const g of s.awbGroups) {
      for (const [name, count] of Object.entries(g.destinations)) {
        const key = name.trim() || "Sin destino"
        totals[key] = (totals[key] ?? 0) + count
      }
    }
    return totals
  }

  it("builds a 100% squared card with TRUE checks and destination distribution", () => {
    const results = {
      [AWB_A]: reconcileGuide(sorteo, op351, AWB_A),
      [AWB_B]: reconcileGuide(sorteo, desgloseFromSorteo(sorteo, AWB_B), AWB_B),
    }
    const card = buildSummaryCardData(sorteo, results, at)

    expect(card).toMatchObject({
      fileName: SORTEO_NAME,
      generatedAt: at,
      allSquared: true,
      status: "cuadrado-100",
      totalGuides: 2,
      loadedGuides: 2,
      squaredGuides: 2,
      guidesWithIssues: 0,
      pendingGuides: 0,
      totalExpectedTrackings: 956,
      validatedTrackings: 956,
      totalLoadedTrackings: 956,
      totalTrueChecks: 956 * 4,
      totalPossibleChecks: 956 * 4,
      totalDiscrepancies: 0,
      overallPercent: 100,
    })
    expect(card.guides).toEqual([
      { awb: AWB_A, expectedCount: 434, loadedCount: 434, okRows: 434, issueCount: 0, missingCount: 0, state: "cuadrada", percent: 100 },
      { awb: AWB_B, expectedCount: 522, loadedCount: 522, okRows: 522, issueCount: 0, missingCount: 0, state: "cuadrada", percent: 100 },
    ])

    const totals = destinationTotals(sorteo)
    expect(card.destinations.map((d) => [d.name, d.count])).toEqual(
      Object.entries(totals).sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0])),
    )
    expect(card.destinations.reduce((acc, d) => acc + d.count, 0)).toBe(956)
    for (let i = 1; i < card.destinations.length; i++) {
      expect(card.destinations[i - 1].count).toBeGreaterThanOrEqual(card.destinations[i].count)
    }
    const shareSum = card.destinations.reduce((acc, d) => acc + d.share, 0)
    expect(shareSum).toBeGreaterThan(99.5)
    expect(shareSum).toBeLessThan(100.5)
    expect(card.destinations[0].share).toBeCloseTo((card.destinations[0].count / 956) * 100, 1)
  })

  it("builds a partial card when guides are pending", () => {
    const card = buildSummaryCardData(sorteo, { [AWB_A]: reconcileGuide(sorteo, op351, AWB_A) }, at)

    expect(card.allSquared).toBe(false)
    expect(card.status).toBe("parcial")
    expect(card).toMatchObject({ loadedGuides: 1, squaredGuides: 1, pendingGuides: 1, guidesWithIssues: 0 })
    expect(card.validatedTrackings).toBe(434)
    expect(card.totalTrueChecks).toBe(434 * 4)
    expect(card.totalPossibleChecks).toBe(434 * 4)
    expect(card.totalDiscrepancies).toBe(0)
    expect(card.overallPercent).toBe(Math.round((434 / 956) * 1000) / 10)
    expect(card.overallPercent).toBeLessThan(100)
    expect(card.guides[0]).toMatchObject({ state: "cuadrada", percent: 100 })
    expect(card.guides[1]).toEqual({
      awb: AWB_B,
      expectedCount: 522,
      loadedCount: 0,
      okRows: 0,
      issueCount: 0,
      missingCount: 0,
      state: "pendiente",
      percent: 0,
    })
  })

  it("builds a card with discrepancies and never rounds up to 100%", () => {
    const base = desgloseFromSorteo(sorteo, AWB_B)
    const rows = base.rows.map((r) => ({ ...r }))
    rows.splice(20, 1)
    rows[0] = { ...rows[0], destino: "Otro destino" }
    const withIssues = reconcileGuide(sorteo, withRows(base, rows), AWB_B)
    const card = buildSummaryCardData(
      sorteo,
      { [AWB_A]: reconcileGuide(sorteo, op351, AWB_A), [AWB_B]: withIssues },
      at,
    )

    expect(card.allSquared).toBe(false)
    expect(card.status).toBe("con-diferencias")
    expect(card).toMatchObject({ loadedGuides: 2, squaredGuides: 1, guidesWithIssues: 1, pendingGuides: 0 })
    expect(card.totalDiscrepancies).toBe(2)
    expect(card.validatedTrackings).toBe(434 + 520)
    expect(card.totalLoadedTrackings).toBe(434 + 521)
    expect(card.totalPossibleChecks).toBe((434 + 521) * 4)
    expect(card.totalTrueChecks).toBe((434 + 521) * 4 - 1)
    expect(card.overallPercent).toBe(99.8)

    const guideB = card.guides[1]
    expect(guideB).toMatchObject({
      awb: AWB_B,
      state: "con-diferencias",
      expectedCount: 522,
      loadedCount: 521,
      okRows: 520,
      issueCount: 1,
      missingCount: 1,
      percent: 99.6,
    })

    const nearlyAll = base.rows.map((r) => ({ ...r }))
    nearlyAll.splice(0, 1)
    const single = buildSummaryCardData(
      sorteo,
      { [AWB_B]: reconcileGuide(sorteo, withRows(base, nearlyAll), AWB_B) },
      at,
    )
    expect(single.guides[1].percent).toBe(99.8)
    expect(single.guides[1].percent).toBeLessThan(100)

    const bigBase = desgloseFromSorteo(sorteo, AWB_B)
    const bigRows = [...bigBase.rows, { ...bigBase.rows[0], rowNumber: 9999, index: "9999" }]
    const dup = buildSummaryCardData(sorteo, { [AWB_B]: reconcileGuide(sorteo, withRows(bigBase, bigRows), AWB_B) }, at)
    expect(dup.guides[1].state).toBe("con-diferencias")
    expect(dup.guides[1].percent).toBe(99.8)
  })

  it("caps per-guide and overall percentages at 99.9 when not fully squared", () => {
    const rows = Array.from({ length: 5000 }, (_, i) => ({
      rowNumber: i + 2,
      awb: "111-22223333",
      cn35: "CN1",
      tracking: `TRK${i}`,
      caja: "CAJA ABIERTA",
      destino: "qualitypost",
    }))
    const big: SorteoDataset = {
      ...sorteo,
      fileName: "Big.xlsx",
      totalRows: rows.length,
      awbGroups: [
        {
          awb: "111-22223333",
          expectedCount: rows.length,
          uniqueTrackingCount: rows.length,
          destinations: { qualitypost: rows.length },
          cn35Count: 1,
          duplicateTrackingsInSorteo: [],
        },
      ],
      byTracking: new Map(rows.map((r) => [r.tracking, r])),
      byTrackingLower: new Map(rows.map((r) => [r.tracking.toLowerCase(), r])),
      rowsByAwb: new Map([["111-22223333", rows]]),
    }
    const d = desgloseFromSorteo(big, "111-22223333")
    const r = reconcileGuide(big, withRows(d, d.rows.slice(1)), "111-22223333")
    expect(r.status).toBe("con-diferencias")
    const card = buildSummaryCardData(big, { "111-22223333": r }, at)
    expect(card.guides[0].percent).toBe(99.9)
    expect(card.overallPercent).toBe(99.9)
    expect(card.status).toBe("con-diferencias")
  })

  it("names the PNG after the Sorteo file", () => {
    expect(summaryImageFileName("LY SORTEO 16 dic.xlsx")).toBe("LY SORTEO 16 dic_resumen.png")
    expect(summaryImageFileName("sorteo.XLS")).toBe("sorteo_resumen.png")
    expect(summaryImageFileName("")).toBe("sorteo_resumen.png")
  })
})
