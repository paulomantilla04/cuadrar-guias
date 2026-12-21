import type { SummaryCardData, SummaryCardGuideItem } from "@/lib/reconciler"

export type SummaryCardTheme = "dark" | "light"

interface Palette {
  bg: string
  surface: string
  hairline: string
  hairlineStrong: string
  fg: string
  muted: string
  faint: string
  track: string
  ok: string
  warn: string
  bad: string
  segments: string[]
}

const PALETTES: Record<SummaryCardTheme, Palette> = {
  dark: {
    bg: "#0a0a0a",
    surface: "#141414",
    hairline: "#262626",
    hairlineStrong: "#3a3a3a",
    fg: "#fafafa",
    muted: "#a3a3a3",
    faint: "#737373",
    track: "#262626",
    ok: "#10b981",
    warn: "#f59e0b",
    bad: "#ef4444",
    segments: [
      "#fafafa",
      "#d4d4d4",
      "#a3a3a3",
      "#737373",
      "#525252",
      "#404040",
    ],
  },
  light: {
    bg: "#fafafa",
    surface: "#ffffff",
    hairline: "#e5e5e5",
    hairlineStrong: "#d4d4d4",
    fg: "#0a0a0a",
    muted: "#525252",
    faint: "#a3a3a3",
    track: "#ececec",
    ok: "#059669",
    warn: "#d97706",
    bad: "#dc2626",
    segments: [
      "#0a0a0a",
      "#404040",
      "#737373",
      "#a3a3a3",
      "#c4c4c4",
      "#e0e0e0",
    ],
  },
}

const WIDTH = 640
const PAD = 36
const INNER = WIDTH - PAD * 2
const SCALE = 2
const MAX_DESTINATIONS = 5
const HAIR = 1

const numberFormat = new Intl.NumberFormat("es-MX")
const percentFormat = new Intl.NumberFormat("es-MX", {
  maximumFractionDigits: 1,
})
const dateFormat = new Intl.DateTimeFormat("es-MX", {
  day: "2-digit",
  month: "short",
  year: "numeric",
})
const timeFormat = new Intl.DateTimeFormat("es-MX", {
  hour: "2-digit",
  minute: "2-digit",
})

const fmt = (n: number) => numberFormat.format(n)
const pct = (n: number) => `${percentFormat.format(n)}%`

interface Fonts {
  sans: string
  mono: string
}

function resolveFonts(): Fonts {
  const fallbackSans =
    'Montserrat, ui-sans-serif, system-ui, -apple-system, "Segoe UI", sans-serif'
  const fallbackMono =
    '"Geist Mono", ui-monospace, SFMono-Regular, Menlo, Consolas, monospace'
  if (typeof document === "undefined") {
    return { sans: fallbackSans, mono: fallbackMono }
  }
  const style = getComputedStyle(document.documentElement)
  const sans = style.getPropertyValue("--font-sans").trim()
  const mono = style.getPropertyValue("--font-mono").trim()
  return {
    sans:
      sans && !sans.startsWith("var(")
        ? `${sans}, ${fallbackSans}`
        : fallbackSans,
    mono:
      mono && !mono.startsWith("var(")
        ? `${mono}, ${fallbackMono}`
        : fallbackMono,
  }
}

function accentFor(data: SummaryCardData, p: Palette) {
  if (data.status === "cuadrado-100") return p.ok
  if (data.status === "con-diferencias") return p.bad
  return p.warn
}

function stampLabel(data: SummaryCardData) {
  if (data.status === "cuadrado-100") return "100% CUADRADO"
  if (data.status === "con-diferencias") return "CON DIFERENCIAS"
  return "CUADRE PARCIAL"
}

function guideColor(guide: SummaryCardGuideItem, p: Palette) {
  if (guide.state === "cuadrada") return p.ok
  if (guide.state === "con-diferencias") return p.bad
  return p.faint
}

function guideStatusText(guide: SummaryCardGuideItem) {
  if (guide.state === "cuadrada") return "VERDADERO"
  if (guide.state === "pendiente") return "Pendiente"
  return `${pct(guide.percent)} · ${fmt(guide.issueCount + guide.missingCount)} dif.`
}

class Painter {
  constructor(
    readonly ctx: CanvasRenderingContext2D,
    readonly p: Palette,
    readonly fonts: Fonts
  ) {}

  font(family: "sans" | "mono", size: number, weight = 400, tracking = 0) {
    this.ctx.font = `${weight} ${size}px ${this.fonts[family]}`
    const ctx = this.ctx as CanvasRenderingContext2D & {
      letterSpacing?: string
    }
    if ("letterSpacing" in ctx) ctx.letterSpacing = `${tracking}px`
  }

  text(
    value: string,
    x: number,
    y: number,
    color: string,
    align: CanvasTextAlign = "left",
    maxWidth?: number
  ) {
    const ctx = this.ctx
    ctx.fillStyle = color
    ctx.textAlign = align
    ctx.textBaseline = "alphabetic"
    const content = maxWidth !== undefined ? this.fit(value, maxWidth) : value
    ctx.fillText(content, x, y)
  }

  width(value: string) {
    return this.ctx.measureText(value).width
  }

  fit(value: string, maxWidth: number) {
    if (this.width(value) <= maxWidth) return value
    let lo = 0
    let hi = value.length
    while (lo < hi) {
      const mid = Math.ceil((lo + hi) / 2)
      if (this.width(`${value.slice(0, mid)}…`) <= maxWidth) lo = mid
      else hi = mid - 1
    }
    return `${value.slice(0, lo)}…`
  }

  rect(x: number, y: number, w: number, h: number, color: string) {
    this.ctx.fillStyle = color
    this.ctx.fillRect(x, y, w, h)
  }

  hline(x: number, y: number, w: number, color = this.p.hairline) {
    this.rect(x, Math.round(y), w, HAIR, color)
  }

  stroke(x: number, y: number, w: number, h: number, color: string) {
    const ctx = this.ctx
    const half = HAIR / 2
    ctx.strokeStyle = color
    ctx.lineWidth = HAIR
    ctx.strokeRect(x + half, y + half, w - half * 2, h - half * 2)
  }

  bar(
    x: number,
    y: number,
    w: number,
    h: number,
    ratio: number,
    color: string
  ) {
    this.rect(x, y, w, h, this.p.track)
    const filled = Math.max(0, Math.min(1, ratio)) * w
    if (filled > 0) this.rect(x, y, filled, h, color)
  }

  label(
    value: string,
    x: number,
    y: number,
    color = this.p.faint,
    align: CanvasTextAlign = "left"
  ) {
    this.font("sans", 9, 600, 1.6)
    this.text(value.toUpperCase(), x, y, color, align)
  }
}

function paint(
  ctx: CanvasRenderingContext2D,
  data: SummaryCardData,
  theme: SummaryCardTheme,
  height: number
) {
  const p = PALETTES[theme]
  const fonts = resolveFonts()
  const g = new Painter(ctx, p, fonts)
  const accent = accentFor(data, p)

  g.rect(0, 0, WIDTH, height, p.bg)
  g.rect(0, 0, WIDTH, 3, accent)

  let y = PAD + 8

  g.rect(PAD, y - 8, 8, 8, p.fg)
  g.font("sans", 10, 700, 2.4)
  g.text("CUADRE DE GUÍAS", PAD + 16, y, p.fg)

  const stamp = stampLabel(data)
  g.font("mono", 10, 600, 1.2)
  const stampW = g.width(stamp) + 34
  const stampX = WIDTH - PAD - stampW
  const stampY = y - 15
  g.rect(stampX, stampY, stampW, 22, p.surface)
  g.stroke(stampX, stampY, stampW, 22, accent)
  g.rect(stampX + 11, stampY + 8, 6, 6, accent)
  g.text(stamp, stampX + 24, stampY + 15, accent)

  y += 34
  g.font("sans", 20, 600, -0.2)
  g.text(data.fileName, PAD, y, p.fg, "left", INNER)

  y += 20
  g.font("mono", 11, 400, 0)
  const when = `${dateFormat.format(data.generatedAt)} · ${timeFormat.format(data.generatedAt)}`
  g.text(when, PAD, y, p.muted)
  g.text(
    `${fmt(data.totalExpectedTrackings)} trackings en Sorteo`,
    WIDTH - PAD,
    y,
    p.faint,
    "right"
  )

  y += 30
  g.hline(PAD, y, INNER)

  y += 58
  g.font("mono", 52, 500, -2)
  const hero = pct(data.overallPercent)
  g.text(hero, PAD, y, accent)
  const heroW = g.width(hero)
  g.font("sans", 11, 500, 0)
  g.text("de trackings cuadrados", PAD + heroW + 14, y - 22, p.fg)
  g.font("mono", 10, 400, 0)
  g.text(
    `${fmt(data.validatedTrackings)} de ${fmt(Math.max(data.totalExpectedTrackings, data.totalLoadedTrackings))} sin incidencias`,
    PAD + heroW + 14,
    y - 6,
    p.muted
  )

  y += 18
  g.bar(PAD, y, INNER, 4, data.overallPercent / 100, accent)

  y += 26
  const cellH = 88
  const cellW = INNER / 3
  g.rect(PAD, y, INNER, cellH, p.surface)
  g.stroke(PAD, y, INNER, cellH, p.hairline)
  for (let i = 1; i < 3; i++) {
    g.rect(PAD + cellW * i, y, HAIR, cellH, p.hairline)
  }

  const discrepancyText =
    data.totalDiscrepancies === 0
      ? "0 diferencias"
      : `${fmt(data.totalDiscrepancies)} ${data.totalDiscrepancies === 1 ? "incidencia" : "incidencias"}`

  const cells: {
    label: string
    value: string
    sub: string
    subColor: string
  }[] = [
    {
      label: "Guías cuadradas",
      value: `${fmt(data.squaredGuides)} / ${fmt(data.totalGuides)}`,
      sub:
        data.pendingGuides > 0
          ? `${fmt(data.pendingGuides)} ${data.pendingGuides === 1 ? "pendiente" : "pendientes"}`
          : `${fmt(data.loadedGuides)} cargadas`,
      subColor: data.pendingGuides > 0 ? p.warn : p.muted,
    },
    {
      label: "Trackings validados",
      value: fmt(data.validatedTrackings),
      sub: `de ${fmt(data.totalExpectedTrackings)}`,
      subColor: p.muted,
    },
    {
      label: "Cruces VERDADERO",
      value: fmt(data.totalTrueChecks),
      sub: discrepancyText,
      subColor: data.totalDiscrepancies === 0 ? p.ok : p.bad,
    },
  ]

  cells.forEach((cell, i) => {
    const cx = PAD + cellW * i + 16
    const maxW = cellW - 32
    g.label(cell.label, cx, y + 22)
    g.font("mono", 26, 500, -0.8)
    g.text(cell.value, cx, y + 56, p.fg, "left", maxW)
    g.font("mono", 10, 500, 0)
    g.text(cell.sub, cx, y + 74, cell.subColor, "left", maxW)
  })

  y += cellH + 36

  g.label("Desglose por guía", PAD, y)
  g.font("mono", 10, 400, 0)
  g.text(
    `${fmt(data.loadedGuides)}/${fmt(data.totalGuides)} cargadas`,
    WIDTH - PAD,
    y,
    p.faint,
    "right"
  )
  y += 12
  g.hline(PAD, y, INNER, p.hairlineStrong)

  const twoCol = data.guides.length > 10
  const cols = twoCol ? 2 : 1
  const gap = 24
  const colW = twoCol ? (INNER - gap) / 2 : INNER
  const rowH = twoCol ? 36 : 40
  const rows = Math.ceil(data.guides.length / cols)

  data.guides.forEach((guide, index) => {
    const col = twoCol ? Math.floor(index / rows) : 0
    const row = twoCol ? index % rows : index
    const gx = PAD + col * (colW + gap)
    const gy = y + row * rowH
    const color = guideColor(guide, p)
    const baseY = gy + (twoCol ? 18 : 20)

    g.font("mono", twoCol ? 11 : 12, 500, 0)
    g.text(guide.awb, gx, baseY, guide.state === "pendiente" ? p.muted : p.fg)
    const awbW = g.width(guide.awb)

    g.font("mono", 10, 400, 0)
    const counts =
      guide.state === "pendiente"
        ? `${fmt(guide.expectedCount)}`
        : `${fmt(guide.loadedCount)}/${fmt(guide.expectedCount)}`

    g.font("mono", twoCol ? 10 : 11, 600, 0)
    const status = guideStatusText(guide)
    const statusW = g.width(status)
    g.text(status, gx + colW, baseY, color, "right")

    g.font("mono", 10, 400, 0)
    g.text(
      counts,
      gx + awbW + 10,
      baseY,
      p.faint,
      "left",
      Math.max(0, colW - awbW - statusW - 22)
    )

    g.bar(gx, baseY + 7, colW, 2, guide.percent / 100, color)
    g.hline(gx, gy + rowH, colW)
  })

  y += rows * rowH + 34

  g.label("Destinos", PAD, y)
  g.font("mono", 10, 400, 0)
  g.text(
    `${fmt(data.destinations.length)} ${data.destinations.length === 1 ? "destino" : "destinos"}`,
    WIDTH - PAD,
    y,
    p.faint,
    "right"
  )
  y += 12

  const top = data.destinations.slice(0, MAX_DESTINATIONS)
  const rest = data.destinations.slice(MAX_DESTINATIONS)
  const segments = [...top]
  if (rest.length > 0) {
    segments.push({
      name: `Otros (${rest.length})`,
      count: rest.reduce((acc, d) => acc + d.count, 0),
      share: Math.round(rest.reduce((acc, d) => acc + d.share, 0) * 10) / 10,
    })
  }
  const segTotal = segments.reduce((acc, d) => acc + d.count, 0)

  g.rect(PAD, y, INNER, 10, p.track)
  let sx = PAD
  segments.forEach((seg, i) => {
    const w = segTotal > 0 ? (seg.count / segTotal) * INNER : 0
    g.rect(sx, y, w, 10, p.segments[i % p.segments.length])
    if (i > 0) g.rect(sx, y, 1, 10, p.bg)
    sx += w
  })

  y += 26
  let lx = PAD
  const lineH = 22
  segments.forEach((seg, i) => {
    g.font("sans", 11, 500, 0)
    const name = g.fit(seg.name, 180)
    const nameW = g.width(name)
    g.font("mono", 10, 400, 0)
    const meta = `${fmt(seg.count)} · ${pct(seg.share)}`
    const metaW = g.width(meta)
    const itemW = 14 + nameW + 8 + metaW
    if (lx > PAD && lx + itemW > PAD + INNER) {
      lx = PAD
      y += lineH
    }
    g.rect(lx, y - 8, 8, 8, p.segments[i % p.segments.length])
    if (theme === "light" && i >= 4) g.stroke(lx, y - 8, 8, 8, p.hairlineStrong)
    g.font("sans", 11, 500, 0)
    g.text(name, lx + 14, y, p.fg)
    g.font("mono", 10, 400, 0)
    g.text(meta, lx + 14 + nameW + 8, y, p.muted)
    lx += itemW + 22
  })

  y += 28
  g.hline(PAD, y, INNER)
  y += 22
  g.font("mono", 10, 400, 0.2)
  g.text("Verificado en Destino · Estatus caja · CN35 · AWB", PAD, y, p.muted)
  g.text(
    `${fmt(data.totalTrueChecks)}/${fmt(data.totalPossibleChecks)} VERDADERO`,
    WIDTH - PAD,
    y,
    p.faint,
    "right"
  )

  return y + PAD - 6
}

export async function renderSummaryCardToCanvas(
  canvas: HTMLCanvasElement,
  data: SummaryCardData,
  theme: SummaryCardTheme
): Promise<void> {
  if (typeof document !== "undefined") {
    try {
      await document.fonts?.ready
    } catch {}
  }

  const probe = document.createElement("canvas")
  probe.width = 2
  probe.height = 2
  const probeCtx = probe.getContext("2d")
  if (!probeCtx) throw new Error("Canvas 2D no disponible en este navegador.")
  const height = Math.ceil(paint(probeCtx, data, theme, 1))

  canvas.width = WIDTH * SCALE
  canvas.height = height * SCALE
  canvas.style.aspectRatio = `${WIDTH} / ${height}`
  const ctx = canvas.getContext("2d")
  if (!ctx) throw new Error("Canvas 2D no disponible en este navegador.")
  ctx.setTransform(SCALE, 0, 0, SCALE, 0, 0)
  paint(ctx, data, theme, height)
}

export function canvasToPngBlob(canvas: HTMLCanvasElement): Promise<Blob> {
  return new Promise((resolve, reject) => {
    canvas.toBlob((blob) => {
      if (blob) resolve(blob)
      else reject(new Error("No se pudo generar la imagen PNG."))
    }, "image/png")
  })
}
