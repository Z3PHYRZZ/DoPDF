import { PDFDocument, rgb } from '../pdf'
import { attr, descendant, localName, type XmlNode } from './xml'
import { openOoxml, readXml } from './ooxml'
import {
  BORDER,
  INK,
  applyMetadata,
  drawLines,
  embedImageBytes,
  imageFormatName,
  lineHeight,
  linesHeight,
  loadOfficeFonts,
  resetSafeTextStats,
  restoreSafeTextStats,
  safeTextStats,
  safeTextWarning,
  wrapRuns,
  type Align,
  type OfficeFonts,
  type Run,
} from './render'
import type { PDFPage, RGB } from 'pdf-lib'

/** A source this module can flatten: RTF text, ODF documents/presentations. */
export type LooseKind = 'rtf' | 'odt' | 'odp' | 'ppt'

export type TableCell = { runs: Run[]; width?: number; shading?: RGB; borders?: boolean; align?: Align }

export type Block =
  | {
      kind: 'para'
      runs: Run[]
      heading?: number
      indent?: number
      align?: Align
      spaceBefore?: number
      spaceAfter?: number
      lineSpacing?: number
    }
  | { kind: 'pageBreak' }
  | { kind: 'image'; bytes: Uint8Array; w: number; h: number; format?: string }
  | { kind: 'tableRow'; cells: TableCell[]; header?: boolean }

const PAGE_W = 595.28
const PAGE_H = 841.89
const MARGIN = 56

/** Flattening disclosure for RTF: shown on every RTF conversion so the
 *  simplification is never mistaken for a faithful layout rebuild. */
export const RTF_LAYOUT_WARNING =
  'RTF layout simplified: exact positioning, floating objects and columns are not reproduced'

/** Flattening disclosure for legacy PowerPoint: always shown, because
 *  the reader recovers slide text and nothing visual. */
export const PPT_TEXT_ONLY_WARNING =
  'legacy PowerPoint (.ppt): slide text only — shapes, images, backgrounds and layout are not reproduced'

// --- RTF -----------------------------------------------------------------

/**
 * RTF destinations whose contents are metadata, not body copy: the whole
 * group is skipped. Destinations we render (pict, header/footer,
 * listtext, footnote) or pre-parse (fonttbl, colortbl, stylesheet) are
 * handled before this list is consulted — pict used to sit in here,
 * which made its handler unreachable and dropped every RTF image
 * silently.
 */
const RTF_SKIP_DESTINATIONS: Record<string, true> = {
  info: true, annotation: true, atnauthor: true, atnref: true, atntime: true,
  listtable: true, listoverridetable: true, rsidtbl: true, generator: true,
  themedata: true, colorschememapping: true, datastore: true, latentstyles: true,
  xmlnstbl: true, mmathPr: true, wgrffmtfilter: true, panose: true, falt: true,
  filetbl: true, revtbl: true, bkmkstart: true, bkmkend: true, tc: true, tcn: true,
  xe: true, rxe: true, private: true, background: true, userprops: true,
  protusertbl: true, docvar: true, keycode: true, datafield: true,
  ffname: true, ffhelptext: true, ffstattext: true, objclass: true, objname: true,
  objdata: true, pgptbl: true, pgp: true, sn: true, sv: true, picprop: true,
  blipuid: true, shpinst: true, shprslt: true, fontemb: true, fontfile: true,
  fname: true, ftncn: true, ftnsep: true, ftnsepc: true, aftnsep: true,
  aftnsepc: true, hlloc: true, hlsrc: true, nextfile: true, template: true,
  atrfstart: true, atrfend: true, leveltext: true, levelnumbers: true,
}

/** Private-use code points Word/LibreOffice write for list bullets and
 *  Symbol/Wingdings glyphs (\u61623 is the standard bullet). Without the
 *  map they print as "?" even though the glyph is obvious. */
const RTF_PUA_GLYPHS: Record<number, string> = {
  0xf0b7: '•', 0xf0a7: '•', 0xf0a8: '•', 0xf0b2: '•', 0xf0d8: '→',
  0xf0e0: '←', 0xf0fc: '✓', 0xf0fb: '✗', 0xf02d: '–', 0xf0a0: '•',
  0xf0b0: '•', 0xf0c8: '•', 0xf0e8: '•', 0xf076: '•', 0xf0b1: '•',
  0xf020: ' ', 0xf0b3: '•', 0xf0a9: '•', 0xf0aa: '•',
}

export type HeaderFooter = {
  default?: Run[][]
  first?: Run[][]
  even?: Run[][]
  odd?: Run[][]
}

export type RtfPageSetup = {
  width: number
  height: number
  marginTop: number
  marginBottom: number
  marginLeft: number
  marginRight: number
  headerDistance?: number
  footerDistance?: number
}

export type RtfDocument = {
  blocks: Block[]
  header: HeaderFooter
  footer: HeaderFooter
  warnings: string[]
  excludedHidden: number
  pageSetup?: RtfPageSetup
}

/** Placeholders substituted per page when header/footer are drawn. The
 *  control characters cannot occur in RTF text, so they never collide
 *  with document copy. */
export const PAGE_NUMBER_PLACEHOLDER = '\u0001page\u0001'
export const PAGE_COUNT_PLACEHOLDER = '\u0001pages\u0001'

type RtfState = {
  bold: boolean
  italic: boolean
  underline: boolean
  strike: boolean
  size: number
  skip: number
  font?: number
  color?: RGB
  highlight?: RGB
  hidden: boolean
  link?: string
  dy?: number
}

type RtfPara = {
  heading?: number
  align: Align
  indentTwips: number
  listLevel?: number
  listMarker?: string
  pageBreakBefore: boolean
  inTable: boolean
  spaceBeforeTwips: number
  spaceAfterTwips: number
  lineSpacing?: number
  slValue?: number
  slMult?: number
}

type FontInfo = { name: string; mono: boolean; serif: boolean }

/** Index of the `}` closing the group that is already open at `from`
 *  (depth starts at 1), honouring escapes and \bin raw payloads, whose
 *  bytes may contain braces. Returns text.length when unbalanced. */
function rtfGroupEnd(text: string, from: number): number {
  let depth = 1
  let j = from
  while (j < text.length) {
    const ch = text[j]
    if (ch === '\\') {
      const bin = /^bin(\d+) ?/.exec(text.slice(j + 1, j + 16))
      if (bin) {
        j += 1 + bin[0].length + Number(bin[1])
        continue
      }
      j += 2
      continue
    }
    if (ch === '{') depth++
    else if (ch === '}') {
      depth--
      if (depth === 0) return j
    }
    j++
  }
  return text.length
}

/** The contents of the group starting at the `{` at `open`, or ''. */
function rtfGroupContent(text: string, open: number): string {
  if (text[open] !== '{') return ''
  return text.slice(open + 1, rtfGroupEnd(text, open + 1))
}

const MONO_FONT = /courier|consolas|menlo|monaco|mono|jetbrains|fira ?code|source ?code|cascadia|andale|fixedsys|terminal|lucida console/i
const SANS_FONT = /arial|helvetica|calibri|candara|corbel|verdana|tahoma|segoe|liberation sans|noto sans|dejavu sans|lucida sans|trebuchet|comic sans|impact|franklin|myriad|open sans|roboto|inter|sans/i
const SERIF_FONT = /times|georgia|garamond|cambria|book antiqua|palatino|liberation serif|noto serif|dejavu serif|century|baskerville|serif/i

/** Font table: id → family flags. The name wins over the \f<family>
 *  class because LibreOffice labels Calibri and Consolas \froman. */
function parseFontTable(text: string): Map<number, FontInfo> {
  const fonts = new Map<number, FontInfo>()
  const at = text.indexOf('{\\fonttbl')
  if (at < 0) return fonts
  const content = rtfGroupContent(text, at)
  for (let i = 0; i < content.length; i++) {
    if (content[i] !== '{') continue
    const entry = rtfGroupContent(content, i)
    i += entry.length + 1
    const id = /\\f(\d+)/.exec(entry)
    if (!id) continue
    // Name: text after the control words, minus nested groups (\falt…)
    // and the terminating semicolon.
    const name = entry
      .replace(/\{[^{}]*\}/g, '')
      .replace(/\\[a-zA-Z]+-?\d* ?/g, '')
      .replace(/\\'../g, '')
      .replace(/;/g, '')
      .trim()
    const family = /\\f(modern|roman|swiss|script|decor|tech|bidi|nil|default)/.exec(entry)?.[1]
    const mono = MONO_FONT.test(name) || (!name && family === 'modern')
    const serif = !mono && (SERIF_FONT.test(name) && !SANS_FONT.test(name) || (!name && family === 'roman'))
    fonts.set(Number(id[1]), { name, mono, serif })
  }
  return fonts
}

/** Colour table: index → colour; index 0 (and empty entries) is "auto". */
function parseColorTable(text: string): (RGB | undefined)[] {
  const at = text.indexOf('{\\colortbl')
  if (at < 0) return []
  const content = rtfGroupContent(text, at).replace(/^\\colortbl ?/, '')
  return content.split(';').map((entry) => {
    const r = /\\red(\d+)/.exec(entry)
    const g = /\\green(\d+)/.exec(entry)
    const b = /\\blue(\d+)/.exec(entry)
    if (!r && !g && !b) return undefined
    return rgb(Number(r?.[1] ?? 0) / 255, Number(g?.[1] ?? 0) / 255, Number(b?.[1] ?? 0) / 255)
  })
}

/** Paragraph style id → heading level, from the stylesheet names
 *  ("Heading 1", "Title"…). LibreOffice numbers its heading styles
 *  s1…s9 but list styles s68+, so the id alone means nothing. */
function parseHeadingStyles(text: string): Map<number, number> {
  const styles = new Map<number, number>()
  const at = text.indexOf('{\\stylesheet')
  if (at < 0) return styles
  const content = rtfGroupContent(text, at)
  const entry = /\{\\s(\d+)\\[^{}]*?\s(heading\s*([1-9])|title|subtitle)\s*;/gi
  for (const m of content.matchAll(entry)) {
    const level = m[3] ? Number(m[3]) : /^title$/i.test(m[2]) ? 1 : 2
    styles.set(Number(m[1]), Math.min(6, level))
  }
  return styles
}

const CODE_PAGES: Record<number, string> = {
  874: 'windows-874', 932: 'shift_jis', 936: 'gbk', 949: 'euc-kr', 950: 'big5',
  1250: 'windows-1250', 1251: 'windows-1251', 1252: 'windows-1252',
  1253: 'windows-1253', 1254: 'windows-1254', 1255: 'windows-1255',
  1256: 'windows-1256', 1257: 'windows-1257', 1258: 'windows-1258',
}

/** A DIB (as \dibitmap carries) wrapped in a BMP file header so the
 *  shared image embedder can decode it. */
function bmpFromDib(dib: Uint8Array): Uint8Array {
  if (dib.length < 16 || (dib[0] === 0x42 && dib[1] === 0x4d)) return dib
  const view = new DataView(dib.buffer, dib.byteOffset, dib.byteLength)
  const headerSize = view.getUint32(0, true)
  const bitCount = headerSize >= 40 ? view.getUint16(14, true) : 24
  const colorsUsed = headerSize >= 40 && dib.length >= 36 ? view.getUint32(32, true) : 0
  const palette = colorsUsed || (bitCount <= 8 ? 1 << bitCount : 0)
  const dataOffset = 14 + headerSize + palette * 4
  const out = new Uint8Array(14 + dib.length)
  out[0] = 0x42
  out[1] = 0x4d
  const outView = new DataView(out.buffer)
  outView.setUint32(2, out.length, true)
  outView.setUint32(10, dataOffset, true)
  out.set(dib, 14)
  return out
}

/**
 * RTF reader for the shapes Word, WordPad and LibreOffice write: groups,
 * character formatting (bold/italic/underline/strike, size, colour,
 * highlight, mono/serif font flags, hyperlinks), headings from the
 * stylesheet, lists with their written markers, tables with cell
 * widths/shading/borders/merges, PNG/JPEG/WMF/EMF pictures at their
 * goal size, header/footer (first/even/odd variants, page-number
 * fields), footnotes, page breaks (\page, \pagebb, section breaks),
 * \uN Unicode with its \uc fallback skipped (including \'xx fallbacks),
 * and \'xx code-page bytes. Anything still unreproducible (embedded
 * objects, floating shapes, Macintosh PICT, columns) is counted in
 * warnings instead of vanishing.
 */
export function readRtfDocument(bytes: Uint8Array): RtfDocument {
  const text = new TextDecoder('latin1').decode(bytes)
  const fonts = parseFontTable(text)
  const colors = parseColorTable(text)
  const headingStyles = parseHeadingStyles(text)
  const blocks: Block[] = []
  const header: HeaderFooter = {}
  const footer: HeaderFooter = {}
  const warnings: string[] = []
  let excludedHidden = 0

  const defaultFont = Number(/\\deff(\d+)/.exec(text)?.[1] ?? NaN)
  const freshState = (): RtfState => ({
    bold: false, italic: false, underline: false, strike: false,
    size: 22, skip: 0, font: Number.isFinite(defaultFont) ? defaultFont : undefined,
    hidden: false,
  })
  const freshPara = (): RtfPara => ({
    align: 'left', indentTwips: 0, pageBreakBefore: false, inTable: false,
    spaceBeforeTwips: 0, spaceAfterTwips: 0,
  })
  let state = freshState()
  let paraProps = freshPara()
  const stack: { state: RtfState; para: RtfPara }[] = []
  let para: Run[] = []
  let pendingText = ''
  let ucSkip = 1
  let codePage = 1252
  let decoder: TextDecoder | null = null

  // Counted losses, phrased like the OOXML converters' warnings so
  // aggregateWarnings merges them across a batch.
  const omittedImages = new Map<string, number>()
  let embeddedObjects = 0
  let floatingShapes = 0
  let nestedTableWarned = false
  let columnsWarned = false
  let lastImageWasShp = false

  // Table assembly: row definition (cellx/shading/merges) then cells.
  type CellDef = { right: number; shading?: RGB; borders: boolean; mergeFirst: boolean; mergeCont: boolean }
  let tableActive = false
  let cellDefs: CellDef[] = []
  let pendingCell: Omit<CellDef, 'right'> = { borders: false, mergeFirst: false, mergeCont: false }
  let rowCells: TableCell[] = []
  let cellParas: Run[][] = []
  let rowHeader = false
  let cellIndex = 0
  const pendingCellImages: Block[] = []

  // Capture contexts: header/footer/list-marker/footnote groups divert
  // paragraph collection until their closing brace.
  type Capture = {
    kind: 'header' | 'footer' | 'marker' | 'footnote'
    variant?: keyof HeaderFooter
    depth: number
    paras: Run[][]
    savedPara: Run[]
    savedProps: RtfPara
    savedText: string
  }
  let capture: Capture | null = null
  // Tracked separately: assignments happen inside closures, which
  // TypeScript's narrowing cannot see in the main loop.
  let captureDepth = -1
  const pendingFootnotes: Run[][] = []
  let footnoteCount = 0
  let pendingField: { kind: 'page' | 'pages' | 'hyperlink' | 'other'; url?: string } | null = null
  let sectionBreakPending = false
  let sectionDefSeen = false
  const pageSetup: Partial<RtfPageSetup> = {}
  const setPage = (key: keyof RtfPageSetup, twips: number | undefined) => {
    if (twips !== undefined && twips > 0) pageSetup[key] = twips / 20
  }

  const decodeByte = (code: number): string => {
    const label = CODE_PAGES[codePage]
    if (!label || code < 0x80) return String.fromCharCode(code)
    try {
      decoder ??= new TextDecoder(label)
      return decoder.decode(new Uint8Array([code]))
    } catch {
      return String.fromCharCode(code)
    }
  }

  const flushText = () => {
    if (!pendingText) return
    const value = pendingText
    pendingText = ''
    if (state.hidden) {
      if (value.trim()) excludedHidden++
      return
    }
    const font = state.font !== undefined ? fonts.get(state.font) : undefined
    para.push({
      text: value,
      bold: state.bold,
      italic: state.italic,
      underline: state.underline,
      strike: state.strike,
      size: state.size / 2,
      color: state.color,
      highlight: state.highlight,
      mono: font?.mono || undefined,
      serif: font?.serif || undefined,
      link: state.link,
      dy: state.dy,
    })
  }

  const paraHasText = (runs: Run[]) => runs.some((r) => r.text.trim())

  const flushPara = () => {
    flushText()
    const runs = para
    para = []
    if (capture?.kind === 'header' || capture?.kind === 'footer' || capture?.kind === 'footnote') {
      if (paraHasText(runs)) capture.paras.push(runs)
      return
    }
    if (capture?.kind === 'marker') {
      if (paraHasText(runs)) capture.paras.push(runs)
      return
    }
    if (tableActive) {
      if (paraHasText(runs) || cellParas.length) cellParas.push(runs)
      return
    }
    if (!paraHasText(runs)) {
      // An empty paragraph still carries a pending page-break-before
      // forward to the next real paragraph.
      return
    }
    if (paraProps.pageBreakBefore || (sectionBreakPending && sectionDefSeen)) {
      const last = blocks[blocks.length - 1]
      if (blocks.length && last.kind !== 'pageBreak') blocks.push({ kind: 'pageBreak' })
    }
    paraProps.pageBreakBefore = false
    sectionBreakPending = false
    sectionDefSeen = false
    const marker = paraProps.listMarker
    const outRuns = marker ? [{ text: `${marker}  `, size: runs[0]?.size ?? 11 }, ...runs] : runs
    // \li is the text indent; the marker hangs 18pt left of it.
    // LibreOffice writes \ilvl0 with a deeper \li for nested items,
    // so take whichever signal says deeper.
    const indent = marker
      ? Math.max(
          paraProps.indentTwips ? Math.max(0, paraProps.indentTwips / 20 - 18) : 18,
          (paraProps.listLevel ?? 0) * 18 + (paraProps.indentTwips ? 0 : 18),
        )
      : Math.max(0, Math.min(144, paraProps.indentTwips / 20))
    blocks.push({
      kind: 'para',
      runs: outRuns,
      heading: paraProps.heading,
      indent: indent || undefined,
      align: paraProps.align !== 'left' ? paraProps.align : undefined,
      spaceBefore: paraProps.spaceBeforeTwips ? Math.min(72, paraProps.spaceBeforeTwips / 20) : undefined,
      spaceAfter: paraProps.spaceAfterTwips ? Math.min(72, paraProps.spaceAfterTwips / 20) : undefined,
      lineSpacing: paraProps.lineSpacing,
    })
    paraProps.listMarker = undefined
    paraProps.listLevel = undefined
    while (pendingFootnotes.length) {
      const note = pendingFootnotes.shift()!
      blocks.push({ kind: 'para', runs: note, indent: 18 })
    }
  }

  const endCell = () => {
    flushText()
    if (paraHasText(para) || cellParas.length) cellParas.push(para)
    para = []
    const runs: Run[] = []
    cellParas.forEach((cellPara, index) => {
      if (index) runs.push({ text: '\n', size: 11 })
      runs.push(...cellPara)
    })
    cellParas = []
    const def = cellDefs[cellIndex]
    const prevRight = cellIndex > 0 && cellDefs[cellIndex - 1] ? cellDefs[cellIndex - 1].right : 0
    cellIndex++
    const cell: TableCell = {
      runs,
      width: def ? Math.max(24, (def.right - prevRight) / 20) : undefined,
      shading: def?.shading,
      borders: def?.borders || undefined,
      align: paraProps.align !== 'left' ? paraProps.align : undefined,
    }
    if (def?.mergeCont && rowCells.length) {
      // Horizontally merged continuation: its width (and any stray
      // text) belongs to the cell it merges into.
      const target = rowCells[rowCells.length - 1]
      target.width = (target.width ?? 0) + (cell.width ?? 0)
      if (paraHasText(runs)) target.runs = [...target.runs, { text: ' ', size: 11 }, ...runs]
      return
    }
    rowCells.push(cell)
  }

  const endRow = () => {
    if (paraHasText(para) || cellParas.length || cellIndex < cellDefs.length) endCell()
    else {
      flushText()
      para = []
      cellParas = []
    }
    if (rowCells.length) blocks.push({ kind: 'tableRow', cells: rowCells, header: rowHeader || undefined })
    blocks.push(...pendingCellImages.splice(0))
    rowCells = []
    cellIndex = 0
    cellDefs = []
    pendingCell = { borders: false, mergeFirst: false, mergeCont: false }
    rowHeader = false
    tableActive = false
    paraProps.inTable = false
  }

  const startCapture = (kind: Capture['kind'], variant?: keyof HeaderFooter) => {
    // Captures do not nest (a list marker inside a header renders as
    // header text); a second capture would lose the outer one.
    if (capture) return
    flushText()
    capture = {
      kind,
      variant,
      depth: stack.length,
      paras: [],
      savedPara: para,
      savedProps: paraProps,
      savedText: pendingText,
    }
    para = []
    pendingText = ''
    paraProps = freshPara()
    captureDepth = capture.depth
  }

  const finishCapture = () => {
    if (!capture) return
    flushPara()
    const done = capture
    capture = null
    captureDepth = -1
    para = done.savedPara
    paraProps = done.savedProps
    pendingText = done.savedText
    if (done.kind === 'header' && done.variant) header[done.variant] = done.paras
    else if (done.kind === 'footer' && done.variant) footer[done.variant] = done.paras
    else if (done.kind === 'marker') {
      const marker = done.paras.flatMap((p) => p.map((r) => r.text)).join('').replace(/\t/g, '').trim()
      if (marker) paraProps.listMarker = RTF_PUA_GLYPHS[marker.codePointAt(0) ?? 0] ?? marker
    } else if (done.kind === 'footnote') {
      footnoteCount++
      const runs = done.paras.flat()
      if (runs.length) {
        pendingFootnotes.push([{ text: `Footnote ${footnoteCount}: `, size: 10, italic: true }, ...runs])
      }
    }
  }

  /** Consume one \uc fallback character; true when the token is eaten. */
  const eatFallback = (): boolean => {
    if (state.skip > 0) {
      state.skip--
      return true
    }
    return false
  }

  const addText = (value: string) => {
    if (eatFallback()) return
    pendingText += value
    lastImageWasShp = false
  }

  /** Parse a \pict group (already entered); returns the index of its
   *  closing brace so the main loop pops the group normally. */
  const parsePict = (from: number): number => {
    const end = rtfGroupEnd(text, from)
    const raw = text.slice(from, end)
    // Nested groups (picprop, blipuid…) carry no image bytes; strip
    // them so their hex/text cannot pollute the payload.
    let stripped = ''
    for (let k = 0; k < raw.length; k++) {
      if (raw[k] === '{') {
        k = rtfGroupEnd(raw, k + 1)
        continue
      }
      stripped += raw[k]
    }
    const control = (word: string): number | undefined => {
      const m = new RegExp(`\\\\${word}(-?\\d+)`).exec(stripped)
      return m ? Number(m[1]) : undefined
    }
    const format = /\\pngblip/.test(stripped)
      ? 'PNG'
      : /\\jpegblip/.test(stripped)
        ? 'JPEG'
        : /\\emfblip/.test(stripped)
          ? 'EMF'
          : /\\wmetafile/.test(stripped)
            ? 'WMF'
            : /\\macpict/.test(stripped)
              ? 'Macintosh PICT'
              : /\\dibitmap|\\wbitmap/.test(stripped)
                ? 'BMP'
                : undefined
    let bytes: Uint8Array | null = null
    const bin = /\\bin(\d+) ?/.exec(raw)
    if (bin) {
      const start = bin.index + bin[0].length
      const data = raw.slice(start, start + Number(bin[1]))
      bytes = Uint8Array.from(data, (ch) => ch.charCodeAt(0) & 0xff)
    } else {
      const hex = stripped.replace(/\\[a-zA-Z]+-?\d* ?/g, '').replace(/[^0-9a-fA-F]/g, '')
      if (hex.length >= 2) {
        const clean = hex.length % 2 ? hex.slice(0, -1) : hex
        bytes = new Uint8Array(clean.length / 2)
        for (let k = 0; k < bytes.length; k++) bytes[k] = parseInt(clean.slice(k * 2, k * 2 + 2), 16)
      }
    }
    if (format === 'BMP' && bytes) bytes = bmpFromDib(bytes)
    // Goal size is in twips and already includes \picscalex/y.
    const goalW = control('picwgoal')
    const goalH = control('pichgoal')
    const w = goalW ? goalW / 20 : control('picw') ? (control('picw')! * 72) / 2540 : 0
    const h = goalH ? goalH / 20 : control('pich') ? (control('pich')! * 72) / 2540 : 0
    flushText()
    if (!bytes?.length || format === 'Macintosh PICT' || capture) {
      // Macintosh PICT has no decoder here; pictures inside a
      // header/footer cannot be drawn by the page furniture either.
      // Both are counted, never dropped quietly.
      const label = format ?? (bytes?.length ? imageFormatName(bytes) : 'unknown-format')
      omittedImages.set(label, (omittedImages.get(label) ?? 0) + 1)
      return end
    }
    if (paraHasText(para) && !tableActive) flushPara()
    if (tableActive) {
      // A picture inside a cell cannot sit in the cell's text flow;
      // it is emitted right after the row instead of being dropped.
      flushPara()
      pendingCellImages.push({ kind: 'image', bytes, w, h, format })
      return end
    }
    blocks.push({ kind: 'image', bytes, w, h, format })
    return end
  }

  for (let i = 0; i < text.length; i++) {
    const ch = text[i]
    if (ch === '\\') {
      const next = text[i + 1]
      if (next === undefined) break
      if (next === '\\' || next === '{' || next === '}') {
        addText(next)
        i++
        continue
      }
      if (next === "'") {
        const code = parseInt(text.slice(i + 2, i + 4), 16)
        // The \'xx after \uN is the code-page fallback for that one
        // character: the \uc skip counter applies to it exactly as it
        // does to a plain character. Missing this turned café into
        // caféé.
        if (Number.isFinite(code)) addText(decodeByte(code))
        i += 3
        continue
      }
      if (next === '~' || next === '-' || next === '_' || next === ' ') {
        addText(next === '~' || next === ' ' ? '\u00a0' : next === '-' ? '\u00ad' : '\u2011')
        i++
        continue
      }
      if (next === '*') {
        const dest = /^\\([a-zA-Z]+)/.exec(text.slice(i + 2))?.[1]
        if (dest === 'shppict' || dest === 'nonshppict') {
          // Shape picture with a fallback copy: render one of them.
          if (dest === 'nonshppict' && lastImageWasShp) {
            i = rtfGroupEnd(text, i + 2) - 1
            continue
          }
          lastImageWasShp = dest === 'shppict'
          i += 1 + dest.length
          continue
        }
        if (dest === 'fldinst') {
          const end = rtfGroupEnd(text, i + 2)
          pendingField = parseFieldInstruction(text.slice(i + 2, end))
          i = end - 1
          continue
        }
        if (dest === 'do' || dest === 'shp') floatingShapes++
        // Ignorable destination: skip its group entirely.
        i = rtfGroupEnd(text, i + 2) - 1
        continue
      }
      const m = /^([a-zA-Z]+)(-?\d+)? ?/.exec(text.slice(i + 1))
      if (!m) {
        i++
        continue
      }
      const word = m[1]
      const param = m[2]
      const num = param !== undefined ? Number(param) : undefined
      i += m[0].length

      if (word === 'u' && num !== undefined) {
        let code = num
        if (code < 0) code += 65536
        pendingText += RTF_PUA_GLYPHS[code] ?? String.fromCharCode(code)
        lastImageWasShp = false
        // \ucN: the next N fallback characters (plain or \'xx) are for
        // readers without Unicode and must be discarded.
        state.skip = ucSkip
        continue
      }
      if (word === 'bin' && num !== undefined) {
        i += num
        continue
      }
      if (word === 'pict') {
        i = parsePict(i + 1) - 1
        continue
      }
      if (word === 'shppict' || word === 'nonshppict') {
        if (word === 'nonshppict' && lastImageWasShp) {
          i = rtfGroupEnd(text, i + 1) - 1
          continue
        }
        lastImageWasShp = word === 'shppict'
        continue
      }
      if (word === 'header' || word === 'headerl' || word === 'headerr' || word === 'headerf') {
        startCapture('header', word === 'header' ? 'default' : word === 'headerf' ? 'first' : word === 'headerl' ? 'even' : 'odd')
        continue
      }
      if (word === 'footer' || word === 'footerl' || word === 'footerr' || word === 'footerf') {
        startCapture('footer', word === 'footer' ? 'default' : word === 'footerf' ? 'first' : word === 'footerl' ? 'even' : 'odd')
        continue
      }
      if (word === 'listtext' || word === 'pntext' || word === 'pntxta' || word === 'pntxtb') {
        startCapture('marker')
        continue
      }
      if (word === 'footnote' || word === 'endnote') {
        startCapture('footnote')
        continue
      }
      if (word === 'fldinst') {
        const end = rtfGroupEnd(text, i + 1)
        pendingField = parseFieldInstruction(text.slice(i + 1, end))
        i = end - 1
        continue
      }
      if (word === 'fldrslt') {
        if (pendingField?.kind === 'page' || pendingField?.kind === 'pages') {
          // The stored result ("3") is stale the moment pagination
          // changes; substitute the real page number at draw time.
          pendingText += pendingField.kind === 'page' ? PAGE_NUMBER_PLACEHOLDER : PAGE_COUNT_PLACEHOLDER
          pendingField = null
          i = rtfGroupEnd(text, i + 1) - 1
          continue
        }
        if (pendingField?.kind === 'hyperlink' && pendingField.url) {
          flushText()
          state.link = pendingField.url
          state.underline = true
          state.color ??= rgb(0.02, 0.3, 0.7)
        }
        pendingField = null
        continue
      }
      if (word === 'object') {
        embeddedObjects++
        i = rtfGroupEnd(text, i + 1) - 1
        continue
      }
      if (word === 'shp' || word === 'do') {
        floatingShapes++
        i = rtfGroupEnd(text, i + 1) - 1
        continue
      }
      if (word === 'annotation') excludedHidden++
      if (
        word === 'fonttbl' || word === 'colortbl' || word === 'stylesheet' ||
        RTF_SKIP_DESTINATIONS[word]
      ) {
        i = rtfGroupEnd(text, i + 1) - 1
        continue
      }

      switch (word) {
        case 'par':
          flushPara()
          break
        case 'sect':
          flushPara()
          sectionBreakPending = true
          sectionDefSeen = false
          break
        case 'sectd':
          if (sectionBreakPending) sectionDefSeen = true
          break
        case 'sbkpage':
        case 'sbkodd':
        case 'sbkeven':
          if (sectionBreakPending) {
            flushPara()
            const last = blocks[blocks.length - 1]
            if (blocks.length && last.kind !== 'pageBreak') blocks.push({ kind: 'pageBreak' })
            sectionBreakPending = false
            sectionDefSeen = false
          }
          break
        case 'sbknone':
        case 'sbkcol':
          sectionBreakPending = false
          sectionDefSeen = false
          break
        case 'cols':
          if (num !== undefined && num > 1 && !columnsWarned) {
            columnsWarned = true
            warnings.push('multi-column layout simplified to one column')
          }
          break
        case 'page':
        case 'column':
          flushPara()
          if (blocks.length && blocks[blocks.length - 1].kind !== 'pageBreak') {
            blocks.push({ kind: 'pageBreak' })
          }
          break
        case 'pagebb':
          // Page-break-before: the break belongs to this paragraph.
          paraProps.pageBreakBefore = num !== 0
          break
        case 'line':
        case 'softline':
          flushText()
          para.push({ text: '\n', size: state.size / 2 })
          break
        case 'tab':
          addText('\t')
          break
        case 'chpgn':
          pendingText += PAGE_NUMBER_PLACEHOLDER
          break
        case 'emdash': addText('—'); break
        case 'endash': addText('–'); break
        case 'bullet': addText('•'); break
        case 'lquote': addText('‘'); break
        case 'rquote': addText('’'); break
        case 'ldblquote': addText('“'); break
        case 'rdblquote': addText('”'); break
        case 'ellipsis': addText('…'); break
        case 'emspace': addText('\u2003'); break
        case 'enspace': addText('\u2002'); break
        case 'qmspace': addText('\u2005'); break
        // Inline style switches start a new run: text collected before
        // the switch keeps the style it was written with.
        case 'b':
          flushText()
          state.bold = num !== 0
          break
        case 'i':
          flushText()
          state.italic = num !== 0
          break
        case 'ul':
        case 'uld':
        case 'uldash':
        case 'uldashd':
        case 'uldashdd':
        case 'uldb':
        case 'ulhwave':
        case 'ulldash':
        case 'ulth':
        case 'ulthd':
        case 'ulthdash':
        case 'ulwave':
        case 'ulw':
          flushText()
          state.underline = num !== 0
          break
        case 'ulnone':
          flushText()
          state.underline = false
          break
        case 'strike':
        case 'strikedl':
          flushText()
          state.strike = num !== 0
          break
        case 'v':
        case 'deleted':
          // Hidden / tracked-deleted text never prints.
          flushText()
          state.hidden = num !== 0
          break
        case 'super':
          flushText()
          state.dy = num === 0 ? undefined : 4
          break
        case 'sub':
          flushText()
          state.dy = num === 0 ? undefined : -3
          break
        case 'nosupersub':
          flushText()
          state.dy = undefined
          break
        case 'up':
          flushText()
          state.dy = num !== undefined ? num / 2 : undefined
          break
        case 'dn':
          flushText()
          state.dy = num !== undefined ? -num / 2 : undefined
          break
        case 'fs':
          flushText()
          if (num) state.size = num
          break
        case 'f':
          flushText()
          if (num !== undefined) state.font = num
          break
        case 'cf':
          flushText()
          state.color = num !== undefined && num > 0 ? colors[num] : undefined
          break
        case 'cb':
        case 'highlight':
          flushText()
          state.highlight = num !== undefined && num > 0 ? colors[num] : undefined
          break
        case 'deff':
          if (num !== undefined && state.font === undefined) state.font = num
          break
        case 'pard':
          flushText()
          paraProps = freshPara()
          // Writers pair \pard with \plain and explicit character
          // formatting; resetting the switches here keeps hand-written
          // RTF (which omits \plain) from leaking bold/size onward.
          state = { ...state, bold: false, italic: false, underline: false, strike: false, hidden: false, size: 22 }
          break
        case 'plain':
          flushText()
          state = freshState()
          break
        case 's':
          if (num !== undefined) {
            paraProps.heading = headingStyles.get(num) ?? (headingStyles.size === 0 && num >= 1 && num <= 6 ? num : undefined)
          }
          break
        case 'outlinelevel':
          if (num !== undefined) paraProps.heading = Math.min(6, num + 1)
          break
        case 'title':
          paraProps.heading = 1
          break
        case 'ql': paraProps.align = 'left'; break
        case 'qc': paraProps.align = 'center'; break
        case 'qr': paraProps.align = 'right'; break
        case 'qj': paraProps.align = 'justify'; break
        case 'li':
        case 'lin':
          if (num !== undefined) paraProps.indentTwips = num
          break
        case 'ilvl':
          if (num !== undefined) paraProps.listLevel = num
          break
        case 'uc':
          if (num !== undefined) ucSkip = num
          break
        case 'ansicpg':
          if (num !== undefined) {
            codePage = num
            decoder = null
          }
          break
        case 'sb':
          if (num !== undefined) paraProps.spaceBeforeTwips = Math.max(0, num)
          break
        case 'sa':
          if (num !== undefined) paraProps.spaceAfterTwips = Math.max(0, num)
          break
        case 'sl':
          if (num !== undefined) {
            paraProps.slValue = num
            paraProps.lineSpacing =
              paraProps.slMult === 1 ? Math.max(0.8, Math.min(2.5, num / 240)) : undefined
          }
          break
        case 'slmult':
          if (num !== undefined) {
            paraProps.slMult = num
            paraProps.lineSpacing =
              num === 1 && paraProps.slValue !== undefined
                ? Math.max(0.8, Math.min(2.5, paraProps.slValue / 240))
                : undefined
          }
          break
        case 'paperw': setPage('width', num); break
        case 'paperh': setPage('height', num); break
        case 'margl': setPage('marginLeft', num); break
        case 'margr': setPage('marginRight', num); break
        case 'margt': setPage('marginTop', num); break
        case 'margb': setPage('marginBottom', num); break
        case 'pgwsxn': setPage('width', num); break
        case 'pghsxn': setPage('height', num); break
        case 'marglsxn': setPage('marginLeft', num); break
        case 'margrsxn': setPage('marginRight', num); break
        case 'margtsxn': setPage('marginTop', num); break
        case 'margbsxn': setPage('marginBottom', num); break
        case 'headery': setPage('headerDistance', num); break
        case 'footery': setPage('footerDistance', num); break
        case 'landscape':
          if (pageSetup.width && pageSetup.height && pageSetup.width < pageSetup.height) {
            ;[pageSetup.width, pageSetup.height] = [pageSetup.height, pageSetup.width]
          }
          break
        // --- tables ---
        case 'trowd':
          if (capture) break
          flushPara()
          tableActive = true
          cellDefs = []
          rowCells = []
          cellIndex = 0
          cellParas = []
          pendingCell = { borders: false, mergeFirst: false, mergeCont: false }
          rowHeader = false
          break
        case 'trhdr':
          rowHeader = true
          break
        case 'intbl':
          paraProps.inTable = true
          if (!tableActive && !capture) tableActive = true
          break
        case 'itap':
          if (num !== undefined && num > 1 && !nestedTableWarned) {
            nestedTableWarned = true
            warnings.push('nested tables flattened into their containing cell')
          }
          break
        case 'clcbpat':
          if (num !== undefined && num > 0) pendingCell.shading = colors[num]
          break
        case 'clmgf':
          pendingCell.mergeFirst = true
          break
        case 'clmrg':
          pendingCell.mergeCont = true
          break
        case 'clbrdrt':
        case 'clbrdrl':
        case 'clbrdrb':
        case 'clbrdrr':
          pendingCell.borders = true
          break
        case 'cellx':
          if (num !== undefined) {
            cellDefs.push({ right: num, ...pendingCell })
            pendingCell = { borders: false, mergeFirst: false, mergeCont: false }
          }
          break
        case 'cell':
          if (capture) {
            addText(' | ')
            break
          }
          if (!tableActive) tableActive = true
          endCell()
          break
        case 'nestcell':
          addText(' | ')
          break
        case 'nestrow':
          flushText()
          para.push({ text: '\n', size: state.size / 2 })
          break
        case 'row':
          if (capture) {
            flushPara()
            break
          }
          if (tableActive) endRow()
          else flushPara()
          break
        default:
          break
      }
      continue
    }
    if (ch === '{') {
      stack.push({ state: { ...state }, para: { ...paraProps } })
      continue
    }
    if (ch === '}') {
      let finishedCapture = false
      if (capture && stack.length === captureDepth) {
        finishCapture()
        finishedCapture = true
      } else {
        flushText()
      }
      const prev = stack.pop()
      if (prev) {
        // The \uc fallback counter is a stream property, not group
        // state: \u233 inside a group still eats its fallback after
        // the closing brace.
        const skip = state.skip
        state = prev.state
        state.skip = skip
        // A finished capture restored the saved paragraph props (with
        // any list marker it set); the group clone predates it.
        if (!capture && !finishedCapture) paraProps = prev.para
      }
      continue
    }
    if (ch === '\r' || ch === '\n') continue
    addText(ch)
  }
  if (capture) finishCapture()
  if (tableActive) endRow()
  flushPara()
  while (pendingFootnotes.length) {
    blocks.push({ kind: 'para', runs: pendingFootnotes.shift()!, indent: 18 })
  }
  // A trailing page break would add a blank final page.
  while (blocks.length && blocks[blocks.length - 1].kind === 'pageBreak') blocks.pop()

  for (const [format, count] of omittedImages) {
    warnings.push(
      `${count} image${count === 1 ? '' : 's'} could not be embedded (${format}) and ${count === 1 ? 'was' : 'were'} omitted`,
    )
  }
  if (embeddedObjects) {
    warnings.push(`${embeddedObjects} embedded object${embeddedObjects === 1 ? '' : 's'} not reproduced`)
  }
  if (floatingShapes) {
    warnings.push(
      `${floatingShapes} floating shape${floatingShapes === 1 ? '' : 's'}/text box${floatingShapes === 1 ? '' : 'es'} not reproduced`,
    )
  }
  const setup =
    pageSetup.width && pageSetup.height &&
    pageSetup.width >= 200 && pageSetup.width <= 2000 &&
    pageSetup.height >= 200 && pageSetup.height <= 2000
      ? {
          width: pageSetup.width,
          height: pageSetup.height,
          marginTop: Math.min(pageSetup.marginTop ?? MARGIN, pageSetup.height / 3),
          marginBottom: Math.min(pageSetup.marginBottom ?? MARGIN, pageSetup.height / 3),
          marginLeft: Math.min(pageSetup.marginLeft ?? MARGIN, pageSetup.width / 3),
          marginRight: Math.min(pageSetup.marginRight ?? MARGIN, pageSetup.width / 3),
          headerDistance: pageSetup.headerDistance,
          footerDistance: pageSetup.footerDistance,
        }
      : undefined
  return { blocks, header, footer, warnings, excludedHidden, pageSetup: setup }
}

function parseFieldInstruction(instruction: string): { kind: 'page' | 'pages' | 'hyperlink' | 'other'; url?: string } {
  const body = instruction.replace(/^\\fldinst ?/, '').trim()
  if (/^PAGE\b/i.test(body)) return { kind: 'page' }
  if (/^NUMPAGES\b/i.test(body)) return { kind: 'pages' }
  const link = /^HYPERLINK\s+"([^"]+)"/i.exec(body)
  if (link && /^https?:\/\//i.test(link[1])) return { kind: 'hyperlink', url: link[1] }
  return { kind: 'other' }
}

/** Body blocks only, for callers that do not draw page furniture. */
export function readRtf(bytes: Uint8Array): Block[] {
  return readRtfDocument(bytes).blocks
}

// --- Legacy PowerPoint ---------------------------------------------------

/** PowerPoint 97–2003 record types we read. */
const RT_DOCUMENT = 0x03e8
const RT_TEXT_CHARS = 0x0fa0
const RT_TEXT_BYTES = 0x0fa8
const RT_SLIDE_LIST_WITH_TEXT = 0x0ff0
const RT_SLIDE_PERSIST_ATOM = 0x03f3

type OleEntry = { name: string; type: number; start: number; size: number }

/** Minimal OLE2 (compound file) reader: FAT, mini-FAT, directory, streams. */
function readOleStreams(bytes: Uint8Array): Map<string, Uint8Array> {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const u16 = (o: number) => view.getUint16(o, true)
  const u32 = (o: number) => view.getUint32(o, true)
  if (bytes.length < 512 || u32(0) !== 0xe011cfd0 || u32(4) !== 0xe11ab1a1) {
    throw new Error(
      'This .ppt file could not be read — it may be corrupt, or not a real PowerPoint 97–2003 file. Open it in PowerPoint or LibreOffice, save it as .pptx, and try again.',
    )
  }
  const sectorSize = 1 << u16(30)
  const miniSize = 1 << u16(32)
  const dirStart = u32(48)
  const miniCutoff = u32(56)
  const miniFatStart = u32(60)
  const difatStart = u32(68)
  const numDifat = u32(72)
  const sectorOffset = (s: number) => (s + 1) * sectorSize

  const fatSectors: number[] = []
  for (let i = 0; i < 109; i++) {
    const s = u32(76 + i * 4)
    if (s < 0xfffffffa) fatSectors.push(s)
  }
  let difat = difatStart
  for (let n = 0; n < numDifat && difat < 0xfffffffa; n++) {
    const off = sectorOffset(difat)
    const per = sectorSize / 4 - 1
    for (let i = 0; i < per; i++) {
      const s = u32(off + i * 4)
      if (s < 0xfffffffa) fatSectors.push(s)
    }
    difat = u32(off + per * 4)
  }
  const fat: number[] = []
  for (const s of fatSectors) {
    const off = sectorOffset(s)
    for (let i = 0; i < sectorSize / 4; i++) fat.push(u32(off + i * 4))
  }
  const chain = (start: number): number[] => {
    const out: number[] = []
    let s = start
    while (s < 0xfffffffa && out.length < 1_000_000) {
      out.push(s)
      s = fat[s] ?? 0xfffffffe
    }
    return out
  }
  const readChain = (start: number, size?: number): Uint8Array => {
    const parts = chain(start)
    const out = new Uint8Array(parts.length * sectorSize)
    let off = 0
    for (const s of parts) {
      out.set(bytes.subarray(sectorOffset(s), sectorOffset(s) + sectorSize), off)
      off += sectorSize
    }
    return size === undefined ? out : out.subarray(0, Math.min(size, out.length))
  }

  // The directory is read into its own buffer, so it needs its own
  // little-endian reader: the file-level helpers index the file, not this
  // copy, and mixing them read sector bytes as directory entries.
  const dirReader = (() => {
    const dir = readChain(dirStart)
    const dirView = new DataView(dir.buffer, dir.byteOffset, dir.byteLength)
    return {
      dir,
      u16: (o: number) => dirView.getUint16(o, true),
      u32: (o: number) => dirView.getUint32(o, true),
    }
  })()
  const entries: OleEntry[] = []
  for (let off = 0; off + 128 <= dirReader.dir.length; off += 128) {
    const nameLen = dirReader.u16(off + 64)
    // Name length counts the UTF-16 terminator and fits the 64-byte field.
    if (!nameLen || nameLen > 64 || nameLen % 2) continue
    const type = dirReader.dir[off + 66]
    if (type !== 1 && type !== 2 && type !== 5) continue
    let name = ''
    for (let i = 0; i + 1 < nameLen - 1; i += 2) name += String.fromCharCode(dirReader.u16(off + i))
    if (!name) continue
    entries.push({
      name,
      type,
      start: dirReader.u32(off + 116),
      size: dirReader.u32(off + 120) + dirReader.u32(off + 124) * 2 ** 32,
    })
  }
  const root = entries.find((e) => e.type === 5)
  const miniFatRaw = miniFatStart < 0xfffffffa ? readChain(miniFatStart) : new Uint8Array(0)
  const miniFat: number[] = []
  const miniView = new DataView(miniFatRaw.buffer, miniFatRaw.byteOffset, miniFatRaw.byteLength)
  for (let i = 0; i + 4 <= miniFatRaw.length; i += 4) miniFat.push(miniView.getUint32(i, true))
  const miniStream = root?.size ? readChain(root.start, root.size) : new Uint8Array(0)
  const readMini = (start: number, size: number): Uint8Array => {
    const out = new Uint8Array(Math.ceil(size / miniSize) * miniSize)
    let s = start
    let off = 0
    while (s < 0xfffffffa && off < out.length) {
      const from = s * miniSize
      if (from >= miniStream.length) break
      out.set(miniStream.subarray(from, from + miniSize), off)
      off += miniSize
      s = miniFat[s] ?? 0xfffffffe
    }
    return out.subarray(0, Math.min(size, out.length))
  }
  // The PowerPoint stream can be either large (FAT) or small (mini-FAT);
  // the directory size decides, and the declared size is the source of
  // truth for both.
  const streams = new Map<string, Uint8Array>()
  for (const e of entries) {
    if (e.type !== 2 || !e.name || !e.size) continue
    const data = e.size < miniCutoff ? readMini(e.start, e.size) : readChain(e.start, e.size)
    // Guard against a directory claiming more than the file holds.
    if (data.length) streams.set(e.name, data)
  }
  return streams
}

type PptRecord = { kind: number; instance: number; body: Uint8Array; children: PptRecord[] }

function readPptRecords(buf: Uint8Array): PptRecord[] {
  const view = new DataView(buf.buffer, buf.byteOffset, buf.byteLength)
  const out: PptRecord[] = []
  const walk = (from: number, to: number, into: PptRecord[]) => {
    for (let off = from; off + 8 <= to; ) {
      const verInst = view.getUint16(off, true)
      const kind = view.getUint16(off + 2, true)
      const len = view.getUint32(off + 4, true)
      if (len > to - off - 8) break
      const body = buf.subarray(off + 8, off + 8 + len)
      const rec: PptRecord = { kind, instance: verInst >> 4, body, children: [] }
      into.push(rec)
      // Container records carry ver=0xF and contain further records.
      if ((verInst & 0xf) === 0xf) walk(off + 8, off + 8 + len, rec.children)
      off += 8 + len
    }
  }
  walk(0, buf.length, out)
  return out
}

/** Slide text of a legacy .ppt: text atoms grouped per slide in order. */
function pptSlideTexts(records: PptRecord[]): string[][] {
  const slides: string[][] = []
  const find = (list: PptRecord[], kind: number): PptRecord[] => {
    const out: PptRecord[] = []
    for (const r of list) {
      if (r.kind === kind) out.push(r)
      out.push(...find(r.children, kind))
    }
    return out
  }
  // SlideListWithText (0x0FF0) instance 0 lists the real slides; instance
  // 1 and 2 carry the master and notes. Each list is a flat run of
  // SlidePersistAtom followed by its SlideTextAtom (0x0FA0/0x0FA8) text.
  const lists = find(records, RT_SLIDE_LIST_WITH_TEXT)
  const mainList = lists.find((r) => r.instance === 0) ?? lists[0]
  if (mainList) {
    let current: string[] | null = null
    for (const child of mainList.children) {
      if (child.kind === RT_SLIDE_PERSIST_ATOM) {
        current = []
        slides.push(current)
        continue
      }
      if (!current) continue
      if (child.kind === RT_TEXT_CHARS) {
        current.push(new TextDecoder('utf-16le').decode(child.body))
      } else if (child.kind === RT_TEXT_BYTES) {
        current.push(new TextDecoder('latin1').decode(child.body))
      }
    }
  }
  if (!slides.length) {
    // Fallback: every text atom in document order, one flowing document.
    const all: string[] = []
    for (const r of find(records, RT_DOCUMENT)) {
      for (const atom of find(r.children, RT_TEXT_CHARS)) {
        all.push(new TextDecoder('utf-16le').decode(atom.body))
      }
    }
    if (all.length) slides.push(all)
  }
  return slides.filter((s) => s.some((t) => t.trim()))
}

export function readLegacyPpt(bytes: Uint8Array): string[][] {
  let streams: Map<string, Uint8Array>
  try {
    streams = oleStreamNames(bytes)
  } catch (error) {
    // Internal reader failures (truncated sectors, bad directory…)
    // become one sentence the user can act on.
    if (error instanceof Error && error.message.startsWith('This .ppt file could not be read')) throw error
    throw new Error(
      'This .ppt file could not be read — it may be corrupt, or not a real PowerPoint 97–2003 file. Open it in PowerPoint or LibreOffice, save it as .pptx, and try again.',
    )
  }
  const doc = streams.get('PowerPoint Document')
  if (!doc) {
    throw new Error(
      'This file is not a PowerPoint 97–2003 deck — it may be a legacy Word or Excel file, or corrupt. Save it as .pptx and try again.',
    )
  }
  const records = readPptRecords(doc)
  // Slides live in slide containers (0x03EE) in document order, each
  // carrying its text atoms; the SlideListWithText index only names them.
  const slides: string[][] = []
  const collectSlides = (list: PptRecord[]) => {
    for (const record of list) {
      if (record.kind === 0x03ee) {
        const texts: string[] = []
        const collectText = (nodes: PptRecord[]) => {
          for (const node of nodes) {
            if (node.kind === RT_TEXT_CHARS) {
              texts.push(new TextDecoder('utf-16le').decode(node.body))
            } else if (node.kind === RT_TEXT_BYTES) {
              texts.push(new TextDecoder('latin1').decode(node.body))
            }
            if (node.children.length) collectText(node.children)
          }
        }
        collectText(record.children)
        if (texts.some((t) => t.trim())) slides.push(texts)
        continue
      }
      if (record.children.length) collectSlides(record.children)
    }
  }
  collectSlides(records)
  return slides.length ? slides : pptSlideTexts(records)
}

/**
 * Slide text as layout blocks: the first text atom is the title, a
 * multi-paragraph body atom becomes bulleted lines (its paragraphs are
 * separated by carriage returns in the text atom), and single-line
 * atoms (shape text, table cells) stay plain lines. A long
 * multi-paragraph atom is dense body copy, not a bullet list, so it
 * keeps its line breaks without markers.
 */
export function pptToBlocks(slides: string[][]): Block[] {
  const blocks: Block[] = []
  slides.forEach((slide, slideIndex) => {
    if (slideIndex) blocks.push({ kind: 'pageBreak' })
    slide.forEach((atom, atomIndex) => {
      const lines = atom
        .split(/\r\n|\r|\n|\v/)
        .map((line) => line.replace(/[\u0000-\u0008\u000e-\u001f]/g, '').trim())
        .filter(Boolean)
      const bulleted = atomIndex > 0 && lines.length > 1 && lines.length <= 8
      lines.forEach((line, lineIndex) => {
        const isTitle = atomIndex === 0 && lineIndex === 0
        const text = bulleted ? `•  ${line.replace(/^[•·\-*]\s+/, '')}` : line
        blocks.push({
          kind: 'para',
          runs: [{ text, size: isTitle ? 22 : 14, bold: isTitle }],
          indent: bulleted ? 18 : undefined,
          spaceAfter: isTitle ? 12 : 6,
        })
      })
    })
  })
  return blocks
}

/** The compound file's streams, for tests and error messages. */
export function oleStreamNames(bytes: Uint8Array): Map<string, Uint8Array> {
  return readOleStreams(bytes)
}

// --- PDF layout ----------------------------------------------------------

export type LoosePdfMeta = {
  title?: string
  author?: string
  slideMode?: boolean
  header?: HeaderFooter
  footer?: HeaderFooter
  /** Warnings from the reader (flattening disclosure, counted losses),
   *  merged ahead of the renderer's own. */
  warnings?: string[]
  excludedHidden?: number
  page?: RtfPageSetup
}

export async function looseToPdf(
  blocks: Block[],
  meta: LoosePdfMeta,
): Promise<{ bytes: Uint8Array; pages: number; excludedHidden: number; warnings: string[] }> {
  resetSafeTextStats()
  const doc = await PDFDocument.create()
  const fonts: OfficeFonts = await loadOfficeFonts(doc)
  const warnings: string[] = [...(meta.warnings ?? [])]
  const slideMode = meta.slideMode === true
  const pageW = slideMode ? PAGE_H : (meta.page?.width ?? PAGE_W)
  const pageH = slideMode ? PAGE_W : (meta.page?.height ?? PAGE_H)
  const marginTop = slideMode ? 36 : (meta.page?.marginTop ?? MARGIN)
  const marginBottom = slideMode ? 36 : (meta.page?.marginBottom ?? MARGIN)
  const marginLeft = slideMode ? 36 : (meta.page?.marginLeft ?? MARGIN)
  const marginRight = slideMode ? 36 : (meta.page?.marginRight ?? MARGIN)
  const contentW = pageW - marginLeft - marginRight
  const contentH = pageH - marginTop - marginBottom
  const pages: PDFPage[] = []
  let page: PDFPage = doc.addPage([pageW, pageH])
  pages.push(page)
  let y = pageH - marginTop
  const newPage = () => {
    page = doc.addPage([pageW, pageH])
    pages.push(page)
    y = pageH - marginTop
  }
  const ensure = (h: number) => {
    if (y - h < marginBottom && y < pageH - marginTop) newPage()
  }
  const omittedImages = new Map<string, number>()
  let hasContent = false

  for (const block of blocks) {
    if (block.kind === 'pageBreak') {
      // A break at the very top (or two in a row) must not manufacture
      // a blank page; the reader already trims trailing breaks.
      if (y < pageH - marginTop) newPage()
      continue
    }
    if (block.kind === 'image') {
      const img = await embedImageBytes(doc, block.bytes)
      if (!img) {
        const format = block.format ?? imageFormatName(block.bytes)
        omittedImages.set(format, (omittedImages.get(format) ?? 0) + 1)
        continue
      }
      hasContent = true
      // Respect the block's goal size; fall back to the native size,
      // and always fit inside the content box preserving aspect.
      let drawW = block.w > 0 ? block.w : img.width
      let drawH = block.h > 0 ? block.h : (drawW * img.height) / Math.max(1, img.width)
      const scale = Math.min(1, contentW / drawW, contentH / drawH)
      drawW *= scale
      drawH *= scale
      ensure(drawH)
      page.drawImage(img, { x: marginLeft, y: y - drawH, width: drawW, height: drawH })
      y -= drawH + 8
      continue
    }
    if (block.kind === 'tableRow') {
      const cells = block.cells.filter((c) => (c.width ?? 1) > 0)
      if (!cells.length) continue
      hasContent = true
      const declared = cells.reduce((sum, c) => sum + (c.width ?? 0), 0)
      const widths = cells.map((c) =>
        declared > 0 ? ((c.width ?? declared / cells.length) / declared) * Math.min(declared, contentW) : contentW / cells.length,
      )
      const padX = 5
      const padY = 3
      const wrapped = cells.map((cell, index) => {
        const runs = block.header ? cell.runs.map((r) => ({ ...r, bold: r.bold ?? true })) : cell.runs
        return wrapRuns(runs, Math.max(16, widths[index] - padX * 2), fonts, { size: 11 })
      })
      const rowH = Math.max(14, ...wrapped.map((lines) => linesHeight(lines, 11))) + padY * 2
      ensure(Math.min(rowH, contentH))
      let x = marginLeft
      cells.forEach((cell, index) => {
        const w = widths[index]
        if (cell.shading) {
          page.drawRectangle({ x, y: y - rowH, width: w, height: rowH, color: cell.shading })
        }
        if (cell.borders) {
          page.drawRectangle({
            x, y: y - rowH, width: w, height: rowH,
            borderColor: BORDER, borderWidth: 0.6,
          })
        }
        drawLines(page, wrapped[index], x + padX, y - padY, w - padX * 2, cell.align ?? 'left')
        x += w
      })
      y -= rowH
      continue
    }
    const explicitSize = block.runs.reduce((max, r) => Math.max(max, r.size ?? 11), 0)
    // A heading with an explicit size keeps it (LibreOffice writes
    // \fs28 for Heading 1); only unsized headings get the default ramp.
    const headingSize = block.heading
      ? explicitSize > 11.5
        ? explicitSize
        : Math.max(13, 22 - (block.heading - 1) * 2)
      : undefined
    const size = headingSize ?? (explicitSize || 11)
    const runs = block.heading
      ? block.runs.map((r) => ({ ...r, size: headingSize, bold: r.bold ?? true }))
      : block.runs
    const indent = Math.min(block.indent ?? 0, contentW / 2)
    const spacing = block.lineSpacing ? { factor: block.lineSpacing } : undefined
    const lines = wrapRuns(runs, contentW - indent, fonts, { size })
    if (!lines.length) continue
    hasContent = true
    const spaceBefore = y < pageH - marginTop ? (block.spaceBefore ?? 0) : 0
    // Split a paragraph that is taller than the remaining page across
    // pages line by line instead of drawing it off the bottom edge.
    let rest = lines
    let firstChunk = true
    while (rest.length) {
      const before = firstChunk && y < pageH - marginTop ? spaceBefore : 0
      let fit = 0
      let fitH = 0
      while (fit < rest.length && before + fitH + lineHeight(rest[fit], size, spacing) <= y - marginBottom) {
        fitH += lineHeight(rest[fit], size, spacing)
        fit++
      }
      if (!fit) {
        if (y < pageH - marginTop) {
          newPage()
          continue
        }
        fit = 1
      }
      y -= before
      const used = drawLines(page, rest.slice(0, fit), marginLeft + indent, y, contentW - indent, block.align ?? 'left', { spacing })
      y -= used
      rest = rest.slice(fit)
      firstChunk = false
      if (rest.length) newPage()
    }
    y -= block.spaceAfter ?? (block.heading ? 8 : 4)
  }

  // Header/footer, drawn last so page numbers (and the page count)
  // are real. Variants: first page, even, odd, then the default.
  const pickVariant = (furniture: HeaderFooter | undefined, index: number): Run[][] | undefined => {
    if (!furniture) return undefined
    if (index === 0 && furniture.first) return furniture.first
    if (index % 2 === 1 && furniture.even) return furniture.even
    if (index % 2 === 0 && furniture.odd) return furniture.odd
    return furniture.default ?? furniture.odd ?? furniture.even ?? furniture.first
  }
  const substitute = (paras: Run[][], index: number): Run[][] =>
    paras.map((runs) =>
      runs.map((run) => ({
        ...run,
        text: run.text
          .split(PAGE_NUMBER_PLACEHOLDER).join(String(index + 1))
          .split(PAGE_COUNT_PLACEHOLDER).join(String(pages.length)),
      })),
    )
  if (meta.header || meta.footer) {
    // Count unrepresentable furniture characters once per variant, not
    // once per page: snapshot the stats, draw, restore, then wrap each
    // distinct variant a single time for the count.
    const statsBefore = safeTextStats()
    const counted = new Set<Run[][]>()
    pages.forEach((target, index) => {
      const headerParas = pickVariant(meta.header, index)
      if (headerParas?.length) {
        counted.add(headerParas)
        let hy = pageH - Math.max(18, (meta.page?.headerDistance ?? marginTop - 28))
        for (const runs of substitute(headerParas, index)) {
          const lines = wrapRuns(runs, contentW, fonts, { size: 10 })
          hy -= drawLines(target, lines, marginLeft, hy, contentW, 'left')
        }
      }
      const footerParas = pickVariant(meta.footer, index)
      if (footerParas?.length) {
        counted.add(footerParas)
        let fy = Math.max(18, meta.page?.footerDistance ?? marginBottom - 28) + 12
        for (const runs of substitute(footerParas, index)) {
          const lines = wrapRuns(runs, contentW, fonts, { size: 10 })
          fy -= drawLines(target, lines, marginLeft, fy, contentW, 'left')
        }
      }
    })
    restoreSafeTextStats(statsBefore)
    for (const paras of counted) {
      for (const runs of substitute(paras, 0)) wrapRuns(runs, contentW, fonts, { size: 10 })
    }
  }

  if (!hasContent) {
    warnings.push('the document contained no readable text — the PDF is blank')
  }
  for (const [format, count] of omittedImages) {
    warnings.push(
      `${count} image${count === 1 ? '' : 's'} could not be embedded (${format}) and ${count === 1 ? 'was' : 'were'} omitted`,
    )
  }
  applyMetadata(doc, meta)
  const warning = safeTextWarning()
  if (warning) warnings.push(warning)
  return {
    bytes: await doc.save({ useObjectStreams: true }),
    pages: pages.length,
    excludedHidden: meta.excludedHidden ?? 0,
    warnings: [...new Set(warnings)],
  }
}
