import { PDFDocument, rgb } from '../pdf'
import type { PDFImage, PDFPage, RGB } from 'pdf-lib'
import { attr, child, childrenOf, descendant, descendants, localName, textOf, type XmlNode } from './xml'
import { openOoxml, readPartBytes, readXml } from './ooxml'
import {
  INK,
  addLinkAnnotations,
  applyMetadata,
  drawLines,
  embedImageBytes,
  hexColor,
  imageFormatName,
  linesHeight,
  loadOfficeFonts,
  resetSafeTextStats,
  safeTextWarning,
  setOutline,
  wrapRuns,
  type Align,
  type LinkRect,
  type OfficeFonts,
  type OutlineEntry,
  type Run,
} from './render'
import type JSZip from 'jszip'

/**
 * OpenDocument (ODT/ODP) reader with real formatting: automatic and
 * named styles from content.xml and styles.xml (with parent-style
 * inheritance), page layout and master-page header/footer, lists,
 * tables, images, hyperlinks and page breaks for text documents;
 * positioned shapes with fills, text frames, images, tables and
 * master background for presentations.
 *
 * Hidden content (hidden slides, text:display="none" runs, hidden
 * shapes/sections) never prints; it is counted in excludedHidden.
 * Anything that cannot be reproduced (embedded objects/charts,
 * animations, speaker notes, unembeddable images) is disclosed in
 * warnings with the same phrasing the OOXML converters use, so
 * aggregateWarnings can merge them across a batch.
 */

type Props = Record<string, string>

type StyleDef = {
  name: string
  family: string
  parent?: string
  listStyleName?: string
  masterPageName?: string
  displayName?: string
  /** property-element local name -> merged attributes (local names) */
  props: Map<string, Props>
}

type ResolvedStyle = {
  text: Props
  para: Props
  graphic: Props
  cell: Props
  column: Props
  row: Props
  table: Props
  drawingPage: Props
  listStyleName?: string
  masterPageName?: string
  chain: string[]
}

type ListLevel = {
  kind: 'bullet' | 'number' | 'image' | 'none'
  bulletChar: string
  numFormat: string
  prefix: string
  suffix: string
  displayLevels: number
  startValue?: number
  /** distance from list margin to the marker */
  markerX: number
  /** distance from list margin to the text */
  textX: number
  labelStyle?: string
}

type PageLayout = {
  name: string
  width: number
  height: number
  marginTop: number
  marginBottom: number
  marginLeft: number
  marginRight: number
  headerMinHeight: number
  headerSpacing: number
  footerMinHeight: number
  footerSpacing: number
  background?: RGB
}

type MasterPage = {
  name: string
  layoutName?: string
  styleName?: string
  node: XmlNode
  header?: XmlNode
  footer?: XmlNode
  headerLeft?: XmlNode
  footerLeft?: XmlNode
}

/** Counted losses, rendered as warnings at the end. */
class Drops {
  images = 0
  imageFormats = new Set<string>()
  objects = 0
  overflowShapes = 0
  notesSlides = 0
  animations = 0
  transitions = 0
  effects = 0
  textBoxes = 0
  hiddenSlides = 0
  hiddenRuns = 0
  excludedHidden = 0

  warnings(): string[] {
    const out: string[] = []
    if (this.images) {
      const formats = [...this.imageFormats].join(', ')
      out.push(
        `${this.images} image${this.images === 1 ? '' : 's'} could not be embedded${formats ? ` (${formats})` : ''} and ${this.images === 1 ? 'was' : 'were'} omitted`,
      )
    }
    if (this.objects) out.push(`${this.objects} chart/SmartArt/object${this.objects === 1 ? '' : 's'} not reproduced`)
    if (this.overflowShapes) {
      out.push(`text overflows its box in ${this.overflowShapes} shape${this.overflowShapes === 1 ? '' : 's'}`)
    }
    if (this.notesSlides) {
      out.push(`speaker notes on ${this.notesSlides} slide${this.notesSlides === 1 ? '' : 's'} not printed`)
    }
    if (this.animations) out.push(`${this.animations} animation${this.animations === 1 ? '' : 's'} not reproduced`)
    if (this.transitions) {
      out.push(`${this.transitions} slide transition${this.transitions === 1 ? '' : 's'} not reproduced`)
    }
    if (this.effects) out.push(`${this.effects} shape/image effect${this.effects === 1 ? '' : 's'} not reproduced`)
    if (this.textBoxes) {
      out.push(`${this.textBoxes} text box${this.textBoxes === 1 ? '' : 'es'} placed in the text flow (box position not reproduced)`)
    }
    if (this.hiddenSlides) out.push(`${this.hiddenSlides} hidden slide${this.hiddenSlides === 1 ? '' : 's'} not printed`)
    if (this.hiddenRuns) out.push(`${this.hiddenRuns} hidden text run${this.hiddenRuns === 1 ? '' : 's'} not printed`)
    return out
  }
}

// --- lengths ---------------------------------------------------------------

const UNIT_PT: Record<string, number> = {
  pt: 1,
  pc: 12,
  in: 72,
  cm: 72 / 2.54,
  mm: 72 / 25.4,
  px: 0.75,
  em: 12,
  rem: 12,
}

/** ODF length ("2.5cm", "11pt", "0.5in") to points; undefined if absent. */
function length(value: string | undefined, fallback?: number): number | undefined {
  if (value === undefined) return fallback
  const m = /^(-?[\d.]+)\s*(pt|pc|in|cm|mm|px|em|rem)?$/.exec(value.trim())
  if (!m) return fallback
  const n = Number(m[1])
  if (!Number.isFinite(n)) return fallback
  return n * (UNIT_PT[m[2] ?? 'pt'] ?? 1)
}

function percent(value: string | undefined): number | undefined {
  if (!value) return undefined
  const m = /^(-?[\d.]+)%$/.exec(value.trim())
  return m ? Number(m[1]) : undefined
}

// --- style book ------------------------------------------------------------

function propsOf(node: XmlNode | undefined): Props {
  const out: Props = {}
  if (!node?.attrs) return out
  for (const [k, v] of Object.entries(node.attrs)) out[localName(k)] = v
  return out
}

const PROP_ELEMENTS: Record<string, keyof ResolvedStyle> = {
  'text-properties': 'text',
  'paragraph-properties': 'para',
  'graphic-properties': 'graphic',
  'table-cell-properties': 'cell',
  'table-column-properties': 'column',
  'table-row-properties': 'row',
  'table-properties': 'table',
  'drawing-page-properties': 'drawingPage',
}

class StyleBook {
  styles = new Map<string, StyleDef>()
  defaults = new Map<string, StyleDef>()
  listStyles = new Map<string, Map<number, ListLevel>>()
  pageLayouts = new Map<string, PageLayout>()
  masterPages = new Map<string, MasterPage>()
  gradients = new Map<string, { start?: RGB; end?: RGB }>()
  fontGeneric = new Map<string, string>()
  private resolvedCache = new Map<string, ResolvedStyle>()

  /** Ingests one part (content.xml or styles.xml). Later parts win on
   *  name clashes, so callers feed styles.xml before content.xml. */
  ingest(root: XmlNode | null): void {
    if (!root) return
    const doc = root.children[0] ?? root
    for (const section of doc.children) {
      const name = localName(section.name)
      if (name === 'font-face-decls') {
        for (const face of section.children) {
          const faceName = attr(face, 'name')
          const generic = attr(face, 'font-family-generic')
          if (faceName && generic) this.fontGeneric.set(faceName.toLowerCase(), generic)
        }
      } else if (name === 'styles' || name === 'automatic-styles') {
        for (const node of section.children) this.ingestStyleNode(node)
      } else if (name === 'master-styles') {
        for (const node of section.children) {
          if (localName(node.name) !== 'master-page') continue
          const masterName = attr(node, 'name')
          if (!masterName) continue
          this.masterPages.set(masterName, {
            name: masterName,
            layoutName: attr(node, 'page-layout-name'),
            styleName: attr(node, 'style-name'),
            node,
            header: child(node, 'header'),
            footer: child(node, 'footer'),
            headerLeft: child(node, 'header-left'),
            footerLeft: child(node, 'footer-left'),
          })
        }
      }
    }
    // Flat ODF keeps styles directly under the root element.
    if (localName(doc.name) === 'document') {
      for (const node of doc.children) this.ingestStyleNode(node)
    }
  }

  private ingestStyleNode(node: XmlNode): void {
    const name = localName(node.name)
    if (name === 'style' || name === 'default-style') {
      const def = this.readStyleDef(node)
      if (!def) return
      if (name === 'default-style') this.defaults.set(def.family, def)
      else this.styles.set(def.name, def)
      // Presentation styles carry their outline list style nested.
      for (const inner of node.children) {
        if (localName(inner.name) === 'list-style') this.readListStyle(inner)
      }
    } else if (name === 'list-style') {
      this.readListStyle(node)
    } else if (name === 'page-layout') {
      const layoutName = attr(node, 'name')
      const propsNode = child(node, 'page-layout-properties')
      if (!layoutName || !propsNode) return
      const p = propsOf(propsNode)
      const headerProps = propsOf(child(node, 'header-style')?.children[0] ?? ({} as XmlNode))
      const footerProps = propsOf(child(node, 'footer-style')?.children[0] ?? ({} as XmlNode))
      this.pageLayouts.set(layoutName, {
        name: layoutName,
        width: length(p['page-width'], 595.28)!,
        height: length(p['page-height'], 841.89)!,
        marginTop: length(p['margin-top'], 56)!,
        marginBottom: length(p['margin-bottom'], 56)!,
        marginLeft: length(p['margin-left'], 56)!,
        marginRight: length(p['margin-right'], 56)!,
        headerMinHeight: length(headerProps['min-height'], 0)!,
        headerSpacing: length(headerProps['margin-bottom'], 0)!,
        footerMinHeight: length(footerProps['min-height'], 0)!,
        footerSpacing: length(footerProps['margin-top'], 0)!,
        background: p['background-color'] ? hexColor(p['background-color']) : undefined,
      })
    } else if (name === 'gradient') {
      const gradName = attr(node, 'name')
      if (gradName) {
        this.gradients.set(gradName, {
          start: hexColor(attr(node, 'start-color')),
          end: hexColor(attr(node, 'end-color')),
        })
      }
    }
  }

  private readStyleDef(node: XmlNode): StyleDef | null {
    const family = attr(node, 'family') ?? ''
    const styleName = attr(node, 'name') ?? ''
    if (!family) return null
    const props = new Map<string, Props>()
    for (const inner of node.children) {
      const key = localName(inner.name)
      if (!(key in PROP_ELEMENTS)) continue
      // loext:graphic-properties shares the local name and merges in.
      props.set(key, { ...(props.get(key) ?? {}), ...propsOf(inner) })
    }
    return {
      name: styleName,
      family,
      parent: attr(node, 'parent-style-name') || undefined,
      listStyleName: attr(node, 'list-style-name') || undefined,
      masterPageName: attr(node, 'master-page-name') || undefined,
      displayName: attr(node, 'display-name'),
      props,
    }
  }

  private readListStyle(node: XmlNode): void {
    const listName = attr(node, 'name')
    if (!listName) return
    const levels = new Map<number, ListLevel>()
    for (const lvl of node.children) {
      const kindName = localName(lvl.name)
      const level = Number(attr(lvl, 'level') ?? '1') || 1
      const levelPropsNode = child(lvl, 'list-level-properties')
      const lp = levelPropsNode ? propsOf(levelPropsNode) : {}
      const alignNode = levelPropsNode ? child(levelPropsNode, 'list-level-label-alignment') : undefined
      const ap = alignNode ? propsOf(alignNode) : {}
      let markerX: number
      let textX: number
      if (ap['margin-left'] !== undefined) {
        textX = length(ap['margin-left'], level * 18)!
        markerX = textX + (length(ap['text-indent'], -18) ?? -18)
      } else {
        markerX = length(lp['space-before'], (level - 1) * 18)!
        textX = markerX + (length(lp['min-label-width'], 18) ?? 18)
      }
      const numFormat = attr(lvl, 'num-format') ?? ''
      levels.set(level, {
        kind:
          kindName === 'list-level-style-bullet'
            ? 'bullet'
            : kindName === 'list-level-style-image'
              ? 'image'
              : numFormat === ''
                ? 'none'
                : 'number',
        bulletChar: attr(lvl, 'bullet-char') ?? '•',
        numFormat,
        prefix: attr(lvl, 'num-prefix') ?? '',
        suffix: attr(lvl, 'num-suffix') ?? (kindName === 'list-level-style-number' && numFormat ? '.' : ''),
        displayLevels: Math.max(1, Number(attr(lvl, 'display-levels') ?? '1') || 1),
        startValue: attr(lvl, 'start-value') ? Number(attr(lvl, 'start-value')) : undefined,
        markerX: Math.max(0, markerX),
        textX: Math.max(textX, markerX + 9),
        labelStyle: attr(lvl, 'style-name'),
      })
    }
    if (levels.size) this.listStyles.set(listName, levels)
  }

  /** Fully inherited properties for a style name (parent chain merged,
   *  nearest definition wins per attribute). */
  resolve(name: string | undefined): ResolvedStyle {
    const empty: ResolvedStyle = {
      text: {}, para: {}, graphic: {}, cell: {}, column: {}, row: {}, table: {}, drawingPage: {}, chain: [],
    }
    if (!name) return empty
    const cached = this.resolvedCache.get(name)
    if (cached) return cached
    const chain: StyleDef[] = []
    const seen = new Set<string>()
    let cursor: string | undefined = name
    while (cursor && !seen.has(cursor)) {
      seen.add(cursor)
      const def = this.styles.get(cursor)
      if (!def) break
      chain.unshift(def)
      cursor = def.parent
    }
    const out: ResolvedStyle = { ...empty, text: {}, para: {}, graphic: {}, cell: {}, column: {}, row: {}, table: {}, drawingPage: {}, chain: chain.map((d) => d.name) }
    for (const def of chain) {
      for (const [element, props] of def.props) {
        const key = PROP_ELEMENTS[element]
        if (key && key !== 'chain' && key !== 'listStyleName' && key !== 'masterPageName') {
          Object.assign(out[key] as Props, props)
        }
      }
      if (def.listStyleName) out.listStyleName = def.listStyleName
      if (def.masterPageName) out.masterPageName = def.masterPageName
    }
    this.resolvedCache.set(name, out)
    return out
  }

  /** resolve() with the family default-style underneath. Only used for
   *  paragraph/text families: the graphic default carries a blue fill
   *  that must not leak onto every shape. */
  resolveWithDefault(name: string | undefined, family: string): ResolvedStyle {
    const resolved = this.resolve(name)
    const def = this.defaults.get(family)
    if (!def) return resolved
    const base: ResolvedStyle = {
      text: {}, para: {}, graphic: {}, cell: {}, column: {}, row: {}, table: {}, drawingPage: {}, chain: [],
    }
    for (const [element, props] of def.props) {
      const key = PROP_ELEMENTS[element]
      if (key && key !== 'chain' && key !== 'listStyleName' && key !== 'masterPageName') {
        Object.assign(base[key] as Props, props)
      }
    }
    return {
      ...resolved,
      text: { ...base.text, ...resolved.text },
      para: { ...base.para, ...resolved.para },
    }
  }

  layoutForMaster(masterName: string | undefined): { master?: MasterPage; layout?: PageLayout } {
    const master = masterName ? this.masterPages.get(masterName) : undefined
    const layout = master?.layoutName ? this.pageLayouts.get(master.layoutName) : undefined
    return { master, layout }
  }

  firstMaster(): MasterPage | undefined {
    return this.masterPages.values().next().value as MasterPage | undefined
  }
}

// --- text style mapping ----------------------------------------------------

type TextState = {
  bold?: boolean
  italic?: boolean
  underline?: boolean
  strike?: boolean
  size?: number
  color?: RGB
  mono?: boolean
  serif?: boolean
  dy?: number
  highlight?: RGB
  transform?: string
  hidden?: boolean
}

const MONO_FONTS = /consolas|courier|menlo|monaco|dejavu sans mono|liberation mono|source code|fira code|jetbrains|ubuntu mono|andale mono|monospace|mono\b/
const SERIF_FONTS = /times|cambria|georgia|garamond|palatino|book antiqua|liberation serif|dejavu serif|noto serif|source serif|mincho|songti|simsun|serif\b|roman/
const SANS_FONTS = /calibri|arial|helvetica|verdana|tahoma|segoe|liberation sans|dejavu sans|noto sans|open sans|roboto|lato|sans\b|swiss|gothic/

function classifyFont(book: StyleBook, fontName: string | undefined): { mono: boolean; serif: boolean } | undefined {
  if (!fontName) return undefined
  const name = fontName.replace(/['"]/g, '').trim().toLowerCase()
  if (!name || name.startsWith('+')) return undefined
  if (MONO_FONTS.test(name)) return { mono: true, serif: false }
  if (SANS_FONTS.test(name)) return { mono: false, serif: false }
  if (SERIF_FONTS.test(name)) return { mono: false, serif: true }
  const generic = book.fontGeneric.get(name)
  if (generic === 'roman') return { mono: false, serif: true }
  if (generic === 'swiss') return { mono: false, serif: false }
  if (generic === 'modern') return { mono: true, serif: false }
  return undefined
}

/** Applies a text-properties bag onto a text state (returns a copy). */
function applyTextProps(book: StyleBook, base: TextState, props: Props): TextState {
  const out: TextState = { ...base }
  const sizePct = percent(props['font-size'])
  if (sizePct !== undefined && out.size) out.size = (out.size * sizePct) / 100
  else {
    const size = length(props['font-size'])
    if (size) out.size = size
  }
  const weight = props['font-weight']
  if (weight) out.bold = weight === 'bold' || weight === 'bolder' || Number(weight) >= 600
  const style = props['font-style']
  if (style) out.italic = style === 'italic' || style === 'oblique'
  if (props['color']) {
    const color = hexColor(props['color'])
    if (color) out.color = color
  }
  const fontClass = classifyFont(book, props['font-name'] ?? props['font-family'])
  if (fontClass) {
    out.mono = fontClass.mono
    out.serif = fontClass.serif
  }
  const underline = props['text-underline-style'] ?? props['text-underline']
  if (underline) out.underline = underline !== 'none'
  const strike = props['text-line-through-style'] ?? props['text-line-through-type']
  if (strike) out.strike = strike !== 'none'
  const position = props['text-position']
  if (position && position !== '0% 100%') {
    const size = out.size ?? 11
    if (position.startsWith('super')) out.dy = size * 0.35
    else if (position.startsWith('sub')) out.dy = -size * 0.15
    else {
      const pct = percent(position.split(/\s+/)[0])
      if (pct !== undefined && pct !== 0) out.dy = (size * pct) / 100
    }
  }
  if (props['background-color'] && props['background-color'] !== 'transparent') {
    const hl = hexColor(props['background-color'])
    if (hl) out.highlight = hl
  }
  if (props['text-transform']) out.transform = props['text-transform']
  if (props['font-variant'] === 'small-caps') out.transform = 'uppercase'
  if (props['display'] === 'none') out.hidden = true
  else if (props['display']) out.hidden = false
  return out
}

function runFromState(text: string, state: TextState, link?: string): Run {
  let value = text
  if (state.transform === 'uppercase') value = value.toUpperCase()
  else if (state.transform === 'lowercase') value = value.toLowerCase()
  else if (state.transform === 'capitalize') value = value.replace(/\b\w/g, (c) => c.toUpperCase())
  return {
    text: value,
    bold: state.bold,
    italic: state.italic,
    underline: state.underline,
    strike: state.strike,
    size: state.size,
    color: state.color,
    mono: state.mono,
    serif: state.serif,
    dy: state.dy,
    highlight: state.highlight,
    link,
  }
}

type ParaProps = {
  align: Align
  marginLeft: number
  marginRight: number
  marginTop: number
  marginBottom: number
  textIndent: number
  lineFactor: number
  lineExact?: number
  breakBefore: boolean
  breakAfter: boolean
  keepWithNext: boolean
  contextualSpacing: boolean
  background?: RGB
  borderBottom?: { width: number; color: RGB }
}

function parseBorder(value: string | undefined): { width: number; color: RGB } | undefined {
  if (!value || value === 'none' || value === 'hidden') return undefined
  const width = length(value.split(/\s+/)[0], 0.5) ?? 0.5
  const colorMatch = /#[0-9a-f]{6}/i.exec(value)
  return { width: Math.max(0.25, width), color: hexColor(colorMatch?.[0]) ?? rgb(0, 0, 0) }
}

function paraPropsOf(props: Props, fallbackAlign: Align = 'left'): ParaProps {
  const alignRaw = props['text-align']
  const align: Align =
    alignRaw === 'center'
      ? 'center'
      : alignRaw === 'end' || alignRaw === 'right'
        ? 'right'
        : alignRaw === 'justify'
          ? 'justify'
          : alignRaw === 'start' || alignRaw === 'left'
            ? 'left'
            : fallbackAlign
  let lineFactor = 0.95
  let lineExact: number | undefined
  const lineHeight = props['line-height']
  if (lineHeight) {
    const pct = percent(lineHeight)
    if (pct !== undefined) lineFactor = (pct / 100) * 0.95
    else if (lineHeight !== 'normal') {
      const exact = length(lineHeight)
      if (exact) lineExact = exact
    }
  }
  return {
    align,
    marginLeft: length(props['margin-left'], 0)!,
    marginRight: length(props['margin-right'], 0)!,
    marginTop: length(props['margin-top'], 0)!,
    marginBottom: length(props['margin-bottom'], 0)!,
    textIndent: length(props['text-indent'], 0)!,
    lineFactor,
    lineExact,
    breakBefore: props['break-before'] === 'page' || props['break-before'] === 'column',
    breakAfter: props['break-after'] === 'page' || props['break-after'] === 'column',
    keepWithNext: props['keep-with-next'] === 'always',
    contextualSpacing: props['contextual-spacing'] === 'true',
    background:
      props['background-color'] && props['background-color'] !== 'transparent'
        ? hexColor(props['background-color'])
        : undefined,
    borderBottom: parseBorder(props['border-bottom'] ?? props['border']),
  }
}

// --- shared conversion context ---------------------------------------------

type Ctx = {
  zip: JSZip
  book: StyleBook
  doc: PDFDocument
  fonts: OfficeFonts
  drops: Drops
  links: LinkRect[]
  /** current page / slide number, for page-number fields */
  pageNumber: () => number
  totalPages: () => number
  hasPageCountField: boolean
  footnotes: { marker: string; paras: XmlNode[] }[]
  footnoteSeq: number
  listCounters: Map<string, number[]>
  imageCache: Map<string, PDFImage | null>
}

async function loadImage(ctx: Ctx, href: string): Promise<PDFImage | null> {
  const cached = ctx.imageCache.get(href)
  if (cached !== undefined) return cached
  let image: PDFImage | null = null
  const path = href.replace(/^\.\//, '').replace(/^\//, '')
  let decoded = path
  try {
    decoded = decodeURIComponent(path)
  } catch {
    // keep raw
  }
  const bytes = await readPartBytes(ctx.zip, decoded)
  if (bytes) {
    image = await embedImageBytes(ctx.doc, bytes)
    if (!image) {
      ctx.drops.images++
      const format = imageFormatName(bytes)
      if (format !== 'unknown-format') ctx.drops.imageFormats.add(format)
      else if (/\.(wmf|emf|svm|svg)$/i.test(decoded)) ctx.drops.imageFormats.add(decoded.split('.').pop()!.toUpperCase())
    }
  } else if (!/^[a-z]+:/i.test(href)) {
    ctx.drops.images++
  } else {
    // Externally linked image: never fetched (browser-only, privacy).
    ctx.drops.images++
  }
  ctx.imageCache.set(href, image)
  return image
}

function imageHrefOf(frame: XmlNode): string | undefined {
  const image = child(frame, 'image') ?? descendant(frame, 'image')
  return image ? attr(image, 'href') : undefined
}

function isHiddenNode(ctx: Ctx, node: XmlNode): boolean {
  const visibility = attr(node, 'visibility')
  if (visibility === 'hidden' || visibility === 'collapsed') return true
  const styleName = attr(node, 'style-name') ?? attr(node, 'presentation-style-name')
  if (styleName) {
    const resolved = ctx.book.resolve(styleName)
    if (resolved.graphic['display'] === 'none' || resolved.text['display'] === 'none') return true
    if (resolved.drawingPage['visibility'] === 'hidden') return true
  }
  return false
}

// --- inline content ----------------------------------------------------------

type InlineItem =
  | { kind: 'run'; run: Run }
  | { kind: 'image'; frame: XmlNode }
  | { kind: 'break' }

const FIELD_CACHED = new Set([
  'variable-get', 'user-field-get', 'sequence', 'bookmark-ref', 'note-ref', 'reference-mark',
  'expression', 'text-input', 'placeholder', 'sender-firstname', 'sender-lastname', 'author-name',
  'initial-creator', 'creation-date', 'modification-date', 'print-date', 'database-display',
  'chapter', 'file-name', 'title', 'subject', 'keywords', 'description', 'template-name',
])

/**
 * Collects the inline runs of a paragraph, walking node.order so text
 * and child elements stay interleaved. Fields resolve to live values
 * (page number / page count) or their cached text; hidden runs are
 * dropped and counted; draw:frame images become inline items.
 */
function collectInlines(ctx: Ctx, node: XmlNode, state: TextState, link: string | undefined, out: InlineItem[]): void {
  for (const part of node.order) {
    if (typeof part === 'string') {
      if (part) {
        if (state.hidden) {
          if (part.trim()) {
            ctx.drops.hiddenRuns++
            ctx.drops.excludedHidden++
          }
        } else {
          out.push({ kind: 'run', run: runFromState(part, state, link) })
        }
      }
      continue
    }
    const name = localName(part.name)
    if (name === 'span' || name === 'a') {
      const styleName = attr(part, 'style-name')
      const resolved = styleName ? ctx.book.resolve(styleName) : undefined
      const next = resolved ? applyTextProps(ctx.book, state, resolved.text) : state
      const href = name === 'a' ? attr(part, 'href') : undefined
      collectInlines(ctx, part, next, href ?? link, out)
    } else if (name === 's') {
      const count = Math.max(1, Number(attr(part, 'c') ?? '1') || 1)
      if (!state.hidden) out.push({ kind: 'run', run: runFromState(' '.repeat(count), state, link) })
    } else if (name === 'tab') {
      if (!state.hidden) out.push({ kind: 'run', run: runFromState('\t', state, link) })
    } else if (name === 'line-break') {
      if (!state.hidden) out.push({ kind: 'run', run: runFromState('\n', state, link) })
    } else if (name === 'page-number') {
      // Never the cached placeholder ("<number>" in notes/master).
      if (!state.hidden) out.push({ kind: 'run', run: runFromState(String(ctx.pageNumber()), state, link) })
    } else if (name === 'page-count') {
      ctx.hasPageCountField = true
      if (!state.hidden) out.push({ kind: 'run', run: runFromState(String(ctx.totalPages()), state, link) })
    } else if (name === 'date' || name === 'time') {
      const cached = textOf(part).trim()
      if (cached && !state.hidden) out.push({ kind: 'run', run: runFromState(cached, state, link) })
    } else if (name === 'note') {
      const citation = textOf(child(part, 'note-citation')).trim() || String(++ctx.footnoteSeq)
      const body = child(part, 'note-body')
      if (!state.hidden) {
        out.push({
          kind: 'run',
          run: runFromState(citation, { ...state, size: (state.size ?? 11) * 0.75, dy: (state.size ?? 11) * 0.35 }, link),
        })
        if (body) ctx.footnotes.push({ marker: citation, paras: body.children.filter((c) => ['p', 'h'].includes(localName(c.name))) })
      }
    } else if (name === 'frame') {
      if (isHiddenNode(ctx, part)) {
        ctx.drops.excludedHidden++
        continue
      }
      if (imageHrefOf(part)) out.push({ kind: 'image', frame: part })
      else if (descendant(part, 'object') || descendant(part, 'object-ole')) ctx.drops.objects++
      else {
        // Anchored text box inside a paragraph: its text flows inline.
        for (const inner of descendants(part, 'p')) collectInlines(ctx, inner, state, link, out)
      }
    } else if (name === 'image') {
      out.push({ kind: 'image', frame: part })
    } else if (name === 'object' || name === 'object-ole' || name === 'plugin') {
      ctx.drops.objects++
    } else if (name === 'bookmark' || name === 'bookmark-start' || name === 'bookmark-end' || name === 'reference-mark-start' || name === 'reference-mark-end' || name === 'soft-page-break') {
      continue
    } else if (FIELD_CACHED.has(name) || part.children.length || part.text) {
      // Unknown inline wrapper / field: keep its (cached) text.
      collectInlines(ctx, part, state, link, out)
    }
  }
}

function headingLevelOf(ctx: Ctx, node: XmlNode, styleName: string | undefined): number | undefined {
  const outline = attr(node, 'outline-level')
  if (outline) return Math.min(9, Math.max(1, Number(outline) || 1))
  if (!styleName) return undefined
  const def = ctx.book.styles.get(styleName)
  const chainNames = [styleName, ...ctx.book.resolve(styleName).chain]
  for (const candidate of chainNames) {
    const m = /^heading[ _](\d+)$/i.exec(candidate.replace(/_20_/g, ' '))
    if (m) return Math.min(9, Number(m[1]))
    if (/^title$/i.test(candidate)) return 1
    if (/^subtitle$/i.test(candidate)) return 2
  }
  void def
  return undefined
}

const HEADING_FALLBACK = [22, 18, 16, 14, 13, 12, 12, 12, 12]

// --- block layout ------------------------------------------------------------

type BlockLayout = {
  height: number
  marginTop: number
  marginBottom: number
  breakBefore: boolean
  breakAfter: boolean
  keepWithNext: boolean
  contextualSpacing: boolean
  styleKey: string
  heading?: { level: number; title: string }
  /** table rows for page splitting (header rows repeat) */
  rows?: { height: number; draw: (page: PDFPage, x: number, top: number) => void; header: boolean }[]
  draw: (page: PDFPage, x: number, top: number) => void
}

type BlockOpts = {
  /** base text state from a containing shape / cell */
  baseText?: TextState
  basePara?: Props
  listStyleName?: string
  /** ODP: shrink text to fit is handled by caller via sizeScale */
  sizeScale?: number
  inCell?: boolean
}

function scaleRuns(runs: Run[], scale: number): Run[] {
  if (scale === 1) return runs
  return runs.map((r) => ({ ...r, size: r.size ? r.size * scale : r.size, dy: r.dy ? r.dy * scale : r.dy }))
}

async function layoutParagraph(
  ctx: Ctx,
  node: XmlNode,
  width: number,
  opts: BlockOpts,
  marker?: { text: string; markerX: number; textX: number; labelStyle?: string },
): Promise<BlockLayout[]> {
  const styleName = attr(node, 'style-name')
  const resolved = ctx.book.resolveWithDefault(styleName, 'paragraph')
  const para = paraPropsOf({ ...(opts.basePara ?? {}), ...resolved.para })
  let state = applyTextProps(ctx.book, opts.baseText ?? {}, resolved.text)
  const heading = localName(node.name) === 'h' ? headingLevelOf(ctx, node, styleName) ?? 1 : headingLevelOf(ctx, node, styleName)
  if (heading && state.size === undefined) {
    state = { ...state, size: HEADING_FALLBACK[heading - 1] ?? 12, bold: state.bold ?? true }
  }
  if (state.hidden || resolved.text['display'] === 'none') {
    if (textOf(node).trim()) {
      ctx.drops.hiddenRuns++
      ctx.drops.excludedHidden++
    }
    return []
  }
  const items: InlineItem[] = []
  collectInlines(ctx, node, state, undefined, items)
  const baseSize = (state.size ?? 11) * (opts.sizeScale ?? 1)
  const indentLeft = para.marginLeft + (marker ? marker.textX : 0)
  const contentWidth = Math.max(24, width - indentLeft - para.marginRight)
  const spacing = para.lineExact !== undefined ? { exact: para.lineExact } : { factor: para.lineFactor }
  const blocks: BlockLayout[] = []
  let pendingRuns: Run[] = []
  let firstSegment = true

  const flushRuns = (force = false) => {
    const runs = scaleRuns(pendingRuns, opts.sizeScale ?? 1)
    pendingRuns = []
    const hasText = runs.some((r) => r.text.trim())
    if (!hasText && !force) return
    const wrapWidth = Math.max(24, contentWidth - Math.max(0, para.textIndent))
    const lines = hasText ? wrapRuns(runs, wrapWidth, ctx.fonts, { size: baseSize }) : []
    const height = lines.length ? linesHeight(lines, baseSize, spacing) : baseSize * 1.34 * para.lineFactor
    const isFirst = firstSegment
    firstSegment = false
    const markerText = isFirst ? marker : undefined
    blocks.push({
      height,
      marginTop: isFirst ? para.marginTop : 0,
      marginBottom: 0,
      breakBefore: isFirst && para.breakBefore,
      breakAfter: false,
      keepWithNext: para.keepWithNext,
      contextualSpacing: para.contextualSpacing,
      styleKey: styleName ?? '',
      heading: heading && isFirst ? { level: heading, title: runs.map((r) => r.text).join('').trim() } : undefined,
      draw: (page, x, top) => {
        if (para.background) {
          page.drawRectangle({ x: x + para.marginLeft, y: top - height, width: width - para.marginLeft - para.marginRight, height, color: para.background })
        }
        if (markerText && markerText.text) {
          const labelState = markerText.labelStyle
            ? applyTextProps(ctx.book, state, ctx.book.resolve(markerText.labelStyle).text)
            : state
          const markerRuns = scaleRuns([runFromState(markerText.text, labelState)], opts.sizeScale ?? 1)
          const markerLines = wrapRuns(markerRuns, Math.max(12, markerText.textX - markerText.markerX + 6), ctx.fonts, { size: baseSize })
          drawLines(page, markerLines, x + para.marginLeft + markerText.markerX, top, markerText.textX - markerText.markerX + 6, 'left', { spacing })
        }
        if (lines.length) {
          drawLines(page, lines, x + indentLeft + Math.max(0, para.textIndent), top, wrapWidth, para.align, {
            spacing,
            onLink: (rect) => ctx.links.push(rect),
          })
        }
        if (para.borderBottom) {
          page.drawLine({
            start: { x: x + para.marginLeft, y: top - height - 1 },
            end: { x: x + width - para.marginRight, y: top - height - 1 },
            thickness: para.borderBottom.width,
            color: para.borderBottom.color,
          })
        }
      },
    })
  }

  for (const item of items) {
    if (item.kind === 'run') {
      pendingRuns.push(item.run)
    } else if (item.kind === 'image') {
      flushRuns()
      const imageBlock = await layoutImageFrame(ctx, item.frame, contentWidth, para.align, opts)
      if (imageBlock) {
        imageBlock.marginTop = firstSegment ? para.marginTop : 0
        imageBlock.breakBefore = firstSegment && para.breakBefore
        imageBlock.styleKey = styleName ?? ''
        firstSegment = false
        blocks.push(imageBlock)
      }
    }
  }
  flushRuns(blocks.length === 0)
  if (blocks.length) {
    blocks[blocks.length - 1].marginBottom = para.marginBottom
    blocks[blocks.length - 1].breakAfter = para.breakAfter
  }
  return blocks
}

async function layoutImageFrame(
  ctx: Ctx,
  frame: XmlNode,
  width: number,
  align: Align,
  opts: BlockOpts,
): Promise<BlockLayout | null> {
  const href = imageHrefOf(frame) ?? attr(frame, 'href')
  if (!href) return null
  const image = await loadImage(ctx, href)
  if (!image) return null
  let w = length(attr(frame, 'width')) ?? Math.min(width, image.width)
  let h = length(attr(frame, 'height')) ?? (w * image.height) / Math.max(1, image.width)
  if (w > width) {
    h = (h * width) / w
    w = width
  }
  const frameGraphic = ctx.book.resolve(attr(frame, 'style-name')).graphic
  const frameMarginLeft = length(frameGraphic['margin-left'], 0)!
  const xOff = (align === 'center' ? (width - w) / 2 : align === 'right' ? width - w : 0) + frameMarginLeft
  return {
    height: h,
    marginTop: 0,
    marginBottom: 0,
    breakBefore: false,
    breakAfter: false,
    keepWithNext: false,
    contextualSpacing: false,
    styleKey: '',
    draw: (page, x, top) => {
      page.drawImage(image, { x: x + xOff, y: top - h, width: w, height: h })
    },
  }
}

function formatNumber(n: number, format: string): string {
  if (format === 'a' || format === 'A') {
    let value = Math.max(1, n)
    let out = ''
    while (value > 0) {
      value--
      out = String.fromCharCode(97 + (value % 26)) + out
      value = Math.floor(value / 26)
    }
    return format === 'A' ? out.toUpperCase() : out
  }
  if (format === 'i' || format === 'I') {
    const table: [number, string][] = [
      [1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'],
      [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i'],
    ]
    let value = Math.max(1, n)
    let out = ''
    for (const [v, s] of table) while (value >= v) { out += s; value -= v }
    return format === 'I' ? out.toUpperCase() : out
  }
  return String(n)
}

function bulletText(char: string): string {
  const code = char.codePointAt(0) ?? 0x2022
  if (code >= 0xe000 && code <= 0xf8ff) return '•' // Symbol-font private use
  if ('●•·▪■◆►▸'.includes(char)) return '•'
  if ('○◦□◇'.includes(char)) return 'o'
  if (code < 0x2500) return char
  return '•'
}

async function layoutList(
  ctx: Ctx,
  node: XmlNode,
  width: number,
  opts: BlockOpts,
  level: number,
  inheritedStyleName: string | undefined,
): Promise<BlockLayout[]> {
  const styleName = attr(node, 'style-name') ?? inheritedStyleName ?? opts.listStyleName
  const levels = styleName ? ctx.book.listStyles.get(styleName) : undefined
  const levelDef = levels?.get(level) ?? levels?.get(1)
  const continueId = attr(node, 'continue-list')
  const ownId = attr(node, 'id')
  const counterKey = continueId ?? ownId ?? `${styleName ?? 'list'}:${level}:${Math.random()}`
  if (continueId || attr(node, 'continue-numbering') === 'true') {
    // counters persist under the referenced / same-style key
  }
  let counters = ctx.listCounters.get(continueId ?? counterKey)
  if (!counters) {
    counters = []
    ctx.listCounters.set(counterKey, counters)
    if (ownId) ctx.listCounters.set(ownId, counters)
  }
  const blocks: BlockLayout[] = []
  for (const item of node.children) {
    const itemName = localName(item.name)
    if (itemName !== 'list-item' && itemName !== 'list-header') continue
    const isHeader = itemName === 'list-header'
    let marker: { text: string; markerX: number; textX: number; labelStyle?: string } | undefined
    if (levelDef && !isHeader) {
      if (levelDef.kind === 'bullet' || levelDef.kind === 'image') {
        marker = { text: bulletText(levelDef.bulletChar), markerX: levelDef.markerX, textX: levelDef.textX, labelStyle: levelDef.labelStyle }
      } else if (levelDef.kind === 'number') {
        const start = attr(item, 'start-value') ? Number(attr(item, 'start-value')) : undefined
        counters[level - 1] = start ?? (counters[level - 1] ?? (levelDef.startValue ?? 1) - 1) + 1
        for (let deeper = level; deeper < counters.length; deeper++) counters[deeper] = 0
        const parts: string[] = []
        for (let l = Math.max(1, level - levelDef.displayLevels + 1); l <= level; l++) {
          const def = levels?.get(l)
          parts.push(formatNumber(counters[l - 1] || 1, def?.numFormat || '1'))
        }
        marker = {
          text: `${levelDef.prefix}${parts.join('.')}${levelDef.suffix}`,
          markerX: levelDef.markerX,
          textX: levelDef.textX,
          labelStyle: levelDef.labelStyle,
        }
      } else {
        marker = { text: '', markerX: levelDef.markerX, textX: levelDef.textX }
      }
    }
    let markerUsed = false
    for (const inner of item.children) {
      const innerName = localName(inner.name)
      if (innerName === 'list') {
        blocks.push(...(await layoutList(ctx, inner, width, opts, level + 1, styleName)))
      } else if (innerName === 'p' || innerName === 'h') {
        blocks.push(...(await layoutParagraph(ctx, inner, width, opts, markerUsed ? undefined : marker)))
        markerUsed = true
      } else {
        blocks.push(...(await layoutBlockNode(ctx, inner, width, opts)))
      }
    }
  }
  return blocks
}

async function layoutTable(ctx: Ctx, node: XmlNode, width: number, opts: BlockOpts): Promise<BlockLayout> {
  const tableStyle = ctx.book.resolve(attr(node, 'style-name'))
  const tableWidth = Math.min(width, length(tableStyle.table['width'], width) ?? width)
  const columnWidths: number[] = []
  const collectColumns = (parent: XmlNode) => {
    for (const col of childrenOf(parent, 'table-column')) {
      const colStyle = ctx.book.resolve(attr(col, 'style-name'))
      const repeated = Math.max(1, Number(attr(col, 'number-columns-repeated') ?? '1') || 1)
      const rel = colStyle.column['relative-column-width']
      const w = rel ? Number(rel.replace('*', '')) || 1 : length(colStyle.column['column-width'], 72)!
      for (let i = 0; i < repeated; i++) columnWidths.push(w)
    }
  }
  collectColumns(node)
  for (const group of childrenOf(node, 'table-column-group')) collectColumns(group)

  type RowNode = { node: XmlNode; header: boolean }
  const rowNodes: RowNode[] = []
  const collectRows = (parent: XmlNode, header: boolean) => {
    for (const row of childrenOf(parent, 'table-row')) {
      const repeated = Math.min(100, Math.max(1, Number(attr(row, 'number-rows-repeated') ?? '1') || 1))
      for (let i = 0; i < repeated; i++) rowNodes.push({ node: row, header })
    }
  }
  for (const headerGroup of childrenOf(node, 'table-header-rows')) collectRows(headerGroup, true)
  collectRows(node, false)
  for (const group of childrenOf(node, 'table-row-group')) collectRows(group, false)

  const maxCols = Math.max(
    columnWidths.length,
    ...rowNodes.map(({ node: row }) =>
      row.children.reduce((sum, cell) => {
        const n = localName(cell.name)
        if (n !== 'table-cell' && n !== 'covered-table-cell') return sum
        return sum + Math.max(1, Number(attr(cell, 'number-columns-repeated') ?? '1') || 1)
      }, 0),
    ),
    1,
  )
  while (columnWidths.length < maxCols) columnWidths.push(columnWidths[columnWidths.length - 1] ?? 72)
  const totalRaw = columnWidths.slice(0, maxCols).reduce((a, b) => a + b, 0) || 1
  const widths = columnWidths.slice(0, maxCols).map((w) => (w / totalRaw) * tableWidth)

  const rows: NonNullable<BlockLayout['rows']> = []
  for (const { node: row, header } of rowNodes) {
    const rowStyle = ctx.book.resolve(attr(row, 'style-name') ?? attr(row, 'default-cell-style-name'))
    const minRowHeight = length(rowStyle.row['row-height'] ?? rowStyle.row['min-row-height'], 0)!
    type CellLayout = {
      x: number
      w: number
      blocks: BlockLayout[]
      contentHeight: number
      padTop: number
      padBottom: number
      padLeft: number
      background?: RGB
      borders: { top?: { width: number; color: RGB }; bottom?: { width: number; color: RGB }; left?: { width: number; color: RGB }; right?: { width: number; color: RGB } }
      verticalAlign: string
    }
    const cells: CellLayout[] = []
    let colIndex = 0
    let rowHeight = minRowHeight
    for (const cell of row.children) {
      const cellName = localName(cell.name)
      if (cellName !== 'table-cell' && cellName !== 'covered-table-cell') continue
      const repeated = Math.max(1, Number(attr(cell, 'number-columns-repeated') ?? '1') || 1)
      const spanned = Math.max(1, Number(attr(cell, 'number-columns-spanned') ?? '1') || 1)
      if (cellName === 'covered-table-cell') {
        colIndex += repeated
        continue
      }
      for (let r = 0; r < repeated; r++) {
        const cellStyle = ctx.book.resolve(attr(cell, 'style-name') ?? attr(row, 'default-cell-style-name'))
        const padLeft = length(cellStyle.cell['padding-left'] ?? cellStyle.cell['padding'] ?? cellStyle.graphic['padding-left'], 5.4)!
        const padRight = length(cellStyle.cell['padding-right'] ?? cellStyle.cell['padding'] ?? cellStyle.graphic['padding-right'], 5.4)!
        const padTop = length(cellStyle.cell['padding-top'] ?? cellStyle.cell['padding'] ?? cellStyle.graphic['padding-top'], 0)!
        const padBottom = length(cellStyle.cell['padding-bottom'] ?? cellStyle.cell['padding'] ?? cellStyle.graphic['padding-bottom'], 0)!
        const cellW = widths.slice(colIndex, colIndex + spanned).reduce((a, b) => a + b, 0)
        const cellX = widths.slice(0, colIndex).reduce((a, b) => a + b, 0)
        const innerWidth = Math.max(16, cellW - padLeft - padRight)
        const blocks: BlockLayout[] = []
        for (const inner of cell.children) {
          blocks.push(...(await layoutBlockNode(ctx, inner, innerWidth, { ...opts, inCell: true })))
        }
        const contentHeight = blocks.reduce((sum, b) => sum + b.marginTop + b.height + b.marginBottom, 0)
        const background =
          (cellStyle.cell['background-color'] && cellStyle.cell['background-color'] !== 'transparent'
            ? hexColor(cellStyle.cell['background-color'])
            : undefined) ??
          (cellStyle.graphic['fill'] === 'solid' ? hexColor(cellStyle.graphic['fill-color']) : undefined)
        cells.push({
          x: cellX,
          w: cellW,
          blocks,
          contentHeight,
          padTop,
          padBottom,
          padLeft,
          background,
          borders: {
            top: parseBorder(cellStyle.cell['border-top'] ?? cellStyle.cell['border']),
            bottom: parseBorder(cellStyle.cell['border-bottom'] ?? cellStyle.cell['border']),
            left: parseBorder(cellStyle.cell['border-left'] ?? cellStyle.cell['border']),
            right: parseBorder(cellStyle.cell['border-right'] ?? cellStyle.cell['border']),
          },
          verticalAlign: cellStyle.cell['vertical-align'] ?? cellStyle.graphic['textarea-vertical-align'] ?? 'top',
        })
        rowHeight = Math.max(rowHeight, contentHeight + padTop + padBottom + 5)
        colIndex += 1
      }
    }
    const finalHeight = Math.max(rowHeight, 12)
    rows.push({
      height: finalHeight,
      header,
      draw: (page, x, top) => {
        for (const cell of cells) {
          const cellTop = top
          const cellBottom = top - finalHeight
          if (cell.background) {
            page.drawRectangle({ x: x + cell.x, y: cellBottom, width: cell.w, height: finalHeight, color: cell.background })
          }
          const extra = finalHeight - cell.padTop - cell.padBottom - cell.contentHeight
          const vOff = cell.verticalAlign === 'middle' || cell.verticalAlign === 'center' ? extra / 2 : cell.verticalAlign === 'bottom' ? extra : 0
          let cy = cellTop - cell.padTop - Math.max(0, vOff)
          for (const block of cell.blocks) {
            cy -= block.marginTop
            block.draw(page, x + cell.x + cell.padLeft, cy)
            cy -= block.height + block.marginBottom
          }
          const edge = (border: { width: number; color: RGB } | undefined, x1: number, y1: number, x2: number, y2: number) => {
            if (border) page.drawLine({ start: { x: x1, y: y1 }, end: { x: x2, y: y2 }, thickness: border.width, color: border.color })
          }
          edge(cell.borders.top, x + cell.x, cellTop, x + cell.x + cell.w, cellTop)
          edge(cell.borders.bottom, x + cell.x, cellBottom, x + cell.x + cell.w, cellBottom)
          edge(cell.borders.left, x + cell.x, cellBottom, x + cell.x, cellTop)
          edge(cell.borders.right, x + cell.x + cell.w, cellBottom, x + cell.x + cell.w, cellTop)
        }
      },
    })
  }
  const height = rows.reduce((sum, r) => sum + r.height, 0)
  return {
    height,
    marginTop: length(tableStyle.table['margin-top'], 0)!,
    marginBottom: length(tableStyle.table['margin-bottom'], 0)!,
    breakBefore: false,
    breakAfter: false,
    keepWithNext: false,
    contextualSpacing: false,
    styleKey: '',
    rows,
    draw: (page, x, top) => {
      let y = top
      for (const row of rows) {
        row.draw(page, x, y)
        y -= row.height
      }
    },
  }
}

/** Lays out one body-level node (paragraph, list, table, frame, section…). */
async function layoutBlockNode(ctx: Ctx, node: XmlNode, width: number, opts: BlockOpts): Promise<BlockLayout[]> {
  const name = localName(node.name)
  if (name === 'p' || name === 'h') return layoutParagraph(ctx, node, width, opts)
  if (name === 'list') return layoutList(ctx, node, width, opts, 1, undefined)
  if (name === 'table') return [await layoutTable(ctx, node, width, opts)]
  if (name === 'section') {
    const styleName = attr(node, 'style-name')
    const resolved = styleName ? ctx.book.resolve(styleName) : undefined
    // section-properties display="none" hides the whole section.
    const sectionProps = child(node, 'section-properties')
    const display = sectionProps ? attr(sectionProps, 'display') : resolved?.para['display']
    if (display === 'none') {
      if (textOf(node).trim()) {
        ctx.drops.hiddenRuns++
        ctx.drops.excludedHidden++
      }
      return []
    }
    const blocks: BlockLayout[] = []
    for (const inner of node.children) blocks.push(...(await layoutBlockNode(ctx, inner, width, opts)))
    return blocks
  }
  if (name === 'frame') {
    if (isHiddenNode(ctx, node)) {
      ctx.drops.excludedHidden++
      return []
    }
    const table = child(node, 'table')
    if (table) return [await layoutTable(ctx, table, Math.min(width, length(attr(node, 'width'), width) ?? width), opts)]
    if (imageHrefOf(node)) {
      const block = await layoutImageFrame(ctx, node, width, 'left', opts)
      return block ? [block] : []
    }
    if (descendant(node, 'object') || descendant(node, 'object-ole')) {
      ctx.drops.objects++
      return []
    }
    const textBox = child(node, 'text-box')
    if (textBox) {
      if (!opts.inCell && attr(node, 'anchor-type') !== 'as-char') ctx.drops.textBoxes++
      const boxWidth = Math.min(width, length(attr(node, 'width'), width) ?? width)
      const blocks: BlockLayout[] = []
      for (const inner of textBox.children) blocks.push(...(await layoutBlockNode(ctx, inner, boxWidth - 12, opts)))
      const height = blocks.reduce((sum, b) => sum + b.marginTop + b.height + b.marginBottom, 0) + 6
      const graphic = ctx.book.resolve(attr(node, 'style-name')).graphic
      const fill = graphic['fill'] === 'solid' ? hexColor(graphic['fill-color']) : undefined
      const border = graphic['stroke'] && graphic['stroke'] !== 'none' ? parseBorder(`0.75pt solid ${graphic['stroke-color'] ?? '#000000'}`) : undefined
      return [{
        height,
        marginTop: 4,
        marginBottom: 4,
        breakBefore: false,
        breakAfter: false,
        keepWithNext: false,
        contextualSpacing: false,
        styleKey: '',
        draw: (page, x, top) => {
          if (fill) page.drawRectangle({ x, y: top - height, width: boxWidth, height, color: fill })
          if (border) {
            page.drawRectangle({ x, y: top - height, width: boxWidth, height, borderColor: border.color, borderWidth: border.width })
          }
          let cy = top - 3
          for (const block of blocks) {
            cy -= block.marginTop
            block.draw(page, x + 6, cy)
            cy -= block.height + block.marginBottom
          }
        },
      }]
    }
    return []
  }
  if (name === 'custom-shape' || name === 'rect' || name === 'ellipse' || name === 'circle' || name === 'g') {
    // Drawing shapes anchored in text flow: keep their text.
    const blocks: BlockLayout[] = []
    for (const inner of node.children) {
      const innerName = localName(inner.name)
      if (innerName === 'p' || innerName === 'h' || innerName === 'list') {
        blocks.push(...(await layoutBlockNode(ctx, inner, width, opts)))
      } else if (innerName !== 'enhanced-geometry') {
        blocks.push(...(await layoutBlockNode(ctx, inner, width, opts)))
      }
    }
    return blocks
  }
  if (name === 'object' || name === 'object-ole' || name === 'plugin') {
    ctx.drops.objects++
    return []
  }
  if (name === 'sequence-decls' || name === 'forms' || name === 'scripts') return []
  // Index/TOC and other containers: render their block children.
  const blocks: BlockLayout[] = []
  for (const inner of node.children) {
    const innerName = localName(inner.name)
    if (['p', 'h', 'list', 'table', 'section', 'frame'].includes(innerName)) {
      blocks.push(...(await layoutBlockNode(ctx, inner, width, opts)))
    }
  }
  return blocks
}

async function layoutBlocks(ctx: Ctx, nodes: XmlNode[], width: number, opts: BlockOpts): Promise<BlockLayout[]> {
  const blocks: BlockLayout[] = []
  for (const node of nodes) blocks.push(...(await layoutBlockNode(ctx, node, width, opts)))
  return blocks
}

function blocksHeight(blocks: BlockLayout[]): number {
  return blocks.reduce((sum, b) => sum + b.marginTop + b.height + b.marginBottom, 0)
}

function drawBlocks(page: PDFPage, blocks: BlockLayout[], x: number, top: number): number {
  let y = top
  for (const block of blocks) {
    y -= block.marginTop
    block.draw(page, x, y)
    y -= block.height + block.marginBottom
  }
  return top - y
}

// --- package loading ---------------------------------------------------------

type OdfPackage = {
  zip: JSZip
  book: StyleBook
  content: XmlNode
  body: XmlNode
}

async function loadOdf(bytes: Uint8Array): Promise<OdfPackage> {
  const zip = await openOoxml(bytes)
  const content = await readXml(zip, 'content.xml', { strict: true, label: 'main document' })
  if (!content) throw new Error('This OpenDocument file has no content.xml part.')
  const book = new StyleBook()
  book.ingest(await readXml(zip, 'styles.xml'))
  book.ingest(content)
  const body = descendant(content, 'body') ?? content
  return { zip, book, content, body }
}

async function applyOdfMetadata(zip: JSZip, doc: PDFDocument): Promise<void> {
  const meta = await readXml(zip, 'meta.xml')
  if (!meta) return
  const text = (name: string) => textOf(descendant(meta, name)).trim() || undefined
  const keywords = descendants(meta, 'keyword').map((n) => textOf(n).trim()).filter(Boolean)
  const created = text('creation-date')
  const modified = text('date')
  applyMetadata(doc, {
    title: text('title'),
    author: text('creator') ?? text('initial-creator'),
    subject: text('subject') ?? text('description'),
    keywords: keywords.length ? keywords : undefined,
    language: text('language'),
    created: created ? new Date(created) : undefined,
    modified: modified ? new Date(modified) : undefined,
  })
}

function newCtx(zip: JSZip, book: StyleBook, doc: PDFDocument, fonts: OfficeFonts): Ctx {
  return {
    zip,
    book,
    doc,
    fonts,
    drops: new Drops(),
    links: [],
    pageNumber: () => 1,
    totalPages: () => 1,
    hasPageCountField: false,
    footnotes: [],
    footnoteSeq: 0,
    listCounters: new Map(),
    imageCache: new Map(),
  }
}

type ConvertResult = { bytes: Uint8Array; pages: number; excludedHidden: number; warnings: string[] }

function finishWarnings(ctx: Ctx, skippedLinks: number): string[] {
  const warnings = ctx.drops.warnings()
  if (skippedLinks) {
    warnings.push(`${skippedLinks} link${skippedLinks === 1 ? '' : 's'} could not be reproduced (unsafe or unresolved target)`)
  }
  const safe = safeTextWarning()
  if (safe) warnings.push(safe)
  return [...new Set(warnings)]
}

// --- ODT ---------------------------------------------------------------------

const DEFAULT_LAYOUT: PageLayout = {
  name: 'default',
  width: 595.28,
  height: 841.89,
  marginTop: 56,
  marginBottom: 56,
  marginLeft: 56,
  marginRight: 56,
  headerMinHeight: 0,
  headerSpacing: 0,
  footerMinHeight: 0,
  footerSpacing: 0,
}

async function renderOdt(pkg: OdfPackage, totalPagesHint: number): Promise<{ doc: PDFDocument; ctx: Ctx; pages: number; outline: OutlineEntry[] }> {
  const doc = await PDFDocument.create()
  const fonts = await loadOfficeFonts(doc)
  const ctx = newCtx(pkg.zip, pkg.book, doc, fonts)
  const textRoot = child(pkg.body, 'text') ?? pkg.body

  let master = pkg.book.firstMaster()
  let layout = (master?.layoutName ? pkg.book.pageLayouts.get(master.layoutName) : undefined) ?? DEFAULT_LAYOUT
  let page: PDFPage
  let pageIndex = 0
  let y = 0
  let contentTop = 0
  let contentBottom = 0
  let contentX = 0
  let contentWidth = 0
  let atPageTop = true
  let pendingSpaceAfter = 0
  let prevStyleKey = ''
  let prevContextual = false
  const outline: OutlineEntry[] = []

  ctx.pageNumber = () => Math.max(1, pageIndex)
  ctx.totalPages = () => totalPagesHint

  const headerFooterBlocks = async (node: XmlNode | undefined, width: number): Promise<BlockLayout[]> => {
    if (!node) return []
    const paras = node.children.filter((c) => ['p', 'h', 'list', 'table'].includes(localName(c.name)))
    if (!paras.length || !textOf(node).trim()) {
      // A header holding only a page-number field still prints.
      if (!descendant(node, 'page-number') && !descendant(node, 'page-count')) return []
    }
    return layoutBlocks(ctx, paras, width, {})
  }

  const drawFootnotes = async () => {
    if (!ctx.footnotes.length) return
    const notes = ctx.footnotes.splice(0)
    const blocks: BlockLayout[] = []
    for (const note of notes) {
      for (const para of note.paras) {
        blocks.push(
          ...(await layoutParagraph(ctx, para, contentWidth, { baseText: { size: 9 } }, {
            text: note.marker,
            markerX: 0,
            textX: 14,
          })),
        )
      }
    }
    const height = blocksHeight(blocks)
    const top = contentBottom + height + 6
    page.drawLine({
      start: { x: contentX, y: top + 4 },
      end: { x: contentX + Math.min(140, contentWidth * 0.35), y: top + 4 },
      thickness: 0.5,
      color: INK,
    })
    drawBlocks(page, blocks, contentX, top)
  }

  const startPage = async (nextMaster?: MasterPage) => {
    if (pageIndex > 0) await drawFootnotes()
    if (nextMaster) {
      master = nextMaster
      layout = (master.layoutName ? pkg.book.pageLayouts.get(master.layoutName) : undefined) ?? layout
    }
    pageIndex++
    page = doc.addPage([layout.width, layout.height])
    if (layout.background) {
      page.drawRectangle({ x: 0, y: 0, width: layout.width, height: layout.height, color: layout.background })
    }
    contentX = layout.marginLeft
    contentWidth = Math.max(72, layout.width - layout.marginLeft - layout.marginRight)
    const headerNode = pageIndex % 2 === 0 && master?.headerLeft ? master.headerLeft : master?.header
    const footerNode = pageIndex % 2 === 0 && master?.footerLeft ? master.footerLeft : master?.footer
    const headerBlocks = await headerFooterBlocks(headerNode, contentWidth)
    const footerBlocks = await headerFooterBlocks(footerNode, contentWidth)
    const headerHeight = headerBlocks.length ? blocksHeight(headerBlocks) + layout.headerSpacing : 0
    const footerHeight = footerBlocks.length ? blocksHeight(footerBlocks) + layout.footerSpacing : 0
    contentTop = layout.height - layout.marginTop - headerHeight
    contentBottom = layout.marginBottom + footerHeight
    if (headerBlocks.length) {
      drawBlocks(page, headerBlocks, contentX, layout.height - layout.marginTop)
    }
    if (footerBlocks.length) {
      drawBlocks(page, footerBlocks, contentX, layout.marginBottom + blocksHeight(footerBlocks))
    }
    y = contentTop
    atPageTop = true
    pendingSpaceAfter = 0
  }

  await startPage()

  const placeBlock = async (block: BlockLayout) => {
    if (block.breakBefore && !atPageTop) await startPage()
    let spaceBefore = atPageTop ? block.marginTop : pendingSpaceAfter + block.marginTop
    if (!atPageTop && prevContextual && block.contextualSpacing && prevStyleKey && prevStyleKey === block.styleKey) {
      spaceBefore = block.marginTop
    }
    if (block.rows && block.rows.length) {
      // Tables split between rows; header rows repeat on each page.
      const headerRows = block.rows.filter((r) => r.header)
      const headerHeight = headerRows.reduce((sum, r) => sum + r.height, 0)
      let firstRow = true
      for (const row of block.rows) {
        const needed = (firstRow ? spaceBefore : 0) + row.height
        if (!atPageTop && y - needed < contentBottom && row.height + headerHeight <= contentTop - contentBottom) {
          await startPage()
          let hy = y
          for (const headerRow of headerRows) {
            if (headerRow === row) continue
            headerRow.draw(page, contentX, hy)
            hy -= headerRow.height
          }
          y = hy
          atPageTop = false
        } else if (firstRow) {
          y -= spaceBefore
        }
        row.draw(page, contentX, y)
        y -= row.height
        atPageTop = false
        firstRow = false
      }
    } else {
      const keepExtra = block.keepWithNext ? 18 : 0
      if (!atPageTop && y - spaceBefore - block.height - keepExtra < contentBottom && block.height <= contentTop - contentBottom) {
        await startPage()
        spaceBefore = block.marginTop
      }
      y -= spaceBefore
      if (block.heading && block.heading.title) {
        outline.push({ title: block.heading.title, level: block.heading.level, pageIndex: pageIndex - 1, y })
      }
      block.draw(page, contentX, y)
      y -= block.height
      atPageTop = false
    }
    pendingSpaceAfter = block.marginBottom
    prevStyleKey = block.styleKey
    prevContextual = block.contextualSpacing
    if (block.breakAfter) await startPage()
  }

  // Master-page switches ride on paragraph styles; scan top-level
  // paragraphs in order and break to the new master when it changes.
  for (const node of textRoot.children) {
    const name = localName(node.name)
    if (name === 'sequence-decls' || name === 'forms' || name === 'scripts') continue
    if (name === 'p' || name === 'h') {
      const styleName = attr(node, 'style-name')
      const masterName = styleName ? pkg.book.resolve(styleName).masterPageName : undefined
      if (masterName && masterName !== master?.name) {
        const nextMaster = pkg.book.masterPages.get(masterName)
        if (nextMaster) await startPage(nextMaster)
      }
    }
    const blocks = await layoutBlockNode(ctx, node, contentWidth, {})
    for (const block of blocks) await placeBlock(block)
  }
  await drawFootnotes()
  return { doc, ctx, pages: pageIndex, outline }
}

export async function odtToPdf(bytes: Uint8Array): Promise<ConvertResult> {
  resetSafeTextStats()
  const pkg = await loadOdf(bytes)
  // Page-count fields need the total before rendering; render twice
  // only when one is present (first pass discovers it).
  let rendered = await renderOdt(pkg, 1)
  if (rendered.ctx.hasPageCountField && rendered.pages !== 1) {
    resetSafeTextStats()
    rendered = await renderOdt(pkg, rendered.pages)
  }
  const { doc, ctx, pages, outline } = rendered
  const skippedLinks = addLinkAnnotations(doc, ctx.links)
  if (outline.length) setOutline(doc, outline)
  await applyOdfMetadata(pkg.zip, doc)
  return {
    bytes: await doc.save({ useObjectStreams: true }),
    pages,
    excludedHidden: ctx.drops.excludedHidden,
    warnings: finishWarnings(ctx, skippedLinks),
  }
}

// --- ODP ---------------------------------------------------------------------

type ShapeBox = { x: number; y: number; w: number; h: number }

function shapeBox(node: XmlNode): ShapeBox | null {
  const w = length(attr(node, 'width'))
  const h = length(attr(node, 'height'))
  if (w === undefined || h === undefined) return null
  return { x: length(attr(node, 'x'), 0)!, y: length(attr(node, 'y'), 0)!, w, h }
}

/** Graphic properties with the chain cut before the generic
 *  "standard"/default styles, whose blue fill is a template default
 *  that must not paint every shape. */
function graphicPropsOf(book: StyleBook, styleName: string | undefined): Props {
  if (!styleName) return {}
  const chain: StyleDef[] = []
  const seen = new Set<string>()
  let cursor: string | undefined = styleName
  while (cursor && !seen.has(cursor)) {
    seen.add(cursor)
    if (/^(standard|default)$/i.test(cursor)) break
    const def = book.styles.get(cursor)
    if (!def) break
    chain.unshift(def)
    cursor = def.parent
  }
  const out: Props = {}
  for (const def of chain) Object.assign(out, def.props.get('graphic-properties') ?? {})
  return out
}

function fillOf(ctx: Ctx, graphic: Props): { color?: RGB; opacity?: number } {
  const fill = graphic['fill']
  if (!fill || fill === 'none') return {}
  const opacity = percent(graphic['opacity'])
  const opacityValue = opacity !== undefined ? opacity / 100 : undefined
  if (fill === 'solid') return { color: hexColor(graphic['fill-color']), opacity: opacityValue }
  if (fill === 'gradient') {
    ctx.drops.effects++
    const gradient = graphic['fill-gradient-name'] ? ctx.book.gradients.get(graphic['fill-gradient-name']) : undefined
    return { color: gradient?.start ?? hexColor(graphic['fill-color']), opacity: opacityValue }
  }
  // bitmap / hatch fills are approximated as no fill, disclosed.
  ctx.drops.effects++
  return {}
}

function strokeOf(graphic: Props): { color: RGB; width: number; dash?: number[]; opacity?: number } | undefined {
  const stroke = graphic['stroke']
  if (!stroke || stroke === 'none' || stroke === 'hidden') return undefined
  const width = Math.max(0.25, length(graphic['stroke-width'], 0.75) ?? 0.75)
  const opacity = percent(graphic['stroke-opacity'])
  return {
    color: hexColor(graphic['stroke-color']) ?? rgb(0, 0, 0),
    width,
    dash: stroke === 'dash' ? [width * 4, width * 3] : undefined,
    opacity: opacity !== undefined ? opacity / 100 : undefined,
  }
}

const SHAPE_ELEMENTS = new Set([
  'custom-shape', 'rect', 'ellipse', 'circle', 'polygon', 'polyline', 'path', 'line',
  'connector', 'frame', 'text-box', 'measure', 'caption', 'control', 'g',
])

async function renderShape(
  ctx: Ctx,
  page: PDFPage,
  pageHeight: number,
  node: XmlNode,
  offset: { x: number; y: number; scaleX: number; scaleY: number },
  slide: { display: Record<string, boolean> },
): Promise<string> {
  const name = localName(node.name)
  if (name === 'notes' || name === 'page-thumbnail' || name === 'enhanced-geometry') return ''
  if (isHiddenNode(ctx, node)) {
    ctx.drops.excludedHidden++
    return ''
  }
  const presentationClass = attr(node, 'class')
  if (presentationClass && presentationClass in slide.display && !slide.display[presentationClass]) return ''

  if (name === 'g') {
    const box = shapeBox(node)
    let childOffset = offset
    if (box) {
      // Group children use their own coordinates in LO exports; when a
      // viewBox is present they are in viewBox units instead.
      const viewBox = (attr(node, 'viewBox') ?? '').split(/\s+/).map(Number)
      if (viewBox.length === 4 && viewBox[2] > 0 && viewBox[3] > 0) {
        childOffset = {
          x: offset.x + (box.x - viewBox[0] * (box.w / viewBox[2])) * offset.scaleX,
          y: offset.y + (box.y - viewBox[1] * (box.h / viewBox[3])) * offset.scaleY,
          scaleX: offset.scaleX * (box.w / viewBox[2]),
          scaleY: offset.scaleY * (box.h / viewBox[3]),
        }
      }
    }
    let text = ''
    for (const inner of node.children) {
      text += await renderShape(ctx, page, pageHeight, inner, childOffset, slide)
    }
    return text
  }

  const rawBox = shapeBox(node)
  const box: ShapeBox | null = rawBox
    ? {
        x: offset.x + rawBox.x * offset.scaleX,
        y: offset.y + rawBox.y * offset.scaleY,
        w: rawBox.w * offset.scaleX,
        h: rawBox.h * offset.scaleY,
      }
    : null
  const styleName = attr(node, 'style-name') ?? attr(node, 'presentation-style-name')
  const graphic = graphicPropsOf(ctx.book, styleName)
  const resolved = styleName ? ctx.book.resolve(styleName) : undefined
  const rotation = Number(attr(node, 'transform')?.match(/rotate\(([\d.-]+)\)/)?.[1] ?? 0) || 0
  void rotation // rotated shapes draw unrotated; positions still land on-slide

  // Lines / connectors use endpoints instead of a box.
  if (name === 'line' || name === 'connector') {
    const stroke = strokeOf(graphic) ?? { color: rgb(0, 0, 0), width: 0.75 }
    const x1 = offset.x + (length(attr(node, 'x1'), 0) ?? 0) * offset.scaleX
    const y1 = offset.y + (length(attr(node, 'y1'), 0) ?? 0) * offset.scaleY
    const x2 = offset.x + (length(attr(node, 'x2'), 0) ?? 0) * offset.scaleX
    const y2 = offset.y + (length(attr(node, 'y2'), 0) ?? 0) * offset.scaleY
    page.drawLine({
      start: { x: x1, y: pageHeight - y1 },
      end: { x: x2, y: pageHeight - y2 },
      thickness: stroke.width,
      color: stroke.color,
      dashArray: stroke.dash,
      opacity: stroke.opacity,
    })
    return ''
  }
  if (!box) {
    // Container without geometry: render children in place.
    let text = ''
    for (const inner of node.children) {
      if (SHAPE_ELEMENTS.has(localName(inner.name))) text += await renderShape(ctx, page, pageHeight, inner, offset, slide)
    }
    return text
  }
  const pdfY = pageHeight - box.y - box.h

  if (name === 'frame') {
    const table = child(node, 'table')
    if (table) {
      // The sibling draw:image is LO's table preview bitmap; the real
      // table renders instead and the preview is not a dropped image.
      const tableBlock = await layoutTable(ctx, table, box.w, {})
      tableBlock.draw(page, box.x, pageHeight - box.y)
      return textOf(table).trim()
    }
    const href = imageHrefOf(node)
    if (href) {
      const image = await loadImage(ctx, href)
      if (image) page.drawImage(image, { x: box.x, y: pdfY, width: box.w, height: box.h })
      return ''
    }
    if (descendant(node, 'object') || descendant(node, 'object-ole') || descendant(node, 'plugin')) {
      ctx.drops.objects++
      return ''
    }
    const textBox = child(node, 'text-box')
    if (textBox) {
      return renderShapeText(ctx, page, pageHeight, node, textBox.children, box, graphic, resolved)
    }
    return ''
  }

  // Shape fill / stroke.
  const fill = fillOf(ctx, graphic)
  const stroke = strokeOf(graphic)
  const geometryType = attr(descendant(node, 'enhanced-geometry') ?? node, 'type') ?? ''
  const isEllipse = name === 'ellipse' || name === 'circle' || /ellipse|oval|circle/.test(geometryType)
  const isTriangle = /triangle/.test(geometryType)
  const isDiamond = /diamond/.test(geometryType)
  if (fill.color || stroke) {
    if (isEllipse) {
      page.drawEllipse({
        x: box.x + box.w / 2,
        y: pdfY + box.h / 2,
        xScale: box.w / 2,
        yScale: box.h / 2,
        color: fill.color,
        opacity: fill.opacity,
        borderColor: stroke?.color,
        borderWidth: stroke?.width,
        borderOpacity: stroke?.opacity,
        borderDashArray: stroke?.dash,
      })
    } else if (isTriangle || isDiamond) {
      const points = isTriangle
        ? `M ${box.x + box.w / 2} ${box.y} L ${box.x + box.w} ${box.y + box.h} L ${box.x} ${box.y + box.h} Z`
        : `M ${box.x + box.w / 2} ${box.y} L ${box.x + box.w} ${box.y + box.h / 2} L ${box.x + box.w / 2} ${box.y + box.h} L ${box.x} ${box.y + box.h / 2} Z`
      page.drawSvgPath(points, {
        x: 0,
        y: pageHeight,
        color: fill.color,
        opacity: fill.opacity,
        borderColor: stroke?.color,
        borderWidth: stroke?.width,
        borderOpacity: stroke?.opacity,
      })
    } else {
      page.drawRectangle({
        x: box.x,
        y: pdfY,
        width: box.w,
        height: box.h,
        color: fill.color,
        opacity: fill.opacity,
        borderColor: stroke?.color,
        borderWidth: stroke?.width,
        borderOpacity: stroke?.opacity,
        borderDashArray: stroke?.dash,
      })
    }
  }

  const textNodes = node.children.filter((c) => ['p', 'h', 'list', 'table'].includes(localName(c.name)))
  if (textNodes.length) {
    return renderShapeText(ctx, page, pageHeight, node, textNodes, box, graphic, resolved)
  }
  return ''
}

async function renderShapeText(
  ctx: Ctx,
  page: PDFPage,
  pageHeight: number,
  shape: XmlNode,
  textNodes: XmlNode[],
  box: ShapeBox,
  graphic: Props,
  resolved: ResolvedStyle | undefined,
): Promise<string> {
  const textStyleName = attr(shape, 'text-style-name')
  const textStyle = textStyleName ? ctx.book.resolve(textStyleName) : resolved
  const baseText = applyTextProps(ctx.book, {}, textStyle?.text ?? {})
  const padLeft = length(graphic['padding-left'], 7.1)!
  const padRight = length(graphic['padding-right'], 7.1)!
  const padTop = length(graphic['padding-top'], 3.5)!
  const padBottom = length(graphic['padding-bottom'], 3.5)!
  const innerWidth = Math.max(24, box.w - padLeft - padRight)
  const innerHeight = Math.max(12, box.h - padTop - padBottom)
  const listStyleName = resolved?.listStyleName ?? (textStyleName ? ctx.book.resolve(textStyleName).listStyleName : undefined)
  const shrinkToFit = graphic['shrink-to-fit'] === 'true' || graphic['fit-to-size'] === 'true'

  let scale = 1
  let blocks = await layoutBlocks(ctx, textNodes, innerWidth, { baseText, basePara: textStyle?.para, listStyleName, sizeScale: scale })
  let height = blocksHeight(blocks)
  if (height > innerHeight + 2 && shrinkToFit) {
    // Trial layouts must not double-count hidden runs / images.
    const savedHidden = ctx.drops.hiddenRuns
    const savedExcluded = ctx.drops.excludedHidden
    while (height > innerHeight + 2 && scale > 0.45) {
      scale *= 0.92
      blocks = await layoutBlocks(ctx, textNodes, innerWidth, { baseText, basePara: textStyle?.para, listStyleName, sizeScale: scale })
      height = blocksHeight(blocks)
    }
    ctx.drops.hiddenRuns = savedHidden
    ctx.drops.excludedHidden = savedExcluded
  }
  if (height > innerHeight + 2 && graphic['auto-grow-height'] !== 'true') ctx.drops.overflowShapes++
  const vertical = graphic['textarea-vertical-align'] ?? 'top'
  const vOff = vertical === 'middle' || vertical === 'center' ? Math.max(0, (innerHeight - height) / 2) : vertical === 'bottom' ? Math.max(0, innerHeight - height) : 0
  drawBlocks(page, blocks, box.x + padLeft, pageHeight - box.y - padTop - vOff)
  return textNodes.map((n) => textOf(n).trim()).filter(Boolean).join(' ')
}

function notesHaveText(notes: XmlNode): boolean {
  for (const para of descendants(notes, 'p')) {
    // Strip field placeholder text ("<number>", header/footer fields).
    let text = ''
    const walk = (node: XmlNode) => {
      for (const part of node.order) {
        if (typeof part === 'string') text += part
        else if (!['page-number', 'page-count', 'header', 'footer', 'date-time'].includes(localName(part.name))) walk(part)
      }
    }
    walk(para)
    if (text.trim()) return true
  }
  return false
}

export async function odpToPdf(bytes: Uint8Array): Promise<ConvertResult> {
  resetSafeTextStats()
  const pkg = await loadOdf(bytes)
  const presentation = child(pkg.body, 'presentation') ?? pkg.body
  const slides = childrenOf(presentation, 'page')
  if (!slides.length) throw new Error('This presentation has no slides.')
  const doc = await PDFDocument.create()
  const fonts = await loadOfficeFonts(doc)
  const ctx = newCtx(pkg.zip, pkg.book, doc, fonts)
  let slideNumber = 0
  let visibleSlides = 0
  const outline: OutlineEntry[] = []
  ctx.pageNumber = () => Math.max(1, slideNumber)
  ctx.totalPages = () => slides.length

  for (const slide of slides) {
    slideNumber++
    const masterName = attr(slide, 'master-page-name')
    const { master, layout } = pkg.book.layoutForMaster(masterName)
    const pageLayout = layout ?? { ...DEFAULT_LAYOUT, width: 720, height: 540 }
    const drawingPage = ctx.book.resolve(attr(slide, 'style-name')).drawingPage
    const hidden =
      attr(slide, 'visibility') === 'hidden' ||
      drawingPage['visibility'] === 'hidden' ||
      isHiddenNode(ctx, slide)
    if (hidden) {
      ctx.drops.hiddenSlides++
      ctx.drops.excludedHidden++
      continue
    }
    visibleSlides++
    const page = doc.addPage([pageLayout.width, pageLayout.height])

    // Background: slide drawing-page fill, else master fill, else white.
    const masterDrawingPage = master?.styleName ? ctx.book.resolve(master.styleName).drawingPage : {}
    const backgroundVisible = drawingPage['background-visible'] !== 'false'
    const bgProps = drawingPage['fill'] ? drawingPage : masterDrawingPage
    if (backgroundVisible && bgProps['fill'] === 'solid') {
      const bg = hexColor(bgProps['fill-color'])
      if (bg) page.drawRectangle({ x: 0, y: 0, width: pageLayout.width, height: pageLayout.height, color: bg })
    } else if (pageLayout.background) {
      page.drawRectangle({ x: 0, y: 0, width: pageLayout.width, height: pageLayout.height, color: pageLayout.background })
    }

    const display: Record<string, boolean> = {
      'page-number': drawingPage['display-page-number'] !== 'false',
      footer: drawingPage['display-footer'] !== 'false',
      'date-time': drawingPage['display-date-time'] !== 'false',
      header: drawingPage['display-header'] !== 'false',
    }
    // Master background objects (logos, footer shapes), skipping the
    // placeholder templates and the master's notes section.
    if (master && drawingPage['background-objects-visible'] !== 'false') {
      for (const shape of master.node.children) {
        const shapeName = localName(shape.name)
        if (!SHAPE_ELEMENTS.has(shapeName)) continue
        if (attr(shape, 'placeholder') === 'true') continue
        await renderShape(ctx, page, pageLayout.height, shape, { x: 0, y: 0, scaleX: 1, scaleY: 1 }, { display })
      }
    }

    let title = ''
    for (const shape of slide.children) {
      const shapeName = localName(shape.name)
      if (shapeName === 'notes') {
        if (notesHaveText(shape)) ctx.drops.notesSlides++
        continue
      }
      if (!SHAPE_ELEMENTS.has(shapeName) && shapeName !== 'table') continue
      const text = await renderShape(ctx, page, pageLayout.height, shape, { x: 0, y: 0, scaleX: 1, scaleY: 1 }, { display })
      if (!title && text.trim()) title = text.trim().slice(0, 120)
    }
    if (title) outline.push({ title, level: 1, pageIndex: visibleSlides - 1, y: pageLayout.height })

    // Animations / transitions are disclosed, never silently dropped.
    const hasAnimation = descendants(slide, 'par').some((n) => n.name.startsWith('anim:')) ||
      slide.children.some((c) => c.name.startsWith('anim:'))
    if (hasAnimation) ctx.drops.animations++
    const transition = attr(slide, 'transition-type')
    if (transition && transition !== 'none') ctx.drops.transitions++
  }

  if (!visibleSlides) throw new Error('This .odp file has no visible slides.')
  const skippedLinks = addLinkAnnotations(doc, ctx.links)
  if (outline.length) setOutline(doc, outline)
  await applyOdfMetadata(pkg.zip, doc)
  return {
    bytes: await doc.save({ useObjectStreams: true }),
    pages: visibleSlides,
    excludedHidden: ctx.drops.excludedHidden,
    warnings: finishWarnings(ctx, skippedLinks),
  }
}
