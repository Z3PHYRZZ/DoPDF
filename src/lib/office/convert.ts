import { PDFDocument } from '../pdf'
import { docxToPdf } from './docx'
import {
  PPT_TEXT_ONLY_WARNING,
  RTF_LAYOUT_WARNING,
  looseToPdf,
  pptToBlocks,
  readLegacyPpt,
  readRtfDocument,
  type LooseKind,
} from './loose'
import { odpToPdf, odtToPdf } from './odf'
import { openOoxml, sniffOfficeKind } from './ooxml'
import { pptxToPdf } from './pptx'
import { setOutline } from './render'
import { xlsxToPdf } from './xlsx'

export type OfficeKind = 'docx' | 'pptx' | 'xlsx' | LooseKind

export const OFFICE_ACCEPT =
  '.docx,.docm,.dotx,.dotm,.pptx,.pptm,.potx,.potm,.ppsx,.ppsm,.xlsx,.xlsm,.xltx,.xltm,' +
  '.rtf,.odt,.odp,.ppt,.ptt,' +
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document,' +
  'application/vnd.openxmlformats-officedocument.presentationml.presentation,' +
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,' +
  'application/rtf,.text/rtf,application/vnd.oasis.opendocument.text,' +
  'application/vnd.oasis.opendocument.presentation,application/msword,' +
  'application/vnd.ms-powerpoint'

/** Per-file guardrail: Office files beyond this are refused with a
 *  clear message instead of exhausting the tab's memory. */
export const MAX_OFFICE_BYTES = 100 * 1024 * 1024

const EXTENSION_KINDS: Record<string, OfficeKind> = {
  docx: 'docx',
  docm: 'docx',
  dotx: 'docx',
  dotm: 'docx',
  pptx: 'pptx',
  pptm: 'pptx',
  potx: 'pptx',
  potm: 'pptx',
  ppsx: 'pptx',
  ppsm: 'pptx',
  xlsx: 'xlsx',
  xlsm: 'xlsx',
  xltx: 'xlsx',
  xltm: 'xlsx',
  xlsb: 'xlsx',
  // Flattened through the loose readers: text, headings, tables and
  // pictures survive; exact layout is simplified and disclosed in the
  // result warnings (legacy .ppt is text-only).
  rtf: 'rtf',
  odt: 'odt',
  odp: 'odp',
  // .ptt is what people type for a template deck; treat it as .ppt.
  ppt: 'ppt',
  ptt: 'ppt',
}

export function officeKind(fileName: string): OfficeKind | null {
  const trimmed = fileName.trim().toLowerCase()
  const ext = trimmed.split('.').pop() ?? ''
  return EXTENSION_KINDS[ext] ?? null
}

/**
 * Kind from package contents, falling back to the extension. A renamed
 * file (xlsx saved as .docx) or a macro-enabled file converts as what
 * it is; content wins over the name.
 */
export async function sniffOffice(bytes: Uint8Array, fileName?: string): Promise<OfficeKind | null> {
  // RTF is plain text with a magic header; a renamed .rtf converts as
  // what it is instead of failing inside the DOCX reader.
  if (bytes.length >= 5 && String.fromCharCode(...bytes.slice(0, 5)) === '{\\rtf') return 'rtf'
  try {
    const zip = await openOoxml(bytes)
    const sniffed = await sniffOfficeKind(zip)
    if (sniffed) return sniffed
    // ODF packages are ZIPs too, but carry content.xml + mimetype.
    if (zip.file('content.xml')) {
      const mime = await zip.file('mimetype')?.async('string')
      if (mime?.includes('opendocument.presentation')) return 'odp'
      if (mime?.includes('opendocument.text')) return 'odt'
      if (mime?.includes('opendocument.spreadsheet')) {
        // A spreadsheet is not a text document: dumping its cells as
        // paragraphs with no warning was worse than refusing clearly.
        throw new Error(
          'OpenDocument spreadsheets (.ods) are not supported yet — open the file in LibreOffice or Excel, save it as .xlsx, and try again.',
        )
      }
      if (mime?.includes('opendocument.')) {
        throw new Error(
          'This OpenDocument file type is not supported — only text (.odt) and presentation (.odp) files convert. Save it as .docx or .pptx and try again.',
        )
      }
    }
  } catch (error) {
    // Unsupported-ODF refusals above are deliberate; anything else
    // means "not a zip", so fall through to the extension and let the
    // converter produce its usual clear error.
    if (error instanceof Error && error.message.startsWith('OpenDocument')) throw error
    if (error instanceof Error && error.message.startsWith('This OpenDocument')) throw error
  }
  return fileName ? officeKind(fileName) : null
}

export async function convertOffice(
  kind: OfficeKind,
  bytes: Uint8Array,
): Promise<{ bytes: Uint8Array; pages: number; excludedHidden: number; warnings: string[] }> {
  if (bytes.length > MAX_OFFICE_BYTES) {
    throw new Error('This file is larger than 100 MB and was refused.')
  }
  if (kind === 'docx') return await docxToPdf(bytes)
  if (kind === 'pptx') return await pptxToPdf(bytes)
  if (kind === 'xlsx') return await xlsxToPdf(bytes)
  if (kind === 'rtf') {
    const doc = readRtfDocument(bytes)
    return await looseToPdf(doc.blocks, {
      header: doc.header,
      footer: doc.footer,
      page: doc.pageSetup,
      excludedHidden: doc.excludedHidden,
      warnings: [RTF_LAYOUT_WARNING, ...doc.warnings],
    })
  }
  if (kind === 'odt') return await odtToPdf(bytes)
  if (kind === 'odp') return await odpToPdf(bytes)
  return await looseToPdf(pptToBlocks(readLegacyPpt(bytes)), {
    slideMode: true,
    warnings: [PPT_TEXT_ONLY_WARNING],
  })
}

/** Sniff-then-convert: the entry point the tool uses. */
export async function convertOfficeBytes(
  bytes: Uint8Array,
  fileName?: string,
): Promise<{ bytes: Uint8Array; pages: number; excludedHidden: number; warnings: string[]; kind: OfficeKind }> {
  const kind = await sniffOffice(bytes, fileName)
  if (!kind) {
    throw new Error(
      'only Word (.docx/.docm/.dotx/.rtf/.odt), PowerPoint (.pptx/.pptm/.ppt/.odp) and Excel (.xlsx/.xlsm) files are supported — OpenDocument spreadsheets (.ods) are not.',
    )
  }
  return { ...(await convertOffice(kind, bytes)), kind }
}

export async function mergePdfs(
  parts: Uint8Array[],
  titles?: string[],
): Promise<{ bytes: Uint8Array; pages: number }> {
  if (parts.length === 1 && !titles?.length) {
    const single = await PDFDocument.load(parts[0])
    return { bytes: parts[0], pages: single.getPageCount() }
  }
  const out = await PDFDocument.create()
  let pages = 0
  const outline: { title: string; level: number; pageIndex: number }[] = []
  for (let i = 0; i < parts.length; i++) {
    const src = await PDFDocument.load(parts[i])
    if (titles?.[i]) outline.push({ title: titles[i], level: 1, pageIndex: pages })
    const copied = await out.copyPages(src, src.getPageIndices())
    for (const p of copied) out.addPage(p)
    pages += copied.length
  }
  // One bookmark per source file so a combined PDF stays navigable.
  if (outline.length > 1) setOutline(out, outline)
  return { bytes: await out.save({ useObjectStreams: true }), pages }
}

type WarningRule = {
  pattern: RegExp
  severity: number
  render: (total: number, extras: Set<string>) => string
}

const plural = (n: number, word: string) => `${n} ${word}${n === 1 ? '' : 's'}`

// Counted warnings repeat per file in a batch ("text overflows in 84
// shapes; … in 195 shapes; … in 49 shapes"), which is unreadable,
// especially on mobile. Aggregate identical types into one line with
// the total, ordered by how much the user should care.
const WARNING_RULES: WarningRule[] = [
  {
    pattern: /^text overflows its box in (\d+) shapes?$/,
    severity: 0,
    render: (n) => `text overflows its box in ${plural(n, 'shape')}`,
  },
  {
    pattern: /^(\d+) characters? could not be represented in the PDF font and (?:was|were) replaced with "\?"$/,
    severity: 1,
    render: (n) =>
      `${plural(n, 'character')} could not be represented in the PDF font and ${n === 1 ? 'was' : 'were'} replaced with "?"`,
  },
  {
    pattern: /^(\d+) images? could not be embedded(?: \(([^)]+)\))? and (?:was|were) omitted$/,
    severity: 2,
    render: (n, extras) =>
      `${plural(n, 'image')} could not be embedded${extras.size ? ` (${[...extras].join(', ')})` : ''} and ${n === 1 ? 'was' : 'were'} omitted`,
  },
  {
    pattern: /^(\d+) chart\/SmartArt\/objects? not reproduced$/,
    severity: 3,
    render: (n) => `${plural(n, 'chart/SmartArt/object')} not reproduced`,
  },
  {
    pattern: /^(\d+) floating shapes?\/text box(?:es)? not reproduced$/,
    severity: 3,
    render: (n) => `${plural(n, 'floating shape')}/text box${n === 1 ? '' : 'es'} not reproduced`,
  },
  {
    pattern: /^(\d+) embedded objects? not reproduced$/,
    severity: 3,
    render: (n) => `${plural(n, 'embedded object')} not reproduced`,
  },
  {
    pattern: /^speaker notes on (\d+) slides? not printed$/,
    severity: 4,
    render: (n) => `speaker notes on ${plural(n, 'slide')} not printed`,
  },
  {
    pattern: /^(\d+) shape\/image effects? not reproduced$/,
    severity: 5,
    render: (n) => `${plural(n, 'shape/image effect')} not reproduced`,
  },
  {
    pattern: /^(\d+) image effects? \(duotone\/grayscale\/brightness\) not reproduced$/,
    severity: 5,
    render: (n) => `${plural(n, 'image effect')} (duotone/grayscale/brightness) not reproduced`,
  },
  {
    pattern: /^(\d+) links? could not be reproduced \(unsafe or unresolved target\)$/,
    severity: 6,
    render: (n) => `${plural(n, 'link')} could not be reproduced (unsafe or unresolved target)`,
  },
  {
    pattern: /^(\d+) Greek\/Cyrillic characters? transliterated to Latin letters$/,
    severity: 7,
    render: (n) => `${plural(n, 'Greek/Cyrillic character')} transliterated to Latin letters`,
  },
]

/**
 * Merge per-file converter warnings for a batch result note: counted
 * warnings of the same type sum into one line, identical notes
 * dedupe, and the rest keep their order after the counted ones.
 */
export function aggregateWarnings(warnings: string[]): string[] {
  const totals = new Map<number, { total: number; extras: Set<string> }>()
  const rest: string[] = []
  for (const warning of warnings) {
    // safeTextWarning joins its two counts with "; " in one string.
    for (const part of warning.split('; ')) {
      const ruleIndex = WARNING_RULES.findIndex((rule) => rule.pattern.test(part))
      if (ruleIndex === -1) {
        if (!rest.includes(part)) rest.push(part)
        continue
      }
      const match = WARNING_RULES[ruleIndex].pattern.exec(part)!
      const entry = totals.get(ruleIndex) ?? { total: 0, extras: new Set<string>() }
      entry.total += Number(match[1])
      if (match[2]) for (const extra of match[2].split(', ')) entry.extras.add(extra)
      totals.set(ruleIndex, entry)
    }
  }
  const counted = [...totals.entries()]
    .sort((a, b) => WARNING_RULES[a[0]].severity - WARNING_RULES[b[0]].severity)
    .map(([index, entry]) => WARNING_RULES[index].render(entry.total, entry.extras))
  return [...counted, ...rest]
}
