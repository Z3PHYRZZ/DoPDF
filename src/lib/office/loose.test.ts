import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import {
  PPT_TEXT_ONLY_WARNING,
  RTF_LAYOUT_WARNING,
  looseToPdf,
  pptToBlocks,
  readLegacyPpt,
  readRtfDocument,
} from './loose'
import { convertOfficeBytes, sniffOffice } from './convert'
import { extractPdf } from '../docx/extract'

const enc = (rtf: string) => new TextEncoder().encode(rtf)
const blockText = (rtf: string) =>
  readRtfDocument(enc(rtf))
    .blocks.map((b) => (b.kind === 'para' ? b.runs.map((r) => r.text).join('') : b.kind))
    .join('\n')

// 1x1 PNG, as LibreOffice writes it: hex payload inside \pict with a
// nested \picprop group and \picwgoal/\pichgoal goal size in twips.
const PNG_HEX =
  '89504e470d0a1a0a0000000d49484452000000010000000108060000001f15c4890000000a49444154789c6360000000020001e221bc330000000049454e44ae426082'

describe('RTF unicode fallback and symbols', () => {
  it('skips the \\uc fallback after \\uN, including \\\'xx escapes (café, not caféé)', () => {
    const rtf = String.raw`{\rtf1\ansi\uc1\pard\plain and caf\u233\'e9 na\u239\'efve \u8212\'97 dash \u8220\'93quotes\u8221\'94.\par}`
    expect(blockText(rtf)).toContain('and café naïve — dash “quotes”.')
  })

  it('honours \\uc0 (no fallback to skip) and plain-character fallbacks', () => {
    const rtf = String.raw`{\rtf1\ansi\uc0\pard caf\u233x\par\pard\uc1 caf\u233? done\par}`
    const text = blockText(rtf)
    expect(text).toContain('caféx')
    expect(text).toContain('café done')
  })

  it('maps private-use bullet code points and control symbols', () => {
    const rtf = String.raw`{\rtf1\ansi\uc1\pard {\listtext\pard\plain  \u61623\'3f\tab}\ilvl1\ls2 Nested item\par\pard a\~b c\-d e\_f\par}`
    const doc = readRtfDocument(enc(rtf))
    const first = doc.blocks[0]
    expect(first.kind).toBe('para')
    if (first.kind === 'para') {
      expect(first.runs.map((r) => r.text).join('')).toContain('•')
      expect(first.runs.map((r) => r.text).join('')).toContain('Nested item')
      expect(first.indent).toBe(36)
    }
    expect(blockText(rtf)).toContain('a\u00a0b')
  })

  it('keeps numbered list markers from \\listtext', () => {
    const rtf = String.raw`{\rtf1\ansi\pard {\listtext\pard\plain  2.\tab}\ilvl0\ls4 Numbered second\par}`
    expect(blockText(rtf)).toContain('2.  Numbered second')
  })
})

describe('RTF pictures', () => {
  it('embeds a PNG \\pict at its goal size, skipping nested picprop/blipuid groups', async () => {
    const rtf = String.raw`{\rtf1\ansi\pard Before\par\pard {\pict{\*\picprop{\sp{\sn wzName}{\sv pic}}}{\*\blipuid 0123456789abcdef}\picscalex60\picwgoal2880\pichgoal1440\pngblip ` +
      `\n${PNG_HEX}}\n` +
      String.raw`\par\pard Caption under image.\par}`
    const doc = readRtfDocument(enc(rtf))
    const image = doc.blocks.find((b) => b.kind === 'image')
    expect(image).toMatchObject({ kind: 'image', w: 144, h: 72, format: 'PNG' })
    const out = await looseToPdf(doc.blocks, {})
    expect(out.warnings.join(' ')).not.toMatch(/could not be embedded/)
    const pages = await extractPdf(out.bytes)
    expect(pages[0].images.length).toBeGreaterThan(0)
    expect(pages[0].images[0].width).toBeCloseTo(144, 0)
    expect(pages[0].images[0].height).toBeCloseTo(72, 0)
  })

  it('counts unsupported picture formats instead of dropping them silently', async () => {
    const rtf = String.raw`{\rtf1\ansi\pard {\pict\picwgoal1440\pichgoal1440\macpict 00112233445566778899aabbccddeeff}\par\pard {\pict\picwgoal1440\pichgoal1440\wmetafile8 0100090000030000000000000000000000000000}\par\pard Text\par}`
    const doc = readRtfDocument(enc(rtf))
    expect(doc.warnings.join(' ')).toMatch(/1 image could not be embedded \(Macintosh PICT\) and was omitted/)
    const out = await looseToPdf(doc.blocks, { warnings: doc.warnings })
    expect(out.warnings.join(' ')).toMatch(/1 image could not be embedded \(WMF\) and was omitted/)
  })

  it('fits an oversized image block inside the content width', async () => {
    const bytes = Uint8Array.from(Buffer.from(PNG_HEX, 'hex'))
    const out = await looseToPdf([{ kind: 'image', bytes, w: 2000, h: 1000, format: 'PNG' }], {})
    const pages = await extractPdf(out.bytes)
    expect(pages[0].images[0].width).toBeLessThanOrEqual(484)
    expect(pages[0].images[0].width / pages[0].images[0].height).toBeCloseTo(2, 1)
  })
})

describe('RTF page breaks, header/footer, fields', () => {
  it('treats \\pagebb as page-break-before', async () => {
    const rtf = String.raw`{\rtf1\ansi\pard First page\par\pard\pagebb Second Page Heading\par\pard After break\par}`
    const doc = readRtfDocument(enc(rtf))
    expect(doc.blocks.map((b) => b.kind)).toEqual(['para', 'pageBreak', 'para', 'para'])
    const out = await convertOfficeBytes(enc(rtf), 'doc.rtf')
    expect(out.pages).toBe(2)
    expect(out.warnings).toContain(RTF_LAYOUT_WARNING)
  })

  it('renders header/footer with a real page number, not the stored field result', async () => {
    const rtf = String.raw`{\rtf1\ansi\sectd{\header\pard\plain HEADER-TEXT fixture\par}{\footer\pard\plain FOOTER-TEXT page {\field{\*\fldinst  PAGE }{\fldrslt 3}}\par}\pard Body one\par\page\pard Body two\par}`
    const out = await convertOfficeBytes(enc(rtf), 'doc.rtf')
    expect(out.pages).toBe(2)
    const pages = await extractPdf(out.bytes)
    const texts = pages.map((p) => p.lines.map((l) => l.text).join('\n'))
    expect(texts[0]).toContain('HEADER-TEXT')
    expect(texts[0]).toContain('FOOTER-TEXT page 1')
    expect(texts[1]).toContain('FOOTER-TEXT page 2')
  })

  it('supports \\chpgn and first-page header variants', async () => {
    const rtf = String.raw`{\rtf1\ansi\sectd{\headerf\pard FIRST-HEADER\par}{\header\pard REST-HEADER\par}{\footer\pard page \chpgn  of {\field{\*\fldinst NUMPAGES}{\fldrslt 9}}\par}\pard One\par\page\pard Two\par}`
    const out = await convertOfficeBytes(enc(rtf), 'doc.rtf')
    const pages = await extractPdf(out.bytes)
    const texts = pages.map((p) => p.lines.map((l) => l.text).join('\n'))
    expect(texts[0]).toContain('FIRST-HEADER')
    expect(texts[0]).toContain('page 1 of 2')
    expect(texts[1]).toContain('REST-HEADER')
    expect(texts[1]).toContain('page 2 of 2')
  })
})

describe('RTF colour, fonts, tables', () => {
  it('parses colortbl/\\cf and fonttbl mono/serif flags', () => {
    const rtf = String.raw`{\rtf1\ansi\deff0{\fonttbl{\f0\froman\fprq2\fcharset0 Cambria;}{\f1\froman\fprq2\fcharset0 Consolas;}{\f2\fswiss\fprq2\fcharset0 Arial;}}
{\colortbl;\red0\green0\blue0;\red192\green0\blue0;}
\pard\plain {\f1 MONO-REGULAR code(); }{\b\f1 MONO-BOLD}{\cf2 REDWORD }{\f2 SANSWORD}\par}`
    const doc = readRtfDocument(enc(rtf))
    const runs = doc.blocks.flatMap((b) => (b.kind === 'para' ? b.runs : []))
    const find = (needle: string) => runs.find((r) => r.text.includes(needle))
    expect(find('MONO-REGULAR')?.mono).toBe(true)
    expect(find('MONO-BOLD')?.mono).toBe(true)
    expect(find('MONO-BOLD')?.bold).toBe(true)
    expect(find('REDWORD')?.color).toMatchObject({ red: 192 / 255, green: 0, blue: 0 })
    expect(find('SANSWORD')?.mono).toBeUndefined()
    expect(find('SANSWORD')?.serif).toBeUndefined()
  })

  it('lays out table cells with widths, shading and merges — never concatenated', async () => {
    const rtf = String.raw`{\rtf1\ansi{\colortbl;\red0\green0\blue0;\red217\green226\blue243;}
\pard Before\par
\trowd\trhdr\clcbpat2\cellx2772\clcbpat2\cellx5652\clcbpat2\cellx8532\pard\plain\intbl Name\cell\pard\plain\intbl Qty\cell\pard\plain\intbl Price\cell\row
\trowd\cellx2772\cellx5652\cellx8532\pard\plain\intbl Apples\cell\pard\plain\intbl 12\cell\pard\plain\intbl RM 3.50\cell\row
\trowd\clmgf\cellx2772\clmrg\cellx5652\cellx8532\pard\plain\intbl Merged note\cell\pard\plain\intbl\cell\pard\plain\intbl Total\cell\row
\pard After\par}`
    const doc = readRtfDocument(enc(rtf))
    const rows = doc.blocks.filter((b) => b.kind === 'tableRow')
    expect(rows).toHaveLength(3)
    if (rows[0].kind === 'tableRow') {
      expect(rows[0].cells.map((c) => c.runs.map((r) => r.text).join(''))).toEqual(['Name', 'Qty', 'Price'])
      expect(rows[0].cells[0].shading).toBeDefined()
      expect(rows[0].header).toBe(true)
    }
    if (rows[2].kind === 'tableRow') {
      expect(rows[2].cells).toHaveLength(2)
      expect(rows[2].cells[0].width).toBeCloseTo(5652 / 20, 0)
    }
    const out = await looseToPdf(doc.blocks, {})
    const text = (await extractPdf(out.bytes))[0].lines.map((l) => l.text).join('\n')
    expect(text).toContain('Name')
    expect(text).not.toContain('NameQtyPrice')
    expect(text).not.toContain('Apples12')
  })

  it('warns on an empty RTF instead of a silent blank PDF', async () => {
    const out = await convertOfficeBytes(enc(String.raw`{\rtf1\ansi\par}`), 'empty.rtf')
    expect(out.pages).toBe(1)
    expect(out.warnings.join(' ')).toMatch(/no readable text/)
    expect(out.warnings).toContain(RTF_LAYOUT_WARNING)
  })
})

describe('legacy PowerPoint', () => {
  it('splits bullet paragraphs into marked lines and keeps the title heuristic', () => {
    const blocks = pptToBlocks([
      ['Deck Title', 'First bullet\rSecond bullet\rNested sub point', 'INSIDE-RED-BOX'],
      ['Dense Slide', Array.from({ length: 14 }, (_, i) => `Dense line ${i + 1}`).join('\r')],
    ])
    const paras = blocks.filter((b) => b.kind === 'para')
    const texts = paras.map((b) => (b.kind === 'para' ? b.runs[0].text : ''))
    expect(texts).toContain('•  First bullet')
    expect(texts).toContain('•  Nested sub point')
    expect(texts).toContain('INSIDE-RED-BOX')
    expect(texts).toContain('Dense line 14')
    expect(texts.some((t) => t.startsWith('•  Dense'))).toBe(false)
    const title = paras[0]
    if (title.kind === 'para') {
      expect(title.runs[0]).toMatchObject({ text: 'Deck Title', size: 22, bold: true })
    }
    expect(blocks.some((b) => b.kind === 'pageBreak')).toBe(true)
    expect(PPT_TEXT_ONLY_WARNING).toMatch(/slide text only/)
  })

  it('gives a user-friendly error for a corrupt .ppt', async () => {
    expect(() => readLegacyPpt(enc('this is not a powerpoint file at all'))).toThrow(/could not be read/)
    expect(() => readLegacyPpt(enc('this is not a powerpoint file at all'))).not.toThrow(/OLE2/)
    await expect(convertOfficeBytes(enc('garbage'), 'deck.ppt')).rejects.toThrow(/could not be read/)
  })
})

describe('sniffing', () => {
  it('rejects an ODS spreadsheet clearly instead of dumping cells as text', async () => {
    const zip = new JSZip()
    zip.file('mimetype', 'application/vnd.oasis.opendocument.spreadsheet')
    zip.file('content.xml', '<office:document-content/>')
    const bytes = new Uint8Array(await zip.generateAsync({ type: 'nodebuffer' }))
    await expect(sniffOffice(bytes, 'sheet.ods')).rejects.toThrow(/\.ods.*not supported/)
    // Even renamed to a supported extension, the content decides.
    await expect(convertOfficeBytes(bytes, 'sheet.odt')).rejects.toThrow(/\.ods.*not supported/)
  })

  it('sniffs a renamed RTF by its magic header', async () => {
    const bytes = enc(String.raw`{\rtf1\ansi\pard Hello\par}`)
    await expect(sniffOffice(bytes, 'notes.docx')).resolves.toBe('rtf')
    const out = await convertOfficeBytes(bytes, 'notes.docx')
    expect(out.kind).toBe('rtf')
  })
})
