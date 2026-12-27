import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { PDFDocument, PDFName } from 'pdf-lib'
import { odtToPdf, odpToPdf } from './odf'
import { extractPdf } from '../docx/extract'

const PNG = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAIAAACQkWg2AAAAFklEQVR4nGM4YWREEmIY1TCqYfhqAAAUBCwQ4b89uwAAAABJRU5ErkJggg==',
  'base64',
)
// Placeable WMF header: a vector metafile embedImageBytes cannot embed.
const WMF = Buffer.from([0xd7, 0xcd, 0xc6, 0x9a, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0])

const NS =
  'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" ' +
  'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" ' +
  'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" ' +
  'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" ' +
  'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" ' +
  'xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0" ' +
  'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" ' +
  'xmlns:xlink="http://www.w3.org/1999/xlink" ' +
  'xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" ' +
  'xmlns:dc="http://purl.org/dc/elements/1.1/" ' +
  'xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0"'

async function extractText(bytes: Uint8Array) {
  const pages = await extractPdf(bytes)
  return {
    pages,
    text: pages.map((p) => p.lines.map((l) => l.text).join('\n')),
  }
}

/** LibreOffice-shaped ODT: named styles + page layout + master header/
 *  footer in styles.xml, automatic styles (P1/T1…) in content.xml. */
async function odtFixture(): Promise<Uint8Array> {
  const zip = new JSZip()
  zip.file('mimetype', 'application/vnd.oasis.opendocument.text')
  zip.file(
    'styles.xml',
    `<?xml version="1.0" encoding="UTF-8"?>
    <office:document-styles ${NS} office:version="1.3">
      <office:styles>
        <style:default-style style:family="paragraph">
          <style:text-properties style:font-name="Cambria" fo:font-size="11pt"/>
        </style:default-style>
        <style:style style:name="Standard" style:family="paragraph">
          <style:paragraph-properties fo:margin-top="0in" fo:margin-bottom="0.139in" fo:line-height="115%"/>
        </style:style>
        <style:style style:name="Heading_20_1" style:display-name="Heading 1" style:family="paragraph" style:parent-style-name="Standard">
          <style:paragraph-properties fo:margin-top="0.3335in" fo:margin-bottom="0in"/>
          <style:text-properties style:font-name="Calibri" fo:font-size="14pt" fo:font-weight="bold" fo:color="#365f91"/>
        </style:style>
        <style:style style:name="Header" style:family="paragraph" style:parent-style-name="Standard">
          <style:paragraph-properties fo:margin-bottom="0in" fo:line-height="100%"/>
        </style:style>
        <style:style style:name="Footer" style:family="paragraph" style:parent-style-name="Standard">
          <style:paragraph-properties fo:margin-bottom="0in" fo:line-height="100%"/>
        </style:style>
        <text:list-style style:name="WWNum1">
          <text:list-level-style-bullet text:level="1" text:bullet-char="•">
            <style:list-level-properties text:list-level-position-and-space-mode="label-alignment">
              <style:list-level-label-alignment text:list-tab-stop-position="0.25in" fo:text-indent="-0.25in" fo:margin-left="0.25in"/>
            </style:list-level-properties>
          </text:list-level-style-bullet>
        </text:list-style>
        <text:list-style style:name="WWNum5">
          <text:list-level-style-number text:level="1" style:num-suffix="." style:num-format="1">
            <style:list-level-properties text:list-level-position-and-space-mode="label-alignment">
              <style:list-level-label-alignment text:list-tab-stop-position="0.25in" fo:text-indent="-0.25in" fo:margin-left="0.25in"/>
            </style:list-level-properties>
          </text:list-level-style-number>
        </text:list-style>
      </office:styles>
      <office:automatic-styles>
        <style:page-layout style:name="Mpm1">
          <style:page-layout-properties fo:page-width="8.5in" fo:page-height="11in" fo:margin-top="0.5in" fo:margin-bottom="0.5in" fo:margin-left="1.25in" fo:margin-right="1.25in"/>
          <style:header-style><style:header-footer-properties fo:min-height="0.5in" fo:margin-bottom="0.4602in"/></style:header-style>
          <style:footer-style><style:header-footer-properties fo:min-height="0.5in" fo:margin-top="0.4602in"/></style:footer-style>
        </style:page-layout>
      </office:automatic-styles>
      <office:master-styles>
        <style:master-page style:name="Standard" style:page-layout-name="Mpm1">
          <style:header><text:p text:style-name="Header">HEADER-TEXT fixture</text:p></style:header>
          <style:footer><text:p text:style-name="Footer">FOOTER-TEXT page <text:page-number text:select-page="current">2</text:page-number> of <text:page-count>9</text:page-count></text:p></style:footer>
        </style:master-page>
      </office:master-styles>
    </office:document-styles>`,
  )
  zip.file(
    'content.xml',
    `<?xml version="1.0" encoding="UTF-8"?>
    <office:document-content ${NS} office:version="1.3">
      <office:automatic-styles>
        <style:style style:name="P1" style:family="paragraph" style:parent-style-name="Standard">
          <style:paragraph-properties fo:margin-bottom="0in" fo:line-height="100%"/>
          <style:text-properties style:font-name="Cambria" fo:font-size="11pt"/>
        </style:style>
        <style:style style:name="P2" style:family="paragraph" style:parent-style-name="Heading_20_1">
          <style:paragraph-properties fo:break-before="page"/>
        </style:style>
        <style:style style:name="T1" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style>
        <style:style style:name="T2" style:family="text"><style:text-properties fo:color="#c00000"/></style:style>
        <style:style style:name="T3" style:family="text"><style:text-properties style:font-name="Consolas" fo:font-weight="bold"/></style:style>
        <style:style style:name="T4" style:family="text"><style:text-properties text:display="none"/></style:style>
        <style:style style:name="Table1" style:family="table">
          <style:table-properties style:width="6in" table:align="left"/>
        </style:style>
        <style:style style:name="Table1.A" style:family="table-column">
          <style:table-column-properties style:column-width="2in"/>
        </style:style>
        <style:style style:name="Table1.A1" style:family="table-cell">
          <style:table-cell-properties fo:background-color="#d9e2f3" fo:padding-left="0.075in" fo:padding-right="0.075in" fo:border="0.5pt solid #000000"/>
        </style:style>
        <style:style style:name="Table1.A2" style:family="table-cell">
          <style:table-cell-properties fo:padding-left="0.075in" fo:padding-right="0.075in" fo:border="0.5pt solid #000000"/>
        </style:style>
        <style:style style:name="fr1" style:family="graphic">
          <style:graphic-properties fo:margin-left="0.1256in" draw:fill="none"/>
        </style:style>
      </office:automatic-styles>
      <office:body><office:text>
        <text:h text:style-name="Heading_20_1" text:outline-level="1">Heading One Title</text:h>
        <text:p text:style-name="Standard">Normal <text:span text:style-name="T1">BOLDWORD</text:span> <text:span text:style-name="T2">REDWORD</text:span> <text:span text:style-name="T3">MONO-BOLD</text:span><text:span text:style-name="T4">SECRET-HIDDEN</text:span></text:p>
        <text:list text:style-name="WWNum1">
          <text:list-item><text:p text:style-name="Standard">List item alpha</text:p></text:list-item>
          <text:list-item><text:p text:style-name="Standard">List item beta</text:p></text:list-item>
        </text:list>
        <text:list text:style-name="WWNum5">
          <text:list-item><text:p text:style-name="Standard">Numbered first</text:p></text:list-item>
          <text:list-item><text:p text:style-name="Standard">Numbered second</text:p></text:list-item>
        </text:list>
        <table:table table:name="Table1" table:style-name="Table1">
          <table:table-column table:style-name="Table1.A" table:number-columns-repeated="3"/>
          <table:table-row>
            <table:table-cell table:style-name="Table1.A1"><text:p text:style-name="P1">Name</text:p></table:table-cell>
            <table:table-cell table:style-name="Table1.A1"><text:p text:style-name="P1">Qty</text:p></table:table-cell>
            <table:table-cell table:style-name="Table1.A1"><text:p text:style-name="P1">Price</text:p></table:table-cell>
          </table:table-row>
          <table:table-row>
            <table:table-cell table:style-name="Table1.A2" table:number-columns-spanned="2"><text:p text:style-name="P1">Merged note cell</text:p></table:table-cell>
            <table:covered-table-cell/>
            <table:table-cell table:style-name="Table1.A2"><text:p text:style-name="P1">Total RM 42</text:p></table:table-cell>
          </table:table-row>
        </table:table>
        <text:p text:style-name="Standard">Link: <text:a xlink:type="simple" xlink:href="https://example.com/dopdf">LINKTEXT</text:a></text:p>
        <text:p text:style-name="Standard"><draw:frame draw:style-name="fr1" draw:name="Picture 1" text:anchor-type="as-char" svg:width="3in" svg:height="1.875in"><draw:image xlink:href="Pictures/photo.png" xlink:type="simple" draw:mime-type="image/png"/></draw:frame></text:p>
        <text:p text:style-name="Standard">Caption under image.</text:p>
        <draw:frame draw:name="Chart 1" text:anchor-type="paragraph" svg:width="4in" svg:height="2in"><draw:object xlink:href="./Object 1"/></draw:frame>
        <text:h text:style-name="P2" text:outline-level="1">Second Page Heading</text:h>
        <text:p text:style-name="Standard">Text after explicit page break. ENDMARKER.</text:p>
      </office:text></office:body>
    </office:document-content>`,
  )
  zip.file('Pictures/photo.png', PNG)
  zip.file(
    'meta.xml',
    `<?xml version="1.0"?><office:document-meta ${NS}><office:meta><dc:title>Fixture Title</dc:title><dc:creator>Nyot</dc:creator></office:meta></office:document-meta>`,
  )
  return await zip.generateAsync({ type: 'uint8array' })
}

/** LibreOffice-shaped ODP: 16:9 master layout, dark first slide,
 *  shape fills, bullets, table frame with preview image, notes with a
 *  page-number placeholder, a hidden slide and a WMF picture. */
async function odpFixture(): Promise<Uint8Array> {
  const zip = new JSZip()
  zip.file('mimetype', 'application/vnd.oasis.opendocument.presentation')
  zip.file(
    'styles.xml',
    `<?xml version="1.0" encoding="UTF-8"?>
    <office:document-styles ${NS} office:version="1.3">
      <office:styles>
        <style:style style:name="standard" style:family="graphic">
          <style:graphic-properties draw:fill="solid" draw:fill-color="#729fcf"/>
        </style:style>
      </office:styles>
      <office:automatic-styles>
        <style:page-layout style:name="PM1">
          <style:page-layout-properties fo:margin-top="0cm" fo:margin-bottom="0cm" fo:margin-left="0cm" fo:margin-right="0cm" fo:page-width="33.858cm" fo:page-height="19.05cm" style:print-orientation="landscape"/>
        </style:page-layout>
        <style:style style:name="Mdp1" style:family="drawing-page">
          <style:drawing-page-properties draw:fill="solid" draw:fill-color="#ffffff"/>
        </style:style>
      </office:automatic-styles>
      <office:master-styles>
        <style:master-page style:name="DEFAULT" style:page-layout-name="PM1" draw:style-name="Mdp1">
          <draw:frame draw:layer="backgroundobjects" svg:width="30.471cm" svg:height="3.18cm" svg:x="1.692cm" svg:y="0.76cm" presentation:class="title" presentation:placeholder="true"><draw:text-box/></draw:frame>
        </style:master-page>
      </office:master-styles>
    </office:document-styles>`,
  )
  zip.file(
    'content.xml',
    `<?xml version="1.0" encoding="UTF-8"?>
    <office:document-content ${NS} office:version="1.3">
      <office:automatic-styles>
        <style:style style:name="dp1" style:family="drawing-page">
          <style:drawing-page-properties presentation:background-visible="true" draw:fill="solid" draw:fill-color="#1f3864" presentation:display-page-number="false"/>
        </style:style>
        <style:style style:name="dp3" style:family="drawing-page">
          <style:drawing-page-properties presentation:background-visible="true"/>
        </style:style>
        <style:style style:name="gr1" style:family="graphic" style:parent-style-name="standard">
          <style:graphic-properties draw:stroke="none" draw:fill="none" draw:textarea-vertical-align="middle" fo:padding-top="0.125cm" fo:padding-bottom="0.125cm" fo:padding-left="0.25cm" fo:padding-right="0.25cm"/>
        </style:style>
        <style:style style:name="gr3" style:family="graphic" style:parent-style-name="standard">
          <style:graphic-properties draw:stroke="solid" svg:stroke-width="0.035cm" svg:stroke-color="#000000" draw:fill="solid" draw:fill-color="#c00000" fo:padding-left="0.25cm" fo:padding-right="0.25cm"/>
        </style:style>
        <style:style style:name="gr9" style:family="graphic" style:parent-style-name="standard">
          <style:graphic-properties draw:stroke="none" draw:fill="none" fo:padding-left="0.25cm" fo:padding-right="0.25cm"/>
        </style:style>
        <style:style style:name="P1" style:family="paragraph">
          <style:paragraph-properties fo:margin-left="0cm" fo:margin-top="0cm" fo:margin-bottom="0cm" fo:line-height="100%" fo:text-align="start"/>
        </style:style>
        <style:style style:name="P2" style:family="paragraph">
          <style:text-properties fo:font-size="18pt"/>
        </style:style>
        <style:style style:name="T1" style:family="text">
          <style:text-properties fo:color="#ffffff" style:font-name="Calibri" fo:font-size="40pt" fo:font-weight="bold"/>
        </style:style>
        <style:style style:name="T3" style:family="text">
          <style:text-properties fo:color="#ffffff" style:font-name="Calibri" fo:font-size="16pt" fo:font-weight="bold"/>
        </style:style>
        <style:style style:name="T5" style:family="text">
          <style:text-properties fo:color="#000000" style:font-name="Calibri" fo:font-size="32pt" fo:font-weight="bold"/>
        </style:style>
        <style:style style:name="T6" style:family="text">
          <style:text-properties fo:color="#000000" style:font-name="Calibri" fo:font-size="18pt"/>
        </style:style>
        <style:style style:name="co1" style:family="table-column">
          <style:table-column-properties style:column-width="7.62cm"/>
        </style:style>
        <style:style style:name="ce1" style:family="table-cell">
          <style:graphic-properties draw:fill="solid" draw:fill-color="#d9e2f3" fo:padding-left="0.254cm" fo:padding-right="0.254cm"/>
        </style:style>
        <text:list-style style:name="L6">
          <text:list-level-style-bullet text:level="1" text:bullet-char="•">
            <style:list-level-properties text:min-label-width="0.953cm"/>
          </text:list-level-style-bullet>
          <text:list-level-style-bullet text:level="2" text:bullet-char="•">
            <style:list-level-properties text:space-before="0.952cm" text:min-label-width="0.953cm"/>
          </text:list-level-style-bullet>
        </text:list-style>
      </office:automatic-styles>
      <office:body><office:presentation>
        <draw:page draw:name="page1" draw:style-name="dp1" draw:master-page-name="DEFAULT">
          <draw:custom-shape draw:name="Text 0" draw:style-name="gr1" draw:text-style-name="P2" svg:width="30.479cm" svg:height="2.539cm" svg:x="1.524cm" svg:y="1.27cm">
            <text:p text:style-name="P1"><text:span text:style-name="T1">Deck Title Slide</text:span></text:p>
            <draw:enhanced-geometry draw:type="ooxml-rect"/>
          </draw:custom-shape>
          <draw:custom-shape draw:name="Shape 2" draw:style-name="gr3" svg:width="7.619cm" svg:height="4.063cm" svg:x="1.524cm" svg:y="7.62cm">
            <text:p text:style-name="P1"><text:span text:style-name="T3">INSIDE-RED-BOX</text:span></text:p>
            <draw:enhanced-geometry draw:type="ooxml-rect"/>
          </draw:custom-shape>
          <draw:frame draw:name="Image 0" draw:style-name="gr1" svg:width="12.191cm" svg:height="7.619cm" svg:x="18.796cm" svg:y="7.112cm">
            <draw:image xlink:href="Pictures/photo.png" xlink:type="simple" draw:mime-type="image/png"/>
          </draw:frame>
          <presentation:notes>
            <draw:frame presentation:class="notes" presentation:placeholder="true" svg:width="15cm" svg:height="10cm" svg:x="1.9cm" svg:y="12cm">
              <draw:text-box><text:p text:style-name="P1">SECRET SPEAKER NOTES</text:p></draw:text-box>
            </draw:frame>
            <draw:frame presentation:class="page-number" svg:width="8cm" svg:height="1.27cm" svg:x="10cm" svg:y="24cm">
              <draw:text-box><text:p text:style-name="P1"><text:page-number>&lt;number&gt;</text:page-number></text:p></draw:text-box>
            </draw:frame>
          </presentation:notes>
        </draw:page>
        <draw:page draw:name="page2" draw:style-name="dp3" draw:master-page-name="DEFAULT">
          <draw:custom-shape draw:name="Text 0" draw:style-name="gr1" draw:text-style-name="P2" svg:width="30.479cm" svg:height="2.031cm" svg:x="1.524cm" svg:y="1.016cm">
            <text:p text:style-name="P1"><text:span text:style-name="T5">Bullets And Table</text:span></text:p>
            <draw:enhanced-geometry draw:type="ooxml-rect"/>
          </draw:custom-shape>
          <draw:custom-shape draw:name="Text 1" draw:style-name="gr9" draw:text-style-name="P2" svg:width="15.239cm" svg:height="6.603cm" svg:x="1.524cm" svg:y="3.556cm">
            <text:list text:style-name="L6">
              <text:list-item><text:p text:style-name="P1"><text:span text:style-name="T6">First bullet point</text:span></text:p></text:list-item>
              <text:list-item>
                <text:list>
                  <text:list-item><text:p text:style-name="P1"><text:span text:style-name="T6">Nested sub point</text:span></text:p></text:list-item>
                </text:list>
              </text:list-item>
            </text:list>
            <draw:enhanced-geometry draw:type="ooxml-rect"/>
          </draw:custom-shape>
          <draw:frame draw:name="Table 0" svg:width="15.239cm" svg:height="2.492cm" svg:x="1.524cm" svg:y="10.922cm">
            <table:table>
              <table:table-column table:style-name="co1"/>
              <table:table-column table:style-name="co1"/>
              <table:table-row table:default-cell-style-name="ce1">
                <table:table-cell><text:p text:style-name="P1">Col A</text:p></table:table-cell>
                <table:table-cell><text:p text:style-name="P1">Col B</text:p></table:table-cell>
              </table:table-row>
              <table:table-row>
                <table:table-cell><text:p text:style-name="P1">cell-1</text:p></table:table-cell>
                <table:table-cell><text:p text:style-name="P1">cell-2</text:p></table:table-cell>
              </table:table-row>
            </table:table>
            <draw:image xlink:href="Pictures/TablePreview1.svm" xlink:type="simple"/>
          </draw:frame>
          <draw:frame draw:name="Bad Image" svg:width="4cm" svg:height="3cm" svg:x="20cm" svg:y="10cm">
            <draw:image xlink:href="Pictures/bad.wmf" xlink:type="simple"/>
          </draw:frame>
          <draw:frame presentation:class="page-number" svg:width="3cm" svg:height="1cm" svg:x="30cm" svg:y="17.5cm">
            <draw:text-box><text:p text:style-name="P1"><text:page-number>&lt;number&gt;</text:page-number></text:p></draw:text-box>
          </draw:frame>
        </draw:page>
        <draw:page draw:name="page3" draw:style-name="dp3" draw:master-page-name="DEFAULT" presentation:visibility="hidden">
          <draw:custom-shape draw:style-name="gr1" svg:width="20cm" svg:height="2cm" svg:x="1.5cm" svg:y="1cm">
            <text:p text:style-name="P1"><text:span text:style-name="T5">HIDDEN SLIDE TEXT</text:span></text:p>
          </draw:custom-shape>
        </draw:page>
      </office:presentation></office:body>
    </office:document-content>`,
  )
  zip.file('Pictures/photo.png', PNG)
  zip.file('Pictures/bad.wmf', WMF)
  zip.file('Pictures/TablePreview1.svm', WMF)
  return await zip.generateAsync({ type: 'uint8array' })
}

describe('odtToPdf', () => {
  it('renders styles, lists, table, image, header/footer and page break at Letter size', async () => {
    const result = await odtToPdf(await odtFixture())
    expect(result.pages).toBe(2)
    const { pages, text } = await extractText(result.bytes)
    expect(pages).toHaveLength(2)
    expect(Math.round(pages[0].width)).toBe(612)
    expect(Math.round(pages[0].height)).toBe(792)
    expect(text[0]).toContain('HEADER-TEXT fixture')
    expect(text[0]).toContain('FOOTER-TEXT page 1 of 2')
    expect(text[1]).toContain('FOOTER-TEXT page 2 of 2')
    expect(text[0]).toContain('Heading One Title')
    expect(text[0]).toContain('BOLDWORD')
    expect(text[0]).toContain('REDWORD')
    expect(text[0]).toContain('MONO-BOLD')
    expect(text[0]).toContain('List item alpha')
    expect(text[0]).toContain('Numbered first')
    expect(text[0]).toContain('Merged note cell')
    expect(text[0]).toContain('Total RM 42')
    expect(text[0]).toContain('LINKTEXT')
    expect(text[0]).toContain('Caption under image.')
    expect(pages[0].images.length).toBeGreaterThan(0)
    expect(text[1]).toContain('Second Page Heading')
    expect(text[1]).toContain('ENDMARKER')
    expect(text.join('\n')).not.toContain('SECRET-HIDDEN')
    expect(result.excludedHidden).toBeGreaterThanOrEqual(1)
    expect(result.warnings.join(' ')).toMatch(/hidden text run/)
    expect(result.warnings.join(' ')).toMatch(/1 chart\/SmartArt\/object not reproduced/)
    // Hyperlink annotation is present on page 1.
    const doc = await PDFDocument.load(result.bytes)
    const annots = doc.getPage(0).node.get(PDFName.of('Annots'))
    expect(annots).toBeDefined()
    expect(doc.getTitle()).toBe('Fixture Title')
  })

  it('throws a clear error when content.xml is missing', async () => {
    const zip = new JSZip()
    zip.file('mimetype', 'application/vnd.oasis.opendocument.text')
    const bytes = await zip.generateAsync({ type: 'uint8array' })
    await expect(odtToPdf(bytes)).rejects.toThrow(/content\.xml/)
  })
})

describe('odpToPdf', () => {
  it('renders 16:9 slides with background, shapes, bullets and table; notes and hidden slide excluded', async () => {
    const result = await odpToPdf(await odpFixture())
    expect(result.pages).toBe(2)
    const { pages, text } = await extractText(result.bytes)
    expect(pages).toHaveLength(2)
    expect(Math.round(pages[0].width)).toBe(960)
    expect(Math.round(pages[0].height)).toBe(540)
    expect(text[0]).toContain('Deck Title Slide')
    expect(text[0]).toContain('INSIDE-RED-BOX')
    expect(pages[0].images.length).toBeGreaterThan(0)
    // Dark slide background + red shape fill are painted.
    expect(pages[0].fills.length).toBeGreaterThanOrEqual(2)
    expect(text[1]).toContain('Bullets And Table')
    expect(text[1]).toContain('First bullet point')
    expect(text[1]).toContain('Nested sub point')
    expect(text[1]).toContain('Col A')
    expect(text[1]).toContain('cell-2')
    const all = text.join('\n')
    expect(all).not.toContain('<number>')
    expect(all).not.toContain('SECRET SPEAKER NOTES')
    expect(all).not.toContain('HIDDEN SLIDE TEXT')
    expect(result.excludedHidden).toBeGreaterThanOrEqual(1)
    expect(result.warnings.join(' ')).toMatch(/speaker notes on 1 slide not printed/)
    expect(result.warnings.join(' ')).toMatch(/1 hidden slide not printed/)
    expect(result.warnings.join(' ')).toMatch(/1 image could not be embedded \(WMF\) and was omitted/)
  })

  it('errors when every slide is hidden instead of printing them', async () => {
    const zip = new JSZip()
    zip.file(
      'content.xml',
      `<?xml version="1.0"?><office:document-content ${NS}><office:body><office:presentation>
        <draw:page draw:name="p1" presentation:visibility="hidden"/>
      </office:presentation></office:body></office:document-content>`,
    )
    const bytes = await zip.generateAsync({ type: 'uint8array' })
    await expect(odpToPdf(bytes)).rejects.toThrow(/no visible slides/)
  })
})
