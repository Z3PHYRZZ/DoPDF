import { PDFDocument, canvasToJpegBytes, loadPdfJs } from './pdf'

/** A re-encoded candidate: the bytes plus the quality that produced them. */
export type CompressAttempt = { bytes: Uint8Array; quality: number }

/**
 * Pick the result to hand back. Re-encoding is only a win when it actually
 * shrinks the file: rasterising an already-compact, text-heavy PDF turns a
 * 6 KB document into a 900 KB one. When nothing beats the source, the
 * original bytes are returned untouched so the user never gets a "compressed"
 * file bigger than their input.
 */
export function pickSmaller(
  original: Uint8Array,
  attempts: CompressAttempt[],
): { bytes: Uint8Array; quality: number; keptOriginal: boolean } {
  let best: CompressAttempt | null = null
  for (const attempt of attempts) {
    // Strictly smaller only: an identical-size re-encode adds rasterisation
    // loss for no gain, so the original wins ties.
    if (attempt.bytes.length < original.length && (!best || attempt.bytes.length < best.bytes.length)) {
      best = attempt
    }
  }
  if (!best) return { bytes: original, quality: 1, keptOriginal: true }
  return { bytes: best.bytes, quality: best.quality, keptOriginal: false }
}

/** User-facing note for a compress run, naming what actually happened. */
export function compressNote(before: number, after: number, keptOriginal: boolean, quality?: number): string {
  const from = formatSize(before)
  const to = formatSize(after)
  if (keptOriginal) {
    return `Already compact: re-encoding would have made it larger, so the ${from} file is unchanged.`
  }
  const q = quality !== undefined ? ` at quality ${Math.round(quality * 100)}%` : ''
  const saved = Math.round((1 - after / before) * 100)
  return `${from} → ${to}${q} (${saved}% smaller).`
}

function formatSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`
}

/**
 * Re-encode every page as JPEG at `quality`. Rasterisation is the only lever
 * this tool has, so it is applied per candidate and the caller decides.
 */
export async function rasterisePdf(
  bytes: ArrayBuffer | Uint8Array,
  quality: number,
  onPage?: (page: number, total: number) => void,
): Promise<Uint8Array> {
  const doc = await loadPdfJs(bytes)
  const out = await PDFDocument.create()
  try {
    for (let i = 1; i <= doc.numPages; i++) {
      onPage?.(i, doc.numPages)
      const page = await doc.getPage(i)
      const viewport = page.getViewport({ scale: 1.4 })
      const canvas = document.createElement('canvas')
      canvas.width = Math.ceil(viewport.width)
      canvas.height = Math.ceil(viewport.height)
      const ctx = canvas.getContext('2d')!
      ctx.fillStyle = '#fff'
      ctx.fillRect(0, 0, canvas.width, canvas.height)
      await page.render({ canvasContext: ctx, viewport }).promise
      const jpeg = await canvasToJpegBytes(canvas, quality)
      const img = await out.embedJpg(jpeg)
      const pdfPage = out.addPage([viewport.width / 1.4, viewport.height / 1.4])
      pdfPage.drawImage(img, { x: 0, y: 0, width: viewport.width / 1.4, height: viewport.height / 1.4 })
    }
    return await out.save({ useObjectStreams: true })
  } finally {
    await doc.destroy().catch(() => {})
  }
}
