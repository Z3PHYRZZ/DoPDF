import { useState } from 'react'
import { Dropzone, FileChips, Button, ErrorNote, Field, Segmented } from '../components/ui'
import { ToolLayout, useToolRun, ResultCard } from '../components/ToolShell'
import { readBytes, formatBytes } from '../lib/pdf'
import { compressNote, pickSmaller, rasterisePdf, type CompressAttempt } from '../lib/compress'

export default function CompressTool() {
  const [file, setFile] = useState<File | null>(null)
  const [preset, setPreset] = useState<'low' | 'medium' | 'high'>('medium')
  const [targetMb, setTargetMb] = useState('')
  const { running, progress, error, result, run, reset } = useToolRun()

  const presets = { low: 0.8, medium: 0.6, high: 0.35 } as const

  const doRun = () =>
    run(async (setProgress) => {
      if (!file) throw new Error('Choose a PDF first.')
      const bytes = await readBytes(file)

      if (targetMb) {
        const target = Number(targetMb) * 1024 * 1024
        if (!target) throw new Error('Target size must be a number (MB).')
        const attempts: CompressAttempt[] = []
        let lo = 0.15
        let hi = 0.85
        setProgress('Estimating size...')
        for (let iter = 0; iter < 5; iter++) {
          const quality = (lo + hi) / 2
          const attempt = await rasterisePdf(bytes, quality, (p, total) =>
            setProgress(`Pass ${iter + 1} of 5 · page ${p}/${total}`),
          )
          attempts.push({ bytes: attempt, quality })
          if (attempt.length <= target) lo = quality
          else hi = quality
          setProgress(`Pass ${iter + 1}: ${formatBytes(attempt.length)}`)
        }
        const picked = pickSmaller(new Uint8Array(bytes), attempts)
        // A target the source already meets needs no work at all.
        if (bytes.byteLength <= target) {
          return {
            filename: 'compressed.pdf',
            bytes: new Uint8Array(bytes),
            note: `Already under ${formatBytes(target)}: the ${formatBytes(bytes.byteLength)} file is unchanged.`,
          }
        }
        if (picked.keptOriginal) {
          throw new Error(
            `Could not reach ${formatBytes(target)}: re-encoding the ${formatBytes(bytes.byteLength)} file would make it larger, not smaller.`,
          )
        }
        return {
          filename: 'compressed.pdf',
          bytes: picked.bytes,
          note: compressNote(bytes.byteLength, picked.bytes.length, false, picked.quality),
        }
      }

      const quality = presets[preset]
      setProgress('Re-encoding pages...')
      const attempt = await rasterisePdf(bytes, quality, (p, total) => setProgress(`Re-encoding page ${p}/${total}...`))
      const picked = pickSmaller(new Uint8Array(bytes), [{ bytes: attempt, quality }])
      return {
        filename: 'compressed.pdf',
        bytes: picked.bytes,
        note: compressNote(bytes.byteLength, picked.bytes.length, picked.keptOriginal, quality),
      }
    })

  return (
    <ToolLayout
      title="Compress PDF"
      description="Re-encodes pages as JPEG to shrink the file. Best for scans and image-heavy PDFs."
    >
      {result ? (
        <ResultCard result={result} onReset={reset} />
      ) : (
        <div className="space-y-5">
          {!file ? (
            <Dropzone accept="application/pdf" multiple={false} onFiles={(f) => setFile(f[0])} />
          ) : (
            <>
              <FileChips files={[file]} onClear={() => setFile(null)} />
              <Field label="Quality preset">
                <Segmented
                  value={preset}
                  onChange={setPreset}
                  options={[
                    { value: 'low', label: 'Best quality' },
                    { value: 'medium', label: 'Balanced' },
                    { value: 'high', label: 'Smallest' },
                  ]}
                />
              </Field>
              <Field label="Or target size (MB, overrides preset)">
                <input
                  type="number"
                  step="0.1"
                  min="0.1"
                  className="w-32 rounded-xl border border-taupe bg-canvas px-3 py-2 text-sm"
                  placeholder="2.0"
                  value={targetMb}
                  onChange={(e) => setTargetMb(e.target.value)}
                />
              </Field>
              <p className="rounded-xl border border-taupe bg-lifted p-3 text-sm text-slate">
                Compression re-encodes each page as an image, so text becomes non-selectable. If
                re-encoding would make the file bigger, the original is returned unchanged.
              </p>
              {error && <ErrorNote message={error} />}
              <Button onClick={doRun} loading={running}>
                Compress
              </Button>
            </>
          )}
        </div>
      )}
    </ToolLayout>
  )
}
