import { describe, expect, it } from 'vitest'
import { compressNote, pickSmaller } from './compress'

const bytes = (n: number) => new Uint8Array(n)

describe('compress never returns a larger file', () => {
  it('keeps the original when every re-encode is bigger (the 6 KB → 900 KB case)', () => {
    const original = bytes(6184)
    const picked = pickSmaller(original, [
      { bytes: bytes(909_500), quality: 0.8 },
      { bytes: bytes(696_100), quality: 0.6 },
      { bytes: bytes(410_000), quality: 0.35 },
    ])
    expect(picked.keptOriginal).toBe(true)
    expect(picked.bytes.length).toBe(6184)
  })

  it('takes the smallest attempt when re-encoding actually shrinks', () => {
    const original = bytes(219_503)
    const picked = pickSmaller(original, [
      { bytes: bytes(150_000), quality: 0.8 },
      { bytes: bytes(104_800), quality: 0.35 },
    ])
    expect(picked.keptOriginal).toBe(false)
    expect(picked.bytes.length).toBe(104_800)
    expect(picked.quality).toBe(0.35)
  })

  it('an equal-size re-encode loses to the original (no rasterisation for free)', () => {
    const picked = pickSmaller(bytes(1000), [{ bytes: bytes(1000), quality: 0.6 }])
    expect(picked.keptOriginal).toBe(true)
  })

  it('says plainly when nothing was saved', () => {
    expect(compressNote(6184, 6184, true)).toMatch(/Already compact/)
  })

  it('names the size drop and quality when it did shrink', () => {
    expect(compressNote(219_503, 104_800, false, 0.35)).toBe('214.4 KB → 102.3 KB at quality 35% (52% smaller).')
  })
})
