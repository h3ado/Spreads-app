import { describe, expect, it } from 'vitest'
import { codewords, encodeQr, formatBits, qrSvg, reedSolomon, versionFor } from '../../src/collab/qr'

describe('QR encoder', () => {
  it('computes Reed-Solomon codewords (ISO 18004 worked example, 1-M "HELLO WORLD")', () => {
    const data = [32, 91, 11, 120, 209, 114, 220, 77, 67, 64, 236, 17, 236, 17, 236, 17]
    expect(reedSolomon(data, 10)).toEqual([196, 35, 39, 119, 235, 215, 231, 226, 93, 23])
  })

  it('format information for level M matches the standard table', () => {
    expect(formatBits(0).toString(2).padStart(15, '0')).toBe('101010000010010')
    expect(formatBits(5).toString(2).padStart(15, '0')).toBe('100000011001110')
    expect(formatBits(7).toString(2).padStart(15, '0')).toBe('100101010100000')
  })

  it('picks the smallest version and pads the data', () => {
    expect(versionFor(14)).toBe(1)
    expect(versionFor(15)).toBe(2)
    expect(versionFor(213)).toBe(10)
    expect(versionFor(214)).toBeNull()
    const words = codewords(new TextEncoder().encode('hi'), 1)
    expect(words).toHaveLength(26)
    expect(words.slice(0, 6)).toEqual([0x40, 0x26, 0x86, 0x90, 0xec, 0x11])
  })

  it('draws finder patterns, timing and the dark module', () => {
    const url = 'http://192.168.1.23:5173/#share=AbCdEfGhIjKlMnOpQrStUv'
    const modules = encodeQr(url)!
    const size = modules.length
    expect(size).toBe(4 * versionFor(url.length)! + 17)
    for (const [x, y] of [[0, 0], [size - 7, 0], [0, size - 7]]) {
      expect(modules[y].slice(x, x + 7)).toEqual([true, true, true, true, true, true, true])
      expect(modules[y + 1].slice(x, x + 7)).toEqual([true, false, false, false, false, false, true])
      expect(modules[y + 3].slice(x, x + 7)).toEqual([true, false, true, true, true, false, true])
    }
    for (let i = 8; i < size - 8; i++) expect(modules[6][i]).toBe(i % 2 === 0)
    expect(modules[size - 8][8]).toBe(true)
    expect(qrSvg(url)).toMatch(/^<svg [^>]*viewBox="0 0 \d+ \d+"/)
    expect(qrSvg('x'.repeat(300))).toBeNull()
  })
})
