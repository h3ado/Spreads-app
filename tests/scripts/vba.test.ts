import { describe, expect, it } from 'vitest'
import { cfbStream, readCfb, writeCfb } from '../../src/scripts/vba/cfb'
import { compress, decompress, decryptData, encryptData, projectKey } from '../../src/scripts/vba/ovba'
import { buildVbaProject, readVbaProject, visibleSource } from '../../src/scripts/vba/project'

const hex = (text: string) => Uint8Array.from(text.trim().split(/\s+/).map((h) => parseInt(h, 16)))
const ascii = (text: string) => Uint8Array.from([...text].map((c) => c.charCodeAt(0)))

// [MS-OVBA] section 3.2: the spec's worked examples, byte for byte.
const EXAMPLES = [
  {
    name: 'no compression (3.2.1)',
    text: 'abcdefghijklmnopqrstuv.',
    compressed: '01 19 B0 00 61 62 63 64 65 66 67 68 00 69 6A 6B 6C 6D 6E 6F 70 00 71 72 73 74 75 76 2E',
  },
  {
    name: 'normal compression (3.2.2)',
    text: '#aaabcdefaaaaghijaaaaaklaaamnopqaaaaaaaaaaaarstuvwxyzaaa',
    compressed: '01 2F B0 00 23 61 61 61 62 63 64 65 82 66 00 70 61 67 68 69 6A 01 38 08 61 6B 6C 00 20 6D 6E 6F 70 06 71 02 70 04 00 72 73 74 75 76 10 77 78 79 7A 00 2C',
  },
  {
    name: 'maximum compression (3.2.3)',
    text: 'a'.repeat(73),
    compressed: '01 03 B0 02 61 45 00',
  },
]

describe('MS-OVBA compression', () => {
  for (const example of EXAMPLES) {
    it(`decompresses the spec example: ${example.name}`, () => {
      expect(new TextDecoder().decode(decompress(hex(example.compressed)))).toBe(example.text)
    })
    it(`compresses to the spec's bytes: ${example.name}`, () => {
      expect([...compress(ascii(example.text))]).toEqual([...hex(example.compressed)])
    })
  }

  it('round-trips data spanning several chunks, including an incompressible one', () => {
    let seed = 7
    const random = () => (seed = (seed * 1103515245 + 12345) & 0x7fffffff) & 0xff
    const text = 'Sub Hello()\r\n    MsgBox "Hi"\r\nEnd Sub\r\n'.repeat(300)
    const noise = Uint8Array.from({ length: 4096 }, random)
    const data = new Uint8Array([...ascii(text), ...noise, ...ascii(text.slice(0, 1000))])
    const packed = compress(data)
    expect(packed.length).toBeLessThan(data.length)
    expect([...decompress(packed).subarray(0, data.length)]).toEqual([...data])
  })

  it('rejects data that is not a compressed container', () => {
    expect(() => decompress(Uint8Array.of(0x02, 0, 0))).toThrow(/signature/)
  })
})

describe('MS-OVBA data encryption', () => {
  // The PROJECT stream example in section 3.3: CMG/DPB of project {917DED54-…}.
  const id = '{917DED54-440B-4FD1-A5C1-74ACF261E600}'
  it('computes the project key of the example', () => {
    expect(projectKey(id)).toBe(0xdf)
  })
  it('encrypts the example protection state and password', () => {
    expect(encryptData(new Uint8Array(4), id, 0x07)).toBe('0705D8E3D8EDDBF1DBF1DBF1DBF1')
    expect(encryptData(new Uint8Array(1), id, 0x0e)).toBe('0E0CD1ECDFF4E7F5E7F5E7')
  })
  it('decrypts the example visibility state', () => {
    const { version, projKey, data } = decryptData('1517CAF1D6F9D7F9D706')
    expect(version).toBe(2)
    expect(projKey).toBe(0xdf)
    expect([...data]).toEqual([0xff])
  })
})

describe('compound files', () => {
  it('writes and reads back storages, small (mini stream) and large streams', () => {
    const big = Uint8Array.from({ length: 9000 }, (_, i) => i % 251)
    const names = ['PROJECT', 'PROJECTwm', 'VBA/dir', 'VBA/_VBA_PROJECT', 'VBA/Module1', 'VBA/ThisWorkbook', 'VBA/Sheet1', 'VBA/Big']
    const streams: Record<string, Uint8Array> = {}
    names.forEach((name, i) => { streams[name] = name === 'VBA/Big' ? big : ascii(`${name} ${i}`.repeat(i + 1)) })
    const bytes = writeCfb(streams)
    const entries = readCfb(bytes)
    for (const name of names) expect([...cfbStream(entries, name)!]).toEqual([...streams[name]])
    expect(entries.find((e) => e.path === 'VBA')?.type).toBe('storage')
  })
})

describe('vbaProject.bin', () => {
  it('builds a project and reads the module source back', () => {
    const bin = buildVbaProject([
      { name: 'ThisWorkbook', kind: 'workbook', code: '' },
      { name: 'Sheet1', kind: 'sheet', code: '' },
      { name: 'Module1', kind: 'standard', code: 'Sub Hello(): MsgBox "Hi": End Sub' },
    ])
    const project = readVbaProject(bin)
    expect(project.name).toBe('VBAProject')
    expect(project.codePage).toBe(1252)
    expect(project.modules.map((m) => [m.name, m.kind])).toEqual([['ThisWorkbook', 'document'], ['Sheet1', 'document'], ['Module1', 'standard']])
    const module1 = project.modules.find((m) => m.name === 'Module1')!
    expect(module1.source).toContain('Attribute VB_Name = "Module1"')
    expect(visibleSource(module1.source)).toBe('Sub Hello(): MsgBox "Hi": End Sub\n')
  })
})
