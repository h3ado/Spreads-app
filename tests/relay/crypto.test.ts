import { describe, expect, it } from 'vitest'
import { validateRelayUrl } from '../../server/collab/relay-proxy.mjs'
import { acceptableMutations } from '../../src/collab/relay/adapter'
import { associatedData, deriveKeys, fromBase64Url, newRoomKey, open, PBKDF2_ITERATIONS, RelayCryptoError, seal, tag, toBase64Url, unwrapRoomKey, wrapRoomKey } from '../../src/collab/relay/crypto'
import { normaliseRelayUrl, parseRelayLink, relayLinkFragment, relayLinkUrl } from '../../src/collab/relay/link'

const ROOM = 'a'.repeat(32)

describe('end-to-end encryption (src/collab/relay/crypto.ts)', () => {
  it('round-trips a value, and the ciphertext does not contain the plaintext', async () => {
    const keys = await deriveKeys(newRoomKey())
    const value = { muts: [{ id: 'sheet.mutation.set-range-values', params: { cellValue: { 0: { 0: { v: 'PLAINTEXT-MARKER' } } } } }] }
    const ct = await seal(keys, value, ROOM, 'op', 7)
    expect(ct).toMatch(/^[A-Za-z0-9_-]+$/)
    expect(ct).not.toContain('PLAINTEXT')
    expect(Buffer.from(fromBase64Url(ct)).toString('latin1')).not.toContain('PLAINTEXT')
    expect(await open(keys, ct, ROOM, 'op', 7)).toEqual(value)
  })

  it('detects tampering: any changed byte fails the GCM check', async () => {
    const keys = await deriveKeys(newRoomKey())
    const bytes = fromBase64Url(await seal(keys, { v: 42 }, ROOM, 'op', 1))
    for (const index of [0, 11, 12, bytes.length - 17, bytes.length - 1]) {
      const changed = bytes.slice()
      changed[index] ^= 1
      await expect(open(keys, toBase64Url(changed), ROOM, 'op', 1)).rejects.toThrow(RelayCryptoError)
    }
    await expect(open(keys, toBase64Url(bytes.subarray(0, 20)), ROOM, 'op', 1)).rejects.toThrow(/Malformed/)
    await expect(open(keys, 'not base64!', ROOM, 'op', 1)).rejects.toThrow(/Malformed/)
  })

  it('binds a message to its room, kind and position (a replayed or moved message fails)', async () => {
    const keys = await deriveKeys(newRoomKey())
    const ct = await seal(keys, { v: 1 }, ROOM, 'op', 5)
    await expect(open(keys, ct, ROOM, 'op', 6)).rejects.toThrow(RelayCryptoError)
    await expect(open(keys, ct, ROOM, 'snapshot', 5)).rejects.toThrow(RelayCryptoError)
    await expect(open(keys, ct, 'b'.repeat(32), 'op', 5)).rejects.toThrow(RelayCryptoError)
    await expect(open(await deriveKeys(newRoomKey()), ct, ROOM, 'op', 5)).rejects.toThrow(RelayCryptoError)
    expect(new TextDecoder().decode(associatedData(ROOM, 'eph', 'sid:3'))).toBe(`sa-relay-v1|${ROOM}|eph|sid:3`)
  })

  it('uses a fresh 96-bit IV for every message', async () => {
    const keys = await deriveKeys(newRoomKey())
    const ivs = new Set<string>()
    for (let i = 0; i < 2000; i++) ivs.add(toBase64Url(fromBase64Url(await seal(keys, { same: true }, ROOM, 'op', 1)).subarray(0, 12)))
    expect(ivs.size).toBe(2000)
  })

  it('derives a keyed tag the relay can compare but not invert, and new keys are random', async () => {
    const raw = newRoomKey()
    expect(raw).toHaveLength(32)
    expect(toBase64Url(newRoomKey())).not.toBe(toBase64Url(raw))
    const keys = await deriveKeys(raw)
    expect(await tag(keys, 'c:1')).toBe(await tag(await deriveKeys(raw), 'c:1'))
    expect(await tag(keys, 'c:1')).not.toBe(await tag(keys, 'c:2'))
    expect(await tag(keys, 'c:1')).toMatch(/^[A-Za-z0-9_-]{22}$/)
  })

  it('wraps the room key with a passphrase (PBKDF2, ≥600k iterations); a wrong passphrase fails', async () => {
    expect(PBKDF2_ITERATIONS).toBeGreaterThanOrEqual(600_000)
    const raw = newRoomKey()
    const wrapped = await wrapRoomKey(raw, 'correct horse battery')
    expect(wrapped).not.toContain(toBase64Url(raw))
    expect(new DataView(fromBase64Url(wrapped).buffer).getUint32(1)).toBe(PBKDF2_ITERATIONS)
    expect(toBase64Url(await unwrapRoomKey(wrapped, 'correct horse battery'))).toBe(toBase64Url(raw))
    await expect(unwrapRoomKey(wrapped, 'wrong horse')).rejects.toThrow(/Wrong passphrase/)
    await expect(wrapRoomKey(raw, '')).rejects.toThrow(/passphrase/)
    // A crafted link that lowers the iteration count is refused.
    const weak = fromBase64Url(wrapped)
    new DataView(weak.buffer).setUint32(1, 1000)
    await expect(unwrapRoomKey(toBase64Url(weak), 'correct horse battery')).rejects.toThrow(/damaged/)
  }, 20_000)
})

describe('internet links (src/collab/relay/link.ts)', () => {
  const link = { relay: 'wss://relay.example.com', room: ROOM, token: 'T'.repeat(43), key: 'K'.repeat(43) }

  it('carries everything in the fragment and reads it back', () => {
    const url = relayLinkUrl('http://localhost:5173/', link)
    const parsed = new URL(url)
    expect(parsed.search).toBe('')
    expect(parsed.pathname).toBe('/')
    expect(parsed.hash.length).toBeGreaterThan(100)
    expect(parseRelayLink(url)).toEqual(link)
    expect(parseRelayLink(relayLinkFragment(link))).toEqual(link)
    expect(parseRelayLink(relayLinkUrl('http://x/', { ...link, key: undefined, wrapped: 'W'.repeat(108) }))).toEqual({ ...link, key: undefined, wrapped: 'W'.repeat(108) })
  })

  it('refuses incomplete or malformed links', () => {
    expect(parseRelayLink('http://localhost/#share=abc')).toBeNull()
    expect(parseRelayLink(relayLinkFragment({ ...link, room: 'nothex' }))).toBeNull()
    expect(parseRelayLink(relayLinkFragment({ ...link, token: 'short' }))).toBeNull()
    expect(parseRelayLink(relayLinkFragment({ ...link, key: undefined }))).toBeNull()
    expect(parseRelayLink(relayLinkFragment({ ...link, relay: 'ws://relay.example.com' }))).toBeNull()
  })

  it('relay addresses: wss/https anywhere, ws/http only to this computer, no credentials, query or fragment (page and server agree)', () => {
    const cases: Array<[string, string | null]> = [
      ['https://relay.example.com/', 'wss://relay.example.com'],
      ['wss://relay.example.com:8443/sub/', 'wss://relay.example.com:8443/sub'],
      ['ws://127.0.0.1:8787', 'ws://127.0.0.1:8787'],
      ['http://localhost:8787', 'ws://localhost:8787'],
      ['ws://[::1]:8787', 'ws://[::1]:8787'],
      ['ws://relay.example.com', null],
      ['http://192.168.1.5:8787', null],
      ['wss://user:pass@relay.example.com', null],
      ['wss://relay.example.com/?token=x', null],
      ['wss://relay.example.com/#k', null],
      ['ftp://relay.example.com', null],
      ['javascript:alert(1)', null],
      ['not a url', null],
    ]
    for (const [input, expected] of cases) {
      expect(normaliseRelayUrl(input), input).toBe(expected)
      expect(validateRelayUrl(input), input).toBe(expected)
    }
  })
})

describe('collaborators\' mutations are checked on arrival (no server checks them)', () => {
  it('accepts mutations for this workbook only', () => {
    const unit = 'shared-r-abc'
    expect(acceptableMutations([{ id: 'sheet.mutation.set-range-values', params: { unitId: unit } }], unit)).toBe(true)
    expect(acceptableMutations([{ id: 'sheet.mutation.set-range-values', params: { unitId: 'other' } }], unit)).toBe(false)
    expect(acceptableMutations([{ id: 'sheet.command.set-range-values', params: {} }], unit)).toBe(false)
    expect(acceptableMutations([{ id: 'x.mutation.y', params: [] }], unit)).toBe(false)
    expect(acceptableMutations([], unit)).toBe(false)
    expect(acceptableMutations('nope', unit)).toBe(false)
  })
})
