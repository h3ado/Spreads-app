import type { AsyncObject } from '@univerjs/engine-formula'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { configureWebService, resetWebService, WebService } from '../../src/functions/webservice'
import { createHeadlessEngine } from '../parity/engine'
import { err, ErrorType, num, plain, str } from './support'

const webService = new WebService('WEBSERVICE')
const call = async (url: string) => plain(await (webService.calculate(str(url)) as AsyncObject).getValue())

let fetchMock: ReturnType<typeof vi.fn>

beforeEach(() => {
  resetWebService()
  fetchMock = vi.fn(async () => new Response('hello'))
  vi.stubGlobal('fetch', fetchMock)
  vi.spyOn(console, 'info').mockImplementation(() => {})
})

afterEach(() => {
  vi.unstubAllGlobals()
  vi.restoreAllMocks()
})

describe('WEBSERVICE', () => {
  it('makes no request until the app allows external data', async () => {
    expect(await call('https://api.example.com/x')).toBe(ErrorType.VALUE)
    expect(fetchMock).not.toHaveBeenCalled()
  })

  it('returns the response text once enabled, without credentials or a referrer', async () => {
    configureWebService({ enabled: true })
    expect(await call('https://api.example.com/x')).toBe('hello')
    const [url, init] = fetchMock.mock.calls[0] as [URL, RequestInit]
    expect(String(url)).toBe('https://api.example.com/x')
    expect(init).toMatchObject({ method: 'GET', credentials: 'omit', referrerPolicy: 'no-referrer' })
  })

  it('can be limited to listed origins', async () => {
    configureWebService({ enabled: true, allowedOrigins: ['https://api.example.com'] })
    expect(await call('https://api.example.com/rates')).toBe('hello')
    expect(await call('https://evil.example.net/?leak=1')).toBe(ErrorType.VALUE)
    expect(fetchMock).toHaveBeenCalledTimes(1)
  })

  it('can be turned off again', async () => {
    configureWebService({ enabled: true })
    configureWebService({ enabled: false })
    expect(await call('https://api.example.com/off')).toBe(ErrorType.VALUE)
    expect(fetchMock).not.toHaveBeenCalled()
  })

  it('rejects what Excel rejects: other protocols, malformed and oversized addresses', async () => {
    configureWebService({ enabled: true })
    expect(await call('ftp://example.com/file')).toBe(ErrorType.VALUE)
    expect(await call('file:///etc/passwd')).toBe(ErrorType.VALUE)
    expect(await call('javascript:alert(1)')).toBe(ErrorType.VALUE)
    expect(await call('not a url')).toBe(ErrorType.VALUE)
    expect(await call('')).toBe(ErrorType.VALUE)
    expect(await call(`https://example.com/${'a'.repeat(2048)}`)).toBe(ErrorType.VALUE)
    expect(fetchMock).not.toHaveBeenCalled()
  })

  it('returns #VALUE! for failures: HTTP errors, network errors, oversized responses', async () => {
    configureWebService({ enabled: true })
    fetchMock.mockResolvedValueOnce(new Response('nope', { status: 404 }))
    expect(await call('https://api.example.com/404')).toBe(ErrorType.VALUE)
    fetchMock.mockRejectedValueOnce(new TypeError('Failed to fetch'))
    expect(await call('https://api.example.com/cors')).toBe(ErrorType.VALUE)
    fetchMock.mockResolvedValueOnce(new Response('x'.repeat(32768)))
    expect(await call('https://api.example.com/big')).toBe(ErrorType.VALUE)
    fetchMock.mockResolvedValueOnce(new Response('x'.repeat(32767)))
    expect(await call('https://api.example.com/fits')).toHaveLength(32767)
  })

  it('shares one request between identical calls, and retries after a failure', async () => {
    configureWebService({ enabled: true })
    expect(await Promise.all([call('https://api.example.com/a'), call('https://api.example.com/a')])).toEqual(['hello', 'hello'])
    expect(fetchMock).toHaveBeenCalledTimes(1)
    fetchMock.mockRejectedValueOnce(new TypeError('Failed to fetch'))
    expect(await call('https://api.example.com/b')).toBe(ErrorType.VALUE)
    expect(await call('https://api.example.com/b')).toBe('hello')
  })

  it('propagates an error argument and coerces a number to text', async () => {
    expect(plain(await (webService.calculate(err(ErrorType.NA)) as AsyncObject).getValue())).toBe(ErrorType.NA)
    configureWebService({ enabled: true })
    expect(plain(await (webService.calculate(num(5)) as AsyncObject).getValue())).toBe(ErrorType.VALUE)
  })

  it('works as an asynchronous function inside the engine', async () => {
    configureWebService({ enabled: true })
    fetchMock.mockImplementation(async () => new Response('42.5'))
    const engine = createHeadlessEngine()
    try {
      expect(await engine.evaluate('=WEBSERVICE("https://api.example.com/rate")')).toBe('42.5')
      expect(await engine.evaluate('=VALUE(WEBSERVICE("https://api.example.com/rate"))*2')).toBe(85)
      expect(await engine.evaluate('=IFERROR(WEBSERVICE("ftp://x"),"blocked")')).toBe('blocked')
      expect(await engine.evaluate('=1+1')).toBe(2)
    } finally {
      engine.dispose()
    }
  })
})
