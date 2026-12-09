/**
 * =AI(prompt, [input], ...): asks Claude a short question about cell values and puts
 * the answer in the cell, as a number when the reply is purely numeric.
 *
 *   =AI("classify the sentiment as positive, negative or neutral", A2)
 *
 * Loaded on both threads like every custom function, so this file stays free of
 * DOM and UI imports. The formula engine runs in a Web Worker; a question travels
 * over a private MessagePort to the UI thread, where `FormulaHost` applies the
 * rules (consent, credentials, call cap, cache) and calls the proxy.
 *
 * The function never makes the calculation wait for Claude: a new question shows
 * #GETTING_DATA (Univer's "fetching" error value) at once, and when the answer
 * arrives the UI thread recalculates, which finds it in the cache here.
 */
import type { BaseValueObject, FunctionVariantType } from '@univerjs/engine-formula'
import { BaseFunction } from '@univerjs/engine-formula'
import { cells, describe, error, ErrorType, FunctionType, number, scalar, text, toText } from '../functions/helpers'
import { type AiFormulaRequest, type AiFormulaResponse, FormulaCache, formulaKey } from './formula-policy'

const PORT_MESSAGE = 'spreadsheet-app.ai-formula.port'
const NEED_PORT_MESSAGE = 'spreadsheet-app.ai-formula.need-port'
/** Arguments are flattened to text; this keeps one question to a sensible size. */
const MAX_INPUT_LENGTH = 20_000

type PortMessage =
  | { type: 'request'; request: AiFormulaRequest }
  | { type: 'response'; key: string; response: AiFormulaResponse }
  | { type: 'stored' }
  | { type: 'clear-blocked' }

const cache = new FormulaCache()
let port: MessagePort | null = null
let asked = false
/** Set on the UI thread: answers directly when a formula is evaluated there. */
let localHost: ((request: AiFormulaRequest) => Promise<AiFormulaResponse>) | null = null
let localStored: (() => void) | null = null
/** Questions asked before the UI thread's port arrived. */
let queued: AiFormulaRequest[] = []

function adoptPort(next: MessagePort): void {
  port?.close()
  port = next
  for (const request of queued) next.postMessage({ type: 'request', request } satisfies PortMessage)
  queued = []
  next.onmessage = (event: MessageEvent<PortMessage>) => {
    const message = event.data
    if (message.type === 'response') {
      cache.settle(message.key, message.response)
      next.postMessage({ type: 'stored' } satisfies PortMessage)
    } else if (message.type === 'clear-blocked') {
      cache.clearBlocked()
    }
  }
}

/** Worker side: accept the port the UI thread posts (see attachAiFormulaWorker). */
export function installAiWorkerBridge(): void {
  const scope = globalThis as unknown as { addEventListener?: (type: 'message', listener: (event: MessageEvent) => void) => void }
  scope.addEventListener?.('message', (event) => {
    const data = event.data as { type?: unknown } | null
    if (data?.type === PORT_MESSAGE && event.ports[0]) adoptPort(event.ports[0])
  })
}

/**
 * UI side: hands the formula worker a private channel to `host`. `onStored` runs
 * after the worker has cached an answer, which is when a recalculation shows it.
 * @returns a function that closes the channel
 */
export function attachAiFormulaWorker(worker: Worker, host: (request: AiFormulaRequest) => Promise<AiFormulaResponse>, onStored: () => void): { clearBlocked(): void; dispose(): void } {
  let current: MessagePort | null = null
  const open = () => {
    current?.close()
    const channel = new MessageChannel()
    const mine = channel.port1
    current = mine
    mine.onmessage = (event: MessageEvent<PortMessage>) => {
      const message = event.data
      if (message.type === 'request') {
        void host(message.request).then((response) => mine.postMessage({ type: 'response', key: message.request.key, response } satisfies PortMessage))
      } else if (message.type === 'stored') {
        onStored()
      }
    }
    worker.postMessage({ type: PORT_MESSAGE }, [channel.port2])
  }
  const onMessage = (event: MessageEvent) => {
    if ((event.data as { type?: unknown } | null)?.type === NEED_PORT_MESSAGE) open()
  }
  worker.addEventListener('message', onMessage)
  open()
  localHost = host
  localStored = onStored
  return {
    clearBlocked() {
      cache.clearBlocked()
      current?.postMessage({ type: 'clear-blocked' } satisfies PortMessage)
    },
    dispose() {
      worker.removeEventListener('message', onMessage)
      current?.close()
      current = null
      localHost = null
      localStored = null
    },
  }
}

function send(request: AiFormulaRequest): void {
  if (localHost) {
    void localHost(request).then((response) => {
      cache.settle(request.key, response)
      localStored?.()
    })
    return
  }
  if (!port) {
    const scope = globalThis as unknown as { postMessage?: (message: unknown) => void; document?: unknown }
    if (scope.document || typeof scope.postMessage !== 'function') {
      // Not in the app's formula worker (a test, a script): there is nobody to ask.
      cache.settle(request.key, { ok: false, reason: 'unavailable', message: 'AI formulas are not connected.' })
      return
    }
    queued.push(request)
    if (!asked) {
      asked = true
      scope.postMessage({ type: NEED_PORT_MESSAGE })
    }
    return
  }
  port.postMessage({ type: 'request', request } satisfies PortMessage)
}

function flatten(arg: FunctionVariantType): string {
  return cells(arg)
    .map((row) => row.map((value) => (value.isNull() ? '' : value.isError() ? String(value.getValue()) : String(value.getValue()))).join('\t'))
    .join('\n')
}

export class AiFunction extends BaseFunction {
  override minParams = 1
  override maxParams = 255

  override calculate(prompt: FunctionVariantType, ...rest: FunctionVariantType[]): BaseValueObject {
    const question = toText(scalar(prompt))
    if (typeof question !== 'string') return question
    if (!question.trim()) return error(ErrorType.VALUE)
    const inputs = rest.map(flatten)
    if (inputs.reduce((n, s) => n + s.length, question.length) > MAX_INPUT_LENGTH) return error(ErrorType.VALUE)
    const key = formulaKey(question, inputs)
    const entry = cache.get(key)
    if (entry?.state === 'done') return typeof entry.value === 'number' ? number(entry.value) : text(entry.value)
    if (entry?.state === 'blocked') return error(ErrorType.NA)
    if (!entry) {
      cache.start(key)
      send({ key, unitId: this.unitId ?? '', prompt: question, inputs })
      // Sending can settle at once (nobody to ask).
      if (cache.get(key)?.state === 'blocked') return error(ErrorType.NA)
    }
    return error(ErrorType.CONNECT)
  }
}

/** Forgets everything. For tests. */
export function resetAiFormula(): void {
  cache.clear()
  port?.close()
  port = null
  asked = false
  queued = []
  localHost = null
  localStored = null
}

/** For tests: answers questions on this thread. */
export function setLocalAiHost(host: ((request: AiFormulaRequest) => Promise<AiFormulaResponse>) | null, onStored: (() => void) | null = null): void {
  localHost = host
  localStored = onStored
}

export const aiDescription = describe(
  'AI',
  FunctionType.Web,
  'Asks Claude a short question about cell values and returns the answer.',
  [
    ['prompt', 'What to do, e.g. "classify the sentiment as positive, negative or neutral".', '"Summarise in 5 words"'],
    ['input', 'A value or range the prompt is about. Ranges are sent as tab-separated rows.', 'A2', 'optional repeat'],
  ],
  'Sends the prompt and the input values to Claude through the app\'s server and returns the reply as text, or as a number when the reply is purely numeric. Shows #GETTING_DATA while waiting. Answers are cached for the session, so recalculating does not ask again. Returns #N/A when no Claude credentials are set up, when the session limit of 200 calls is reached, or in a workbook opened from a file until you click "Enable AI formulas" (opening a file never sends its data or spends credits by itself).',
)
