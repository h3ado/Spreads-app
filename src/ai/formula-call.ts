/**
 * One =AI() question to Claude through the proxy. Loaded on first use, so the
 * SDK's stream reader stays out of the initial bundle.
 */
import { RefusalError } from './formula-policy'
import { buildFormulaRequest } from './request'
import { httpTransport } from './transport'

const TIMEOUT_MS = 60_000
const transport = httpTransport()

export async function askClaude(prompt: string, inputs: string[]): Promise<string> {
  const stream = await transport.open(buildFormulaRequest(prompt, inputs), AbortSignal.timeout(TIMEOUT_MS))
  const message = await stream.finalMessage()
  // Check the stop reason before reading the content.
  if (message.stop_reason === 'refusal') throw new RefusalError('Claude declined this prompt.')
  const text = message.content.flatMap((block) => (block.type === 'text' ? [block.text] : [])).join('').trim()
  if (!text) throw new Error('Claude returned no text.')
  return text
}
