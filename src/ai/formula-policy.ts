/**
 * The rules of =AI(), kept apart from the formula engine and the browser so they
 * can be tested on their own:
 *
 * - answers are cached for the session, keyed by the prompt and the argument
 *   values, so recalculating never calls Claude again for the same question;
 * - at most `cap` calls per session (default 200), then #N/A and one message;
 * - no credentials: #N/A;
 * - a workbook opened from a file does not call Claude until the user clicks
 *   "Enable AI formulas": opening someone else's file must neither spend the user's
 *   credits nor send its cells out.
 */

export const DEFAULT_CALL_CAP = 200
const MAX_RESULT_LENGTH = 32767

export interface AiFormulaRequest {
  key: string
  unitId: string
  prompt: string
  inputs: string[]
}

export type BlockReason = 'disabled' | 'no-credentials' | 'cap' | 'refused' | 'failed' | 'unavailable'

export type AiFormulaResponse =
  | { ok: true; value: string | number }
  | { ok: false; reason: BlockReason; message: string }

export function formulaKey(prompt: string, inputs: string[]): string {
  return JSON.stringify([prompt, inputs])
}

/** The cell value for a reply: a number when the reply is purely numeric, otherwise the text. */
export function parseFormulaReply(text: string): string | number {
  const trimmed = text.trim()
  if (/^[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?$/.test(trimmed)) {
    const value = Number(trimmed)
    if (Number.isFinite(value)) return value
  }
  return trimmed.length > MAX_RESULT_LENGTH ? trimmed.slice(0, MAX_RESULT_LENGTH) : trimmed
}

type Entry = { state: 'pending' } | { state: 'done'; value: string | number } | { state: 'blocked'; reason: BlockReason }

/**
 * Formula-engine side: what each question currently shows. Answers stay for the
 * session; refusals of the policy (#N/A) stay until the policy may have changed.
 */
export class FormulaCache {
  private entries = new Map<string, Entry>()

  get(key: string): Entry | undefined {
    return this.entries.get(key)
  }

  start(key: string): void {
    this.entries.set(key, { state: 'pending' })
  }

  settle(key: string, response: AiFormulaResponse): void {
    this.entries.set(key, response.ok ? { state: 'done', value: response.value } : { state: 'blocked', reason: response.reason })
  }

  /** Forgets every #N/A so the next calculation asks again (after Enable, sign-in, or a cap change). */
  clearBlocked(): void {
    for (const [key, entry] of this.entries) if (entry.state === 'blocked') this.entries.delete(key)
  }

  clear(): void {
    this.entries.clear()
  }
}

export interface HostOptions {
  /** Sends one prompt to Claude and returns the reply text; throws a RefusalError on a refusal. */
  call: (prompt: string, inputs: string[]) => Promise<string>
  hasCredentials: () => Promise<boolean>
  /** Whether this workbook may run =AI() (false until consent for files that were opened). */
  isEnabled: (unitId: string) => boolean
  onCapReached?: () => void
  onNeedsConsent?: (unitId: string) => void
  cap?: number
}

export class RefusalError extends Error {}

/** UI side: decides whether a question may go to Claude and makes the call. */
export class FormulaHost {
  private calls = 0
  private answers = new Map<string, Promise<AiFormulaResponse>>()
  private capWarned = false

  constructor(private readonly options: HostOptions) {}

  get callCount(): number {
    return this.calls
  }

  get cap(): number {
    return this.options.cap ?? DEFAULT_CALL_CAP
  }

  async handle(request: AiFormulaRequest): Promise<AiFormulaResponse> {
    const known = this.answers.get(request.key)
    if (known) return known
    if (!this.options.isEnabled(request.unitId)) {
      this.options.onNeedsConsent?.(request.unitId)
      return { ok: false, reason: 'disabled', message: 'AI formulas are off for this workbook until you enable them.' }
    }
    if (!(await this.options.hasCredentials())) return { ok: false, reason: 'no-credentials', message: 'No Claude API credentials are set up.' }
    if (this.calls >= this.cap) {
      if (!this.capWarned) {
        this.capWarned = true
        this.options.onCapReached?.()
      }
      return { ok: false, reason: 'cap', message: `The limit of ${this.cap} =AI() calls for this session was reached.` }
    }
    this.calls++
    const answer = this.options.call(request.prompt, request.inputs).then(
      (text): AiFormulaResponse => ({ ok: true, value: parseFormulaReply(text) }),
      (error: unknown): AiFormulaResponse => {
        // Failures are not kept, so a later recalculation after Enable or a fix can try again.
        this.answers.delete(request.key)
        return error instanceof RefusalError
          ? { ok: false, reason: 'refused', message: 'Claude declined this prompt.' }
          : { ok: false, reason: 'failed', message: error instanceof Error ? error.message : String(error) }
      },
    )
    this.answers.set(request.key, answer)
    return answer
  }

  /** New session limits (for tests and a future setting). */
  resetCount(): void {
    this.calls = 0
    this.capWarned = false
  }
}
