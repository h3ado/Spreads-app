// @ts-check
/** Errors the connections endpoint reports to the browser, with their HTTP status. */

export const ERROR_STATUS = /** @type {const} */ ({
  'invalid-request': 400,
  'not-configured': 400,
  forbidden: 403,
  blocked: 403,
  'too-large': 413,
  upstream: 502,
  timeout: 504,
  database: 502,
})

/** @typedef {keyof typeof ERROR_STATUS} ErrorCode */

export class ConnectionError extends Error {
  /** @param {ErrorCode} code @param {string} message */
  constructor(code, message) {
    super(message)
    this.name = 'ConnectionError'
    this.code = code
  }
}

/** @param {unknown} error @returns {error is ConnectionError} */
export function isConnectionError(error) {
  // By shape: the dev server's config bundle can hold a second copy of this module.
  const code = /** @type {{ code?: unknown }} */ (error)?.code
  return error instanceof Error && typeof code === 'string' && Object.hasOwn(ERROR_STATUS, code)
}
