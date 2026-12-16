/**
 * Publishers whose Ed25519 signatures make a plugin file "Verified" (signature.ts).
 *
 * Ships EMPTY: there is no real signing key yet. A publisher is added here, in the app's own
 * code, with its raw public key in base64; the private key never enters this repository.
 *
 * Tests (development builds, or production builds opened with ?perf — `testHooks()`) may add a
 * key generated for the test run with `addTestPublisher`; it lives in memory for that page only.
 */
import type { TrustedPublisher } from './signature'

export const TRUSTED_PUBLISHERS: readonly TrustedPublisher[] = []

const testPublishers: TrustedPublisher[] = []

/** Tests only (the caller checks `testHooks()`): trust a key generated for this test run. */
export function addTestPublisher(publisher: TrustedPublisher): void {
  testPublishers.push({ name: `${publisher.name} (test key)`, publicKey: publisher.publicKey })
}

export function trustedPublishers(): readonly TrustedPublisher[] {
  return testPublishers.length ? [...TRUSTED_PUBLISHERS, ...testPublishers] : TRUSTED_PUBLISHERS
}
