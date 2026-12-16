#!/usr/bin/env node
// @ts-check
/**
 * `npm run relay`: the self-hosted internet relay for live collaboration (server/relay/).
 * Run it on a machine you control (a small VPS); the app connects to it only when you enter
 * its address in Share… › Internet. Configuration by environment or flags only, see
 * server/relay/config.mjs and server/relay/README.md:
 *
 *   RELAY_ADMIN_TOKEN=$(openssl rand -base64 32) RELAY_TLS_CERT=cert.pem RELAY_TLS_KEY=key.pem \
 *     RELAY_HOST=0.0.0.0 RELAY_PORT=8443 npm run relay
 */
import { relayConfig, RelayConfigError } from '../server/relay/config.mjs'
import { createRelay } from '../server/relay/relay.mjs'

let config
try {
  config = relayConfig(process.env, process.argv.slice(2))
} catch (error) {
  console.error(`[relay] not started: ${error instanceof RelayConfigError ? error.message : error}`)
  process.exit(1)
}
for (const line of config.warnings) console.warn(line)
const relay = createRelay(config)
const address = await relay.listen().catch((error) => {
  console.error(`[relay] could not listen on ${config.host}:${config.port}: ${error instanceof Error ? error.message : error}`)
  process.exit(1)
})
const scheme = config.tls ? 'wss' : 'ws'
const host = address.family === 'IPv6' ? `[${address.address}]` : address.address
console.log(`[relay] listening on ${scheme}://${host}:${address.port} (health: ${config.tls ? 'https' : 'http'}://${host}:${address.port}/health)`)
console.log(`[relay] rooms: ${config.openRooms ? 'anyone may create one (RELAY_OPEN_ROOMS=1)' : config.adminToken ? 'created with RELAY_ADMIN_TOKEN' : 'creation disabled'}; data in ${config.dataDir}`)

let stopping = false
const stop = (/** @type {string} */ signal) => {
  if (stopping) return
  stopping = true
  console.log(`[relay] ${signal}: closing connections…`)
  relay.close().then(() => {
    console.log('[relay] stopped')
    process.exit(0)
  })
  setTimeout(() => process.exit(0), 5000).unref()
}
process.on('SIGINT', () => stop('SIGINT'))
process.on('SIGTERM', () => stop('SIGTERM'))
