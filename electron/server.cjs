// @ts-check
/**
 * Starts the app's own Node server (server/index.mjs: the built app, the AI, market,
 * connections and collaboration endpoints) in an Electron utility process on
 * 127.0.0.1, and waits until it answers.
 *
 * The port is picked at random the first time and then kept (userData/server.json),
 * because the page's origin includes the port and the page's storage (autosaves,
 * version history, settings in IndexedDB/localStorage) belongs to that origin. If the
 * remembered port is taken by another program, a new random one is used.
 */
const { utilityProcess } = require('electron')
const fs = require('node:fs')
const net = require('node:net')
const path = require('node:path')
const { parseServerEnv, scrubSecretValues, secretValuesOf, serverEnvironment } = require('./core.cjs')

/** @param {number} port @returns {Promise<boolean>} */
function portFree(port) {
  return new Promise((resolve) => {
    const probe = net.createServer()
    probe.once('error', () => resolve(false))
    probe.listen(port, '127.0.0.1', () => probe.close(() => resolve(true)))
  })
}

/** @returns {Promise<number>} */
function randomFreePort() {
  return new Promise((resolve, reject) => {
    const probe = net.createServer()
    probe.once('error', reject)
    probe.listen(0, '127.0.0.1', () => {
      const address = probe.address()
      const port = typeof address === 'object' && address ? address.port : 0
      probe.close(() => resolve(port))
    })
  })
}

/** @param {string} userData */
async function choosePort(userData) {
  const file = path.join(userData, 'server.json')
  let remembered = 0
  try {
    remembered = Number(JSON.parse(fs.readFileSync(file, 'utf8')).port) || 0
  } catch {
    // first run
  }
  if (remembered >= 1024 && remembered <= 65535 && (await portFree(remembered))) return remembered
  const port = await randomFreePort()
  fs.mkdirSync(userData, { recursive: true })
  fs.writeFileSync(file, JSON.stringify({ port }))
  return port
}

/** @param {number} port @param {number} timeoutMs @param {() => boolean} [stopped] gives up early when the process has exited */
async function waitForServer(port, timeoutMs, stopped = () => false) {
  const deadline = Date.now() + timeoutMs
  while (Date.now() < deadline) {
    if (stopped()) throw new Error('The local server stopped while starting.')
    const up = await new Promise((resolve) => {
      const socket = net.connect(port, '127.0.0.1')
      socket.once('connect', () => {
        socket.destroy()
        resolve(true)
      })
      socket.once('error', () => resolve(false))
    })
    if (up) return
    await new Promise((r) => setTimeout(r, 100))
  }
  throw new Error('The local server did not start.')
}

/** @param {number} port @param {number} timeoutMs */
async function waitForPortFree(port, timeoutMs) {
  const deadline = Date.now() + timeoutMs
  while (Date.now() < deadline) {
    if (await portFree(port)) return true
    await new Promise((r) => setTimeout(r, 100))
  }
  return false
}

/**
 * Server variables in a `.env.local`, or {} when there is none. @param {string} file
 * @returns {Record<string, string>}
 */
function readEnvFile(file) {
  try {
    return parseServerEnv(fs.readFileSync(file, 'utf8'))
  } catch {
    return {}
  }
}

/**
 * Where the server's Claude API key comes from, by precedence (names only, never values):
 * 'settings' (Keychain), 'environment', 'env-file' (userData/.env.local), 'repo-env-file'
 * (the project's .env.local, development only), or null when no key is set (the SDK may still
 * find an `ant auth login` sign-in by itself).
 * @param {Record<string, string>} fromSettings @param {Record<string, string | undefined>} base
 * @param {Record<string, string>} fromConfig @param {Record<string, string>} fromRepo
 * @param {string} name
 */
function sourceOf(fromSettings, base, fromConfig, fromRepo, name) {
  if (fromSettings[name]) return 'settings'
  if (base[name]) return 'environment'
  if (fromConfig[name]) return 'env-file'
  if (fromRepo[name]) return 'repo-env-file'
  return null
}

/**
 * @param {{
 *   appRoot: string,
 *   userData: string,
 *   packaged?: boolean,
 *   settings?: () => { env: Record<string, string>, lan: boolean },
 *   log?: (line: string) => void,
 * }} options
 *   `settings` gives Spreads › Settings' decrypted variables (main process only) each time the
 *   server starts, so a restart picks up changes.
 * @returns {Promise<{ origin: string, port: number, stop(): void, restart(): Promise<{ lan: boolean, lanError?: string }>, secrets(): string[], credentialSource(name: string): string | null, lan(): boolean }>}
 */
async function startLocalServer({ appRoot, userData, packaged = false, settings, log }) {
  const port = await choosePort(userData)
  const write = log ?? ((line) => process.stdout.write(line))
  /** @type {import('electron').UtilityProcess | null} */
  let child = null
  let exited = true
  /** @type {string[]} */
  let secrets = []
  /** @type {(name: string) => string | null} */
  let source = () => null
  let lanOn = false

  /** @param {boolean} allowLan */
  async function spawn(allowLan) {
    const fromSettings = settings ? settings() : { env: {}, lan: false }
    // Credentials live in the Keychain (Settings), the user's config folder or come from `ant auth login`; never in the page.
    const fromConfig = readEnvFile(path.join(userData, '.env.local'))
    const fromRepo = packaged ? {} : readEnvFile(path.join(appRoot, '.env.local'))
    const settingsEnv = { ...fromSettings.env }
    const lan = allowLan && fromSettings.lan
    if (!lan) delete settingsEnv.COLLAB_LAN
    const env = serverEnvironment(process.env, fromConfig, { port, dataDir: path.join(userData, 'collab-data'), fromSettings: settingsEnv, packaged })
    // The server writes only under userData: a relative data folder means one there, never in the
    // app (read-only, inside app.asar when packed) or wherever the app was launched from.
    if (!path.isAbsolute(env.COLLAB_DATA_DIR)) env.COLLAB_DATA_DIR = path.join(userData, env.COLLAB_DATA_DIR)
    secrets = [...secretValuesOf(env), ...secretValuesOf(fromRepo)]
    source = (name) => sourceOf(settingsEnv, process.env, fromConfig, fromRepo, name)
    const proc = utilityProcess.fork(path.join(appRoot, 'server', 'index.mjs'), lan ? ['--lan'] : [], {
      cwd: userData,
      env,
      serviceName: 'Spreads local server',
      stdio: 'pipe',
    })
    child = proc
    exited = false
    // The server's output may quote a variable by accident: known secrets are cut out first.
    proc.stdout?.on('data', (chunk) => write(`[server] ${scrubSecretValues(chunk, secrets)}`))
    proc.stderr?.on('data', (chunk) => process.stderr.write(`[server] ${scrubSecretValues(chunk, secrets)}`))
    proc.once('exit', (code) => {
      if (child === proc) exited = true
      if (code) console.error(`[server] exited with code ${code}`)
    })
    await waitForServer(port, 15_000, () => child === proc && exited)
    if (child === proc && exited) throw new Error('The local server stopped while starting.')
    lanOn = lan
  }

  /** Stops the running server and waits until it has exited and the port is free again. */
  async function stopAndWait() {
    const proc = child
    if (!proc || exited) return
    await new Promise((resolve) => {
      const timer = setTimeout(resolve, 5000)
      proc.once('exit', () => {
        clearTimeout(timer)
        resolve(undefined)
      })
      proc.kill()
    })
    exited = true
    if (!(await waitForPortFree(port, 5000))) throw new Error(`Port ${port} is still in use, so the local server could not restart.`)
  }

  await spawn(true).catch(async (error) => {
    // A LAN setting that cannot work here (no private network address) must not stop the app.
    if (!settings?.().lan) throw error
    await stopAndWait().catch(() => undefined)
    await spawn(false)
  })

  return {
    origin: `http://127.0.0.1:${port}`,
    port,
    stop: () => {
      if (child && !exited) child.kill()
    },
    /** Restarts on the same port (the page's storage belongs to that origin) with the current settings. */
    async restart() {
      await stopAndWait()
      try {
        await spawn(true)
        return { lan: lanOn }
      } catch (error) {
        if (!settings?.().lan) throw error
        await stopAndWait().catch(() => undefined)
        await spawn(false)
        return { lan: false, lanError: 'LAN sharing could not start (is Wi-Fi or Ethernet connected?). The app stays on this Mac only.' }
      }
    },
    secrets: () => [...secrets],
    credentialSource: (name) => source(name),
    lan: () => lanOn,
  }
}

module.exports = { startLocalServer, sourceOf }
