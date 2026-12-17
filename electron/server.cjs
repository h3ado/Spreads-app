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
const { parseServerEnv, serverEnvironment } = require('./core.cjs')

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

/** @param {number} port @param {number} timeoutMs */
async function waitForServer(port, timeoutMs) {
  const deadline = Date.now() + timeoutMs
  while (Date.now() < deadline) {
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

/**
 * @param {{ appRoot: string, userData: string }} options
 * @returns {Promise<{ origin: string, port: number, stop(): void }>}
 */
async function startLocalServer({ appRoot, userData }) {
  const port = await choosePort(userData)
  let fromConfig = {}
  try {
    // Credentials live in the user's config folder (or come from `ant auth login`), never in the page.
    fromConfig = parseServerEnv(fs.readFileSync(path.join(userData, '.env.local'), 'utf8'))
  } catch {
    // no config file
  }
  const env = serverEnvironment(process.env, fromConfig, { port, dataDir: path.join(userData, 'collab-data') })
  // The server writes only under userData: a relative data folder means one there, never in the
  // app (read-only, inside app.asar when packed) or wherever the app was launched from.
  if (!path.isAbsolute(env.COLLAB_DATA_DIR)) env.COLLAB_DATA_DIR = path.join(userData, env.COLLAB_DATA_DIR)
  const child = utilityProcess.fork(path.join(appRoot, 'server', 'index.mjs'), [], {
    cwd: userData,
    env,
    serviceName: 'Spreadsheet local server',
    stdio: 'pipe',
  })
  child.stdout?.on('data', (chunk) => process.stdout.write(`[server] ${chunk}`))
  child.stderr?.on('data', (chunk) => process.stderr.write(`[server] ${chunk}`))
  let exited = false
  child.once('exit', (code) => {
    exited = true
    if (code) console.error(`[server] exited with code ${code}`)
  })
  await waitForServer(port, 15_000)
  if (exited) throw new Error('The local server stopped while starting.')
  return {
    origin: `http://127.0.0.1:${port}`,
    port,
    stop: () => {
      if (!exited) child.kill()
    },
  }
}

module.exports = { startLocalServer }
