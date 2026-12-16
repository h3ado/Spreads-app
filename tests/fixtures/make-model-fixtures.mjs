#!/usr/bin/env node
/**
 * Writes the model-import and VBA-conversion fixtures in tests/fixtures/models/ with the app's own
 * writers (nothing is downloaded):
 *
 * - three-statement.xlsx, monthly-budget.xlsx, dcf.xlsx: the hand-written models of
 *   tests/fixtures/models/models.ts, through the .xlsx exporter (src/io/xlsx);
 * - vbaProject.bin: a compound file (src/scripts/vba/cfb.ts) with the MS-OVBA-compressed
 *   (src/scripts/vba/ovba.ts) module Module1 (`MACRO_MODULE`) plus ThisWorkbook and Sheet1;
 * - macros.xlsm: a workbook carrying that VBA project.
 *
 * Run: node tests/fixtures/make-model-fixtures.mjs
 */
import { mkdirSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { createServer } from 'vite'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..', '..')
const out = join(root, 'tests', 'fixtures', 'models')
mkdirSync(out, { recursive: true })

// Vite loads the TypeScript sources as the app bundles them; its own cache folder leaves a dev server's alone.
const server = await createServer({ root, cacheDir: join(tmpdir(), 'spreadsheet-model-fixtures-vite'), logLevel: 'error', server: { middlewareMode: true, hmr: false }, appType: 'custom', optimizeDeps: { noDiscovery: true } })
try {
  const io = await server.ssrLoadModule('/src/io/index.ts')
  const models = await server.ssrLoadModule('/tests/fixtures/models/models.ts')
  const { buildVbaProject } = await server.ssrLoadModule('/src/scripts/vba/project.ts')

  const write = async (file, format, workbook) => {
    const bytes = await io.encodeFile(format, workbook, { report: new io.FileReport() })
    writeFileSync(join(out, file), bytes)
    console.log(`${file}: ${bytes.length} bytes`)
  }
  await write('three-statement.xlsx', 'xlsx', models.threeStatement())
  await write('monthly-budget.xlsx', 'xlsx', models.monthlyBudget())
  await write('dcf.xlsx', 'xlsx', models.dcf())

  const vba = buildVbaProject([
    { name: 'ThisWorkbook', kind: 'workbook', code: '' },
    { name: 'Sheet1', kind: 'sheet', code: '' },
    { name: 'Module1', kind: 'standard', code: models.MACRO_MODULE },
  ])
  writeFileSync(join(out, 'vbaProject.bin'), vba)
  console.log(`vbaProject.bin: ${vba.length} bytes`)
  await write('macros.xlsm', 'xlsm', models.macroWorkbook(Buffer.from(vba).toString('base64')))
} finally {
  await server.close()
}
