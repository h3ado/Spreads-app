// Builds the example plugins from their sources and the manifests below.
// Usage: node examples/plugins/build.mjs   (tests check every output is up to date)
//
// - examples/plugins/text-tools.saplugin.json: the "install from file" example.
// - The plugin directory's packages (Developer › Plugins ▾ › Browse Plugins…): one
//   public/plugins/<id>.saplugin.json per plugin in examples/plugins/directory/, served from the
//   app's own origin, and the bundled index src/plugins/directory/index.json listing each with its
//   version, permissions, size and the SHA-256 of the package's exact bytes. The app refuses a
//   package whose bytes do not match the index.
import { createHash } from 'node:crypto'
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs'

const AUTHOR = 'Spreadsheet App examples'

export const textToolsManifest = (source) => ({
  format: 'spreadsheet-app-plugin',
  formatVersion: 1,
  id: 'com.example.texttools',
  name: 'Text tools',
  version: '1.0.0',
  author: AUTHOR,
  description: 'Text functions (TEXTTOOLS.SLUG, TEXTTOOLS.WORDCOUNT), a Title Case button for the selection, and a word-count panel.',
  permissions: ['read-workbook', 'write-workbook', 'ui'],
  contributes: {
    functions: [
      { name: 'SLUG', description: 'Turns text into lower-case words joined by hyphens.', params: [{ name: 'text', description: 'The text to turn into a slug.' }] },
      { name: 'WORDCOUNT', description: 'Counts the words in a text, or in every cell of a range.', params: [{ name: 'value', description: 'Text, a cell or a range.' }] },
    ],
    commands: [
      { id: 'titleCase', title: 'Title Case', shortName: 'Title Case', tooltip: 'Capitalise the first letter of every word in the selected text cells', icon: 'M2 3.5h6M5 3.5v9M9.5 7.5h4.5M11.75 7.5v5' },
    ],
    panels: [{ id: 'wordcount', title: 'Word Count' }],
  },
  source,
})

const p = (name, description, optional = false) => ({ name, description, ...(optional ? { optional: true } : {}) })

/** The directory's plugins: file in examples/plugins/directory/, category, and manifest (without source). */
export const DIRECTORY_PLUGINS = [
  {
    file: 'unit-converter.js',
    category: 'Utilities',
    manifest: {
      id: 'com.spreadsheetapp.unitconvert',
      name: 'Unit Converter',
      version: '1.0.0',
      description: 'Converts lengths, masses, volumes, areas, speeds, data sizes, times and temperatures: a panel for a number or the selected cells, and UNITCONVERT.CONVERT(value, from, to).',
      permissions: ['read-workbook', 'write-workbook', 'ui'],
      contributes: {
        functions: [
          { name: 'CONVERT', description: 'Converts a value between two units of the same kind, e.g. "km" to "mi" or "C" to "F".', params: [p('value', 'The number to convert.'), p('from', 'Its unit, e.g. "km".'), p('to', 'The unit to convert to, e.g. "mi".')] },
          { name: 'UNITS', description: 'Lists the units of a kind (Length, Mass, Volume, Area, Speed, Data, Time, Temperature).', params: [p('category', 'The kind of unit.')] },
        ],
        commands: [],
        panels: [{ id: 'converter', title: 'Unit Converter' }],
      },
    },
  },
  {
    file: 'data-cleaner.js',
    category: 'Data',
    manifest: {
      id: 'com.spreadsheetapp.datacleaner',
      name: 'Data Cleaner',
      version: '1.0.0',
      description: 'Tidies the text cells of the selection: trims and collapses spaces (non-breaking ones too), and changes case to UPPER, lower, Proper or Sentence. Formulas and numbers are left alone; each use is one undo step.',
      permissions: ['read-workbook', 'write-workbook', 'ui'],
      contributes: {
        functions: [
          { name: 'CLEAN', description: 'Tidies text: trim (default), upper, lower, proper or sentence.', params: [p('text', 'The text to tidy.'), p('mode', 'trim, upper, lower, proper or sentence.', true)] },
        ],
        commands: [
          { id: 'trim', title: 'Trim Spaces', shortName: 'Trim', tooltip: 'Remove spaces at the ends and runs of spaces inside the selected text cells', icon: 'M2 8h12M2 5v6M14 5v6' },
          { id: 'upper', title: 'UPPER CASE', shortName: 'UPPER', tooltip: 'Change the selected text cells to upper case', icon: 'M2 12l3-8 3 8M3.2 9h3.6M10 4h4M12 4v8' },
          { id: 'lower', title: 'lower case', shortName: 'lower', tooltip: 'Change the selected text cells to lower case', icon: 'M3 12V6M3 8a2 2 0 0 1 4 0v4M10 12V4' },
          { id: 'proper', title: 'Proper Case', shortName: 'Proper', tooltip: 'Capitalise the first letter of every word in the selected text cells', icon: 'M2 12V4h3a2 2 0 0 1 0 4H2M9 12V8M9 9a2 2 0 0 1 3-1' },
          { id: 'sentence', title: 'Sentence case', shortName: 'Sentence', tooltip: 'Capitalise the first letter of each sentence in the selected text cells', icon: 'M2 4h8M2 7h12M2 10h10M2 13h6' },
        ],
        panels: [],
      },
    },
  },
  {
    file: 'random-sample.js',
    category: 'Data',
    manifest: {
      id: 'com.spreadsheetapp.randomsample',
      name: 'Random Sample',
      version: '1.0.0',
      description: 'Copies a random sample of the selected rows (keeping the header) to a new sheet; a seed makes the sample repeatable. Also RANDOMSAMPLE.SEEDED(seed, n) for repeatable random numbers.',
      permissions: ['read-workbook', 'write-workbook', 'ui'],
      contributes: {
        functions: [
          { name: 'SEEDED', description: 'n repeatable random numbers between 0 and 1 for a seed (spills down).', params: [p('seed', 'Any whole number.'), p('n', 'How many numbers (default 1).', true)] },
        ],
        commands: [],
        panels: [{ id: 'sample', title: 'Random Sample' }],
      },
    },
  },
  {
    file: 'loan-calc.js',
    category: 'Finance',
    manifest: {
      id: 'com.spreadsheetapp.loancalc',
      name: 'Loan Quick-Calc',
      version: '1.1.0',
      description: 'Loan payment, total interest and balance at a glance, a balance chart, and a full amortisation schedule written at the active cell. Functions LOANCALC.PAYMENT, TOTALINTEREST and BALANCE.',
      permissions: ['write-workbook', 'ui'],
      contributes: {
        functions: [
          { name: 'PAYMENT', description: 'The level payment per period.', params: [p('principal', 'The amount borrowed.'), p('rate', 'Interest rate a year, e.g. 5%.'), p('years', 'The term in years.'), p('perYear', 'Payments a year (default 12).', true)] },
          { name: 'TOTALINTEREST', description: 'Interest paid over the whole term.', params: [p('principal', 'The amount borrowed.'), p('rate', 'Interest rate a year.'), p('years', 'The term in years.'), p('perYear', 'Payments a year (default 12).', true)] },
          { name: 'BALANCE', description: 'The balance left after a number of payments.', params: [p('principal', 'The amount borrowed.'), p('rate', 'Interest rate a year.'), p('years', 'The term in years.'), p('after', 'Payments made.'), p('perYear', 'Payments a year (default 12).', true)] },
        ],
        commands: [],
        panels: [{ id: 'loan', title: 'Loan Quick-Calc' }],
      },
    },
  },
  {
    file: 'color-legend.js',
    category: 'Formatting',
    manifest: {
      id: 'com.spreadsheetapp.colorlegend',
      name: 'Cell Colour Legend',
      version: '1.0.0',
      description: 'Finds the fill colours used in the selection, lets you name each one, and writes a legend (swatch, meaning, number of cells) next to it, so colour is never the only way a sheet says something.',
      permissions: ['read-workbook', 'write-workbook', 'ui'],
      contributes: { functions: [], commands: [], panels: [{ id: 'legend', title: 'Colour Legend' }] },
    },
  },
  {
    file: 'json-table.js',
    category: 'Data',
    manifest: {
      id: 'com.spreadsheetapp.jsontable',
      name: 'JSON to Table',
      version: '1.0.0',
      description: 'Paste JSON, preview it as a table and write it at the active cell (nested keys become "a.b" columns). JSONTABLE.GET(json, path) reads one value out of JSON text. Nothing is fetched from the internet.',
      permissions: ['write-workbook', 'ui'],
      contributes: {
        functions: [
          { name: 'GET', description: 'The value at a path such as "items[0].price" in JSON text.', params: [p('json', 'JSON text, e.g. a cell.'), p('path', 'Keys and [index] parts joined by dots.')] },
        ],
        commands: [],
        panels: [{ id: 'import', title: 'JSON to Table' }],
      },
    },
  },
]

/** The full manifest of a directory plugin for its source text. */
export function directoryManifest(entry, source) {
  return { format: 'spreadsheet-app-plugin', formatVersion: 1, ...entry.manifest, author: AUTHOR, source }
}

export const packageText = (manifest) => `${JSON.stringify(manifest, null, 2)}\n`
export const packagePath = (id) => `plugins/${id}.saplugin.json`

/** The directory index for the packages' exact bytes. */
export function directoryIndex(packages) {
  return {
    format: 'spreadsheet-app-plugin-directory',
    formatVersion: 1,
    plugins: packages.map(({ entry, manifest, text }) => ({
      id: manifest.id,
      name: manifest.name,
      version: manifest.version,
      author: manifest.author,
      description: manifest.description,
      category: entry.category,
      permissions: manifest.permissions,
      functions: manifest.contributes.functions.map((f) => f.name),
      commands: manifest.contributes.commands.map((c) => c.title),
      panels: manifest.contributes.panels.map((x) => x.title),
      package: packagePath(manifest.id),
      size: Buffer.byteLength(text),
      sha256: createHash('sha256').update(text).digest('hex'),
    })),
  }
}

/** Every directory package (manifest and exact text) from the sources on disk. */
export function buildDirectory(here = new URL('.', import.meta.url)) {
  return DIRECTORY_PLUGINS.map((entry) => {
    const source = readFileSync(new URL(`directory/${entry.file}`, here), 'utf8')
    const manifest = directoryManifest(entry, source)
    return { entry, manifest, text: packageText(manifest) }
  })
}

const here = new URL('.', import.meta.url)
if (process.argv[1] && new URL(`file://${process.argv[1]}`).href === new URL('build.mjs', here).href) {
  const source = readFileSync(new URL('text-tools.js', here), 'utf8')
  writeFileSync(new URL('text-tools.saplugin.json', here), packageText(textToolsManifest(source)))
  console.log('Wrote examples/plugins/text-tools.saplugin.json')
  const packages = buildDirectory(here)
  const publicDir = new URL('../../public/plugins/', here)
  mkdirSync(publicDir, { recursive: true })
  for (const { manifest, text } of packages) {
    writeFileSync(new URL(`${manifest.id}.saplugin.json`, publicDir), text)
    console.log(`Wrote public/${packagePath(manifest.id)} (${manifest.version})`)
  }
  const indexDir = new URL('../../src/plugins/directory/', here)
  mkdirSync(indexDir, { recursive: true })
  writeFileSync(new URL('index.json', indexDir), `${JSON.stringify(directoryIndex(packages), null, 2)}\n`)
  console.log(`Wrote src/plugins/directory/index.json (${packages.length} plugins)`)
}
