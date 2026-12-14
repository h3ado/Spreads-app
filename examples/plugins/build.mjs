// Builds text-tools.saplugin.json from text-tools.js and the manifest below.
// Usage: node examples/plugins/build.mjs   (tests check the JSON is up to date)
import { readFileSync, writeFileSync } from 'node:fs'

export const textToolsManifest = (source) => ({
  format: 'spreadsheet-app-plugin',
  formatVersion: 1,
  id: 'com.example.texttools',
  name: 'Text tools',
  version: '1.0.0',
  author: 'Spreadsheet App examples',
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

const here = new URL('.', import.meta.url)
if (process.argv[1] && new URL(`file://${process.argv[1]}`).href === new URL('build.mjs', here).href) {
  const source = readFileSync(new URL('text-tools.js', here), 'utf8')
  writeFileSync(new URL('text-tools.saplugin.json', here), `${JSON.stringify(textToolsManifest(source), null, 2)}\n`)
  console.log('Wrote examples/plugins/text-tools.saplugin.json')
}
