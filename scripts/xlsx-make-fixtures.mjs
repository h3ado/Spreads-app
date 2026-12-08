/**
 * Hand-made .xlsx fixtures for parts openpyxl cannot write (threaded comments,
 * chartEx charts, dynamic arrays, encrypted packages). Each starts from a small
 * openpyxl fixture (run scripts/xlsx-make-fixtures.py first) and patches in parts
 * written from the documented XML (ECMA-376 and Microsoft's [MS-XLSX] extensions).
 *
 * Run: node scripts/xlsx-make-fixtures.mjs
 */
import { readFileSync, writeFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import JSZip from 'jszip'

const OUT = join(dirname(fileURLToPath(import.meta.url)), '..', 'tests', 'fixtures', 'xlsx')
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'

async function load(name) {
  return JSZip.loadAsync(readFileSync(join(OUT, name)))
}

async function save(zip, name) {
  const bytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
  writeFileSync(join(OUT, name), bytes)
  console.log(`${name}: ${bytes.length} bytes`)
}

async function edit(zip, path, change) {
  zip.file(path, change(await zip.file(path).async('string')))
}

/** Adds a relationship to a .rels part (creating it) and returns its id. */
async function addRel(zip, relsPath, type, target) {
  const existing = zip.file(relsPath) ? await zip.file(relsPath).async('string') : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
  const ids = [...existing.matchAll(/Id="rId(\d+)"/g)].map((m) => Number(m[1]))
  const id = `rId${Math.max(0, ...ids) + 1}`
  zip.file(relsPath, existing.replace('</Relationships>', `<Relationship Id="${id}" Type="${type}" Target="${target}"/></Relationships>`))
  return id
}

async function addOverride(zip, part, type) {
  await edit(zip, '[Content_Types].xml', (xml) => xml.replace('</Types>', `<Override PartName="${part}" ContentType="${type}"/></Types>`))
}

/** Threaded comments with a reply and a resolved thread, plus the legacy fallbacks Excel writes. */
async function threadedComments() {
  const zip = await load('what-if.xlsx')
  const persons = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments" xmlns:x="${MAIN}"><person displayName="Ana Analyst" id="{11111111-1111-4111-8111-111111111111}" userId="ana@example.com" providerId="AD"/><person displayName="Bob Builder" id="{22222222-2222-4222-8222-222222222222}" userId="bob@example.com" providerId="AD"/></personList>`
  const threads = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments" xmlns:x="${MAIN}"><threadedComment ref="B1" dT="2026-11-02T09:15:00.00" personId="{11111111-1111-4111-8111-111111111111}" id="{AAAAAAAA-0000-4000-8000-000000000001}"><text>Is this price final?</text></threadedComment><threadedComment ref="B1" dT="2026-11-02T10:30:00.00" personId="{22222222-2222-4222-8222-222222222222}" id="{AAAAAAAA-0000-4000-8000-000000000002}" parentId="{AAAAAAAA-0000-4000-8000-000000000001}"><text>Yes, signed off by sales.</text></threadedComment><threadedComment ref="B3" dT="2026-11-03T08:00:00.00" personId="{22222222-2222-4222-8222-222222222222}" id="{AAAAAAAA-0000-4000-8000-000000000003}" done="1"><text>Formula checked.</text></threadedComment></ThreadedComments>`
  const legacy = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<comments xmlns="${MAIN}"><authors><author>tc={AAAAAAAA-0000-4000-8000-000000000001}</author><author>tc={AAAAAAAA-0000-4000-8000-000000000003}</author><author>Old Note Author</author></authors><commentList><comment ref="B1" authorId="0" shapeId="0"><text><t>[Threaded comment] Is this price final?</t></text></comment><comment ref="B3" authorId="1" shapeId="0"><text><t>[Threaded comment] Formula checked.</t></text></comment><comment ref="A2" authorId="2" shapeId="0"><text><r><rPr><b/><sz val="9"/></rPr><t>Old Note Author:</t></r><r><rPr><sz val="9"/></rPr><t xml:space="preserve">
A plain note</t></r></text></comment></commentList></comments>`
  zip.file('xl/persons/person.xml', persons)
  zip.file('xl/threadedComments/threadedComment1.xml', threads)
  zip.file('xl/comments1.xml', legacy)
  await addOverride(zip, '/xl/persons/person.xml', 'application/vnd.ms-excel.person+xml')
  await addOverride(zip, '/xl/threadedComments/threadedComment1.xml', 'application/vnd.ms-excel.threadedcomments+xml')
  await addOverride(zip, '/xl/comments1.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml')
  await addRel(zip, 'xl/_rels/workbook.xml.rels', 'http://schemas.microsoft.com/office/2017/10/relationships/person', 'persons/person.xml')
  await addRel(zip, 'xl/worksheets/_rels/sheet1.xml.rels', 'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment', '../threadedComments/threadedComment1.xml')
  await addRel(zip, 'xl/worksheets/_rels/sheet1.xml.rels', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments', '../comments1.xml')
  await save(zip, 'threaded-comments.xlsx')
}

await threadedComments()
