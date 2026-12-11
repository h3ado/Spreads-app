/**
 * Finds custom functions (UDFs) in a script: function declarations whose JSDoc
 * has a `@customfunction` tag, as in Office's JavaScript custom functions.
 *
 *   /**
 *    * Adds tax to a price.
 *    * @customfunction
 *    * @param {number} price The price before tax.
 *    * @param {number} [rate] Tax rate, 0.2 when left out.
 *    * @returns {number} The price with tax.
 *    *\/
 *   function addTax(price, rate = 0.2) { return price * (1 + rate) }
 *
 * becomes =ADDTAX(price, [rate]). `@customfunction MYNAME` picks the
 * spreadsheet name. Pure code: used in the worker, the main thread and tests.
 */
import type { UdfInfo, UdfParam } from './protocol'

const NAME = /^[A-Za-z_][A-Za-z0-9_.]*$/

export interface ParsedUdfs {
  functions: UdfInfo[]
  problems: Array<{ message: string; line: number }>
}

function lineAt(source: string, index: number): number {
  return source.slice(0, index).split('\n').length
}

export function parseCustomFunctions(source: string, script: string): ParsedUdfs {
  const functions: UdfInfo[] = []
  const problems: ParsedUdfs['problems'] = []
  const pattern = /\/\*\*([\s\S]*?)\*\/\s*(?:export\s+)?(async\s+)?function\s*\*?\s*([A-Za-z_$][\w$]*)\s*\(([^)]*)\)/g
  for (const match of source.matchAll(pattern)) {
    const doc = match[1].split('\n').map((line) => line.replace(/^\s*\*?\s?/, '')).join('\n')
    const tag = /@customfunction\b[ \t]*([^\s@]*)/.exec(doc)
    if (!tag) continue
    const functionName = match[3]
    const line = lineAt(source, match.index! + match[0].length - match[4].length - 1)
    const sheetName = (tag[1] || functionName).toUpperCase()
    if (!NAME.test(sheetName) || /^[A-Z]{1,3}[0-9]+$/.test(sheetName)) {
      problems.push({ message: `"${sheetName}" is not a usable function name (it must not look like a cell address).`, line })
      continue
    }
    // The text before the first tag; a tag at the very start (`/** @customfunction */`) means no description.
    const description = doc.split(/(?:^|\n)\s*@/)[0].replace(/\s+/g, ' ').trim()
    const declared = match[4].split(',').map((p) => p.trim()).filter(Boolean)
    const paramDocs = new Map<string, { type: string; description: string; optional: boolean }>()
    for (const p of doc.matchAll(/@param\s+(?:\{([^}]*)\}\s*)?(\[?)([A-Za-z_$][\w$]*)(?:=[^\]]*)?\]?\s*(?:-\s*)?([^\n@]*)/g)) {
      const typeText = (p[1] ?? 'any').trim()
      paramDocs.set(p[3], { type: typeText.replace(/=$/, ''), description: p[4].trim(), optional: p[2] === '[' || typeText.endsWith('=') })
    }
    const params: UdfParam[] = declared.map((text) => {
      const rest = text.startsWith('...')
      const name = text.replace(/^\.\.\./, '').split('=')[0].trim()
      const docs = paramDocs.get(name)
      return { name, description: docs?.description ?? '', optional: rest || text.includes('=') || Boolean(docs?.optional), type: rest ? 'any[]' : docs?.type ?? 'any' }
    })
    const returns = /@returns?\s+(?:\{([^}]*)\})?/.exec(doc)
    functions.push({ name: sheetName, functionName, script, description, params, returns: returns?.[1]?.trim() ?? 'any' })
  }
  const seen = new Set<string>()
  for (const fn of functions) {
    if (seen.has(fn.name)) problems.push({ message: `${fn.name} is declared twice.`, line: 1 })
    seen.add(fn.name)
  }
  return { functions, problems }
}
