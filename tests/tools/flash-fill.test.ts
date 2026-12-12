import { describe, expect, it } from 'vitest'
import { applyProgram, describeProgram, flashFill, flashFillCandidates, shapeOf } from '../../src/tools/flash-fill/logic'

interface Case {
  name: string
  /** Source rows; a string is a one-column row. */
  rows: Array<string | string[]>
  /** Outputs the user typed, by row. */
  examples: Record<number, string>
  /** Expected output of every row, or `null` when no program should be found. */
  expect: string[] | null
}

const NAMES = ['Jane Doe', 'John Smith', 'Ada Lovelace', 'Grace Hopper', 'Alan Turing']
const REVERSED = ['Doe, Jane', 'Smith, John', 'Lovelace, Ada', 'Hopper, Grace', 'Turing, Alan']
const EMAILS = ['jane.doe@example.com', 'john@acme.org', 'ada_l@maths.ac.uk', 'g.hopper@navy.mil']

const CASES: Case[] = [
  // ---- names
  { name: 'first name from "First Last"', rows: NAMES, examples: { 0: 'Jane' }, expect: ['Jane', 'John', 'Ada', 'Grace', 'Alan'] },
  { name: 'last name from "First Last"', rows: NAMES, examples: { 0: 'Doe' }, expect: ['Doe', 'Smith', 'Lovelace', 'Hopper', 'Turing'] },
  { name: 'first name from "Last, First"', rows: REVERSED, examples: { 0: 'Jane' }, expect: ['Jane', 'John', 'Ada', 'Grace', 'Alan'] },
  { name: 'last name from "Last, First"', rows: REVERSED, examples: { 0: 'Doe' }, expect: ['Doe', 'Smith', 'Lovelace', 'Hopper', 'Turing'] },
  { name: 'swap "Last, First" to "First Last"', rows: REVERSED, examples: { 0: 'Jane Doe' }, expect: NAMES },
  { name: 'swap "First Last" to "Last, First"', rows: NAMES, examples: { 0: 'Doe, Jane' }, expect: REVERSED },
  { name: 'initials', rows: NAMES, examples: { 0: 'JD' }, expect: ['JD', 'JS', 'AL', 'GH', 'AT'] },
  { name: 'initials with dots', rows: NAMES, examples: { 0: 'J.D.' }, expect: ['J.D.', 'J.S.', 'A.L.', 'G.H.', 'A.T.'] },
  { name: 'initial and last name', rows: NAMES, examples: { 0: 'J. Doe' }, expect: ['J. Doe', 'J. Smith', 'A. Lovelace', 'G. Hopper', 'A. Turing'] },
  { name: 'last name with first initial', rows: NAMES, examples: { 0: 'Doe J' }, expect: ['Doe J', 'Smith J', 'Lovelace A', 'Hopper G', 'Turing A'] },
  { name: 'last name of names with a middle name needs two examples', rows: ['Mary Ann Smith', 'John Doe', 'Ana Maria de Souza', 'Li Wei'], examples: { 0: 'Smith', 1: 'Doe' }, expect: ['Smith', 'Doe', 'Souza', 'Wei'] },
  { name: 'middle initial', rows: ['Mary Ann Smith', 'John Quincy Adams', 'Ana Maria Souza'], examples: { 0: 'A' }, expect: ['A', 'Q', 'M'] },

  // ---- e-mail
  { name: 'e-mail from a name, domain typed in the example', rows: NAMES, examples: { 0: 'jane.doe@x.com' }, expect: ['jane.doe@x.com', 'john.smith@x.com', 'ada.lovelace@x.com', 'grace.hopper@x.com', 'alan.turing@x.com'] },
  { name: 'e-mail with first initial', rows: NAMES, examples: { 0: 'jdoe@corp.io' }, expect: ['jdoe@corp.io', 'jsmith@corp.io', 'alovelace@corp.io', 'ghopper@corp.io', 'aturing@corp.io'] },
  { name: 'e-mail from two columns', rows: [['Jane', 'Doe'], ['John', 'Smith'], ['Ada', 'Lovelace']], examples: { 0: 'doe.jane@x.org' }, expect: ['doe.jane@x.org', 'smith.john@x.org', 'lovelace.ada@x.org'] },
  { name: 'domain of an e-mail', rows: EMAILS, examples: { 0: 'example.com' }, expect: ['example.com', 'acme.org', 'maths.ac.uk', 'navy.mil'] },
  { name: 'user of an e-mail', rows: EMAILS, examples: { 0: 'jane.doe' }, expect: ['jane.doe', 'john', 'ada_l', 'g.hopper'] },
  { name: 'user of an e-mail, one-word example', rows: ['john@acme.org', 'jane.doe@example.com', 'ada_l@maths.ac.uk'], examples: { 0: 'john' }, expect: ['john', 'jane.doe', 'ada_l'] },

  // ---- phone numbers
  { name: 'format ten digits as a phone number', rows: ['5551234567', '2125550199', '4155550000'], examples: { 0: '(555) 123-4567' }, expect: ['(555) 123-4567', '(212) 555-0199', '(415) 555-0000'] },
  { name: 'reformat dotted phone numbers', rows: ['555.123.4567', '212.555.0199', '415.555.0000'], examples: { 0: '(555) 123-4567' }, expect: ['(555) 123-4567', '(212) 555-0199', '(415) 555-0000'] },
  { name: 'strip phone punctuation', rows: ['(555) 123-4567', '(212) 555-0199', '(415) 555-0000'], examples: { 0: '5551234567' }, expect: ['5551234567', '2125550199', '4155550000'] },
  { name: 'area code', rows: ['(555) 123-4567', '(212) 555-0199', '(415) 555-0000'], examples: { 0: '555' }, expect: ['555', '212', '415'] },
  { name: 'last four digits', rows: ['555-123-4567', '212-555-0199', '415-555-0000'], examples: { 0: '4567' }, expect: ['4567', '0199', '0000'] },

  // ---- dates
  { name: 'ISO date to day/month/year', rows: ['2024-01-31', '2023-12-05', '2025-07-14'], examples: { 0: '31/01/2024' }, expect: ['31/01/2024', '05/12/2023', '14/07/2025'] },
  { name: 'ISO date to "Mon d, yyyy"', rows: ['2024-01-05', '2023-12-25', '2025-07-14'], examples: { 0: 'Jan 5, 2024' }, expect: ['Jan 5, 2024', 'Dec 25, 2023', 'Jul 14, 2025'] },
  { name: 'US date to ISO', rows: ['1/5/2024', '12/25/2023', '7/14/2025'], examples: { 0: '2024-01-05' }, expect: ['2024-01-05', '2023-12-25', '2025-07-14'] },
  { name: 'year of a date', rows: ['2024-01-31', '2023-12-05', '2025-07-14'], examples: { 0: '2024' }, expect: ['2024', '2023', '2025'] },
  { name: 'month name of a date', rows: ['2024-01-31', '2023-12-05', '2025-07-14'], examples: { 0: 'January' }, expect: ['January', 'December', 'July'] },
  { name: 'weekday of a date', rows: ['2024-01-31', '2023-12-05', '2025-07-14'], examples: { 0: 'Wed' }, expect: ['Wed', 'Tue', 'Mon'] },
  { name: 'month and two-digit year', rows: ['2024-01-31', '2023-12-05', '2025-07-14'], examples: { 0: '01/24' }, expect: ['01/24', '12/23', '07/25'] },

  // ---- joining columns
  { name: 'join two columns with a space', rows: [['Jane', 'Doe'], ['John', 'Smith'], ['Ada', 'Lovelace']], examples: { 0: 'Jane Doe' }, expect: ['Jane Doe', 'John Smith', 'Ada Lovelace'] },
  { name: 'join two columns with a separator', rows: [['Paris', 'France'], ['Lima', 'Peru'], ['Oslo', 'Norway']], examples: { 0: 'Paris - France' }, expect: ['Paris - France', 'Lima - Peru', 'Oslo - Norway'] },
  { name: 'join reversed with a comma', rows: [['Jane', 'Doe'], ['John', 'Smith'], ['Ada', 'Lovelace']], examples: { 0: 'Doe, Jane' }, expect: ['Doe, Jane', 'Smith, John', 'Lovelace, Ada'] },
  { name: 'join three columns', rows: [['12', 'Main St', 'Springfield'], ['7', 'Elm Rd', 'Shelbyville'], ['221B', 'Baker St', 'London']], examples: { 0: '12 Main St, Springfield' }, expect: ['12 Main St, Springfield', '7 Elm Rd, Shelbyville', '221B Baker St, London'] },
  { name: 'code built from two columns', rows: [['widget', '42'], ['gadget', '7'], ['doohickey', '103']], examples: { 0: 'WIDGET-42' }, expect: ['WIDGET-42', 'GADGET-7', 'DOOHICKEY-103'] },

  // ---- numbers in mixed text
  { name: 'first number in mixed text', rows: ['Order 1234 shipped 5 items', 'Order 98 shipped 12 items', 'Order 7 shipped 300 items'], examples: { 0: '1234' }, expect: ['1234', '98', '7'] },
  { name: 'second number in mixed text', rows: ['Order 1234 shipped 5 items', 'Order 98 shipped 12 items', 'Order 7 shipped 300 items'], examples: { 0: '5' }, expect: ['5', '12', '300'] },
  { name: 'third number needs the ambiguity resolved by a second example', rows: ['a1 b22 c333', 'x9 y88 z7', 'p10 q20 r30'], examples: { 0: '333', 1: '7' }, expect: ['333', '7', '30'] },
  { name: 'last number in text of varying shape', rows: ['Room 12, floor 3', 'Building 4, room 220, floor 17', 'Floor 9'], examples: { 0: '3', 1: '17' }, expect: ['3', '17', '9'] },
  { name: 'decimal number with its unit dropped', rows: ['Weight: 12.5 kg', 'Weight: 7.25 kg', 'Weight: 100 kg'], examples: { 0: '12.5' }, expect: ['12.5', '7.25', '100'] },
  { name: 'number with thousands separators', rows: ['1234567.891', '9876.5', '120000'], examples: { 0: '1,234,567.89' }, expect: ['1,234,567.89', '9,876.50', '120,000.00'] },
  { name: 'currency with rounding', rows: ['12.5', '7.249', '100'], examples: { 0: '$12.50' }, expect: ['$12.50', '$7.25', '$100.00'] },

  // ---- casing
  { name: 'upper case', rows: NAMES, examples: { 0: 'JANE DOE' }, expect: ['JANE DOE', 'JOHN SMITH', 'ADA LOVELACE', 'GRACE HOPPER', 'ALAN TURING'] },
  { name: 'lower case', rows: NAMES, examples: { 0: 'jane doe' }, expect: ['jane doe', 'john smith', 'ada lovelace', 'grace hopper', 'alan turing'] },
  { name: 'proper case from upper', rows: ['JANE DOE', 'JOHN SMITH', 'ADA LOVELACE'], examples: { 0: 'Jane Doe' }, expect: ['Jane Doe', 'John Smith', 'Ada Lovelace'] },
  { name: 'proper case from lower', rows: ['jane doe', 'john smith', 'ada lovelace'], examples: { 0: 'Jane Doe' }, expect: ['Jane Doe', 'John Smith', 'Ada Lovelace'] },
  { name: 'sentence case', rows: ['HELLO WORLD AGAIN', 'GOOD MORNING ALL', 'SEE YOU SOON'], examples: { 0: 'Hello world again' }, expect: ['Hello world again', 'Good morning all', 'See you soon'] },
  { name: 'upper-case last name, then first', rows: NAMES, examples: { 0: 'DOE Jane' }, expect: ['DOE Jane', 'SMITH John', 'LOVELACE Ada', 'HOPPER Grace', 'TURING Alan'] },
  { name: 'non-ASCII names keep their letters', rows: ['Zoë Müller', 'José Ibáñez', 'Łukasz Żak'], examples: { 0: 'MÜLLER, Zoë' }, expect: ['MÜLLER, Zoë', 'IBÁÑEZ, José', 'ŻAK, Łukasz'] },

  // ---- other extractions
  { name: 'file extension', rows: ['report.final.pdf', 'photo.jpg', 'archive.tar.gz'], examples: { 0: 'pdf', 1: 'jpg' }, expect: ['pdf', 'jpg', 'gz'] },
  { name: 'file name from a path', rows: ['/usr/local/bin/node', '/etc/hosts', '/home/ada/notes/todo.txt'], examples: { 0: 'node', 2: 'todo.txt' }, expect: ['node', 'hosts', 'todo.txt'] },
  { name: 'host of a URL', rows: ['https://example.com/a/b', 'https://docs.acme.org/x', 'https://navy.mil/'], examples: { 0: 'example.com' }, expect: ['example.com', 'docs.acme.org', 'navy.mil'] },
  { name: 'text in parentheses', rows: ['Paris (France)', 'Lima (Peru)', 'Oslo (Norway)'], examples: { 0: 'France' }, expect: ['France', 'Peru', 'Norway'] },
  { name: 'prefix of a product code', rows: ['AB-1234-X', 'CDE-99-Y', 'F-5-ZZ'], examples: { 0: 'AB' }, expect: ['AB', 'CDE', 'F'] },
  { name: 'suffix of a product code', rows: ['AB-1234-X', 'CDE-99-Y', 'F-5-ZZ'], examples: { 0: 'X' }, expect: ['X', 'Y', 'ZZ'] },
  { name: 'fixed prefix added', rows: ['1234', '98', '7'], examples: { 0: 'ID-1234' }, expect: ['ID-1234', 'ID-98', 'ID-7'] },
  { name: 'first three characters upper-cased', rows: ['london', 'paris', 'berlin'], examples: { 0: 'LON' }, expect: ['LON', 'PAR', 'BER'] },
  { name: 'state from "City, ST zip"', rows: ['Springfield, IL 62704', 'Austin, TX 73301', 'Salem, OR 97301'], examples: { 0: 'IL' }, expect: ['IL', 'TX', 'OR'] },
  { name: 'zip from "City, ST zip"', rows: ['Springfield, IL 62704', 'Austin, TX 73301', 'Salem, OR 97301'], examples: { 0: '62704' }, expect: ['62704', '73301', '97301'] },
  { name: 'blank source rows are left alone', rows: ['Jane Doe', '', 'Ada Lovelace'], examples: { 0: 'Jane' }, expect: ['Jane', '', 'Ada'] },

  // ---- Wave 5b: more classic cases
  { name: 'ISO date to dd/mm/yyyy (2024-03-05)', rows: ['2024-03-05', '2023-11-20', '2025-01-09'], examples: { 0: '05/03/2024' }, expect: ['05/03/2024', '20/11/2023', '09/01/2025'] },
  { name: 'ISO date to mm/dd/yyyy needs a second example when day and month could swap', rows: ['2024-03-05', '2023-11-20', '2025-01-09'], examples: { 0: '03/05/2024', 1: '11/20/2023' }, expect: ['03/05/2024', '11/20/2023', '01/09/2025'] },
  { name: 'day name from ISO date', rows: ['2024-03-05', '2023-11-20', '2025-01-09'], examples: { 0: 'Tuesday' }, expect: ['Tuesday', 'Monday', 'Thursday'] },
  { name: 'phone numbers in mixed formats normalised', rows: ['(555) 123-4567', '555.987.6543', '555 222 3333', '555-444-5555'], examples: { 0: '555-123-4567', 1: '555-987-6543' }, expect: ['555-123-4567', '555-987-6543', '555-222-3333', '555-444-5555'] },
  { name: 'phone with country code to national format', rows: ['+1 555 123 4567', '+1 212 555 0199', '+1 415 555 0000'], examples: { 0: '(555) 123-4567' }, expect: ['(555) 123-4567', '(212) 555-0199', '(415) 555-0000'] },
  { name: 'initials of names with different word counts', rows: ['John Ronald Tolkien', 'Ada Lovelace', 'Grace Brewster Hopper', 'Alan Turing'], examples: { 0: 'JRT', 1: 'AL' }, expect: ['JRT', 'AL', 'GBH', 'AT'] },
  { name: 'dotted initials of names with different word counts', rows: ['John Ronald Tolkien', 'Ada Lovelace', 'Mary-Kate Olsen'], examples: { 0: 'J.R.T.' }, expect: ['J.R.T.', 'A.L.', 'M.K.O.'] },
  { name: 'initials of three names', rows: ['Mary Ann Smith', 'John Quincy Adams', 'Ana Maria Souza'], examples: { 0: 'MAS', 1: 'JQA' }, expect: ['MAS', 'JQA', 'AMS'] },
  { name: 'lower-case initials from two columns', rows: [['Jane', 'Doe'], ['John', 'Smith'], ['Ada', 'Lovelace']], examples: { 0: 'jd' }, expect: ['jd', 'js', 'al'] },
  { name: '"Last, First" to "First Last" with a middle initial kept', rows: ['Doe, Jane A.', 'Smith, John B.', 'Hopper, Grace M.'], examples: { 0: 'Jane A. Doe' }, expect: ['Jane A. Doe', 'John B. Smith', 'Grace M. Hopper'] },
  { name: 'e-mail domain without the top-level domain', rows: ['jane@example.com', 'john@acme.org', 'ada@maths.net'], examples: { 0: 'example' }, expect: ['example', 'acme', 'maths'] },
  { name: 'e-mail to a display name', rows: ['jane.doe@example.com', 'john.smith@acme.org', 'ada.lovelace@maths.net'], examples: { 0: 'Jane Doe' }, expect: ['Jane Doe', 'John Smith', 'Ada Lovelace'] },
  { name: 'number of a product code', rows: ['SKU-00123-BLK', 'SKU-04567-RED', 'SKU-00009-WHT'], examples: { 0: '00123' }, expect: ['00123', '04567', '00009'] },
  { name: 'colour suffix of a product code, lower-cased', rows: ['SKU-00123-BLK', 'SKU-04567-RED', 'SKU-00009-WHT'], examples: { 0: 'blk' }, expect: ['blk', 'red', 'wht'] },
  { name: 'product code rebuilt from its parts', rows: [['Shirt', 'Large', 'Blue'], ['Hat', 'Small', 'Red'], ['Coat', 'Medium', 'Green']], examples: { 0: 'SHI-L-BLU' }, expect: ['SHI-L-BLU', 'HAT-S-RED', 'COA-M-GRE'] },
  { name: 'amount from a price string', rows: ['Total: $1,234.50', 'Total: $99.00', 'Total: $5.75'], examples: { 0: '1,234.50' }, expect: ['1,234.50', '99.00', '5.75'] },
  { name: 'percentage digits', rows: ['Growth 12% YoY', 'Growth 7% YoY', 'Growth 145% YoY'], examples: { 0: '12' }, expect: ['12', '7', '145'] },
  { name: 'split on a semicolon, second field', rows: ['red;green;blue', 'cyan;magenta;yellow', 'black;white;grey'], examples: { 0: 'green' }, expect: ['green', 'magenta', 'white'] },
  { name: 'split on a pipe, last field', rows: ['a|b|c', 'one|two|three', 'x|y|zed'], examples: { 0: 'c', 1: 'three' }, expect: ['c', 'three', 'zed'] },
  { name: 'city from "City, ST zip"', rows: ['Springfield, IL 62704', 'Austin, TX 73301', 'Salt Lake City, UT 84101'], examples: { 0: 'Springfield', 2: 'Salt Lake City' }, expect: ['Springfield', 'Austin', 'Salt Lake City'] },
  { name: 'time to hours', rows: ['09:30', '14:05', '23:59'], examples: { 0: '09' }, expect: ['09', '14', '23'] },
  { name: 'proper case from a snake_case identifier', rows: ['first_name', 'last_name', 'zip_code'], examples: { 0: 'First Name' }, expect: ['First Name', 'Last Name', 'Zip Code'] },
  { name: 'folder of a path', rows: ['/home/ada/notes.txt', '/var/log/system.log', '/etc/hosts'], examples: { 0: '/home/ada', 1: '/var/log' }, expect: ['/home/ada', '/var/log', '/etc'] },
  { name: 'year and quarter label', rows: [['2024', '1'], ['2024', '2'], ['2025', '3']], examples: { 0: 'FY24 Q1' }, expect: ['FY24 Q1', 'FY24 Q2', 'FY25 Q3'] },

  // ---- no program
  { name: 'NONE: output unrelated to the input', rows: NAMES, examples: { 0: 'xyz' }, expect: null },
  { name: 'NONE: contradictory examples', rows: ['Jane Doe', 'Jane Doe', 'Ada Lovelace'], examples: { 0: 'Jane', 1: 'Doe' }, expect: null },
  { name: 'NONE: arithmetic', rows: ['2', '3', '4', '5'], examples: { 0: '4', 1: '9' }, expect: null },
  { name: 'NONE: lookup of unrelated words', rows: ['France', 'Peru', 'Norway', 'Japan'], examples: { 0: 'Paris', 1: 'Lima' }, expect: null },
  { name: 'NONE: examples follow no common pattern', rows: NAMES, examples: { 0: 'Jane', 1: 'Smith', 2: 'AL' }, expect: null },
  { name: 'NONE: a remaining row has no second number', rows: ['a1 b22 c3', 'x9 y88 z7', 'p10'], examples: { 0: '22', 1: '88' }, expect: null },
  { name: 'NONE: constant output', rows: NAMES, examples: { 0: 'N/A', 1: 'N/A' }, expect: null },
  { name: 'NONE: no examples', rows: NAMES, examples: {}, expect: null },
  { name: 'NONE: nothing left to fill', rows: ['Jane Doe', 'John Smith'], examples: { 0: 'Jane', 1: 'John' }, expect: null },
  { name: 'NONE: reversal of characters', rows: ['abc', 'hello', 'xyz12'], examples: { 0: 'cba', 1: 'olleh' }, expect: null },
]

function run(test: Case) {
  const sources = test.rows.map((row) => (typeof row === 'string' ? [row] : row))
  const examples = sources.map((_, i) => test.examples[i] ?? null)
  return flashFill({ sources, examples })
}

describe('flash fill', () => {
  it('has at least 40 example sets, several of them unsolvable', () => {
    expect(CASES.length).toBeGreaterThanOrEqual(40)
    expect(CASES.filter((c) => c.expect === null).length).toBeGreaterThanOrEqual(5)
  })

  for (const test of CASES) {
    it(test.name, () => {
      const result = run(test)
      if (test.expect === null) {
        expect(result, result ? describeProgram(result.program) : '').toBeNull()
        return
      }
      expect(result, 'no program found').not.toBeNull()
      expect(result!.outputs.map((text) => text ?? ''), describeProgram(result!.program)).toEqual(test.expect)
    })
  }

  it('reports which rows it filled and describes the program', () => {
    const result = flashFill({ sources: NAMES.map((n) => [n]), examples: ['Jane', null, null, null, null] })!
    expect(result.filled).toEqual([1, 2, 3, 4])
    expect(result.description).toBe('the 1st word of column 1')
  })

  it('a synthesised program runs on rows it has never seen', () => {
    const result = flashFill({ sources: NAMES.map((n) => [n]), examples: ['jane.doe@x.com', null, null, null, null] })!
    expect(applyProgram(result.program, [['Marie Curie'], ['Madonna']])).toEqual(['marie.curie@x.com', null])
  })

  it('offers alternatives when one example fits several programs', () => {
    const sources = [['Mary Ann Smith'], ['John Doe'], ['Ana Maria Souza'], ['Li Wei']]
    const results = flashFillCandidates({ sources, examples: ['Smith', null, null, null] }, { alternatives: 4 })
    expect(results.length).toBeGreaterThan(1)
    const columns = results.map((r) => r.outputs.join('|'))
    expect(new Set(columns).size).toBe(columns.length)
    // "the last word" is one of them.
    expect(columns).toContain('Smith|Doe|Souza|Wei')
  })

  it('every alternative reproduces the examples', () => {
    const sources = NAMES.map((n) => [n])
    for (const result of flashFillCandidates({ sources, examples: ['J', null, null, null, null] }, { alternatives: 4 })) {
      expect(result.outputs[0]).toBe('J')
      expect(result.outputs.slice(1).every((text) => !!text)).toBe(true)
    }
  })

  it('rows of another shape (no extension) still fill from two examples', () => {
    // Two examples both shaped "9-9"; rows without "ext" take the same program.
    const sources = [['tel 555 1234 ext 9'], ['tel 555 9876 ext 12'], ['tel 555 1111'], ['tel 555 2222'], ['tel 555 3333 ext 4'], ['tel 555 4444'], ['tel 555 5555']]
    const result = flashFill({ sources, examples: ['555-1234', '555-9876', null, null, null, null, null] })!
    expect(result.outputs).toEqual(['555-1234', '555-9876', '555-1111', '555-2222', '555-3333', '555-4444', '555-5555'])
  })

  it('describes shapes by character class', () => {
    expect(shapeOf('Doe, Jane')).toBe('Aa, Aa')
    expect(shapeOf('(555) 123-4567')).toBe('(9) 9-9')
    expect(shapeOf('JD')).toBe('A')
    expect(shapeOf('jane.doe')).toBe('a.a')
  })

  it('a single program is returned when alternatives are not asked for', () => {
    expect(flashFillCandidates({ sources: NAMES.map((n) => [n]), examples: ['Jane', null, null, null, null] })).toHaveLength(1)
  })

  it('fills 20,000 rows quickly', () => {
    const sources = Array.from({ length: 20000 }, (_, i) => [`First${i} Last${i % 977}`, `dept-${(i * 7 + 3) % 13}`])
    const examples: (string | null)[] = sources.map(() => null)
    examples[0] = 'last0, FIRST0 (3)'
    const started = performance.now()
    const result = flashFill({ sources, examples })!
    const elapsed = performance.now() - started
    expect(result.outputs[19999]).toBe('last459, FIRST19999 (12)')
    expect(elapsed).toBeLessThan(1500)
  })
})
