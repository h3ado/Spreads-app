import { FormulaDependencyGenerator, FormulaDependencyTree, FormulaDependencyTreeVirtual } from '@univerjs/engine-formula'

/**
 * Where the formulas of conditional formats and data validation sit.
 *
 * Univer 1.6.3 registers such a rule ("other formula") as one dependency tree for the first
 * cell of its range and a virtual tree for every further cell, offset from the first. The
 * first tree is never given a position (row = column = −1), so the tree of the cell at offset
 * (x, y) says it is at row y − 1, column x − 1: a made-up cell in the top-left of the sheet.
 * The engine uses a tree's position for two things, and both go wrong:
 *
 *  1. As the cell the tree writes to. A formula that reads that made-up cell is taken to
 *     depend on the rule. A row highlight comparing with an input near the top, `=$A17=$B$7`
 *     on A17:D56, reads B7 (the "cell" of the tree at offset 2, 7) and A24 (offset 1, 24),
 *     so two of the rule's own trees depend on each other: the engine reports a circular
 *     reference at B7 and A24, cells with no formulas in them, and the app warned about it.
 *  2. As the current cell while the formula runs: ROW() and COLUMN() without an argument
 *     returned the offsets, so Excel's banding rule `=MOD(ROW(),2)=0` coloured the wrong rows
 *     whenever the range did not start on row 2.
 *
 * Here the first tree takes the first cell of the rule's range (the virtual trees follow, so
 * each tree is at its own cell and ROW()/COLUMN() are right), and the trees of other formulas
 * stop being cells that anything can depend on: a rule only reads cells, its result is kept
 * with the rule (by offset), not in the grid.
 */

const PATCHED = Symbol.for('spreadsheet-app.other-formula-trees')

/** FormulaDependencyTreeType.OTHER_FORMULA. */
const OTHER_FORMULA = 1

interface Tree {
  type: number
  isVirtual?: boolean
  unitId: string
  subUnitId: string
  formulaId?: string | null
  row: number
  column: number
  toRTreeItem(): unknown
  inRangeData(range: unknown): boolean
}

type OtherFormulaData = Record<string, Record<string, Record<string, { f: string; ranges: Array<{ startRow: number; startColumn: number }> } | undefined> | undefined> | undefined>

interface Generator {
  _registerOtherFormulas(otherFormulaData: OtherFormulaData, keys: string[], treeList: Tree[]): void
}

export function installOtherFormulaPositions(): void {
  const generator = FormulaDependencyGenerator.prototype as unknown as Generator & { [PATCHED]?: true }
  if (generator[PATCHED] || typeof generator._registerOtherFormulas !== 'function') return
  Object.defineProperty(generator, PATCHED, { value: true })

  const register = generator._registerOtherFormulas
  generator._registerOtherFormulas = function (otherFormulaData, keys, treeList) {
    const before = treeList.length
    register.call(this, otherFormulaData, keys, treeList)
    // The first tree of each rule registered just now: at the first cell of the rule's range.
    for (let i = before; i < treeList.length; i++) {
      const tree = treeList[i]
      if (tree.type !== OTHER_FORMULA || tree.isVirtual || tree.formulaId == null) continue
      const first = otherFormulaData[tree.unitId]?.[tree.subUnitId]?.[tree.formulaId]?.ranges?.[0]
      if (!first) continue
      tree.row = first.startRow
      tree.column = first.startColumn
    }
  }

  for (const proto of [FormulaDependencyTree.prototype, FormulaDependencyTreeVirtual.prototype] as unknown as Tree[]) {
    const toRTreeItem = proto.toRTreeItem
    const inRangeData = proto.inRangeData
    // Nothing depends on a rule: no cell for the dependency search to find, none inside a range.
    proto.toRTreeItem = function (this: Tree) {
      if (this.type !== OTHER_FORMULA) return toRTreeItem.call(this)
      return [{ unitId: this.unitId, sheetId: this.subUnitId, range: { startRow: -1, startColumn: -1, endRow: -1, endColumn: -1 } }]
    }
    proto.inRangeData = function (this: Tree, range: unknown) {
      return this.type === OTHER_FORMULA ? false : inRangeData.call(this, range)
    }
  }
}
