import type { ExportContext } from './context'
import { CONTENT_TYPE, REL } from './package'
import { attr, descendants } from './xml'

/**
 * Excel tells a dynamic-array formula from a legacy array formula by cell metadata:
 * the cell carries cm="1", which points at this record. A workbook needs exactly one.
 * ExcelJS cannot write it, so it is added to the package afterwards.
 */
const METADATA_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>`

/** Marks the given cells (by Univer sheet id, then A1 address) as dynamic-array formulas. */
export async function exportDynamicArrays(ctx: ExportContext, dynamicCells: Map<string, Set<string>>): Promise<void> {
  if (![...dynamicCells.values()].some((cells) => cells.size)) return
  for (const sheet of ctx.sheets) {
    const addresses = dynamicCells.get(sheet.id)
    if (!addresses?.size) continue
    for (const cell of descendants(sheet.doc, 'c')) {
      const address = attr(cell, 'r')
      if (address && addresses.has(address)) cell.setAttribute('cm', '1')
    }
  }
  const path = 'xl/metadata.xml'
  ctx.pkg.setText(path, METADATA_XML)
  await ctx.pkg.addOverride(path, CONTENT_TYPE.metadata)
  await ctx.pkg.addRel(ctx.workbookPath, REL.sheetMetadata, path)
}
