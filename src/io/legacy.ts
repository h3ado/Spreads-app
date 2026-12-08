import type { IWorkbookData } from '@univerjs/presets'
import type { FileReport } from './xlsx/report'

export async function legacyToWorkbook(_bytes: Uint8Array, _name: string, format: 'xls' | 'ods' | 'xlsb', _report: FileReport): Promise<Partial<IWorkbookData>> {
  throw new Error(`Opening .${format} files is not supported yet.`)
}
