import type { IWorkbookData } from '@univerjs/presets'

/**
 * The locale a workbook is created with. Univer fills in Chinese (`zhCN`) when the data names
 * none, and that value was then saved into every .sheet file. The app is English, so a missing
 * locale, or the `zhCN` that earlier files picked up that way, becomes `enUS`.
 */
export function appLocale(data: Partial<IWorkbookData>): IWorkbookData['locale'] {
  const locale = data.locale as string | undefined
  return (!locale || locale === 'zhCN' ? 'enUS' : locale) as IWorkbookData['locale']
}
