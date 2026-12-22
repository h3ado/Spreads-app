/**
 * The template gallery's data: the finance templates, the general ones built
 * in code, and templates the user saved (kept in IndexedDB on this device).
 */
import type { IWorkbookData } from '@univerjs/presets'
import { documentOpener } from '../../app/documents'
import { idbAll, idbDelete, idbPut, STORES } from '../idb'
import { GENERAL_TEMPLATES, type GeneralTemplate } from './general'

export interface GalleryTemplate {
  id: string
  title: string
  description: string
  group: 'General' | 'Personal' | 'Business' | 'School' | 'Calculators' | 'Dashboards' | 'Finance' | 'Investing' | 'Accounting' | 'My templates'
  build(): Partial<IWorkbookData> | Promise<Partial<IWorkbookData>>
  /** Runs after the template opened (a guided builder opens its dialog). */
  afterOpen?(): void
  /** User templates can be deleted. */
  removable?: boolean
  savedAt?: number
}

interface StoredTemplate {
  id: string
  title: string
  description: string
  savedAt: number
  data: string
}

export async function galleryTemplates(): Promise<GalleryTemplate[]> {
  // Only the General templates are needed by Home; the other groups load with the gallery.
  const [everyday, personal, business, school, calculators, corporate, investing, accounting] = await Promise.all([
    import('./everyday'), import('./personal'), import('./business'), import('./school'), import('./calculators'), import('./corporate'), import('./investing'), import('./accounting'),
  ])
  const grouped = (templates: GeneralTemplate[], group: GalleryTemplate['group']): GalleryTemplate[] => templates.map((t) => ({ ...t, group }))
  const general: GalleryTemplate[] = [
    ...grouped(GENERAL_TEMPLATES, 'General'),
    ...grouped([...everyday.PERSONAL_TEMPLATES, ...personal.MORE_PERSONAL_TEMPLATES], 'Personal'),
    ...grouped([...everyday.BUSINESS_TEMPLATES, ...business.MORE_BUSINESS_TEMPLATES], 'Business'),
    ...grouped([everyday.GRADE_BOOK_TEMPLATE, ...school.SCHOOL_TEMPLATES], 'School'),
    ...grouped(calculators.CALCULATOR_TEMPLATES, 'Calculators'),
  ]
  const dashboards: GalleryTemplate[] = (await import('../../dashboard/templates')).DASHBOARD_TEMPLATES.map((t) => ({ ...t, group: 'Dashboards' }))
  const financeModule = await import('../../finance/templates')
  const { launchModelBuilder } = await import('../../finance/templates/catalog')
  const finance: GalleryTemplate[] = [
    ...financeModule.FINANCE_TEMPLATES.map((t): GalleryTemplate => ({ id: `finance:${t.id}`, title: t.title, description: t.description, group: 'Finance', build: t.build })),
    // Guided builders: a blank workbook, then the builder's dialog.
    ...financeModule.FINANCE_BUILDERS.map((t): GalleryTemplate => ({ id: `finance:${t.id}`, title: t.title, description: t.description, group: 'Finance', build: () => financeModule.blankWorkbook(t.title), afterOpen: () => void launchModelBuilder(t.id) })),
    // Corporate finance and planning worksheets, then the Investing and Accounting groups.
    ...grouped(corporate.CORPORATE_FINANCE_TEMPLATES, 'Finance'),
    ...grouped(investing.INVESTING_TEMPLATES, 'Investing'),
    ...grouped(accounting.ACCOUNTING_TEMPLATES, 'Accounting'),
  ]
  let mine: GalleryTemplate[] = []
  try {
    const stored = await idbAll<StoredTemplate>(STORES.templates)
    mine = stored.sort((a, b) => b.savedAt - a.savedAt).map((t) => ({ id: `user:${t.id}`, title: t.title, description: t.description, group: 'My templates', savedAt: t.savedAt, removable: true, build: () => JSON.parse(t.data) as Partial<IWorkbookData> }))
  } catch {
    // No browser storage (private mode): no saved templates.
  }
  return [...mine, ...general, ...dashboards, ...finance]
}

/** Opens a template as a new, unsaved workbook. False when the user kept the current one. */
export async function openTemplate(template: GalleryTemplate): Promise<boolean> {
  const data = await template.build()
  const open = documentOpener()
  if (!open) return false
  const opened = await open(JSON.parse(JSON.stringify(data)) as Partial<IWorkbookData>, template.title)
  // The new workbook becomes the active one on the next frame.
  if (opened && template.afterOpen) setTimeout(() => template.afterOpen?.(), 50)
  return opened
}

/** Save as Template: the workbook as it is now, on this device. */
export async function saveTemplate(title: string, description: string, snapshot: Partial<IWorkbookData>): Promise<void> {
  const id = `${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}`
  const { id: _unit, ...data } = snapshot as Partial<IWorkbookData> & { id?: string }
  void _unit
  await idbPut<StoredTemplate>(STORES.templates, { id, title: title.trim() || 'My template', description: description.trim(), savedAt: Date.now(), data: JSON.stringify({ ...data, name: title.trim() || 'My template' }) })
}

export async function removeTemplate(template: GalleryTemplate): Promise<void> {
  if (!template.id.startsWith('user:')) return
  await idbDelete(STORES.templates, template.id.slice(5))
}
