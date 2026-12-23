/** Page Layout view: a lazy chunk, loaded by ../index.ts when a sheet is first shown in it. */
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import type { PrintStore } from '../store'
import type { SheetViews } from '../views'
import { PageLayoutView } from './view'
import './pagelayout.css'

export function startPageLayout(engine: { univer: Univer; univerAPI: FUniver }, store: PrintStore, views: SheetViews): IDisposable {
  return new PageLayoutView(engine.univerAPI, engine.univer.__getInjector(), store, views)
}
