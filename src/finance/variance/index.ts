import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { createElement } from 'react'
import { launchModelBuilder } from '../templates/catalog'

/** Finance › Variance Analysis…: the dialog (inside the model-builder host). */
export const VARIANCE_COMMAND = 'finance.variance.open'
/** Finance › Draft Commentary: the AI drafts one-line comments for the largest variances (a proposal). */
export const VARIANCE_COMMENTARY_COMMAND = 'finance.variance.commentary'
/** The assistant's command that takes the framed lines (src/ai/index.ts). */
const AI_COMMENTARY_COMMAND = 'ai-assistant.variance-commentary'

/**
 * Variance analysis (Phase 6): Finance › Analysis › Variance Analysis… builds a live
 * Actual-vs-Budget block with a bridge chart (./build.ts); Draft Commentary sends the largest
 * variances to the assistant, whose comments arrive as proposals to approve.
 *
 * Eager: the ribbon and the commands. The block builder and the commentary are lazy.
 *
 * @returns a function that removes everything this installed.
 */
export function installVariance(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  const commands = injector.get(ICommandService)
  const say = (content: string, type: 'warning' | 'error' | 'success' = 'warning') => univerAPI.showMessage({ content, type: type as never, duration: 6000 })

  const draftCommentary = async () => {
    const workbook = univerAPI.getActiveWorkbook()
    if (!workbook) return
    const { varianceBlocks, blockAt, commentaryPayload, framePayload } = await import('./commentary')
    const blocks = varianceBlocks(univerAPI, workbook.getId())
    if (!blocks.length) {
      say('Build a variance analysis first (Finance › Variance Analysis…), then draft its commentary.')
      return
    }
    const sheet = workbook.getActiveSheet()
    const cell = sheet.getSelection()?.getCurrentCell()
    const block = blockAt(blocks, sheet.getSheetId(), cell?.actualRow ?? null)!
    const payload = commentaryPayload(univerAPI, block)
    if (!payload.lines.length) {
      say('This variance analysis has no variances to comment on yet.')
      return
    }
    if (!commands.hasCommand(AI_COMMENTARY_COMMAND)) {
      say('The assistant is not available here.')
      return
    }
    await commands.executeCommand(AI_COMMENTARY_COMMAND, { payload: framePayload(payload), display: `Draft commentary for ${payload.comparison} on ${block.sheetName} (${payload.lines.length} largest variance${payload.lines.length === 1 ? '' : 's'})` })
  }

  disposables.push(commands.registerCommand({
    id: VARIANCE_COMMAND,
    type: CommandType.COMMAND,
    handler: () => {
      if (!launchModelBuilder('variance')) say('The finance tools are still loading; try again.')
      return true
    },
  }))
  disposables.push(commands.registerCommand({
    id: VARIANCE_COMMENTARY_COMMAND,
    type: CommandType.COMMAND,
    handler: () => {
      void draftCommentary().catch((error) => say(error instanceof Error ? error.message : String(error), 'error'))
      return true
    },
  }))

  const icons = injector.get(IconManager)
  const svg = (...children: ReturnType<typeof createElement>[]) =>
    createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true }, ...children)
  disposables.push(
    // Bars rising and falling between two totals: a bridge.
    icons.register('variance-icon', () => svg(
      createElement('path', { key: 'a', d: 'M2 14h12' }),
      createElement('path', { key: 'b', d: 'M2.5 13V6h2v7M6 6V3.5h2V6M9.5 3.5h2v3M12.5 6.5h1.5V13h-1.5z' }),
    )),
    // A speech line with a spark: AI commentary.
    icons.register('variance-commentary-icon', () => svg(
      createElement('path', { key: 'a', d: 'M2.5 3.5h11v7h-6l-3 2.5v-2.5h-2z' }),
      createElement('path', { key: 'b', d: 'M5 6h4M5 8h3' }),
      createElement('path', { key: 'c', d: 'M11.6 5.2l.4.9.9.4-.9.4-.4.9-.4-.9-.9-.4.9-.4z', fill: 'currentColor', stroke: 'none' }),
    )),
  )
  const button = (id: string, order: number, title: string, tooltip: string, icon: string) => ({
    [id]: { order, menuItemFactory: () => ({ id, type: MenuItemType.BUTTON, title, tooltip, icon }) },
  })
  injector.get(IMenuManagerService).mergeMenu({
    ribbon: {
      'ribbon.finance': {
        'ribbon.finance.analysis': {
          order: 2.7,
          title: 'Analysis',
          ...button(VARIANCE_COMMAND, 0, 'Variance Analysis…', 'Actual against budget (and forecast or prior year), matched by label: live Var and Var % formulas, favourable ▲ / unfavourable ▼ by line type, threshold flags and a variance bridge chart', 'variance-icon'),
          ...button(VARIANCE_COMMENTARY_COMMAND, 1, 'Draft Commentary with AI', 'Claude proposes a one-line comment for each of the largest variances of the variance analysis you are in; nothing changes until you approve', 'variance-commentary-icon'),
        },
      },
    },
  })

  // Handle for automated tests and console use in development builds, next to `window.__sheet`.
  if (import.meta.env.DEV) {
    ;(window as unknown as { __variance?: unknown }).__variance = {
      build: async (options: import('./build').VarianceOptions) => (await import('./build')).buildVariance(univerAPI, options),
      preview: async (options: import('./build').VarianceOptions) => (await import('./build')).previewVariance(univerAPI, options),
      blocks: async () => (await import('./commentary')).varianceBlocks(univerAPI, univerAPI.getActiveWorkbook()?.getId() ?? ''),
      draftCommentary,
    }
  }

  return () => {
    disposables.forEach((d) => d.dispose())
    if (import.meta.env.DEV) delete (window as unknown as { __variance?: unknown }).__variance
  }
}
