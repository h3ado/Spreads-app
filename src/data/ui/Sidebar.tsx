/** What the Data side panel shows: the table list, or the builder of one pivot. */
import { useController } from '../current'
import { PivotPanel } from './PivotPanel'
import { TablesPanel } from './TablesPanel'
import './data.css'

export function DataSidebar() {
  const controller = useController()
  if (!controller) return <div className="sd-panel"><p className="sd-note">Loading…</p></div>
  const panel = controller.getPanel()
  if (panel?.kind === 'pivot') return <PivotPanel key={panel.pivotId} controller={controller} pivotId={panel.pivotId} />
  return <TablesPanel controller={controller} />
}
