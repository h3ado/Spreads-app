/**
 * The Assistant's title row. Univer renders it inside the sidebar's own sticky <header>, to the
 * left of its Close button, so this draws no <header> of its own: the mark, "Assistant" and one
 * icon button, New conversation.
 */
import { type ReactElement, useSyncExternalStore } from 'react'
import { icon } from '../../icons'
import { getAssistant } from '../current'
import type { AssistantController } from '../runtime'
import { useKitArt } from './controls'
import './panel.css'

const NEVER = () => () => {}

function NewConversation({ controller }: { controller: AssistantController }): ReactElement {
  const state = useSyncExternalStore(controller.session.subscribe, controller.session.getState)
  const task = useSyncExternalStore(controller.task.subscribe, controller.task.getState)
  const audit = useSyncExternalStore(controller.audit.subscribe, controller.audit.getState)
  const taskActive = task.phase !== 'idle' || audit.phase !== 'idle'
  const taskBusy = controller.task.busy || controller.audit.busy
  return (
    <button
      type="button"
      className="ai-iconbtn"
      aria-label="New conversation"
      title="New conversation"
      disabled={(!state.items.length && !taskActive) || taskBusy}
      onClick={() => controller.newConversation()}
    >
      {icon('ai-new-chat-icon', 16)}
    </button>
  )
}

export function AssistantHeader(): ReactElement {
  const controller = getAssistant()
  const status = useSyncExternalStore(controller?.subscribeStatus ?? NEVER, controller?.getStatus ?? (() => 'error' as const))
  useKitArt()
  const ready = typeof status === 'object' && status.configured
  return (
    <div className="ai-head">
      <span className="ai-head__mark" aria-hidden="true">{icon('ai-assistant-icon', 16)}</span>
      <span className="ai-head__title">Assistant</span>
      {controller && ready && <NewConversation controller={controller} />}
    </div>
  )
}
