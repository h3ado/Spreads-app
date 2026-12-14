// First, before any other module runs: the app's /api/* calls carry the page token, which workers on
// this origin (the script sandbox) never see (src/app/page-token.ts, server/page-token.mjs).
import './app/page-token-install'
import { createRoot } from 'react-dom/client'
import { exposeDevHooks, installCapture } from './diagnostics'
import { crashShellForTest, reportRenderError, ShellErrorBoundary } from './diagnostics/boundary'
import { App } from './app/App'
import './app/app.css'
import './app/ribbon-tab-icons.css'
import './univer/ribbon-excel.css'
import './app/dark-palette.css'
import { applyDocumentScheme } from './app/theme'
import { startLayoutWatch } from './phone/layout'

// The local error log's hooks (uncaught errors, rejections, console.error) go in first; they cost
// nothing until something fails, and nothing is ever sent anywhere (src/diagnostics).
installCapture()
if (import.meta.env.DEV) exposeDevHooks({ crashShell: crashShellForTest })

// Before the first paint, so a dark-mode user never sees a white flash.
applyDocumentScheme()
// Likewise the layout: on a phone the desktop chrome is hidden from the first paint (src/phone/layout.ts).
startLayoutWatch()

createRoot(document.getElementById('root')!, { onCaughtError: reportRenderError, onUncaughtError: reportRenderError }).render(
  <ShellErrorBoundary>
    <App />
  </ShellErrorBoundary>,
)

// The service worker is registered by the app shell once the grid is up (src/app/pwa.ts).
