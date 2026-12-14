import { createRoot } from 'react-dom/client'
import { App } from './app/App'
import './app/app.css'
import './app/ribbon-tab-icons.css'
import './univer/ribbon-excel.css'
import './app/dark-palette.css'
import { applyDocumentScheme } from './app/theme'

// Before the first paint, so a dark-mode user never sees a white flash.
applyDocumentScheme()

createRoot(document.getElementById('root')!).render(<App />)

// The service worker is registered by the app shell once the grid is up (src/app/pwa.ts).
