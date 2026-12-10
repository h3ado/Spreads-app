import { createRoot } from 'react-dom/client'
import { App } from './app/App'
import './app/app.css'
import './app/dark-palette.css'
import { applyDocumentScheme } from './app/theme'

// Before the first paint, so a dark-mode user never sees a white flash.
applyDocumentScheme()

createRoot(document.getElementById('root')!).render(<App />)

// The installable app's service worker (production builds served over http(s); see vite.config.ts).
if (import.meta.env.PROD && 'serviceWorker' in navigator && location.protocol.startsWith('http')) {
  window.addEventListener('load', () => {
    navigator.serviceWorker.register('./sw.js', { scope: './' }).catch((error: unknown) => console.warn('Offline support is unavailable:', error))
  })
}
