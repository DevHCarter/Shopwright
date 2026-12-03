import { StrictMode } from 'react'
import { createRoot } from 'react-dom/client'
import App from './App'
import './styles/theme.css'
import './styles/app.css'
import { notifyUpdate } from './storage/versions.ts'

createRoot(document.getElementById('root')!).render(
  <StrictMode>
    <App />
  </StrictMode>,
)

// Offline support + installable app (see src/sw-template.js). Production builds only: in
// `npm run dev` a service worker would serve stale files while you edit.
if (import.meta.env.PROD && 'serviceWorker' in navigator) {
  // A new deploy installs a new service worker, which takes over this tab at once (sw-template
  // skipWaiting + clients.claim). The page itself still runs the old code until it reloads, so
  // say so. (No controller yet = first visit, nothing to update.)
  const hadController = !!navigator.serviceWorker.controller
  navigator.serviceWorker.addEventListener('controllerchange', () => {
    if (hadController) notifyUpdate('available')
  })
  window.addEventListener('load', () => {
    navigator.serviceWorker
      .register('/sw.js')
      .then((reg) => {
        // Browsers only look for a new sw.js on navigation; a tab left open for days would
        // never notice a deploy. Check hourly while the tab is visible.
        setInterval(() => document.visibilityState === 'visible' && void reg.update().catch(() => {}), 60 * 60 * 1000)
      })
      .catch(() => {
        // Not fatal: the app works without it, just not offline.
      })
  })
}
