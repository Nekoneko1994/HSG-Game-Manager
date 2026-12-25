import { StrictMode } from 'react'
import { createRoot } from 'react-dom/client'
import './index.css'
import App from './App.tsx'

createRoot(document.getElementById('root')!).render(
  <StrictMode>
    <App />
  </StrictMode>,
)


// Do not wait for a network connection, service worker, or update to render
// the game. An offline registration failure must never block the app.
if (import.meta.env.PROD && 'serviceWorker' in navigator) {
  window.addEventListener('load', () => {
    const base = import.meta.env.BASE_URL
    void navigator.serviceWorker.register(base + 'sw.js', { scope: base })
      .catch(error => console.warn('Offline service worker registration:', error))
  }, { once: true })
}

// Request protection from automatic website-storage eviction where supported.
// A denied/unsupported request is not an error and never blocks gameplay.
async function requestPersistentStorage(): Promise<boolean> {
  try {
    if (!navigator.storage?.persisted || !navigator.storage?.persist) return false
    return await navigator.storage.persisted() || await navigator.storage.persist()
  } catch {
    return false
  }
}

if (import.meta.env.PROD) {
  // Some browsers only grant persistence after user interaction.
  void requestPersistentStorage()
  window.addEventListener('pointerdown', () => {
    void requestPersistentStorage()
  }, { once: true, passive: true })
}
