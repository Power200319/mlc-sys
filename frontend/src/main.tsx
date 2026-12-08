import { StrictMode } from 'react'
import { createRoot } from 'react-dom/client'
import './styles/index.css'
import { App } from './components'

createRoot(document.getElementById('root')!).render(
  <StrictMode>
    <App />
  </StrictMode>,
)

// Only register Service Worker in production
if ('serviceWorker' in navigator && import.meta.env.PROD && import.meta.env.VITE_ELECTRON !== 'true') {
  navigator.serviceWorker.register('/sw.js').catch((error) => {
    console.log('Service Worker registration failed:', error)
  })
}
