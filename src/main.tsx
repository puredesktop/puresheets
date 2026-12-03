import './heldInRoom'
import { createRoot } from 'react-dom/client'
import { App } from './App'
import { SheetsStyles } from './ui/styles'
import './compact-in-room.css'
import { applyMobileEmbedAttribute } from './lib/mobileEmbed'

// ?embed=mobile (PureMobile): mark <html> before the first paint so the phone
// rules apply without a flash of desktop chrome.
applyMobileEmbedAttribute()

createRoot(document.getElementById('root')!).render(
  <>
    <SheetsStyles />
    <App />
  </>,
)
