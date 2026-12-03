import { useSyncExternalStore } from 'react'
import { isMobileEmbedLocation, PHONE_MEDIA_QUERY } from '../lib/mobileEmbed'

function phoneQuery(): MediaQueryList | null {
  if (typeof window === 'undefined' || typeof window.matchMedia !== 'function')
    return null
  return window.matchMedia(PHONE_MEDIA_QUERY)
}

function subscribe(onChange: () => void): () => void {
  const query = phoneQuery()
  if (!query) return () => undefined
  query.addEventListener?.('change', onChange)
  window.addEventListener('resize', onChange)
  return () => {
    query.removeEventListener?.('change', onChange)
    window.removeEventListener('resize', onChange)
  }
}

function isPhoneViewport(): boolean {
  return phoneQuery()?.matches === true
}

export interface PhoneLayout {
  /** `?embed=mobile` (or an equivalent spelling) is on the URL. */
  embedMobile: boolean
  /** The viewport is at or under the phone width (640px). */
  phoneViewport: boolean
  /** Either of the above: draw one compact mobile bar instead of the desktop header and ribbon. */
  mobileChrome: boolean
}

/** Phone-first layout state; follows viewport changes live. */
export function usePhoneLayout(): PhoneLayout {
  const phoneViewport = useSyncExternalStore(
    subscribe,
    isPhoneViewport,
    () => false,
  )
  const embedMobile = isMobileEmbedLocation()
  return { embedMobile, phoneViewport, mobileChrome: embedMobile || phoneViewport }
}
