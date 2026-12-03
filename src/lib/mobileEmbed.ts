/**
 * The shared `?embed=mobile` contract: PureMobile (and any phone host) loads an
 * app with this parameter to say "you are inside my chrome — draw one compact
 * bar, not your desktop header and ribbon".
 *
 * Accepted spellings, all equivalent:
 *   ?embed=mobile
 *   ?embed=mobile=1          (some hosts append `=1` to the value)
 *   ?embed=1&mobile=1
 */

/** Phone layout threshold. At or below this width the app is phone-first. */
export const PHONE_MAX_WIDTH = 640
export const PHONE_MEDIA_QUERY = `(max-width: ${PHONE_MAX_WIDTH}px)`

/** True when the query string asks for the mobile embed. */
export function isMobileEmbed(search: string | URLSearchParams): boolean {
  const params =
    typeof search === 'string' ? new URLSearchParams(search) : search
  const embed = params.get('embed')
  if (embed === 'mobile' || embed === 'mobile=1') return true
  return embed === '1' && params.get('mobile') === '1'
}

/** Reads the current window's query string; false where there is no window. */
export function isMobileEmbedLocation(): boolean {
  if (typeof window === 'undefined') return false
  return isMobileEmbed(window.location.search)
}

/**
 * Marks `root` (normally `document.documentElement`) with `data-embed="mobile"`
 * when the embed is active, so CSS can switch before React's first paint.
 * Returns whether it applied.
 */
export function applyMobileEmbedAttribute(
  root: HTMLElement | null | undefined = typeof document === 'undefined'
    ? undefined
    : document.documentElement,
  search: string | URLSearchParams = typeof window === 'undefined'
    ? ''
    : window.location.search,
): boolean {
  if (!root) return false
  const active = isMobileEmbed(search)
  if (active) root.setAttribute('data-embed', 'mobile')
  else if (root.getAttribute('data-embed') === 'mobile')
    root.removeAttribute('data-embed')
  return active
}
