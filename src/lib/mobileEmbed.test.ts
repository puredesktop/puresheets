// @vitest-environment happy-dom
import { describe, expect, it } from 'vitest'
import { applyMobileEmbedAttribute, isMobileEmbed, PHONE_MAX_WIDTH, PHONE_MEDIA_QUERY } from './mobileEmbed'

describe('isMobileEmbed', () => {
  it.each([
    ['?embed=mobile', true],
    ['?embed=mobile=1', true],
    ['?embed=mobile%3D1', true],
    ['?embed=1&mobile=1', true],
    ['?mobile=1&embed=1&x=y', true],
    ['embed=mobile', true],
    ['', false],
    ['?embed=1', false],
    ['?mobile=1', false],
    ['?embed=desktop', false],
    ['?embed=1&mobile=0', false],
    ['?embed=MOBILE', false],
  ])('%s → %s', (search, expected) => {
    expect(isMobileEmbed(search)).toBe(expected)
  })

  it('accepts URLSearchParams', () => {
    expect(isMobileEmbed(new URLSearchParams({ embed: 'mobile' }))).toBe(true)
    expect(isMobileEmbed(new URLSearchParams({ embed: '1', mobile: '1' }))).toBe(true)
  })

  it('names the 640px phone threshold', () => {
    expect(PHONE_MAX_WIDTH).toBe(640)
    expect(PHONE_MEDIA_QUERY).toBe('(max-width: 640px)')
  })
})

describe('applyMobileEmbedAttribute', () => {
  it('sets data-embed="mobile" when active and clears it when not', () => {
    const root = document.createElement('div')
    expect(applyMobileEmbedAttribute(root, '?embed=mobile')).toBe(true)
    expect(root.getAttribute('data-embed')).toBe('mobile')
    expect(applyMobileEmbedAttribute(root, '?embed=1&mobile=1')).toBe(true)
    expect(root.getAttribute('data-embed')).toBe('mobile')
    expect(applyMobileEmbedAttribute(root, '')).toBe(false)
    expect(root.hasAttribute('data-embed')).toBe(false)
  })

  it('leaves another embed value alone', () => {
    const root = document.createElement('div')
    root.setAttribute('data-embed', 'room')
    expect(applyMobileEmbedAttribute(root, '')).toBe(false)
    expect(root.getAttribute('data-embed')).toBe('room')
  })

  it('is a no-op without a root', () => {
    expect(applyMobileEmbedAttribute(null, '?embed=mobile')).toBe(false)
  })
})
