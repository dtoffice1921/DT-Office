import { describe, expect, it } from 'vitest'
import { installMdAssetHost, toBare, toHosted } from '../src/compat/md-asset-host'

describe('md-asset host mapping', () => {
  it('maps both ways and leaves other URLs alone', () => {
    expect(toHosted('md-asset:///Users/a.png')).toBe('md-asset://local/Users/a.png')
    expect(toBare('md-asset://local/Users/a.png')).toBe('md-asset:///Users/a.png')
    expect(toHosted('https://x/a.png')).toBe('https://x/a.png')
    expect(toBare('assets/a.png')).toBe('assets/a.png')
  })

  it('stores the hosted form in the DOM and reads back what was written', () => {
    installMdAssetHost()
    const img = document.createElement('img')
    img.setAttribute('src', 'md-asset:///Users/me/a.png')
    expect(img.outerHTML).toContain('md-asset://local/Users/me/a.png')
    expect(img.getAttribute('src')).toBe('md-asset:///Users/me/a.png')
    const other = document.createElement('img')
    other.src = 'md-asset:///tmp/b.png'
    expect(other.outerHTML).toContain('md-asset://local/tmp/b.png')
    expect(other.getAttribute('alt')).toBeNull()
  })
})
