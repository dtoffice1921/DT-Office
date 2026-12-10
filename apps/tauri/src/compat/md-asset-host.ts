/**
 * The Markdown renderer displays local pictures as `md-asset:///abs/path.png`
 * (no host). Electron accepts that; Tauri cannot: its scheme handlers receive
 * an `http::Uri`, which rejects a scheme URL without an authority, so WebKit's
 * request fails before reaching Rust.
 *
 * Rather than change the renderer the daily Electron build runs, the Tauri
 * build gives those URLs the fixed host `local` (the form html-asset:// already
 * uses) where they enter the DOM, and maps them back where the renderer reads
 * them, so every renderer-side string comparison sees what it wrote.
 */
const BARE = 'md-asset:///'
const HOSTED = 'md-asset://local/'

export function toHosted(value: string): string {
  return value.startsWith(BARE) ? HOSTED + value.slice(BARE.length) : value
}

export function toBare(value: string): string {
  return value.startsWith(HOSTED) ? BARE + value.slice(HOSTED.length) : value
}

const URL_ATTRIBUTES = new Set(['src', 'href', 'srcset', 'poster', 'data'])

export function installMdAssetHost(scope: typeof globalThis = globalThis): void {
  const elementProto = scope.Element?.prototype
  if (!elementProto || (elementProto as { __dtoMdAsset?: boolean }).__dtoMdAsset) return
  ;(elementProto as { __dtoMdAsset?: boolean }).__dtoMdAsset = true

  const setAttribute = elementProto.setAttribute
  elementProto.setAttribute = function (name: string, value: string) {
    const next = URL_ATTRIBUTES.has(name.toLowerCase()) ? toHosted(String(value)) : value
    return setAttribute.call(this, name, next)
  }
  const getAttribute = elementProto.getAttribute
  elementProto.getAttribute = function (name: string) {
    const value = getAttribute.call(this, name)
    return value !== null && URL_ATTRIBUTES.has(name.toLowerCase()) ? toBare(value) : value
  }

  const imageProto = scope.HTMLImageElement?.prototype
  const descriptor = imageProto && Object.getOwnPropertyDescriptor(imageProto, 'src')
  if (imageProto && descriptor?.get && descriptor.set) {
    const { get, set } = descriptor
    Object.defineProperty(imageProto, 'src', {
      configurable: true,
      enumerable: descriptor.enumerable,
      get(this: HTMLImageElement) {
        return toBare(String(get.call(this)))
      },
      set(this: HTMLImageElement, value: string) {
        set.call(this, toHosted(String(value)))
      },
    })
  }
}
