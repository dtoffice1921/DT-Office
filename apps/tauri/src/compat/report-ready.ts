/**
 * Tell the Rust side when the editor has painted its first content, for the
 * launch-time measurement (tools/tauri/measure-mac.sh). Imported first by
 * every bundled page.
 */
import { invoke } from '@tauri-apps/api/core'

function afterTwoFrames(run: () => void): void {
  requestAnimationFrame(() => requestAnimationFrame(run))
}

function report(): void {
  afterTwoFrames(() => {
    invoke('report_ready').catch(() => {})
  })
}

function watchFirstContent(): void {
  const root = document.getElementById('root')
  if (!root || root.childElementCount > 0) {
    report()
    return
  }
  const observer = new MutationObserver(() => {
    if (root.childElementCount === 0) return
    observer.disconnect()
    report()
  })
  observer.observe(root, { childList: true })
}

if (document.readyState === 'loading') {
  document.addEventListener('DOMContentLoaded', watchFirstContent, { once: true })
} else {
  watchFirstContent()
}
