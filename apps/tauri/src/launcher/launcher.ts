import { invoke } from '@tauri-apps/api/core'
import { getCurrentWebviewWindow } from '@tauri-apps/api/webviewWindow'
import '@genoffice/ui/tokens.css'
import './launcher.css'
import '../compat/report-ready'

type LauncherLang = 'vi' | 'en'
type LauncherKey = 'subtitle' | 'newDocs' | 'newMarkdown' | 'newHtml' | 'open' | 'note'

const STRINGS: Record<LauncherLang, Record<LauncherKey, string>> = {
  vi: {
    subtitle: 'Bản thử nghiệm Tauri cho Mac',
    newDocs: 'Văn bản Word mới',
    newMarkdown: 'Markdown mới',
    newHtml: 'Trang HTML mới',
    open: 'Mở tệp…',
    note: 'Giai đoạn 2: Word (Docs), Markdown và HTML. Sheets, Slides, PDF vẫn dùng bản Electron.',
  },
  en: {
    subtitle: 'Tauri trial build for Mac',
    newDocs: 'New Word document',
    newMarkdown: 'New Markdown',
    newHtml: 'New HTML page',
    open: 'Open file…',
    note: 'Phase 2: Word (Docs), Markdown and HTML. Sheets, Slides and PDF stay on the Electron build.',
  },
}

function applyLanguage(lang: string): void {
  const table = STRINGS[lang === 'en' ? 'en' : 'vi']
  document.documentElement.lang = lang === 'en' ? 'en' : 'vi'
  for (const node of document.querySelectorAll<HTMLElement>('[data-text]')) {
    const key = node.dataset.text as LauncherKey
    node.textContent = table[key] ?? ''
  }
}

function applyTheme(theme: string): void {
  if (theme === 'light' || theme === 'dark') document.documentElement.dataset.theme = theme
  else delete document.documentElement.dataset.theme
}

const ask = (channel: string) => invoke<string>('ipc_invoke', { channel, args: [] })

void Promise.all([ask('app:get-language'), ask('app:get-theme')])
  .then(([lang, theme]) => {
    applyLanguage(lang)
    applyTheme(theme)
  })
  .catch(() => applyLanguage('vi'))

const current = getCurrentWebviewWindow()
void current.listen<unknown[]>('eipc/app:language-changed', (e) =>
  applyLanguage(String(e.payload[0])),
)
void current.listen<unknown[]>('eipc/app:theme-changed', (e) => applyTheme(String(e.payload[0])))

document.querySelector('.launcher-actions')?.addEventListener('click', (event) => {
  const button = (event.target as HTMLElement).closest<HTMLButtonElement>('[data-action]')
  if (!button) return
  const action = button.dataset.action
  const run =
    action === 'open'
      ? invoke('open_document_dialog')
      : invoke('new_document', {
          kind: action === 'new-html' ? 'html' : action === 'new-docs' ? 'docs' : 'markdown',
        })
  run.catch((error: unknown) => console.error('[launcher]', error))
})
