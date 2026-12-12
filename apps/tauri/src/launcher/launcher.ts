import { invoke } from '@tauri-apps/api/core'
import { getCurrentWebviewWindow } from '@tauri-apps/api/webviewWindow'
import '@genoffice/ui/tokens.css'
import './launcher.css'
import '../compat/report-ready'

type LauncherLang = 'vi' | 'en'
type LauncherKey =
  'subtitle' | 'newDocs' | 'newSheets' | 'newSlides' | 'newMarkdown' | 'newHtml' | 'open' | 'note'

const STRINGS: Record<LauncherLang, Record<LauncherKey, string>> = {
  vi: {
    subtitle: 'Bản thử nghiệm Tauri cho Mac',
    newDocs: 'Văn bản Word mới',
    newSheets: 'Bảng tính Excel mới',
    newSlides: 'Bản trình chiếu mới',
    newMarkdown: 'Markdown mới',
    newHtml: 'Trang HTML mới',
    open: 'Mở tệp…',
    note: 'Giai đoạn 4 (đang làm): Word, Excel, PowerPoint, PDF, Markdown và HTML.',
  },
  en: {
    subtitle: 'Tauri trial build for Mac',
    newDocs: 'New Word document',
    newSheets: 'New Excel workbook',
    newSlides: 'New presentation',
    newMarkdown: 'New Markdown',
    newHtml: 'New HTML page',
    open: 'Open file…',
    note: 'Phase 4 (in progress): Word, Excel, PowerPoint, PDF, Markdown and HTML.',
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
  const kinds: Record<string, string> = {
    'new-docs': 'docs',
    'new-sheets': 'sheets',
    'new-slides': 'slides',
    'new-html': 'html',
  }
  const run =
    action === 'open'
      ? invoke('open_document_dialog')
      : invoke('new_document', { kind: kinds[action ?? ''] ?? 'markdown' })
  run.catch((error: unknown) => console.error('[launcher]', error))
})
