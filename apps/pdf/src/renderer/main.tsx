import { createRoot } from 'react-dom/client'
import { htmlDir, htmlLang, type Lang } from '@dtoffice/i18n'
import App from './App'
import { LocaleProvider } from './i18n/locale'
import type { UiTheme } from '../shared/ipc'
import '@dtoffice/ui/tokens.css'
import '@dtoffice/ui/screentip.css'
import '@dtoffice/ui/ai-model-picker.css'
import '@dtoffice/ui/ai-queue-strip.css'
import '@dtoffice/ui/ai-usage.css'
import '@dtoffice/ui/ai-skills.css'
import '@dtoffice/ui/color-picker.css'
import '@dtoffice/ui/dropdown.css'
import '@dtoffice/ui/ribbon-collapse.css'
import '@dtoffice/ui/markdown.css'
import '@dtoffice/ui/ai-panel-prefs.css'
import '@dtoffice/ui/ai-scope-quote.css'
import './styles.css'
import { applyAiPanelPrefs, installScreenTips } from '@dtoffice/ui'

installScreenTips()

function applyTheme(theme: UiTheme): void {
  if (theme === 'system') document.documentElement.removeAttribute('data-theme')
  else document.documentElement.setAttribute('data-theme', theme)
}

void (async () => {
  const [lang, theme] = await Promise.all([
    window.pdfApi.getLanguage().catch(() => 'zh' as const),
    window.pdfApi.getTheme().catch(() => 'system' as const),
  ])
  document.documentElement.lang = htmlLang(lang as Lang)
  document.documentElement.dir = htmlDir(lang)
  applyTheme(theme)
  window.pdfApi.onThemeChanged(applyTheme)
  await window.pdfApi
    ?.getAiPanelPrefs?.()
    .then(applyAiPanelPrefs)
    .catch(() => {})
  window.pdfApi?.onAiPanelPrefsChanged?.(applyAiPanelPrefs)
  createRoot(document.getElementById('root')!).render(
    <LocaleProvider initial={lang}>
      <App />
    </LocaleProvider>,
  )
})()
