import type { Lang } from '@genoffice/i18n'

const titles: Record<Lang, string> = {
  ar: 'مساعد الذكاء الاصطناعي',
  cs: 'Asistent AI',
  de: 'KI-Assistent',
  en: 'AI assistant',
  es: 'Asistente de IA',
  fr: 'Assistant IA',
  he: 'עוזר AI',
  hi: 'AI सहायक',
  id: 'Asisten AI',
  it: 'Assistente IA',
  ja: 'AI アシスタント',
  ko: 'AI 도우미',
  ms: 'Pembantu AI',
  nl: 'AI-assistent',
  pl: 'Asystent AI',
  pt: 'Assistente de IA',
  ru: 'Помощник ИИ',
  th: 'ผู้ช่วย AI',
  tr: 'AI asistanı',
  vi: 'Trợ lý AI',
  zh: 'AI 助手',
  'zh-TW': 'AI 助理',
}

// Lite supports multiple providers. Preserve the existing Electron labels.
export function aiAssistantTitle(lang: Lang, electronTitle = 'Gemini AI'): string {
  return '__TAURI_INTERNALS__' in globalThis ? titles[lang] : electronTitle
}
