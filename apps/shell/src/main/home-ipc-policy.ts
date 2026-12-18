import { HOME_CHANNELS } from '../shared/home-api'

// Help uses the Home bundle. Editors may also open a source document.
const shared = new Set<string>([
  HOME_CHANNELS.openPath,
  HOME_CHANNELS.getLanguage,
  HOME_CHANNELS.onboardingSeen,
  HOME_CHANNELS.getTheme,
  HOME_CHANNELS.getAppVersion,
])

export function requiresHomeWindow(channel: string): boolean {
  return channel.startsWith('home:') && !shared.has(channel)
}
