import { app } from 'electron'
app.commandLine.appendSwitch('js-flags', '--max-old-space-size=4096')
import { startDocsStandalone } from './docs-main'

startDocsStandalone()
