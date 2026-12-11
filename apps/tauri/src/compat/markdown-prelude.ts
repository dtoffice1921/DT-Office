import { invoke } from '@tauri-apps/api/core'
import { installMdAssetHost } from './md-asset-host'
import { installPrintBridge } from './print-bridge'

installMdAssetHost()
installPrintBridge(document, (html) =>
  invoke('ipc_invoke', { channel: 'markdown:print-html', args: [{ html }] }),
)
