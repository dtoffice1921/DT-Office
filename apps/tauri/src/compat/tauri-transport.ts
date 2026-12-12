import { invoke } from '@tauri-apps/api/core'
import { getCurrentWebviewWindow } from '@tauri-apps/api/webviewWindow'
import type { Transport } from './ipc-renderer'

/** Commands go to ipc.rs; events are the ones Rust emits to this window only. */
export const tauriTransport: Transport = {
  invoke: (command, args) => invoke(command, args),
  listen: (event, handler) =>
    getCurrentWebviewWindow().listen(event, (message) => handler(message.payload)),
}
