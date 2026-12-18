/** Mimic the identity shared by Electron's senderFrame and sender.mainFrame. */
export function trustedIpcEvent<T extends object>(sender: T, url: string) {
  const senderFrame = { url, frameTreeNodeId: 1 }
  return {
    sender: Object.assign(sender, { mainFrame: senderFrame, getURL: () => url }),
    senderFrame,
  }
}
