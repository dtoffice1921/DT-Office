import { forwardRef, useEffect, useImperativeHandle, useMemo, useRef } from 'react'
import {
  isFromInspector,
  isInspectorHandshake,
  type FromInspector,
  type ToInspector,
} from './inspector-protocol'
import { DraftPreview } from './DraftPreview'
import { useI18n } from '../i18n/locale'

export interface PreviewFrameHandle {
  post(msg: ToInspector): void
}

interface Props {
  /** html-preview:// URL bound to this view; null until the main process reports it */
  url: string | null
  /** bump to reload the frame after the buffer was pushed to the main process */
  nonce: number
  /** per-view secret token shared via main-process IPC + Isolated World */
  token?: string | null
  /** current parse-map version, synced to the inspector over the authenticated MessagePort */
  version?: number
  zoom: number
  onMessage: (msg: FromInspector) => void
  /** fires for every document the frame loads, link navigations included */
  onLoad?: () => void
  /** page the AI is still writing: mirrored over the frame until it lands */
  draft?: string | null
}

/**
 * The document runs in a sandboxed frame with an opaque origin: untrusted
 * page scripts run in world 0 while the inspector runs in an Electron Isolated
 * World and authenticates a dedicated MessagePort using the per-view secret
 * token. Once the port is established, window.postMessage payloads from
 * untrusted page scripts are completely ignored.
 */
export const PreviewFrame = forwardRef<PreviewFrameHandle, Props>(function PreviewFrame(
  { url, nonce, token = null, version = 1, zoom, onMessage, onLoad, draft },
  ref,
) {
  const frameRef = useRef<HTMLIFrameElement>(null)
  const portRef = useRef<MessagePort | null>(null)
  const tokenRef = useRef<string | null>(token)
  tokenRef.current = token
  const versionRef = useRef<number>(version)
  versionRef.current = version
  const { t } = useI18n()
  const onMessageRef = useRef(onMessage)
  onMessageRef.current = onMessage
  const src = useMemo(() => (url ? `${url}?v=${nonce}` : 'about:blank'), [url, nonce])

  useEffect(() => {
    // Drop any previous frame's MessagePort whenever src changes.
    if (portRef.current) {
      portRef.current.onmessage = null
      portRef.current.close()
      portRef.current = null
    }
  }, [src])

  useEffect(() => {
    if (portRef.current) {
      portRef.current.postMessage({ type: 'gx:setVersion', version })
    }
  }, [version])

  useEffect(() => {
    const listener = (event: MessageEvent) => {
      if (event.source !== frameRef.current?.contentWindow) return
      const expectedToken = tokenRef.current
      if (isInspectorHandshake(event.data, expectedToken) && event.ports?.[0]) {
        if (portRef.current) {
          portRef.current.onmessage = null
          portRef.current.close()
        }
        const port = event.ports[0]
        portRef.current = port
        port.onmessage = (portEvent: MessageEvent) => {
          if (isFromInspector(portEvent.data, tokenRef.current)) {
            onMessageRef.current(portEvent.data)
          }
        }
        port.postMessage({ type: 'gx:channel-ack', version: versionRef.current })
        return
      }
      // Fallback only when no per-view token/port handshake is active (e.g. legacy tests)
      if (!expectedToken && !portRef.current && isFromInspector(event.data)) {
        onMessageRef.current(event.data)
      }
    }
    window.addEventListener('message', listener)
    return () => {
      window.removeEventListener('message', listener)
      if (portRef.current) {
        portRef.current.onmessage = null
        portRef.current.close()
        portRef.current = null
      }
    }
  }, [])

  useImperativeHandle(ref, () => ({
    post(msg) {
      if (portRef.current) {
        portRef.current.postMessage(msg)
        return
      }
      if (!tokenRef.current) {
        frameRef.current?.contentWindow?.postMessage(msg, '*')
      }
    },
  }))

  return (
    <div className="preview-host" style={{ zoom: zoom / 100 }}>
      <iframe
        ref={frameRef}
        className="preview-frame"
        title={t('viewPreview')}
        src={src}
        onLoad={onLoad}
        sandbox="allow-scripts allow-forms allow-popups allow-modals"
        referrerPolicy="no-referrer"
      />
      {draft != null && <DraftPreview html={draft} />}
    </div>
  )
})
