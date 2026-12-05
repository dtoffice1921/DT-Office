import { forwardRef, useEffect, useImperativeHandle, useMemo, useRef } from 'react'
import {
  isFromInspector,
  isInspectorHandshake,
  type FromInspector,
  type ToInspector,
} from './inspector-protocol'
import { DraftPreview } from './DraftPreview'
import { useI18n } from '../i18n/locale'

export interface SnapshotResult {
  html: string
  taintedCanvasCount: number
}

export interface PreviewFrameHandle {
  post(msg: ToInspector): void
  isSnapshotReady(): boolean
  captureSnapshot(opts?: { waitMs?: number; timeoutMs?: number }): Promise<SnapshotResult | null>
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
  const pendingSnapshotsRef = useRef(
    new Map<
      string,
      { resolve: (result: SnapshotResult | null) => void; timer: number }
    >(),
  )
  const tokenRef = useRef<string | null>(token)
  tokenRef.current = token
  const versionRef = useRef<number>(version)
  versionRef.current = version
  const { t } = useI18n()
  const onMessageRef = useRef(onMessage)
  onMessageRef.current = onMessage
  const src = useMemo(() => (url ? `${url}?v=${nonce}` : 'about:blank'), [url, nonce])

  const rejectPendingSnapshots = () => {
    for (const entry of pendingSnapshotsRef.current.values()) {
      window.clearTimeout(entry.timer)
      entry.resolve(null)
    }
    pendingSnapshotsRef.current.clear()
  }

  useEffect(() => {
    // Drop any previous frame's MessagePort whenever src changes.
    rejectPendingSnapshots()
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
            if (portEvent.data.type === 'gx:snapshot') {
              const pending = pendingSnapshotsRef.current.get(portEvent.data.requestId)
              if (pending) {
                pendingSnapshotsRef.current.delete(portEvent.data.requestId)
                window.clearTimeout(pending.timer)
                pending.resolve({
                  html: portEvent.data.html,
                  taintedCanvasCount: portEvent.data.taintedCanvasCount ?? 0,
                })
              }
              return
            }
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
      rejectPendingSnapshots()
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
    isSnapshotReady() {
      return Boolean(portRef.current && url && src !== 'about:blank')
    },
    captureSnapshot(opts) {
      const port = portRef.current
      if (!port || !url || src === 'about:blank') {
        return Promise.resolve(null)
      }
      const requestId =
        typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function'
          ? crypto.randomUUID()
          : `${Date.now()}-${Math.random().toString(36).slice(2)}`
      const waitMs = opts?.waitMs ?? 1200
      const timeoutMs = Math.max(waitMs + 1000, opts?.timeoutMs ?? 4000)
      return new Promise<SnapshotResult | null>((resolve) => {
        const timer = window.setTimeout(() => {
          pendingSnapshotsRef.current.delete(requestId)
          resolve(null)
        }, timeoutMs)
        pendingSnapshotsRef.current.set(requestId, { resolve, timer })
        port.postMessage({ type: 'gx:captureSnapshot', requestId, waitMs })
      })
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
