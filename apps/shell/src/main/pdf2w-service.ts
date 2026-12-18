import {
  existsSync,
  mkdirSync,
  promises as fsPromises,
  readFileSync,
  realpathSync,
  statSync,
} from 'node:fs'
import { basename, dirname, join, resolve } from 'node:path'
import { homedir } from 'node:os'
import { BrowserWindow, app, clipboard, dialog, ipcMain as electronIpcMain } from 'electron'
import {
  guardedIpcMain,
  assertTrustedIpcSender,
  atomicWriteFile,
  isSafeAttachmentPath,
} from '@dtoffice/electron-utils'
import {
  AI_PROVIDERS,
  DEFAULT_GEMINI_MODEL,
  aiFetch,
  decryptSecret,
  getGeminiApiKey,
} from '@dtoffice/ai-provider'
import { convertPdfFileToDocxLocal, ensurePdfium } from './pdf2docx-local'
import { chainPdfium } from '../../../pdf/src/main/wasm-path'
import {
  encodeRgbaPng,
  withPdfDocument,
  type PdfiumModule,
} from '../../../../packages/pdf2docx/src/extract'
import {
  BITMAP_FORMAT_BGR,
  BITMAP_FORMAT_BGRA,
  BITMAP_FORMAT_BGRX,
  BITMAP_FORMAT_GRAY,
} from '../../../../packages/pdf2docx/src/extract/pdfium'
import {
  HOME_CHANNELS,
  type Pdf2wAnalyzeResult,
  type Pdf2wChatSession,
  type Pdf2wConfigInfo,
  type Pdf2wFailedPage,
  type Pdf2wPageExtraction,
  type Pdf2wProgressEvent,
  type Pdf2wRecentPdf,
} from '../shared/home-api'

const EXAM_SYSTEM_PROMPT = `Bạn là một Chuyên Gia Chế Bản Toán - Lý - Hóa (LaTeX / Word Publishing Expert) chuyên chuyển đổi Đề Thi Trung Học Phổ Thông Quốc Gia Việt Nam (Chuẩn cấu trúc mới 2025).

Nhiệm vụ của bạn là đọc hình ảnh trang đề thi này và trích xuất CHÍNH XÁC 100% nội dung thành cấu trúc JSON được yêu cầu.

QUY TẮC BẮT BUỘC:
1. PHÂN LOẠI CÂU HỎI:
   - "PART_1": Trắc nghiệm nhiều lựa chọn (có 4 đáp án A, B, C, D).
     + Lưu ý: Trong mảng \`options\`, KHÔNG lặp lại chữ "A.", "B.", "C.", "D." ở đầu chuỗi. Chỉ ghi nội dung đáp án.
   - "PART_2": Trắc nghiệm Đúng / Sai (có 4 mệnh đề a, b, c, d).
     + Lưu ý: Trong mảng \`sub_statements\`, KHÔNG lặp lại chữ "a)", "b)", "c)", "d)" ở đầu chuỗi. Chỉ ghi nội dung mệnh đề.
   - "PART_3": Trắc nghiệm trả lời ngắn (không có đáp án A,B,C,D).
   - "ESSAY": Tự luận.

2. CÔNG THỨC TOÁN - LÝ - HÓA (RẤT QUAN TRỌNG):
   - BẮT BUỘC bọc TẤT CẢ các biểu thức toán học, ký hiệu vật lý ($U, I, R, t, \\Delta \\Phi, \\vec{B}, \\omega, \\lambda, \\dots$), phương trình hóa học trong cặp dấu \`$...$\` (inline math) theo chuẩn LaTeX.
   - ĐƠN VỊ ĐO LƯỜNG:
     + Đơn vị có lũy thừa hoặc phân số (như $\\text{m/s}^2$, $\\text{kg/m}^3$, $\\text{J/kg.K}$) hoặc độ ($^\\circ\\text{C}$, $\\text{K}$ khi đi kèm biểu thức): bọc trong \`$...$\`.
     + TUYỆT ĐỐI KHÔNG bọc các con số và đơn vị thông thường đơn giản (như 20 g, 100 ml, 5 cm, 10 s, 220 V, 50 Hz, 2 A, 2025) vào trong \`$...$\`. Hãy viết chúng dưới dạng văn bản thuần túy (Plain Text) để giữ nguyên phông chữ Times New Roman bình thường, tránh bị in nghiêng hoặc đổi sang phông chữ toán học!
   - Ví dụ ĐÚNG: "Một vật có khối lượng 50 g dao động với phương trình $x = 5\\cos(4\\pi t - \\frac{\\pi}{3})$ cm."
   - Ví dụ SAI: "Một vật có khối lượng $50\\text{ g}$ dao động với phương trình x = 5cos(4πt - π/3) cm."

3. BẢNG SỐ LIỆU VÀ HÌNH VẼ / ĐỒ THỊ (RẤT QUAN TRỌNG):
   - PHÂN BIỆT RÕ "BẢNG SỐ LIỆU (DATA TABLE)" VÀ "HÌNH VẼ (IMAGE/DIAGRAM)":
     + Nếu câu hỏi có BẢNG SỐ LIỆU, BẢNG GIÁ TRỊ, BẢNG KẾT QUẢ THÍ NGHIỆM (chứa chữ và số trong các ô hàng/cột, kể cả bảng có gộp ô hàng/cột phức tạp):
       -> BẮT BUỘC trích xuất toàn bộ nội dung bảng vào trường \`data_table\` (gồm \`caption\` và danh sách hàng \`rows\`, mỗi hàng chứa danh sách các ô \`cells\` với \`text\`, \`rowspan\`, \`colspan\`, \`is_header\`, \`align\`) để phần mềm tạo thành BẢNG WORD CÓ THỂ CHỈNH SỬA TRỰC TIẾP!
       -> Khi bảng có ô gộp (merged cells), hãy đặt \`rowspan\` (số hàng gộp) hoặc \`colspan\` (số cột gộp) chính xác cho ô gốc, và KHÔNG lặp lại ô đã bị gộp ở các vị trí bị chiếm.
       -> ĐỒNG THỜI đặt \`has_image = false\` (trừ khi ngoài bảng số liệu ra, câu hỏi còn có thêm một hình vẽ/đồ thị riêng biệt khác). TUYỆT ĐỐI KHÔNG cắt bảng số liệu thành ảnh!
     + Chỉ khi câu hỏi có HÌNH VẼ MINH HỌA, ĐỒ THỊ, MẠCH ĐIỆN, HÌNH HỌC (không phải bảng văn bản/số liệu):
       -> Đặt \`has_image = true\`.
       -> Cung cấp tọa độ \`image_bbox = [ymin, xmin, ymax, xmax]\` theo thang chuẩn hóa từ 0 đến 1000.
       -> RẤT QUAN TRỌNG KHI CẮT HÌNH (\`image_bbox\`):
          * Chỉ bao quanh ĐÚNG phần hình vẽ / đồ thị và chú thích ngay dưới hình (như "Hình 1", "Hình 2.1").
          * TUYỆT ĐỐI KHÔNG để khung cắt \`image_bbox\` lấn vào các dòng chữ của đề bài phía trên, các đáp án A, B, C, D phía dưới, hoặc câu hỏi tiếp theo! Thà cắt sát mép hình vẽ còn hơn lấy thừa chữ của văn bản xung quanh.
       -> Xác định vị trí hình vẽ \`image_position\`:
          * Chọn \`"RIGHT"\` nếu hình vẽ nằm ở bên phải của phần chữ câu hỏi (bố cục 2 cột: chữ bên trái, hình bên phải).
          * Chọn \`"CENTER_BELOW"\` nếu hình vẽ nằm ở chính giữa, bên dưới lời dẫn câu hỏi.
   - Nếu không có hình vẽ, đặt \`has_image = false\` và \`image_bbox = null\`.

4. TIÊU ĐỀ ĐỀ THI & PHẦN THI:
   - \`header_lines\`: Chỉ trích xuất thông tin tiêu đề đầu đề thi (Sở GD&ĐT, Tên kỳ thi, Môn thi, Thời gian làm bài, Mã đề) nếu đây là trang đầu tiên có chứa chúng. Bỏ qua các dòng tiêu đề đầu/cuối trang lặp lại như "Trang 1/4 - Mã đề 0204".
   - \`section_headers\`: Ghi nhận các dòng tiêu đề phần nếu xuất hiện trên trang (ví dụ: "PHẦN I. Câu trắc nghiệm nhiều phương án lựa chọn...").`

const EXAM_PAGE_SCHEMA = {
  type: 'OBJECT',
  properties: {
    header_lines: {
      type: 'ARRAY',
      items: { type: 'STRING' },
    },
    section_headers: {
      type: 'ARRAY',
      items: { type: 'STRING' },
    },
    questions: {
      type: 'ARRAY',
      items: {
        type: 'OBJECT',
        properties: {
          part_type: {
            type: 'STRING',
            enum: ['PART_1', 'PART_2', 'PART_3', 'ESSAY'],
          },
          question_label: { type: 'STRING' },
          stem_text: { type: 'STRING' },
          options: {
            type: 'ARRAY',
            items: { type: 'STRING' },
          },
          sub_statements: {
            type: 'ARRAY',
            items: { type: 'STRING' },
          },
          data_table: {
            type: 'OBJECT',
            nullable: true,
            properties: {
              caption: { type: 'STRING' },
              rows: {
                type: 'ARRAY',
                items: {
                  type: 'ARRAY',
                  items: {
                    type: 'OBJECT',
                    properties: {
                      text: { type: 'STRING' },
                      rowspan: { type: 'INTEGER' },
                      colspan: { type: 'INTEGER' },
                      is_header: { type: 'BOOLEAN' },
                      align: {
                        type: 'STRING',
                        enum: ['left', 'center', 'right'],
                      },
                    },
                    required: ['text', 'rowspan', 'colspan', 'is_header', 'align'],
                  },
                },
              },
            },
            required: ['caption', 'rows'],
          },
          has_image: { type: 'BOOLEAN' },
          image_bbox: {
            type: 'ARRAY',
            nullable: true,
            items: { type: 'INTEGER' },
          },
          image_position: {
            type: 'STRING',
            enum: ['RIGHT', 'CENTER_BELOW'],
          },
        },
        required: [
          'part_type',
          'question_label',
          'stem_text',
          'options',
          'sub_statements',
          'has_image',
          'image_position',
        ],
      },
    },
  },
  required: ['header_lines', 'section_headers', 'questions'],
}

function cleanUserQueryText(rawText: string): string {
  if (!rawText) return ''
  const match = rawText.match(/<USER_REQUEST>\s*([\s\S]*?)\s*<\/USER_REQUEST>/)
  if (match && match[1]) {
    return match[1].trim()
  }
  const cleaned = rawText.replace(/<[^>]+>[\s\S]*?<\/[^>]+>/g, '').trim()
  return cleaned || rawText.trim()
}

function formatIsoTime(isoStr: string): string {
  if (!isoStr) return ''
  try {
    const dt = new Date(isoStr)
    if (Number.isNaN(dt.getTime())) return isoStr.slice(0, 16)
    const pad = (n: number) => String(n).padStart(2, '0')
    return `${pad(dt.getDate())}/${pad(dt.getMonth() + 1)}/${dt.getFullYear()} ${pad(dt.getHours())}:${pad(dt.getMinutes())}`
  } catch {
    return isoStr.slice(0, 16)
  }
}

export async function listChatSessions(limit = 30): Promise<Pdf2wChatSession[]> {
  const sessions: Array<Pdf2wChatSession & { sortKey: string }> = []
  const home = homedir()

  // 1. Scan Google Gemini / Antigravity sessions
  const brainDirs = [
    join(home, '.gemini', 'antigravity', 'brain'),
    join(home, '.gemini', 'antigravity-cli', 'brain'),
  ]

  for (const brainDir of brainDirs) {
    try {
      const convEntries = await fsPromises.readdir(brainDir).catch(() => [] as string[])
      for (const convId of convEntries) {
        const transcriptPath = join(
          brainDir,
          convId,
          '.system_generated',
          'logs',
          'transcript.jsonl',
        )
        try {
          const st = await fsPromises.stat(transcriptPath).catch(() => null)
          if (!st || !st.isFile()) continue

          // Read bounded initial chunk (up to 96KB) to quickly extract first user query
          // without pulling massive multi-megabyte log files into memory
          const readLen = Math.min(st.size, 96 * 1024)
          const buf = Buffer.alloc(readLen)
          const fh = await fsPromises.open(transcriptPath, 'r')
          try {
            await fh.read(buf, 0, readLen, 0)
          } finally {
            await fh.close()
          }

          const rawChunk = buf.toString('utf8')
          const lines = rawChunk.split(/\r?\n/).filter(Boolean)
          let firstUserText = ''
          let userTurnCount = 0

          for (const line of lines) {
            try {
              const obj = JSON.parse(line) as {
                type?: string
                content?: string
              }
              if (obj.type === 'USER_INPUT') {
                userTurnCount += 1
                if (!firstUserText) {
                  const cleaned = cleanUserQueryText(obj.content || '')
                  if (cleaned) firstUserText = cleaned
                }
              }
            } catch {
              // ignore partial / malformed line
            }
          }

          // If the file was larger than the initial chunk, estimate turn count
          if (st.size > readLen) {
            userTurnCount = Math.max(userTurnCount, 1)
          }

          if (userTurnCount > 0 || firstUserText) {
            let title = firstUserText.replace(/\s+/g, ' ').trim()
            if (title.length > 75) title = title.slice(0, 72) + '...'
            if (!title) title = `Hội thoại ${convId.slice(0, 8)}`
            const lastTimestamp = st.mtime.toISOString()

            sessions.push({
              source: 'Google Gemini',
              id: convId,
              title,
              updatedAt: formatIsoTime(lastTimestamp),
              sortKey: lastTimestamp,
              turnCount: Math.max(1, userTurnCount),
              filePath: transcriptPath,
            })
          }
        } catch {
          // ignore unreadable transcript
        }
      }
    } catch {
      // ignore directory error
    }
  }

  // 2. Scan Codex / ChatGPT sessions
  const codexDir = join(home, '.codex')
  const codexIndex = join(codexDir, 'session_index.jsonl')
  const codexSessionsDir = join(codexDir, 'sessions')

  try {
    const [indexExists, sessionsExists] = await Promise.all([
      fsPromises
        .stat(codexIndex)
        .then(() => true)
        .catch(() => false),
      fsPromises
        .stat(codexSessionsDir)
        .then(() => true)
        .catch(() => false),
    ])

    if (indexExists && sessionsExists) {
      const fileMap = new Map<string, string>()
      const walkCodexAsync = async (dir: string) => {
        try {
          const entries = await fsPromises.readdir(dir, { withFileTypes: true })
          for (const entry of entries) {
            const full = join(dir, entry.name)
            if (entry.isDirectory()) {
              await walkCodexAsync(full)
            } else if (entry.isFile() && entry.name.endsWith('.jsonl')) {
              fileMap.set(entry.name, full)
            }
          }
        } catch {
          // ignore
        }
      }
      await walkCodexAsync(codexSessionsDir)

      const rawIndex = await fsPromises.readFile(codexIndex, 'utf8')
      const lines = rawIndex.split(/\r?\n/).filter(Boolean)
      for (const line of lines) {
        try {
          const obj = JSON.parse(line) as {
            id?: string
            thread_name?: string
            updated_at?: string
          }
          const sid = obj.id || ''
          const threadName = obj.thread_name || `Phiên Codex ${sid.slice(0, 8)}`
          const updatedAt = obj.updated_at || ''
          let matchedPath: string | null = null
          for (const [fname, fpath] of fileMap.entries()) {
            if (sid && fname.includes(sid)) {
              matchedPath = fpath
              break
            }
          }
          if (matchedPath) {
            sessions.push({
              source: 'Codex / ChatGPT',
              id: sid,
              title: threadName.length > 75 ? threadName.slice(0, 72) + '...' : threadName,
              updatedAt: formatIsoTime(updatedAt),
              sortKey: updatedAt,
              turnCount: 1,
              filePath: matchedPath,
            })
          }
        } catch {
          // ignore
        }
      }
    }
  } catch {
    // ignore
  }

  sessions.sort((a, b) => b.sortKey.localeCompare(a.sortKey))
  return sessions.slice(0, limit).map(({ sortKey: _s, ...rest }) => rest)
}

export async function extractSessionToMarkdown(session: Pdf2wChatSession): Promise<string> {
  const { source, filePath, title } = session
  if (!filePath) {
    throw new Error('Không tìm thấy tệp lưu trữ cuộc trò chuyện này.')
  }

  const raw = await fsPromises.readFile(filePath, 'utf8').catch(() => {
    throw new Error('Không thể đọc tệp lưu trữ cuộc trò chuyện này.')
  })

  const turns: Array<{ role: 'user' | 'assistant'; text: string }> = []
  const lines = raw.split(/\r?\n/).filter(Boolean)

  if (source === 'Google Gemini') {
    let currentAssistantChunks: string[] = []
    for (const line of lines) {
      try {
        const obj = JSON.parse(line) as { type?: string; content?: string }
        const stepType = obj.type || ''
        if (stepType === 'USER_INPUT') {
          if (currentAssistantChunks.length > 0) {
            turns.push({ role: 'assistant', text: currentAssistantChunks.join('\n\n') })
            currentAssistantChunks = []
          }
          const userText = cleanUserQueryText(obj.content || '')
          if (userText) turns.push({ role: 'user', text: userText })
        } else if (stepType === 'PLANNER_RESPONSE') {
          const content = (obj.content || '').trim()
          if (content) currentAssistantChunks.push(content)
        }
      } catch {
        // ignore
      }
    }
    if (currentAssistantChunks.length > 0) {
      turns.push({ role: 'assistant', text: currentAssistantChunks.join('\n\n') })
    }
  } else {
    let currentAssistantChunks: string[] = []
    for (const line of lines) {
      try {
        const obj = JSON.parse(line) as {
          type?: string
          payload?: {
            type?: string
            role?: string
            content?: Array<{ type?: string; text?: string }>
          }
        }
        if (obj.type !== 'response_item') continue
        const payload = obj.payload || {}
        if (payload.type !== 'message') continue
        const role = payload.role || ''
        const contents = payload.content || []
        if (role === 'user') {
          const texts: string[] = []
          for (const c of contents) {
            if (c.type === 'input_text') {
              const t = (c.text || '').trim()
              if (
                t &&
                !t.startsWith('<environment_context>') &&
                !t.startsWith('<permissions instructions>') &&
                !t.startsWith('# AGENTS.md')
              ) {
                texts.push(t)
              }
            }
          }
          if (texts.length > 0) {
            if (currentAssistantChunks.length > 0) {
              turns.push({ role: 'assistant', text: currentAssistantChunks.join('\n\n') })
              currentAssistantChunks = []
            }
            turns.push({ role: 'user', text: texts.join('\n') })
          }
        } else if (role === 'assistant') {
          for (const c of contents) {
            if (c.type === 'output_text') {
              const t = (c.text || '').trim()
              if (t) currentAssistantChunks.push(t)
            }
          }
        }
      } catch {
        // ignore
      }
    }
    if (currentAssistantChunks.length > 0) {
      turns.push({ role: 'assistant', text: currentAssistantChunks.join('\n\n') })
    }
  }

  const mdLines: string[] = [`# Cuộc trò chuyện: ${title}`, '']
  let turnIdx = 0
  for (const turn of turns) {
    if (turn.role === 'user') {
      turnIdx += 1
      mdLines.push(`### 🙋 Người dùng (Lượt ${turnIdx})`)
      mdLines.push(turn.text)
      mdLines.push('')
    } else {
      mdLines.push(`### 🤖 Trợ lý AI (Lượt ${turnIdx})`)
      mdLines.push(turn.text)
      mdLines.push('')
      mdLines.push('---')
      mdLines.push('')
    }
  }
  return mdLines.join('\n').trim()
}

export async function listRecentPdfs(
  extraDirs: string[] = [],
  limit = 20,
): Promise<Pdf2wRecentPdf[]> {
  const home = homedir()
  const searchDirs = [
    ...extraDirs,
    join(home, 'Downloads'),
    join(home, 'Desktop'),
    join(home, 'Documents'),
  ]
  const seen = new Set<string>()
  const pdfFiles: Pdf2wRecentPdf[] = []

  for (const folder of searchDirs) {
    if (!folder) continue
    try {
      const folderStat = await fsPromises.stat(folder).catch(() => null)
      if (!folderStat || !folderStat.isDirectory()) continue

      const entries = await fsPromises.readdir(folder, { withFileTypes: true }).catch(() => [])
      for (const entry of entries) {
        const full = join(folder, entry.name)
        if (entry.isFile() && entry.name.toLowerCase().endsWith('.pdf')) {
          if (seen.has(full)) continue
          seen.add(full)
          try {
            const st = await fsPromises.stat(full).catch(() => null)
            if (st) {
              pdfFiles.push({
                name: entry.name,
                path: full,
                folder: basename(folder),
                mtimeMs: st.mtimeMs,
                sizeBytes: st.size,
              })
            }
          } catch {
            // ignore
          }
        } else if (entry.isDirectory() && !entry.name.startsWith('.')) {
          try {
            const subEntries = await fsPromises
              .readdir(full, { withFileTypes: true })
              .catch(() => [])
            for (const sub of subEntries) {
              if (sub.isFile() && sub.name.toLowerCase().endsWith('.pdf')) {
                const subFull = join(full, sub.name)
                if (seen.has(subFull)) continue
                seen.add(subFull)
                try {
                  const st = await fsPromises.stat(subFull).catch(() => null)
                  if (st) {
                    pdfFiles.push({
                      name: sub.name,
                      path: subFull,
                      folder: `${basename(folder)}/${entry.name}`,
                      mtimeMs: st.mtimeMs,
                      sizeBytes: st.size,
                    })
                  }
                } catch {
                  // ignore
                }
              }
            }
          } catch {
            // ignore
          }
        }
      }
    } catch {
      // ignore
    }
  }

  pdfFiles.sort((a, b) => b.mtimeMs - a.mtimeMs)
  return pdfFiles.slice(0, limit)
}

function bitmapToRgbaBuffer(
  m: PdfiumModule,
  bitmap: number,
): { rgba: Uint8Array; width: number; height: number } | null {
  const width = m._FPDFBitmap_GetWidth(bitmap)
  const height = m._FPDFBitmap_GetHeight(bitmap)
  const stride = m._FPDFBitmap_GetStride(bitmap)
  const format = m._FPDFBitmap_GetFormat(bitmap)
  const buffer = m._FPDFBitmap_GetBuffer(bitmap)
  if (width <= 0 || height <= 0 || !buffer) return null

  const rgba = new Uint8Array(width * height * 4)
  const heap = m.HEAPU8
  for (let y = 0; y < height; y++) {
    const rowIn = buffer + y * stride
    const rowOut = y * width * 4
    if (format === BITMAP_FORMAT_BGRA || format === BITMAP_FORMAT_BGRX) {
      for (let x = 0; x < width; x++) {
        const src = rowIn + x * 4
        const dst = rowOut + x * 4
        rgba[dst] = heap[src + 2]!
        rgba[dst + 1] = heap[src + 1]!
        rgba[dst + 2] = heap[src]!
        rgba[dst + 3] = format === BITMAP_FORMAT_BGRA ? heap[src + 3]! : 255
      }
    } else if (format === BITMAP_FORMAT_BGR) {
      for (let x = 0; x < width; x++) {
        const src = rowIn + x * 3
        const dst = rowOut + x * 4
        rgba[dst] = heap[src + 2]!
        rgba[dst + 1] = heap[src + 1]!
        rgba[dst + 2] = heap[src]!
        rgba[dst + 3] = 255
      }
    } else if (format === BITMAP_FORMAT_GRAY) {
      for (let x = 0; x < width; x++) {
        const v = heap[rowIn + x]!
        const dst = rowOut + x * 4
        rgba[dst] = v
        rgba[dst + 1] = v
        rgba[dst + 2] = v
        rgba[dst + 3] = 255
      }
    } else {
      return null
    }
  }
  return { rgba, width, height }
}

/**
 * Crop a normalized [ymin, xmin, ymax, xmax] (0..1000) region from a 300-DPI RGBA page image,
 * trim excess near-white border, and return PNG bytes + dimensions.
 */
function cropDiagramFromPageRgba(
  pageRgba: Uint8Array,
  pageW: number,
  pageH: number,
  bbox: number[],
): { pngBytes: Uint8Array; width: number; height: number } | null {
  if (!bbox || bbox.length !== 4) return null
  const [ymin, xmin, ymax, xmax] = bbox
  let left = Math.max(0, Math.floor((xmin / 1000) * pageW) - 2)
  let top = Math.max(0, Math.floor((ymin / 1000) * pageH) - 2)
  let right = Math.min(pageW, Math.ceil((xmax / 1000) * pageW) + 2)
  let bottom = Math.min(pageH, Math.ceil((ymax / 1000) * pageH) + 2)

  if (right - left <= 15 || bottom - top <= 15) return null

  // Auto-trim near-white borders (> 245) around the cropped diagram, leaving 6px padding
  let minX = right
  let minY = bottom
  let maxX = left
  let maxY = top
  let foundInk = false

  for (let y = top; y < bottom; y++) {
    for (let x = left; x < right; x++) {
      const idx = (y * pageW + x) * 4
      const r = pageRgba[idx]!
      const g = pageRgba[idx + 1]!
      const b = pageRgba[idx + 2]!
      if (r < 245 || g < 245 || b < 245) {
        foundInk = true
        if (x < minX) minX = x
        if (y < minY) minY = y
        if (x > maxX) maxX = x
        if (y > maxY) maxY = y
      }
    }
  }

  if (foundInk && maxX - minX > 10 && maxY - minY > 10) {
    left = Math.max(left, minX - 6)
    top = Math.max(top, minY - 6)
    right = Math.min(right, maxX + 7)
    bottom = Math.min(bottom, maxY + 7)
  }

  const cropW = right - left
  const cropH = bottom - top
  if (cropW <= 10 || cropH <= 10) return null

  const croppedRgba = new Uint8Array(cropW * cropH * 4)
  for (let y = 0; y < cropH; y++) {
    const srcStart = ((top + y) * pageW + left) * 4
    const dstStart = y * cropW * 4
    croppedRgba.set(pageRgba.subarray(srcStart, srcStart + cropW * 4), dstStart)
  }

  const pngBytes = encodeRgbaPng(croppedRgba, cropW, cropH)
  return { pngBytes, width: cropW, height: cropH }
}

const GEMINI_VISION_TIMEOUT_MS = 45_000
const GEMINI_VISION_MAX_OUTPUT_TOKENS = 32_768
const PDF2W_RENDER_DPI = 200
const MAX_DROPPED_PDF_BYTES = 256 * 1024 * 1024

class GeminiFatalError extends Error {
  constructor(message: string) {
    super(message)
    this.name = 'GeminiFatalError'
  }
}

function resolveGeminiTimeoutMs(): number {
  const raw = Number(process.env.DTOFFICE_PDF2W_TIMEOUT_MS)
  if (Number.isFinite(raw) && raw >= 500 && raw <= 300_000) {
    return Math.round(raw)
  }
  return GEMINI_VISION_TIMEOUT_MS
}

function getGeminiProviderCatalog(): { models: string[]; defaultModel: string } {
  const entry = AI_PROVIDERS.find((p) => p.id === 'gemini')
  const models = entry?.models?.length ? [...entry.models] : ['gemini-4-hydrogen']
  const defaultModel =
    entry?.defaultModel || DEFAULT_GEMINI_MODEL || models[0] || 'gemini-4-hydrogen'
  return { models, defaultModel }
}

function normalizeGeminiVisionModel(raw?: string): string {
  const { defaultModel } = getGeminiProviderCatalog()
  const trimmed = (raw || '').trim()
  if (
    !trimmed ||
    trimmed.includes('1.5') ||
    trimmed.includes('2.0') ||
    trimmed.includes('2.5') ||
    trimmed === 'gemini-4-argon'
  ) {
    return defaultModel
  }
  return trimmed
}

function resolveGeminiApiBaseUrl(): string {
  const override = (process.env.DTOFFICE_GEMINI_API_BASE_URL || '').trim()
  if (override) {
    try {
      const parsed = new URL(override)
      const isLoopback = parsed.hostname === '127.0.0.1' || parsed.hostname === 'localhost'
      if (parsed.protocol === 'https:' || (parsed.protocol === 'http:' && isLoopback)) {
        return override.replace(/\/+$/, '')
      }
    } catch {
      // ignore invalid base override
    }
  }
  return 'https://generativelanguage.googleapis.com'
}

export function buildGeminiVisionGenerationConfig(modelName: string): Record<string, unknown> {
  const cfg: Record<string, unknown> = {
    maxOutputTokens: GEMINI_VISION_MAX_OUTPUT_TOKENS,
    responseMimeType: 'application/json',
    responseSchema: EXAM_PAGE_SCHEMA,
  }
  if (/^gemini-[3-9]/i.test(modelName)) {
    // Gemini 3/4 use discrete thinkingLevel (low minimizes latency); never mix thinkingBudget or low temperature
    cfg.thinkingConfig = { thinkingLevel: 'low' }
  } else if (/^gemini-2\.5.*flash/i.test(modelName)) {
    cfg.thinkingConfig = { thinkingBudget: 0 }
  }
  return cfg
}

function renderPdfPageToPng(
  pdfium: PdfiumModule,
  doc: number,
  idx: number,
  scale: number,
): { pngBytes: Uint8Array; width: number; height: number } | null {
  const page = pdfium._FPDF_LoadPage(doc, idx)
  if (!page) return null
  try {
    const widthPt = pdfium._FPDF_GetPageWidthF(page)
    const heightPt = pdfium._FPDF_GetPageHeightF(page)
    const width = Math.max(1, Math.round(widthPt * scale))
    const height = Math.max(1, Math.round(heightPt * scale))
    const bitmap = pdfium._FPDFBitmap_Create(width, height, 0)
    if (!bitmap) return null
    try {
      pdfium._FPDFBitmap_FillRect(bitmap, 0, 0, width, height, 0xffffffff)
      pdfium._FPDF_RenderPageBitmap(bitmap, page, 0, 0, width, height, 0, 0)
      const rendered = bitmapToRgbaBuffer(pdfium, bitmap)
      if (!rendered) return null
      return {
        width: rendered.width,
        height: rendered.height,
        pngBytes: encodeRgbaPng(rendered.rgba, rendered.width, rendered.height),
      }
    } finally {
      pdfium._FPDFBitmap_Destroy(bitmap)
    }
  } finally {
    pdfium._FPDF_ClosePage(page)
  }
}

function renderPdfPageToRgba(
  pdfium: PdfiumModule,
  doc: number,
  idx: number,
  scale: number,
): { rgba: Uint8Array; width: number; height: number } | null {
  const page = pdfium._FPDF_LoadPage(doc, idx)
  if (!page) return null
  try {
    const widthPt = pdfium._FPDF_GetPageWidthF(page)
    const heightPt = pdfium._FPDF_GetPageHeightF(page)
    const width = Math.max(1, Math.round(widthPt * scale))
    const height = Math.max(1, Math.round(heightPt * scale))
    const bitmap = pdfium._FPDFBitmap_Create(width, height, 0)
    if (!bitmap) return null
    try {
      pdfium._FPDFBitmap_FillRect(bitmap, 0, 0, width, height, 0xffffffff)
      pdfium._FPDF_RenderPageBitmap(bitmap, page, 0, 0, width, height, 0, 0)
      return bitmapToRgbaBuffer(pdfium, bitmap)
    } finally {
      pdfium._FPDFBitmap_Destroy(bitmap)
    }
  } finally {
    pdfium._FPDF_ClosePage(page)
  }
}

const PDF2W_ABORT_MESSAGE = 'Đã hủy tác vụ phân tích PDF theo yêu cầu người dùng.'

function isTimeoutError(err: unknown, timeoutSignal?: AbortSignal): boolean {
  if (timeoutSignal?.aborted) return true
  return err instanceof Error && err.name === 'TimeoutError'
}

function isAbortError(err: unknown, signal?: AbortSignal, timeoutSignal?: AbortSignal): boolean {
  if (signal?.aborted) return true
  if (isTimeoutError(err, timeoutSignal)) return false
  return err instanceof Error && err.name === 'AbortError'
}

function abortableDelay(ms: number, signal?: AbortSignal): Promise<void> {
  if (!signal) return new Promise((r) => setTimeout(r, ms))
  if (signal.aborted) return Promise.reject(new Error(PDF2W_ABORT_MESSAGE))
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => {
      signal.removeEventListener('abort', onAbort)
      resolve()
    }, ms)
    const onAbort = () => {
      clearTimeout(timer)
      reject(new Error(PDF2W_ABORT_MESSAGE))
    }
    signal.addEventListener('abort', onAbort, { once: true })
  })
}

function parseRetryAfterMs(
  retryAfterHeader: string | null,
  fallbackMs: number,
  maxMs: number,
): number {
  if (!retryAfterHeader) return Math.min(maxMs, fallbackMs)
  const sec = Number(retryAfterHeader.trim())
  if (Number.isFinite(sec) && sec > 0) {
    return Math.min(maxMs, Math.round(sec * 1000))
  }
  return Math.min(maxMs, fallbackMs)
}

function extractGeminiJsonText(data: {
  candidates?: Array<{
    content?: {
      parts?: Array<{ text?: string; thought?: boolean }>
    }
  }>
}): string {
  const parts = data.candidates?.[0]?.content?.parts ?? []
  const picked =
    parts.find((p) => !p.thought && typeof p.text === 'string' && p.text.trim().length > 0) ??
    parts.find((p) => typeof p.text === 'string' && p.text.trim().length > 0)
  let raw = (picked?.text || '').trim()
  if (raw.startsWith('```')) {
    raw = raw
      .replace(/^```(?:json)?\s*/i, '')
      .replace(/\s*```$/, '')
      .trim()
  }
  return raw
}

async function callGeminiVisionForPage(
  pngBytes: Uint8Array,
  apiKey: string,
  preferredModel: string,
  pageNumber: number,
  totalPages: number,
  onProgress?: (ev: Pdf2wProgressEvent) => void,
  signal?: AbortSignal,
): Promise<{ page: Pdf2wPageExtraction; modelUsed: string }> {
  if (signal?.aborted) {
    throw new Error(PDF2W_ABORT_MESSAGE)
  }
  const b64Image = Buffer.from(pngBytes).toString('base64')
  const modelName = normalizeGeminiVisionModel(preferredModel)
  const timeoutMs = resolveGeminiTimeoutMs()
  const baseUrl = resolveGeminiApiBaseUrl()
  const maxAttempts = 3
  const backoffCapMs = timeoutMs < 10_000 ? 300 : 3_000

  let lastError = `Không thể kết nối tới Google Gemini API cho trang ${pageNumber}.`
  const startedAt = Date.now()
  let currentStage: 'waiting' | 'retrying' = 'waiting'

  const emitElapsed = (messageOverride?: string) => {
    const elapsedSec = Math.max(0, Math.floor((Date.now() - startedAt) / 1000))
    onProgress?.({
      pageIndex: pageNumber,
      totalPages,
      elapsedSec,
      model: modelName,
      stage: currentStage,
      message:
        messageOverride ??
        `Trang ${pageNumber}/${totalPages} — đang chờ Gemini (${modelName}), đã ${elapsedSec} giây`,
    })
  }

  emitElapsed()
  const heartbeat = setInterval(() => {
    if (!signal?.aborted && currentStage === 'waiting') {
      emitElapsed()
    }
  }, 1000)

  try {
    for (let attempt = 1; attempt <= maxAttempts; attempt++) {
      if (signal?.aborted) {
        throw new Error(PDF2W_ABORT_MESSAGE)
      }
      const reqTimeout = AbortSignal.timeout(timeoutMs)
      const reqSignal = signal ? AbortSignal.any([signal, reqTimeout]) : reqTimeout
      try {
        currentStage = 'waiting'
        const url = `${baseUrl}/v1beta/models/${encodeURIComponent(modelName)}:generateContent`
        const response = await aiFetch(url, {
          method: 'POST',
          headers: {
            'Content-Type': 'application/json',
            'x-goog-api-key': apiKey,
          },
          signal: reqSignal,
          body: JSON.stringify({
            systemInstruction: {
              parts: [{ text: EXAM_SYSTEM_PROMPT }],
            },
            contents: [
              {
                role: 'user',
                parts: [
                  {
                    inlineData: {
                      mimeType: 'image/png',
                      data: b64Image,
                    },
                  },
                  {
                    text: 'Hãy trích xuất toàn bộ nội dung trang đề thi này theo đúng cấu trúc JSON yêu cầu.',
                  },
                ],
              },
            ],
            generationConfig: buildGeminiVisionGenerationConfig(modelName),
          }),
        })

        if (!response.ok) {
          const errText = await response.text()
          if (response.status === 401 || response.status === 403) {
            throw new GeminiFatalError(
              `Khóa API Google Gemini không hợp lệ hoặc bị từ chối truy cập (HTTP ${response.status}). Vui lòng kiểm tra lại trong Cài đặt AI.`,
            )
          }
          if (response.status === 400 || response.status === 404) {
            throw new Error(
              `Mô hình "${modelName}" không khả dụng hoặc không hỗ trợ yêu cầu này (HTTP ${response.status}): ${errText.slice(0, 180)}`,
            )
          }
          lastError = `Trang ${pageNumber} lỗi máy chủ Gemini (HTTP ${response.status} - ${modelName}).`
          if (
            (response.status === 429 || response.status === 503 || response.status >= 500) &&
            attempt < maxAttempts
          ) {
            currentStage = 'retrying'
            const waitMs = parseRetryAfterMs(
              response.headers.get('retry-after'),
              500 * attempt,
              backoffCapMs,
            )
            emitElapsed(
              `Trang ${pageNumber}/${totalPages} — Gemini quá tải/giới hạn (${response.status}), đang thử lại lần ${attempt + 1}/${maxAttempts}...`,
            )
            await abortableDelay(waitMs, signal)
            continue
          }
          throw new Error(lastError)
        }

        const data = (await response.json()) as {
          candidates?: Array<{
            content?: {
              parts?: Array<{ text?: string; thought?: boolean }>
            }
          }>
        }
        const rawJson = extractGeminiJsonText(data)
        if (!rawJson) {
          lastError = `Trang ${pageNumber}: mô hình ${modelName} trả về phản hồi rỗng.`
          if (attempt < maxAttempts) {
            currentStage = 'retrying'
            emitElapsed(
              `Trang ${pageNumber}/${totalPages} — phản hồi rỗng, đang thử lại lần ${attempt + 1}/${maxAttempts}...`,
            )
            await abortableDelay(Math.min(backoffCapMs, 400), signal)
            continue
          }
          throw new Error(lastError)
        }

        const parsed = JSON.parse(rawJson) as Pdf2wPageExtraction
        return {
          page: {
            header_lines: Array.isArray(parsed.header_lines) ? parsed.header_lines : [],
            section_headers: Array.isArray(parsed.section_headers) ? parsed.section_headers : [],
            questions: Array.isArray(parsed.questions) ? parsed.questions : [],
          },
          modelUsed: modelName,
        }
      } catch (err) {
        if (err instanceof GeminiFatalError) throw err
        if (isAbortError(err, signal, reqTimeout)) {
          throw new Error(PDF2W_ABORT_MESSAGE, { cause: err })
        }
        if (isTimeoutError(err, reqTimeout)) {
          lastError = `Hết thời gian chờ Google Gemini (${Math.round(timeoutMs / 1000)} giây) khi xử lý trang ${pageNumber}.`
          throw new Error(lastError, { cause: err })
        }
        lastError = err instanceof Error ? err.message : String(err)
        const isTransientNet =
          err instanceof TypeError || /fetch failed|ECONNRESET|ETIMEDOUT|EAI_AGAIN/i.test(lastError)
        if (isTransientNet && attempt < maxAttempts) {
          currentStage = 'retrying'
          emitElapsed(
            `Trang ${pageNumber}/${totalPages} — lỗi kết nối, đang thử lại lần ${attempt + 1}/${maxAttempts}...`,
          )
          await abortableDelay(Math.min(backoffCapMs, 500 * attempt), signal)
          continue
        }
        throw new Error(lastError, { cause: err })
      }
    }
    throw new Error(lastError)
  } finally {
    clearInterval(heartbeat)
  }
}

export function getSharedGeminiConfig(): { apiKey: string; model: string } {
  const { defaultModel } = getGeminiProviderCatalog()
  let apiKey = getGeminiApiKey()
  let model = process.env.GEMINI_MODEL || defaultModel
  try {
    const settingsPath = join(app.getPath('userData'), 'ai-settings.json')
    if (existsSync(settingsPath)) {
      const parsed = JSON.parse(readFileSync(settingsPath, 'utf8'))
      const geminiCfg = parsed?.providers?.gemini
      const decryptedKey = decryptSecret(geminiCfg?.apiKey).trim()
      if (!apiKey && decryptedKey) {
        apiKey = decryptedKey
      }
      if (geminiCfg?.model) {
        model = String(geminiCfg.model).trim()
      }
    }
  } catch {
    // ignore
  }

  return { apiKey, model: normalizeGeminiVisionModel(model) }
}

export function getPdf2wGeminiConfigInfo(): Pdf2wConfigInfo {
  const { models, defaultModel } = getGeminiProviderCatalog()
  const { apiKey, model } = getSharedGeminiConfig()
  const selectedModel = models.includes(model) ? model : defaultModel
  return {
    models,
    defaultModel,
    selectedModel,
    hasApiKey: apiKey.trim().length > 5,
  }
}

export async function convertPdfLocally(
  pdfPath: string,
  onProgress: (ev: Pdf2wProgressEvent) => void,
  signal?: AbortSignal,
): Promise<Pdf2wAnalyzeResult> {
  if (signal?.aborted) {
    return { ok: false, cancelled: true, error: PDF2W_ABORT_MESSAGE }
  }
  if (!pdfPath || !existsSync(pdfPath)) {
    return { ok: false, error: 'Không tìm thấy tệp PDF đã chọn.' }
  }

  try {
    onProgress({
      pageIndex: 1,
      totalPages: 1,
      message: 'Đang tải bộ chuyển đổi Cục bộ & mô hình OCR tiếng Việt...',
    })

    const localResult = await convertPdfFileToDocxLocal(
      pdfPath,
      (page, total) => {
        if (signal?.aborted) return
        onProgress({
          pageIndex: page,
          totalPages: total,
          message: `Đang xử lý & nhận diện trang ${page}/${total} (PDFium + Apple Vision OCR)...`,
        })
      },
      undefined,
      signal,
    )

    if (signal?.aborted) {
      return { ok: false, cancelled: true, error: PDF2W_ABORT_MESSAGE }
    }

    const ocrCount = localResult.pageResults.filter((r) => r.status === 'ocr').length
    const fallbackCount = localResult.pageResults.filter((r) => r.status === 'scanned').length

    return {
      ok: true,
      docxBytes: localResult.docx,
      modelUsed: `Cục bộ (Apple Vision OCR / Windows OCR - ${ocrCount} trang OCR${fallbackCount > 0 ? `, ${fallbackCount} trang ảnh dự phòng` : ''})`,
      pageResults: localResult.pageResults,
      warnings: localResult.warnings,
    }
  } catch (err) {
    if (isAbortError(err, signal)) {
      return { ok: false, cancelled: true, error: PDF2W_ABORT_MESSAGE }
    }
    return {
      ok: false,
      error: err instanceof Error ? err.message : String(err),
    }
  }
}

export async function analyzePdfForExam(
  pdfPath: string,
  onProgress: (ev: Pdf2wProgressEvent) => void,
  signal?: AbortSignal,
  requestedModel?: string,
): Promise<Pdf2wAnalyzeResult> {
  if (signal?.aborted) {
    return { ok: false, cancelled: true, error: PDF2W_ABORT_MESSAGE }
  }
  if (!pdfPath || !existsSync(pdfPath)) {
    return { ok: false, error: 'Không tìm thấy tệp PDF đã chọn.' }
  }

  const { apiKey, model: defaultModel } = getSharedGeminiConfig()
  const activeModel = normalizeGeminiVisionModel(requestedModel || defaultModel)

  if (!apiKey) {
    onProgress({
      pageIndex: 1,
      totalPages: 1,
      message: 'Chưa có Google Gemini API Key. Đang tự động chuyển đổi Cục bộ & OCR tiếng Việt...',
    })
    return await convertPdfLocally(pdfPath, onProgress, signal)
  }

  try {
    const fileBuf = await fsPromises.readFile(pdfPath)
    const pdfBytes = new Uint8Array(fileBuf.buffer, fileBuf.byteOffset, fileBuf.byteLength)

    const scale = PDF2W_RENDER_DPI / 72
    const pagesByIndex: Record<number, Pdf2wPageExtraction> = {}
    const failedPages: Pdf2wFailedPage[] = []
    let usedModelName = activeModel

    onProgress({
      pageIndex: 1,
      totalPages: 1,
      stage: 'rendering',
      model: activeModel,
      message: `Đang kết xuất trang PDF (${PDF2W_RENDER_DPI} DPI)...`,
    })

    const renderedPages = await chainPdfium(async () => {
      const pdfium = await ensurePdfium()
      return withPdfDocument(pdfium, pdfBytes, (doc) => {
        const count = pdfium._FPDF_GetPageCount(doc)
        if (count <= 0) return null
        const items: Array<{
          idx: number
          pngBytes: Uint8Array
          width: number
          height: number
        } | null> = []
        for (let idx = 0; idx < count; idx++) {
          if (signal?.aborted) break
          const pageImg = renderPdfPageToPng(pdfium, doc, idx, scale)
          items.push(pageImg ? { idx, ...pageImg } : null)
        }
        return items
      })
    })
    if (signal?.aborted) {
      return { ok: false as const, cancelled: true, error: PDF2W_ABORT_MESSAGE }
    }
    if (!renderedPages || renderedPages.length === 0) {
      return { ok: false as const, error: 'Tệp PDF không có trang nào hoặc không thể đọc được.' }
    }
    const totalPages = renderedPages.length
    const diagramCropJobs: Array<{ idx: number; extractedPage: Pdf2wPageExtraction }> = []

    for (let idx = 0; idx < totalPages; idx++) {
      if (signal?.aborted) {
        return { ok: false as const, cancelled: true, error: PDF2W_ABORT_MESSAGE }
      }
      const renderedPage = renderedPages[idx]
      renderedPages[idx] = null
      if (!renderedPage) {
        failedPages.push({
          pageIndex: idx,
          pageNumber: idx + 1,
          error: `Không thể kết xuất hình ảnh trang ${idx + 1}.`,
        })
        continue
      }

      try {
        const { page: extractedPage, modelUsed } = await callGeminiVisionForPage(
          renderedPage.pngBytes,
          apiKey,
          activeModel,
          idx + 1,
          totalPages,
          onProgress,
          signal,
        )
        usedModelName = modelUsed

        if (signal?.aborted) {
          return { ok: false as const, cancelled: true, error: PDF2W_ABORT_MESSAGE }
        }

        const needsDiagramCrop = extractedPage.questions.some(
          (q) => q.has_image && Array.isArray(q.image_bbox) && q.image_bbox.length === 4,
        )
        if (needsDiagramCrop) {
          diagramCropJobs.push({ idx, extractedPage })
        }
        pagesByIndex[idx] = extractedPage
      } catch (err) {
        if (err instanceof GeminiFatalError) {
          return { ok: false as const, error: err.message }
        }
        if (isAbortError(err, signal)) {
          return { ok: false as const, cancelled: true, error: PDF2W_ABORT_MESSAGE }
        }
        const errMsg = err instanceof Error ? err.message : String(err)
        failedPages.push({
          pageIndex: idx,
          pageNumber: idx + 1,
          error: errMsg,
        })
        onProgress({
          pageIndex: idx + 1,
          totalPages,
          model: activeModel,
          stage: 'error',
          message: `Trang ${idx + 1}/${totalPages} gặp lỗi: ${errMsg}`,
        })
      }
    }

    if (diagramCropJobs.length > 0 && !signal?.aborted) {
      await chainPdfium(async () => {
        const pdfium = await ensurePdfium()
        return withPdfDocument(pdfium, pdfBytes, (doc) => {
          for (const job of diagramCropJobs) {
            if (signal?.aborted) break
            const rendered = renderPdfPageToRgba(pdfium, doc, job.idx, scale)
            if (!rendered) continue
            for (const q of job.extractedPage.questions) {
              if (q.has_image && Array.isArray(q.image_bbox) && q.image_bbox.length === 4) {
                const cropped = cropDiagramFromPageRgba(
                  rendered.rgba,
                  rendered.width,
                  rendered.height,
                  q.image_bbox,
                )
                if (cropped) {
                  q.cropped_image_base64 = Buffer.from(cropped.pngBytes).toString('base64')
                  q.cropped_image_width = cropped.width
                  q.cropped_image_height = cropped.height
                }
              }
            }
          }
        })
      })
    }

    const orderedPages = Object.keys(pagesByIndex)
      .map(Number)
      .sort((a, b) => a - b)
      .map((k) => pagesByIndex[k])

    if (orderedPages.length === 0 && failedPages.length > 0) {
      return {
        ok: false as const,
        totalPages,
        pagesByIndex,
        failedPages,
        modelUsed: usedModelName,
        error: failedPages[0].error,
      }
    }

    if (orderedPages.length === 0) {
      return { ok: false as const, error: 'Tệp PDF không có trang nào hoặc không thể đọc được.' }
    }

    // Only auto-fallback to local OCR when ALL pages succeeded with 0 questions
    const hasQuestions = orderedPages.some((p) => p.questions && p.questions.length > 0)
    if (!hasQuestions && failedPages.length === 0) {
      onProgress({
        pageIndex: 1,
        totalPages,
        message: 'Tài liệu không phải đề thi trắc nghiệm. Đang chuyển đổi bằng bộ Cục bộ & OCR...',
      })
      return await convertPdfLocally(pdfPath, onProgress, signal)
    }

    const warnings =
      failedPages.length > 0
        ? [
            `${failedPages.length}/${totalPages} trang chưa nhận diện được, có thể thử lại từng trang.`,
          ]
        : undefined

    return {
      ok: true as const,
      pages: orderedPages,
      pagesByIndex,
      failedPages,
      totalPages,
      warnings,
      modelUsed: usedModelName,
    }
  } catch (err) {
    if (isAbortError(err, signal)) {
      return { ok: false, cancelled: true, error: PDF2W_ABORT_MESSAGE }
    }
    return {
      ok: false,
      error: err instanceof Error ? err.message : String(err),
    }
  }
}

export async function retryPdf2wPage(
  pdfPath: string,
  pageIndex: number,
  onProgress: (ev: Pdf2wProgressEvent) => void,
  signal?: AbortSignal,
  requestedModel?: string,
): Promise<{
  ok: boolean
  pageIndex: number
  pageData?: Pdf2wPageExtraction
  modelUsed?: string
  cancelled?: boolean
  error?: string
}> {
  if (signal?.aborted) {
    return { ok: false, pageIndex, cancelled: true, error: PDF2W_ABORT_MESSAGE }
  }
  if (!pdfPath || !existsSync(pdfPath) || !Number.isInteger(pageIndex) || pageIndex < 0) {
    return { ok: false, pageIndex, error: 'Tham số thử lại trang PDF không hợp lệ.' }
  }

  const { apiKey, model: defaultModel } = getSharedGeminiConfig()
  if (!apiKey) {
    return { ok: false, pageIndex, error: 'Chưa cấu hình khóa API Google Gemini.' }
  }
  const activeModel = normalizeGeminiVisionModel(requestedModel || defaultModel)

  try {
    const fileBuf = await fsPromises.readFile(pdfPath)
    const pdfBytes = new Uint8Array(fileBuf.buffer, fileBuf.byteOffset, fileBuf.byteLength)
    const scale = PDF2W_RENDER_DPI / 72

    const rendered = await chainPdfium(async () => {
      const pdfium = await ensurePdfium()
      return withPdfDocument(pdfium, pdfBytes, (doc) => {
        const count = pdfium._FPDF_GetPageCount(doc)
        if (pageIndex >= count) return null
        const img = renderPdfPageToPng(pdfium, doc, pageIndex, scale)
        return img ? { ...img, totalPages: count } : null
      })
    })
    if (!rendered) {
      return { ok: false, pageIndex, error: `Không thể kết xuất trang ${pageIndex + 1}.` }
    }

    const { page: extractedPage, modelUsed } = await callGeminiVisionForPage(
      rendered.pngBytes,
      apiKey,
      activeModel,
      pageIndex + 1,
      rendered.totalPages,
      onProgress,
      signal,
    )

    const needsCrop = extractedPage.questions.some(
      (q) => q.has_image && Array.isArray(q.image_bbox) && q.image_bbox.length === 4,
    )
    if (needsCrop && !signal?.aborted) {
      await chainPdfium(async () => {
        const pdfium = await ensurePdfium()
        return withPdfDocument(pdfium, pdfBytes, (doc) => {
          const rgba = renderPdfPageToRgba(pdfium, doc, pageIndex, scale)
          if (!rgba) return
          for (const q of extractedPage.questions) {
            if (q.has_image && Array.isArray(q.image_bbox) && q.image_bbox.length === 4) {
              const cropped = cropDiagramFromPageRgba(
                rgba.rgba,
                rgba.width,
                rgba.height,
                q.image_bbox,
              )
              if (cropped) {
                q.cropped_image_base64 = Buffer.from(cropped.pngBytes).toString('base64')
                q.cropped_image_width = cropped.width
                q.cropped_image_height = cropped.height
              }
            }
          }
        })
      })
    }

    return {
      ok: true,
      pageIndex,
      pageData: extractedPage,
      modelUsed,
    }
  } catch (err) {
    if (isAbortError(err, signal)) {
      return { ok: false, pageIndex, cancelled: true, error: PDF2W_ABORT_MESSAGE }
    }
    return {
      ok: false,
      pageIndex,
      error: err instanceof Error ? err.message : String(err),
    }
  }
}

const activePdf2wControllers = new Map<number, AbortController>()
const MAX_CHAT_FILE_BYTES = 32 * 1024 * 1024
const MAX_PICKED_TEXT_BYTES = 16 * 1024 * 1024
const authorizedPickedTextBySender = new Map<number, Set<string>>()
const authorizedPickedPdfBySender = new Map<number, Set<string>>()
const authorizedRecentPdfPaths = new Set<string>()
const authorizedChatSessionPaths = new Set<string>()

function canonicalPath(filePath: string): string {
  const resolved = resolve(filePath)
  try {
    return realpathSync(resolved)
  } catch {
    return resolved
  }
}

function authorizePickedText(sender: Electron.WebContents, filePath: string): void {
  const senderId = sender.id
  let set = authorizedPickedTextBySender.get(senderId)
  if (!set) {
    set = new Set()
    authorizedPickedTextBySender.set(senderId, set)
    sender.once('destroyed', () => {
      authorizedPickedTextBySender.delete(senderId)
    })
  }
  set.add(resolve(filePath))
  set.add(canonicalPath(filePath))
}

function isAuthorizedPickedText(senderId: number, filePath: string): boolean {
  const set = authorizedPickedTextBySender.get(senderId)
  if (!set) return false
  return set.has(resolve(filePath)) || set.has(canonicalPath(filePath))
}

function authorizePickedPdf(sender: Electron.WebContents, filePath: string): void {
  const senderId = sender.id
  let set = authorizedPickedPdfBySender.get(senderId)
  if (!set) {
    set = new Set()
    authorizedPickedPdfBySender.set(senderId, set)
    sender.once('destroyed', () => {
      authorizedPickedPdfBySender.delete(senderId)
    })
  }
  set.add(resolve(filePath))
  set.add(canonicalPath(filePath))
}

function isAuthorizedPdfPath(senderId: number, filePath: string): boolean {
  const resolved = resolve(filePath)
  const canon = canonicalPath(filePath)
  if (authorizedRecentPdfPaths.has(resolved) || authorizedRecentPdfPaths.has(canon)) return true
  const set = authorizedPickedPdfBySender.get(senderId)
  if (!set) return false
  return set.has(resolved) || set.has(canon)
}

export function cancelPdf2wAnalysis(senderId?: number): boolean {
  if (typeof senderId === 'number') {
    const ctrl = activePdf2wControllers.get(senderId)
    if (ctrl) {
      ctrl.abort()
      activePdf2wControllers.delete(senderId)
      return true
    }
  }
  let cancelledAny = false
  for (const [id, ctrl] of activePdf2wControllers.entries()) {
    ctrl.abort()
    activePdf2wControllers.delete(id)
    cancelledAny = true
  }
  return cancelledAny
}

let pdf2wIpcRegistered = false

export function registerPdf2wIpc(deps: {
  getDefaultSaveDir: () => string
  recordRecentFile: (path: string) => void
  getShellWindow: () => BrowserWindow | null
}): void {
  if (pdf2wIpcRegistered) return
  pdf2wIpcRegistered = true
  const ipcMain = guardedIpcMain(electronIpcMain, {
    isPackaged: () => app.isPackaged,
    homeRendererRoot: join(__dirname, '../renderer'),
    homeOnly: () => true,
    homeId: () => {
      const win = deps.getShellWindow()
      return win && !win.isDestroyed() ? win.webContents.id : undefined
    },
  })
  ipcMain.handle(HOME_CHANNELS.pdf2wListChatSessions, async (): Promise<Pdf2wChatSession[]> => {
    const sessions = await listChatSessions(30)
    authorizedChatSessionPaths.clear()
    for (const s of sessions) {
      if (s.filePath) {
        authorizedChatSessionPaths.add(resolve(s.filePath))
        authorizedChatSessionPaths.add(canonicalPath(s.filePath))
      }
    }
    return sessions
  })

  ipcMain.handle(
    HOME_CHANNELS.pdf2wGetChatMarkdown,
    async (
      _event,
      session: unknown,
    ): Promise<{ ok: boolean; markdown?: string; error?: string }> => {
      try {
        if (!session || typeof session !== 'object') {
          return { ok: false, error: 'Phiên trò chuyện không hợp lệ.' }
        }
        const rawSession = session as Pdf2wChatSession
        if (
          typeof rawSession.filePath !== 'string' ||
          !rawSession.filePath ||
          rawSession.filePath.includes('\0') ||
          (!authorizedChatSessionPaths.has(resolve(rawSession.filePath)) &&
            !authorizedChatSessionPaths.has(canonicalPath(rawSession.filePath)))
        ) {
          return { ok: false, error: 'Đường dẫn phiên trò chuyện chưa được phép truy cập.' }
        }
        const st = statSync(canonicalPath(rawSession.filePath))
        if (!st.isFile() || st.size > MAX_CHAT_FILE_BYTES) {
          return { ok: false, error: 'Tệp phiên trò chuyện vượt quá giới hạn cho phép.' }
        }
        const md = await extractSessionToMarkdown(rawSession)
        return { ok: true, markdown: md }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(HOME_CHANNELS.pdf2wListRecentPdfs, async (): Promise<Pdf2wRecentPdf[]> => {
    const saveDir = deps.getDefaultSaveDir()
    const recent = await listRecentPdfs(saveDir ? [saveDir] : [], 20)
    authorizedRecentPdfPaths.clear()
    for (const r of recent) {
      if (r.path) {
        authorizedRecentPdfPaths.add(resolve(r.path))
        authorizedRecentPdfPaths.add(canonicalPath(r.path))
      }
    }
    return recent
  })

  ipcMain.handle(HOME_CHANNELS.pdf2wPickFile, async (event, kind: unknown) => {
    const win = deps.getShellWindow()
    const isPdf = kind === 'pdf'
    const filters = isPdf
      ? [{ name: 'PDF Files', extensions: ['pdf'] }]
      : [
          { name: 'Text / Markdown Files', extensions: ['md', 'txt', 'json'] },
          { name: 'All Files', extensions: ['*'] },
        ]
    const result = win
      ? await dialog.showOpenDialog(win, {
          title: isPdf ? 'Chọn tệp PDF Đề Thi' : 'Chọn tệp văn bản / Markdown',
          properties: ['openFile'],
          filters,
        })
      : await dialog.showOpenDialog({
          title: isPdf ? 'Chọn tệp PDF Đề Thi' : 'Chọn tệp văn bản / Markdown',
          properties: ['openFile'],
          filters,
        })
    if (result.canceled || result.filePaths.length === 0) return null
    const picked = result.filePaths[0] ?? null
    if (picked) {
      if (isPdf) authorizePickedPdf(event.sender, picked)
      else authorizePickedText(event.sender, picked)
    }
    return picked
  })

  ipcMain.handle(HOME_CHANNELS.pdf2wAuthorizeDroppedPdf, (event, rawPath: unknown) => {
    assertTrustedIpcSender(event, {
      isDev: !app.isPackaged,
      allowedFileRoots: [join(__dirname, '../renderer')],
    })
    if (
      typeof rawPath !== 'string' ||
      !rawPath ||
      rawPath.includes('\0') ||
      !rawPath.toLowerCase().endsWith('.pdf')
    ) {
      return null
    }
    if (
      !isSafeAttachmentPath(rawPath, {
        blockedRoots: [app.getPath('userData'), app.getPath('appData')],
        allowedRoots: [
          join(app.getPath('userData'), 'external-cache'),
          join(app.getPath('temp'), 'genoffice-pasted'),
        ],
      })
    ) {
      return null
    }
    const canon = canonicalPath(rawPath)
    try {
      const st = statSync(canon)
      if (!st.isFile() || st.size === 0 || st.size > MAX_DROPPED_PDF_BYTES) return null
    } catch {
      return null
    }
    authorizePickedPdf(event.sender, canon)
    return canon
  })

  ipcMain.handle(
    HOME_CHANNELS.pdf2wReadFile,
    async (
      event,
      filePath: unknown,
    ): Promise<{ ok: boolean; content?: string; error?: string }> => {
      if (
        typeof filePath !== 'string' ||
        !filePath ||
        filePath.includes('\0') ||
        !isAuthorizedPickedText(event.sender.id, filePath)
      ) {
        return { ok: false, error: 'Tệp chưa được chọn qua hộp thoại hợp lệ.' }
      }
      const target = canonicalPath(filePath)
      if (!existsSync(target)) {
        return { ok: false, error: 'Không tìm thấy tệp.' }
      }
      try {
        const st = statSync(target)
        if (!st.isFile() || st.size > MAX_PICKED_TEXT_BYTES) {
          return { ok: false, error: 'Tệp quá lớn hoặc không hợp lệ.' }
        }
        const content = await fsPromises.readFile(target, 'utf8')
        return { ok: true, content }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(HOME_CHANNELS.pdf2wReadClipboard, (): string => {
    return clipboard.readText() || ''
  })

  ipcMain.handle(HOME_CHANNELS.pdf2wGetConfig, (event): Pdf2wConfigInfo => {
    assertTrustedIpcSender(event, {
      isDev: !app.isPackaged,
      allowedFileRoots: [join(__dirname, '../renderer')],
    })
    return getPdf2wGeminiConfigInfo()
  })

  ipcMain.handle(
    HOME_CHANNELS.pdf2wAnalyzePdf,
    async (event, rawInput: unknown): Promise<Pdf2wAnalyzeResult> => {
      assertTrustedIpcSender(event, {
        isDev: !app.isPackaged,
        allowedFileRoots: [join(__dirname, '../renderer')],
      })
      let pdfPath = ''
      let mode: 'local' | 'cloud' = 'local'
      let model: string | undefined
      if (typeof rawInput === 'string') {
        pdfPath = rawInput
      } else if (rawInput && typeof rawInput === 'object' && 'pdfPath' in rawInput) {
        const obj = rawInput as { pdfPath: string; mode?: 'local' | 'cloud'; model?: string }
        pdfPath = obj.pdfPath
        mode = obj.mode || 'local'
        if (typeof obj.model === 'string' && obj.model.trim()) {
          model = obj.model.trim()
        }
      }

      if (
        !pdfPath ||
        typeof pdfPath !== 'string' ||
        pdfPath.includes('\0') ||
        !pdfPath.toLowerCase().endsWith('.pdf') ||
        !isAuthorizedPdfPath(event.sender.id, pdfPath)
      ) {
        return { ok: false, error: 'Tệp PDF chưa được chọn qua hộp thoại hợp lệ.' }
      }
      const canonicalPdf = canonicalPath(pdfPath)
      if (!existsSync(canonicalPdf)) {
        return { ok: false, error: 'Không tìm thấy tệp PDF đã chọn.' }
      }
      const sender = event.sender
      const senderId = sender.id
      activePdf2wControllers.get(senderId)?.abort()
      const controller = new AbortController()
      activePdf2wControllers.set(senderId, controller)
      const onDestroyed = () => controller.abort()
      sender.once('destroyed', onDestroyed)
      try {
        const progressCb = (progress: Pdf2wProgressEvent) => {
          if (!sender.isDestroyed()) {
            sender.send(HOME_CHANNELS.pdf2wProgress, progress)
          }
        }
        if (mode === 'cloud') {
          return await analyzePdfForExam(canonicalPdf, progressCb, controller.signal, model)
        }
        return await convertPdfLocally(canonicalPdf, progressCb, controller.signal)
      } finally {
        if (!sender.isDestroyed()) {
          sender.removeListener('destroyed', onDestroyed)
        }
        if (activePdf2wControllers.get(senderId) === controller) {
          activePdf2wControllers.delete(senderId)
        }
      }
    },
  )

  ipcMain.handle(HOME_CHANNELS.pdf2wRetryPage, async (event, rawInput: unknown) => {
    assertTrustedIpcSender(event, {
      isDev: !app.isPackaged,
      allowedFileRoots: [join(__dirname, '../renderer')],
    })
    const input = (rawInput ?? {}) as { pdfPath?: unknown; pageIndex?: unknown; model?: unknown }
    const pdfPath = typeof input.pdfPath === 'string' ? input.pdfPath : ''
    const pageIndex = typeof input.pageIndex === 'number' ? input.pageIndex : -1
    const model =
      typeof input.model === 'string' && input.model.trim() ? input.model.trim() : undefined

    if (
      !pdfPath ||
      pdfPath.includes('\0') ||
      !pdfPath.toLowerCase().endsWith('.pdf') ||
      !isAuthorizedPdfPath(event.sender.id, pdfPath) ||
      !Number.isInteger(pageIndex) ||
      pageIndex < 0
    ) {
      return { ok: false, pageIndex, error: 'Yêu cầu thử lại trang không hợp lệ.' }
    }
    const canonicalPdf = canonicalPath(pdfPath)
    if (!existsSync(canonicalPdf)) {
      return { ok: false, pageIndex, error: 'Không tìm thấy tệp PDF đã chọn.' }
    }
    const sender = event.sender
    const senderId = sender.id
    activePdf2wControllers.get(senderId)?.abort()
    const controller = new AbortController()
    activePdf2wControllers.set(senderId, controller)
    const onDestroyed = () => controller.abort()
    sender.once('destroyed', onDestroyed)
    try {
      const progressCb = (progress: Pdf2wProgressEvent) => {
        if (!sender.isDestroyed()) {
          sender.send(HOME_CHANNELS.pdf2wProgress, progress)
        }
      }
      return await retryPdf2wPage(canonicalPdf, pageIndex, progressCb, controller.signal, model)
    } finally {
      if (!sender.isDestroyed()) {
        sender.removeListener('destroyed', onDestroyed)
      }
      if (activePdf2wControllers.get(senderId) === controller) {
        activePdf2wControllers.delete(senderId)
      }
    }
  })

  ipcMain.handle(HOME_CHANNELS.pdf2wCancelAnalyze, (event): { ok: boolean } => {
    cancelPdf2wAnalysis(event.sender.id)
    return { ok: true }
  })

  ipcMain.handle(
    HOME_CHANNELS.pdf2wSaveDocx,
    async (event, raw: unknown): Promise<{ ok: boolean; path?: string; error?: string }> => {
      try {
        const input = (raw ?? {}) as {
          bytes?: Uint8Array
          defaultBaseName?: string
          preferredDir?: string
        }
        if (!input.bytes || !(input.bytes instanceof Uint8Array)) {
          return { ok: false, error: 'Dữ liệu tệp Word không hợp lệ.' }
        }
        const safeBase =
          (input.defaultBaseName || 'Tai_lieu_Word_Pdf2w')
            .replace(/\.docx$/i, '')
            .replace(/[\\/:*?"<>|]+/g, '_')
            .trim() || 'Tai_lieu_Word_Pdf2w'

        const defaultDir = deps.getDefaultSaveDir() || join(homedir(), 'Documents')
        let targetDir = defaultDir
        if (input.preferredDir && typeof input.preferredDir === 'string') {
          const resolvedPref = canonicalPath(input.preferredDir)
          const resolvedDefault = canonicalPath(defaultDir)
          const authorizedDirs = new Set<string>([resolvedDefault])
          for (const p of authorizedPickedPdfBySender.get(event.sender.id) ?? []) {
            authorizedDirs.add(canonicalPath(dirname(p)))
          }
          for (const p of authorizedRecentPdfPaths) {
            authorizedDirs.add(canonicalPath(dirname(p)))
          }
          if (
            authorizedDirs.has(resolvedPref) &&
            existsSync(resolvedPref) &&
            isSafeAttachmentPath(resolvedPref, {
              blockedRoots: [app.getPath('userData'), app.getPath('appData')],
            })
          ) {
            targetDir = resolvedPref
          }
        }
        mkdirSync(targetDir, { recursive: true })

        let outPath = join(targetDir, `${safeBase}.docx`)
        let counter = 1
        while (existsSync(outPath)) {
          outPath = join(targetDir, `${safeBase}_${counter}.docx`)
          counter += 1
        }

        const payload = Buffer.from(
          input.bytes.buffer,
          input.bytes.byteOffset,
          input.bytes.byteLength,
        )
        await atomicWriteFile(outPath, payload)
        deps.recordRecentFile(outPath)
        return { ok: true, path: outPath }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )
}
