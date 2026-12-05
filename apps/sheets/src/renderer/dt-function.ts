/**
 * DT / DT(...) Custom AI Formula for DT Office Sheets.
 *
 * Syntax:
 *   =DT
 *   =DT()
 *   =DT("prompt")
 *   =DT(A2)
 *   =DT("Chủ đề: ", A2)
 *   =DT("Tóm tắt nội dung: " & B3)
 *
 * Capabilities:
 * - Whole-sheet 2D context extraction (vertical column values, horizontal row values,
 *   titles/banners, column headers, full populated table grid, and notes) so =DT
 *   understands any task (totals, averages, counts, text summaries, classifications, etc.).
 * - Throttled concurrency queue + backoff retry so dragging =DT across many cells
 *   never overwhelms the Gemini API.
 * - Live reactive formula cells: preserves the formula on the cell, keeps computed values
 *   in a live store + CELL_CONTENT interceptor, and automatically re-evaluates affected
 *   =DT cells when related data across the spreadsheet changes.
 */
import {
  CellValueType,
  ICommandService,
  IUndoRedoService,
  LocalUndoRedoService,
} from '@univerjs/core'
import {
  AsyncCustomFunction,
  FunctionType,
  IFunctionService,
  NumberValueObject,
  StringValueObject,
  type BaseValueObject,
  type IFunctionInfo,
} from '@univerjs/engine-formula'
import { IDescriptionService } from '@univerjs/sheets-formula'
import { INTERCEPTOR_POINT, SheetInterceptorService } from '@univerjs/sheets'
import { extractFunctionNames } from './formula-functions'
import type { UniverRuntime } from './univer-state'
import {
  ROW_COLUMN_MUTATIONS,
  SET_RANGE_VALUES_COMMAND,
  SET_RANGE_VALUES_MUTATION,
} from './app-constants'

const UNDO_COMMAND_ID = 'univer.command.undo'
const REDO_COMMAND_ID = 'univer.command.redo'

interface InternalDtWriteCapture {
  capturedItem: any | null
  service: any | null
}

let activeDtWriteCapture: InternalDtWriteCapture | null = null
let dtUndoPrototypeHookRefCount = 0
let originalPushUndoRedo: any = null

export function acquireDtUndoPrototypeHook(): () => void {
  const proto = LocalUndoRedoService?.prototype as any
  if (!proto || typeof proto.pushUndoRedo !== 'function') return () => {}
  if (dtUndoPrototypeHookRefCount === 0) {
    originalPushUndoRedo = proto.pushUndoRedo
    proto.pushUndoRedo = function (this: any, item: any) {
      if (activeDtWriteCapture) {
        activeDtWriteCapture.capturedItem = item
        activeDtWriteCapture.service = this
        return
      }
      return originalPushUndoRedo.call(this, item)
    }
  }
  dtUndoPrototypeHookRefCount++

  return () => {
    dtUndoPrototypeHookRefCount = Math.max(0, dtUndoPrototypeHookRefCount - 1)
    if (dtUndoPrototypeHookRefCount === 0 && originalPushUndoRedo) {
      proto.pushUndoRedo = originalPushUndoRedo
      originalPushUndoRedo = null
    }
  }
}

export function ensureDtUndoPrototypeHook(): () => void {
  return acquireDtUndoPrototypeHook()
}

export const DT_LOADING_TEXT = 'Đang xử lý AI...'
export const DT_FORMULA_LOADING_TEXT = '⏳ Đang tạo công thức...'
export const DT_FORMULA_GEN_SYSTEM_PROMPT = [
  'Bạn là chuyên gia viết công thức Excel/Google Sheets. Nhiệm vụ của bạn là chuyển đổi yêu cầu của người dùng thành duy nhất một công thức bảng tính chuẩn xác.',
  'Quy tắc bắt buộc:',
  "+ Chỉ trả về duy nhất chuỗi công thức bắt đầu bằng dấu '=', không thêm bất kỳ văn bản giải thích nào, không bọc trong markdown code block.",
  "+ Phân tích đầy đủ tất cả các điều kiện lọc logic trong yêu cầu (ví dụ: 'người dân tộc' có nghĩa là cột Dân tộc khác 'Kinh' -> '<>Kinh'; 'tên Thịnh' -> '*Thịnh*'; 'nam' -> 'Nam').",
  '+ Luôn sử dụng hàm đa điều kiện (COUNTIFS, SUMIFS, AVERAGEIFS, IF kết hợp AND/OR,...) để công thức có tính mở rộng khi bảng tính thay đổi.',
  '+ Khóa dòng dữ liệu bằng dấu $ chính xác theo phạm vi bảng (ví dụ: D$7:D$50).',
].join('\n')
export const DT_VALUE_SYSTEM_PROMPT = [
  'Bạn là trợ lý AI trong bảng tính DT Office. Nhiệm vụ của bạn là thực hiện yêu cầu của người dùng dựa trên ngữ cảnh bảng tính và trả về giá trị kết quả trực tiếp cho ô hiện tại.',
  'Quy tắc bắt buộc:',
  '+ Chỉ trả về giá trị kết quả cuối cùng (số, ngày tháng hoặc văn bản tiếng Việt rõ ràng), không thêm lời giải thích thừa, không bọc trong markdown code block.',
  "+ Không trả về công thức bảng tính bắt đầu bằng dấu '=' trừ khi đề bài yêu cầu hiển thị văn bản mẫu.",
  '+ Giữ nguyên các chuỗi mã, số điện thoại có số 0 ở đầu nếu kết quả là định danh.',
].join('\n')
export const DT_AI_CHAT_SYSTEM_PROMPT = DT_VALUE_SYSTEM_PROMPT
export const DT_FUNCTION_INFO: IFunctionInfo = {
  functionName: 'DT',
  functionType: FunctionType.User,
  abstract: 'AI tự tạo công thức (=DT / =DT()) hoặc xử lý yêu cầu (=DT("yêu cầu")).',
  description:
    'Hàm AI có 2 chế độ: (1) =DT hoặc =DT() không đối số để AI tự tạo công thức Excel phù hợp cho ô hiện tại (VD: =DT hoặc =DT()); (2) =DT("yêu cầu", [tham_chiếu], ...) để AI thực hiện yêu cầu cụ thể và điền kết quả trực tiếp vào ô (VD: =DT("Phân loại xếp hạng theo điểm"), =DT("Tóm tắt: ", A2)). Nên đặt yêu cầu trong dấu ngoặc kép "...".',
  functionParameter: [
    {
      name: 'yêu_cầu',
      detail:
        'Bỏ trống (=DT hoặc =DT()) để AI tự tạo công thức; hoặc nhập yêu cầu trong "..." (VD: =DT("Tóm tắt ngắn gọn")).',
      example: '"Tóm tắt ngắn gọn"',
      require: 0,
      repeat: 0,
    },
    {
      name: 'tham_chiếu',
      detail: 'Ô hoặc chuỗi bổ sung ngữ cảnh cho yêu cầu (tùy chọn).',
      example: 'A2',
      require: 0,
      repeat: 1,
    },
  ],
}
const DT_CALL_PREFIX_RE = /^=DT(?=$|[\s(])/i
const MAX_CONCURRENT_GEMINI_REQUESTS = 3
const TRANSIENT_AI_ERROR_RE =
  /429|rate.?limit|quota|resource_exhausted|too many requests|503|502|504|timeout|timed out|network|econnreset|fetch failed/i
const REACTIVE_DEBOUNCE_MS = 450

type LiveDtStatus = 'loading' | 'ready' | 'error'

export interface LiveDtCellEntry {
  sheetId: string
  row: number
  col: number
  formula: string
  contextHash: string
  rawResult: string
  parsedValue: string | number
  cellType: CellValueType
  status: LiveDtStatus
  generation: number
  loadingText?: string | undefined
  pendingPromise: Promise<string | number> | null
}

/**
 * FIFO concurrency-limited queue for async Gemini formula calls.
 */
export type ConcurrencyQueue = (<T>(task: () => Promise<T>) => Promise<T>) & {
  clear(): void
}

export function createConcurrencyQueue(
  maxConcurrent = MAX_CONCURRENT_GEMINI_REQUESTS,
): ConcurrencyQueue {
  let active = 0
  const pending: Array<{ start: () => void; cancel: () => void }> = []

  const runNext = () => {
    if (active >= maxConcurrent || pending.length === 0) return
    const next = pending.shift()
    if (!next) return
    active += 1
    next.start()
  }

  const enqueue = function enqueue<T>(task: () => Promise<T>): Promise<T> {
    return new Promise<T>((resolve, reject) => {
      pending.push({
        start: () => {
          Promise.resolve()
            .then(task)
            .then(resolve, reject)
            .finally(() => {
              active = Math.max(0, active - 1)
              runNext()
            })
        },
        cancel: () => reject(new DOMException('Cancelled', 'AbortError')),
      })
      runNext()
    })
  } as ConcurrencyQueue

  enqueue.clear = () => {
    for (const item of pending.splice(0)) item.cancel()
  }

  return enqueue
}

const defaultGeminiQueue = createConcurrencyQueue(MAX_CONCURRENT_GEMINI_REQUESTS)

function sleepMs(ms: number): Promise<void> {
  return ms <= 0 ? Promise.resolve() : new Promise((resolve) => setTimeout(resolve, ms))
}

export interface CallGeminiOptions {
  retryDelaysMs?: readonly number[] | undefined
  enqueue?: (<T>(task: () => Promise<T>) => Promise<T>) | undefined
  systemPrompt?: string | undefined
  signal?: AbortSignal | undefined
}

/**
 * Call Gemini AI via DT Office desktop IPC (aiChat) with throttled concurrency and retry.
 */
export async function callGeminiForPrompt(
  promptText: string,
  options?: CallGeminiOptions,
): Promise<string> {
  const cleanPrompt = promptText.trim()
  if (!cleanPrompt) return ''
  if (options?.signal?.aborted) return '[Cancelled]'

  const enqueue = options?.enqueue ?? defaultGeminiQueue
  const retryDelays = options?.retryDelaysMs ?? [700, 1600]
  const systemPrompt = options?.systemPrompt ?? DT_AI_CHAT_SYSTEM_PROMPT

  return enqueue(async () => {
    if (options?.signal?.aborted) return '[Cancelled]'
    const desktop = typeof window !== 'undefined' ? (window as any).desktopApi : null
    if (!desktop || typeof desktop.aiChat !== 'function') {
      return '[Lỗi: Không tìm thấy desktopApi.aiChat trong DT Office]'
    }

    for (let attempt = 0; attempt <= retryDelays.length; attempt++) {
      if (options?.signal?.aborted) return '[Cancelled]'
      try {
        let rawSettings = null
        if (typeof desktop.getAiSettings === 'function') {
          rawSettings = await desktop.getAiSettings()
        }

        const rawModel = rawSettings?.providers?.gemini?.model
        const model =
          rawModel &&
          !rawModel.includes('1.5') &&
          !rawModel.includes('2.0') &&
          !rawModel.includes('2.5')
            ? rawModel
            : 'gemini-3.5-flash-lite'

        // Construct clean schema-compliant AiSettingsInput (aiSettingsInputSchema is .strict())
        const settings = {
          provider: 'gemini',
          providers: {
            gemini: {
              apiKey: rawSettings?.providers?.gemini?.apiKey || '',
              model,
            },
          },
        }

        const res = await desktop.aiChat({
          settings,
          system: systemPrompt,
          user: cleanPrompt,
        })

        const rawContent = res?.content ?? res?.text
        if (res && res.ok && typeof rawContent === 'string') {
          let text = rawContent.trim()
          if (text.startsWith('```') && text.endsWith('```')) {
            text = text
              .replace(/^```[a-zA-Z]*\n?/, '')
              .replace(/\n?```$/, '')
              .trim()
          }
          return text
        }

        const errMsg = res?.error ? String(res.error) : 'Gemini không trả về nội dung'
        if (attempt < retryDelays.length && TRANSIENT_AI_ERROR_RE.test(errMsg)) {
          await sleepMs(retryDelays[attempt] ?? 800)
          continue
        }
        return `[Lỗi: ${errMsg}]`
      } catch (e: any) {
        if (options?.signal?.aborted || e?.name === 'AbortError') return '[Cancelled]'
        const msg = e?.message || String(e)
        if (attempt < retryDelays.length && TRANSIENT_AI_ERROR_RE.test(msg)) {
          await sleepMs(retryDelays[attempt] ?? 800)
          if (options?.signal?.aborted) return '[Cancelled]'
          continue
        }
        console.warn('[DT Formula] desktopApi.aiChat failed', e)
        return `[Lỗi AI: ${msg}]`
      }
    }

    return '[Lỗi: Gemini không trả về nội dung]'
  })
}

export type DtLiveLookup = (
  sheetId: string | null | undefined,
  row: number | null | undefined,
  col: number | null | undefined,
  ...args: unknown[]
) => LiveDtCellEntry | Promise<string | number> | string | number | undefined

/**
 * Univer BaseFunction implementation for =DT / =DT(...)
 */
export class DtFunction extends AsyncCustomFunction {
  override minParams = 0
  override maxParams = 5
  private liveLookup?: DtLiveLookup | undefined

  constructor(name = 'DT', liveLookup?: DtLiveLookup) {
    super(name)
    this.liveLookup = liveLookup
  }

  setLiveLookup(lookup: DtLiveLookup): void {
    this.liveLookup = lookup
  }

  override calculate(_rawPrompt?: BaseValueObject): BaseValueObject {
    const resolved = this.liveLookup?.(
      this.subUnitId || undefined,
      this.row ?? undefined,
      this.column ?? undefined,
    )
    if (
      resolved &&
      typeof resolved === 'object' &&
      !('then' in resolved) &&
      resolved.status === 'ready'
    ) {
      if (resolved.cellType === CellValueType.NUMBER && typeof resolved.parsedValue === 'number') {
        return NumberValueObject.create(resolved.parsedValue)
      }
      return StringValueObject.create(String(resolved.parsedValue))
    }
    if (typeof resolved === 'number') {
      return NumberValueObject.create(resolved)
    }
    if (typeof resolved === 'string') {
      return StringValueObject.create(resolved)
    }
    return StringValueObject.create(DT_LOADING_TEXT)
  }

  override async calculateCustom(...args: unknown[]): Promise<string | number> {
    const resolved = this.liveLookup?.(
      this.subUnitId || undefined,
      this.row ?? undefined,
      this.column ?? undefined,
      ...args,
    )
    if (!resolved) return DT_LOADING_TEXT
    if (typeof resolved === 'string' || typeof resolved === 'number') return resolved
    if ('then' in resolved && typeof resolved.then === 'function') {
      return await resolved
    }
    const entry = resolved as LiveDtCellEntry
    if (entry.status === 'loading') {
      return entry.loadingText ?? DT_LOADING_TEXT
    }
    if (entry.status === 'error') {
      return entry.rawResult || DT_LOADING_TEXT
    }
    return entry.parsedValue
  }
}

interface DtCallSpan {
  bare: boolean
  body: string
}

/**
 * Parse the top-level structure of a `=DT`, `=DT()`, or `=DT(...)` call.
 * Uses balanced string/quote/bracket/paren scanning so nested parentheses, commas,
 * and escaped quotes inside prompts stay intact and composite formulas like
 * `=DT("a") + 1` or `=IF(A1>0, DT(), 0)` are rejected cleanly.
 */
function findDtCallBody(formula: string): DtCallSpan | null {
  const trimmed = formula.trim()
  const prefix = DT_CALL_PREFIX_RE.exec(trimmed)
  if (!prefix) return null

  let idx = prefix[0].length
  while (idx < trimmed.length && /\s/.test(trimmed[idx] ?? '')) idx++
  if (idx === trimmed.length) {
    return { bare: true, body: '' }
  }
  if (trimmed[idx] !== '(') return null

  const openIdx = idx
  let parenDepth = 1
  let inDouble = false
  let inSingle = false
  let bracketDepth = 0

  for (let i = openIdx + 1; i < trimmed.length; i++) {
    const ch = trimmed[i]!
    if (inDouble) {
      if (ch === '"') {
        if (trimmed[i + 1] === '"') i++
        else inDouble = false
      }
      continue
    }
    if (inSingle) {
      if (ch === "'") {
        if (trimmed[i + 1] === "'") i++
        else inSingle = false
      }
      continue
    }
    if (ch === '"') {
      inDouble = true
      continue
    }
    if (ch === "'") {
      inSingle = true
      continue
    }
    if (ch === '[') {
      bracketDepth++
      continue
    }
    if (ch === ']' && bracketDepth > 0) {
      bracketDepth--
      continue
    }
    if (bracketDepth > 0) continue

    if (ch === '(') {
      parenDepth++
    } else if (ch === ')') {
      parenDepth--
      if (parenDepth === 0) {
        if (trimmed.slice(i + 1).trim() !== '') return null
        return { bare: false, body: trimmed.slice(openIdx + 1, i) }
      }
    }
  }

  return null
}

/**
 * Returns true if the input cell formula or text is a standalone =DT, =DT(), or =DT(...) invocation.
 */
export function isDtFormula(formula: string): boolean {
  return findDtCallBody(formula) !== null
}

/**
 * Parse A1 cell reference into 0-based { row, col }
 */
export function parseA1Reference(ref: string): { row: number; col: number } | null {
  const match = /^\$?([A-Za-z]+)\$?([0-9]+)$/.exec(ref.trim())
  if (!match || !match[1] || !match[2]) return null
  const colStr = match[1].toUpperCase()
  let col = 0
  for (let i = 0; i < colStr.length; i++) {
    col = col * 26 + (colStr.charCodeAt(i) - 64)
  }
  col -= 1
  const row = parseInt(match[2], 10) - 1
  if (row < 0 || col < 0) return null
  return { row, col }
}

export interface DtArgSegment {
  type: 'literal' | 'ref'
  value: string
  sheet?: string
}

/**
 * Tokenize and parse all top-level arguments inside =DT(...) formula.
 * Preserves commas, parentheses, escaped quotes (""), and Vietnamese diacritics inside quotes.
 */
export function parseDtFormulaArgs(formula: string): DtArgSegment[] {
  const call = findDtCallBody(formula)
  if (!call || call.bare) return []
  const rawArgs = call.body.trim()
  if (!rawArgs) return []

  const segments: DtArgSegment[] = []
  let current = ''
  let inDouble = false
  let inSingle = false
  let bracketDepth = 0
  let parenDepth = 0

  const tokens: string[] = []
  for (let i = 0; i < rawArgs.length; i++) {
    const ch = rawArgs[i]!
    if (inDouble) {
      current += ch
      if (ch === '"') {
        if (rawArgs[i + 1] === '"') {
          current += '"'
          i++
        } else {
          inDouble = false
        }
      }
      continue
    }
    if (inSingle) {
      current += ch
      if (ch === "'") {
        if (rawArgs[i + 1] === "'") {
          current += "'"
          i++
        } else {
          inSingle = false
        }
      }
      continue
    }
    if (ch === '"') {
      inDouble = true
      current += ch
      continue
    }
    if (ch === "'") {
      inSingle = true
      current += ch
      continue
    }
    if (ch === '[') {
      bracketDepth++
      current += ch
      continue
    }
    if (ch === ']' && bracketDepth > 0) {
      bracketDepth--
      current += ch
      continue
    }
    if (bracketDepth === 0) {
      if (ch === '(') parenDepth++
      else if (ch === ')' && parenDepth > 0) parenDepth--
    }
    if (bracketDepth === 0 && parenDepth === 0 && (ch === ',' || ch === ';' || ch === '&')) {
      if (current.trim()) tokens.push(current.trim())
      current = ''
    } else {
      current += ch
    }
  }
  if (current.trim()) tokens.push(current.trim())

  for (const token of tokens) {
    const t = token.trim()
    if (!t) continue

    if (t.startsWith('"') && t.endsWith('"') && t.length >= 2) {
      segments.push({
        type: 'literal',
        value: t.slice(1, -1).replace(/""/g, '"'),
      })
      continue
    }

    const refMatch = /^(?:(?:'((?:[^']|'')+)'|([A-Za-z0-9_]+))!)?\$?([A-Za-z]+)\$?([0-9]+)$/.exec(t)
    if (refMatch) {
      const sheetName = refMatch[1] ? refMatch[1].replace(/''/g, "'") : refMatch[2]
      const colStr = refMatch[3]
      const rowStr = refMatch[4]
      segments.push({
        type: 'ref',
        value: `${colStr}${rowStr}`,
        ...(sheetName ? { sheet: sheetName } : {}),
      })
      continue
    }

    segments.push({
      type: 'literal',
      value: t,
    })
  }

  return segments
}

/**
 * Backward compatibility parser returning single argument or joined text.
 */
export function parseDtFormula(
  formula: string,
): { type: 'literal'; text: string } | { type: 'ref'; ref: string } | null {
  const segments = parseDtFormulaArgs(formula)
  if (!segments.length) return null
  const first = segments[0]
  if (segments.length === 1 && first && first.type === 'ref') {
    return { type: 'ref', ref: first.value }
  }
  const text = segments.map((s) => s.value).join(' ')
  return { type: 'literal', text }
}

export type DtFormulaMode = { kind: 'zero-arg' } | { kind: 'args'; segments: DtArgSegment[] }

/**
 * Distinguish between zero-argument =DT / =DT() (formula-gen) and parameterized =DT(...) (prompt mode)
 * strictly by parsed call structure. Non-empty parens (even `=DT("")`) stay in `args` mode so empty
 * prompts are reported rather than misclassified as zero-arg formula generation.
 */
export function parseDtFormulaMode(formula: string): DtFormulaMode | null {
  const call = findDtCallBody(formula)
  if (!call) return null
  if (call.bare || call.body.trim() === '') return { kind: 'zero-arg' }
  const segments = parseDtFormulaArgs(formula)
  return { kind: 'args', segments }
}

/**
 * Normalize bare `=DT` into `=DT()` so Univer recognizes the registered function.
 */
export function normalizeDtFormula(formula: string): string {
  const trimmed = formula.trim()
  if (/^=DT$/i.test(trimmed)) return '=DT()'
  return trimmed
}

/**
 * Convert raw AI string output into a typed spreadsheet scalar (number when strictly numeric, else string).
 * Preserves leading-zero IDs/phone numbers (e.g. "0915566043") as strings.
 */
export function parseDtCellResult(raw: string): {
  parsedValue: string | number
  cellType: CellValueType
  isError: boolean
} {
  const trimmed = raw.trim()
  if (/^\[Lỗi(?:\s+AI)?:/i.test(trimmed)) {
    return { parsedValue: trimmed, cellType: CellValueType.STRING, isError: true }
  }
  if (/^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(trimmed)) {
    const num = Number(trimmed)
    if (Number.isFinite(num)) {
      return { parsedValue: num, cellType: CellValueType.NUMBER, isError: false }
    }
  }
  return { parsedValue: trimmed, cellType: CellValueType.STRING, isError: false }
}

function hasBalancedFormulaDelimiters(body: string): boolean {
  let parenDepth = 0
  let braceDepth = 0
  let bracketDepth = 0
  let inDouble = false
  let inSingle = false

  for (let i = 0; i < body.length; i++) {
    const ch = body[i]!
    if (inDouble) {
      if (ch === '"') {
        if (body[i + 1] === '"') i++
        else inDouble = false
      }
      continue
    }
    if (inSingle) {
      if (ch === "'") {
        if (body[i + 1] === "'") i++
        else inSingle = false
      }
      continue
    }
    if (ch === '"') {
      inDouble = true
    } else if (ch === "'") {
      inSingle = true
    } else if (ch === '(') {
      parenDepth++
    } else if (ch === ')') {
      parenDepth--
      if (parenDepth < 0) return false
    } else if (ch === '{') {
      braceDepth++
    } else if (ch === '}') {
      braceDepth--
      if (braceDepth < 0) return false
    } else if (ch === '[') {
      bracketDepth++
    } else if (ch === ']') {
      bracketDepth--
      if (bracketDepth < 0) return false
    }
  }

  return !inDouble && !inSingle && parenDepth === 0 && braceDepth === 0 && bracketDepth === 0
}

function referencesCellAddr(formulaBody: string, targetAddr: string): boolean {
  const match = /^([A-Z]+)([0-9]+)$/i.exec(targetAddr.trim())
  if (!match) return false
  const col = match[1]!.toUpperCase()
  const row = match[2]!
  // Strip quoted strings, foreign sheet prefixes, and structured brackets before scanning A1 refs.
  const stripped = formulaBody
    .replace(/"(?:""|[^"])*"/g, ' ')
    .replace(/(?:'(?:''|[^'])*'|[A-Za-z0-9_]+)!\$?[A-Za-z]+\$?[0-9]+/g, ' ')
  const refRe = new RegExp(`(?<![A-Za-z0-9_])\\$?${col}\\$?${row}(?![A-Za-z0-9_])`, 'i')
  return refRe.test(stripped)
}

export interface ValidateFormulaOptions {
  targetAddr?: string | undefined
  isSupportedFunction?: ((name: string) => boolean) | undefined
}

/**
 * Clean and validate a Gemini formula-generation response.
 * Ensures the returned value is an executable spreadsheet formula starting with `=`,
 * has balanced delimiters, uses supported engine functions, does not self-reference,
 * and is not a recursive `=DT` call.
 */
export function parseGeneratedFormulaResponse(
  raw: string,
  options?: ValidateFormulaOptions,
): { ok: true; formula: string } | { ok: false; error: string } {
  let text = raw.trim()
  if (!text) {
    return { ok: false, error: '[Lỗi: AI không trả về công thức]' }
  }
  if (/^\[Lỗi(?:\s+AI)?:/i.test(text)) {
    return { ok: false, error: text }
  }

  // Strip optional markdown code fences
  if (text.startsWith('```') && text.endsWith('```')) {
    text = text
      .replace(/^```[a-zA-Z]*\n?/, '')
      .replace(/\n?```$/, '')
      .trim()
  }

  // Strip wrapping quotes when Gemini wraps the formula as a quoted literal
  if (
    ((text.startsWith('"') && text.endsWith('"')) ||
      (text.startsWith("'") && text.endsWith("'"))) &&
    text.length >= 3 &&
    text[1] === '='
  ) {
    text = text.slice(1, -1).trim()
  }

  // Extract first line starting with '=' if extra explanation slipped in
  const lines = text
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean)
  const formulaLine = lines.find((l) => l.startsWith('=')) ?? text
  const candidate = formulaLine.trim()

  if (!candidate.startsWith('=') || candidate.length < 2) {
    return { ok: false, error: `[Lỗi: Công thức AI không hợp lệ (${candidate.slice(0, 40)})]` }
  }

  const body = candidate.slice(1).trim()
  if (!body || !hasBalancedFormulaDelimiters(body) || /[+\-*/^&=<>.,;(]$/.test(body)) {
    return {
      ok: false,
      error: `[Lỗi: Cú pháp công thức AI không hợp lệ (${candidate.slice(0, 40)})]`,
    }
  }

  const calledFunctions = extractFunctionNames(candidate)
  if (isDtFormula(candidate) || calledFunctions.includes('DT')) {
    return { ok: false, error: '[Lỗi: AI trả về lại hàm =DT]' }
  }

  if (options?.targetAddr && referencesCellAddr(body, options.targetAddr)) {
    return {
      ok: false,
      error: `[Lỗi: Công thức AI tự tham chiếu ô ${options.targetAddr}]`,
    }
  }

  if (options?.isSupportedFunction) {
    const unsupported = calledFunctions.filter((fn) => !options.isSupportedFunction!(fn))
    if (unsupported.length > 0) {
      return {
        ok: false,
        error: `[Lỗi: Công thức AI dùng hàm không được hỗ trợ (${unsupported.join(', ')})]`,
      }
    }
  }

  return { ok: true, formula: candidate }
}

/**
 * Convert 0-based column index to Excel column letter (0 -> A, 26 -> AA).
 */
export function colIndexToLetter(col: number): string {
  let n = col + 1
  let result = ''
  while (n > 0) {
    const rem = (n - 1) % 26
    result = String.fromCharCode(65 + rem) + result
    n = Math.floor((n - 1) / 26)
  }
  return result || 'A'
}

function isTransientOrErrorValue(val: string): boolean {
  const t = val.trim()
  if (!t) return true
  if (t === DT_LOADING_TEXT || t === DT_FORMULA_LOADING_TEXT) return true
  if (isDtFormula(t)) return true
  if (/^#(NAME\?|REF!|VALUE!|ERROR!|N\/A|DIV\/0!|NUM!|NULL!)$/i.test(t)) return true
  if (/^\[Lỗi(?:\s+AI)?:/i.test(t)) return true
  return false
}

/**
 * Safely extract scalar text from a Univer range.getValue() call.
 */
export function readRangeScalar(range: any): string {
  const val = range?.getValue?.()
  if (val === null || val === undefined) return ''
  if (typeof val === 'object' && 'v' in val) {
    const inner = (val as any).v
    return inner === null || inner === undefined ? '' : String(inner)
  }
  return String(val)
}

function readRangeFormula(range: any): string {
  const raw = typeof range?.getFormula === 'function' ? range.getFormula() : ''
  if (typeof raw === 'string' && raw.trim().startsWith('=')) {
    return raw.trim()
  }
  const val = range?.getValue?.()
  if (val && typeof val === 'object' && typeof (val as any).f === 'string') {
    const f = (val as any).f.trim()
    return f.startsWith('=') ? f : ''
  }
  return ''
}

function describeCellMeta(
  worksheet: any,
  r: number,
  c: number,
  value: string,
  formula?: string,
): string {
  const range = worksheet.getRange(r, c, 1, 1)
  const rawFmt = typeof range?.getNumberFormat === 'function' ? range.getNumberFormat() : ''
  const nf = typeof rawFmt === 'string' && rawFmt !== 'General' ? rawFmt : ''

  let kind = 'text'
  if (/%$/.test(value) || nf.includes('%')) {
    kind = 'percent'
  } else if (/^-?(?:0|[1-9]\d*)(?:[.,]\d+)?$/.test(value)) {
    kind = 'number'
  } else if (/^\d{1,4}[-/]\d{1,2}[-/]\d{1,4}$/.test(value) || /yy|dd/i.test(nf)) {
    kind = 'date'
  }

  const tags: string[] = [kind]
  if (formula && !isDtFormula(formula)) tags.push(`formula: ${formula}`)
  if (nf) tags.push(`fmt: ${nf}`)
  return tags.join(', ')
}

/**
 * Extract populated cell values and non-DT formulas efficiently from either a Univer
 * sparse matrix or bounded getRange scan.
 */
function extractPopulatedSheetCells(worksheet: any): {
  values: Map<string, string>
  formulas: Map<string, string>
  populatedRows: number[]
  maxPopCol: number
} {
  const values = new Map<string, string>()
  const formulas = new Map<string, string>()
  const rowSet = new Set<number>()
  let maxPopCol = -1

  const matrix =
    typeof worksheet.getCellMatrix === 'function'
      ? worksheet.getCellMatrix()
      : typeof worksheet.getSheet === 'function' &&
          typeof worksheet.getSheet()?.getCellMatrix === 'function'
        ? worksheet.getSheet().getCellMatrix()
        : typeof worksheet._worksheet?.getCellMatrix === 'function'
          ? worksheet._worksheet.getCellMatrix()
          : null

  if (matrix && typeof matrix.forValue === 'function') {
    let scannedCount = 0
    matrix.forValue((r: number, c: number, cell: any) => {
      if (scannedCount > 4000 || r > 500) return false
      if (c > 60) return
      const fRaw =
        cell && typeof cell === 'object' && typeof cell.f === 'string' ? cell.f.trim() : ''
      if (fRaw && fRaw.startsWith('=') && !isDtFormula(fRaw)) {
        formulas.set(`${r}:${c}`, fRaw)
        rowSet.add(r)
        if (c > maxPopCol) maxPopCol = c
      }
      const rawVal = cell && typeof cell === 'object' ? cell.v : undefined
      const scalar = rawVal === null || rawVal === undefined ? '' : String(rawVal)
      const clean = scalar.replace(/\s+/g, ' ').trim()
      if (!clean || isTransientOrErrorValue(clean)) return
      values.set(`${r}:${c}`, clean)
      rowSet.add(r)
      if (c > maxPopCol) maxPopCol = c
      scannedCount++
    })
  } else {
    const maxCols = Math.min(
      40,
      typeof worksheet.getMaxColumns === 'function' ? worksheet.getMaxColumns() : 26,
    )
    const maxRows = Math.min(
      250,
      typeof worksheet.getMaxRows === 'function' ? worksheet.getMaxRows() : 100,
    )

    // Try batch range query first to avoid 10,000 separate IPC / getter calls
    const bigRange =
      typeof worksheet.getRange === 'function' ? worksheet.getRange(0, 0, maxRows, maxCols) : null
    const cellDatas = typeof bigRange?.getCellDatas === 'function' ? bigRange.getCellDatas() : null
    const values2D =
      !cellDatas && typeof bigRange?.getValues === 'function' ? bigRange.getValues() : null
    const formulas2D =
      !cellDatas && typeof bigRange?.getFormulas === 'function' ? bigRange.getFormulas() : null

    if (Array.isArray(cellDatas)) {
      for (let r = 0; r < cellDatas.length; r++) {
        const rowData = cellDatas[r]
        if (!Array.isArray(rowData)) continue
        for (let c = 0; c < rowData.length; c++) {
          const cell = rowData[c]
          if (!cell) continue
          const fRaw =
            cell && typeof cell === 'object' && typeof cell.f === 'string' ? cell.f.trim() : ''
          if (fRaw && fRaw.startsWith('=') && !isDtFormula(fRaw)) {
            formulas.set(`${r}:${c}`, fRaw)
            rowSet.add(r)
            if (c > maxPopCol) maxPopCol = c
          }
          const rawVal = cell && typeof cell === 'object' ? cell.v : undefined
          const scalar = rawVal === null || rawVal === undefined ? '' : String(rawVal)
          const clean = scalar.replace(/\s+/g, ' ').trim()
          if (!clean || isTransientOrErrorValue(clean)) continue
          values.set(`${r}:${c}`, clean)
          rowSet.add(r)
          if (c > maxPopCol) maxPopCol = c
        }
      }
    } else if (Array.isArray(values2D)) {
      for (let r = 0; r < values2D.length; r++) {
        const rowData = values2D[r]
        if (!Array.isArray(rowData)) continue
        for (let c = 0; c < rowData.length; c++) {
          const rawVal = rowData[c]
          const fRaw = formulas2D?.[r]?.[c]?.trim?.() ?? ''
          if (fRaw && fRaw.startsWith('=') && !isDtFormula(fRaw)) {
            formulas.set(`${r}:${c}`, fRaw)
            rowSet.add(r)
            if (c > maxPopCol) maxPopCol = c
          }
          const scalar = rawVal === null || rawVal === undefined ? '' : String(rawVal)
          const clean = scalar.replace(/\s+/g, ' ').trim()
          if (!clean || isTransientOrErrorValue(clean)) continue
          values.set(`${r}:${c}`, clean)
          rowSet.add(r)
          if (c > maxPopCol) maxPopCol = c
        }
      }
    } else {
      for (let r = 0; r < maxRows; r++) {
        for (let c = 0; c < maxCols; c++) {
          const range = worksheet.getRange(r, c, 1, 1) ?? worksheet.getRange(r, c)
          const fRaw = readRangeFormula(range)
          if (fRaw && !isDtFormula(fRaw)) {
            formulas.set(`${r}:${c}`, fRaw)
            rowSet.add(r)
            if (c > maxPopCol) maxPopCol = c
          }
          const raw = readRangeScalar(range).replace(/\s+/g, ' ').trim()
          if (!raw || isTransientOrErrorValue(raw)) continue
          values.set(`${r}:${c}`, raw)
          rowSet.add(r)
          if (c > maxPopCol) maxPopCol = c
        }
      }
    }
  }

  const populatedRows = Array.from(rowSet).sort((a, b) => a - b)
  return { values, formulas, populatedRows, maxPopCol }
}

/**
 * Compute a deterministic content hash over relevant sheet values for reactive =DT invalidation.
 * Sibling =DT cells (identified via isLiveDtCell) are excluded unless explicitly referenced so
 * sibling AI completions do not trigger cascading loops.
 */
export function computeFullSheetContextHash(
  worksheet: any,
  row: number,
  col: number,
  formula: string,
  options?: {
    isLiveDtCell?: (r: number, c: number) => boolean
    resolveRefValue?: (sheetName: string | undefined, a1Ref: string) => string
  },
): string {
  const { values, populatedRows, maxPopCol } = extractPopulatedSheetCells(worksheet)
  const parts: string[] = [`target:${row}:${col}`, `formula:${formula.trim()}`]

  for (const r of populatedRows) {
    for (let c = 0; c <= maxPopCol; c++) {
      if (r === row && c === col) continue
      if (options?.isLiveDtCell?.(r, c)) continue
      const v = values.get(`${r}:${c}`)
      if (v) parts.push(`${r}:${c}=${v}`)
    }
  }

  const mode = parseDtFormulaMode(formula)
  if (mode?.kind === 'args' && options?.resolveRefValue) {
    for (const seg of mode.segments) {
      if (seg.type === 'ref') {
        const refVal = options.resolveRefValue(seg.sheet, seg.value)
        parts.push(`ref:${seg.sheet ?? ''}!${seg.value}=${refVal}`)
      }
    }
  }

  // FNV-1a 32-bit hash encoded as hex for compact stable comparison
  const joined = parts.join('\n')
  let hash = 0x811c9dc5
  for (let i = 0; i < joined.length; i++) {
    hash ^= joined.charCodeAt(i)
    hash = Math.imul(hash, 0x01000193)
  }
  return `${(hash >>> 0).toString(16)}:${joined.length}`
}

/**
 * Detect the most likely table header row above `targetRow`.
 */
export function detectHeaderRow(
  worksheet: any,
  targetRow: number,
  targetCol: number,
  maxCols: number,
): number {
  if (targetRow <= 0) return 0

  const scanLimit = Math.min(targetRow, 25)
  let fallbackSingleColHeader: number | null = null

  for (let r = 0; r < scanLimit; r++) {
    let nonEmpty = 0
    let textCount = 0
    let formulaCount = 0
    let hasTarget = false

    for (let c = 0; c < maxCols; c++) {
      const txt = readRangeScalar(worksheet.getRange(r, c, 1, 1)).trim()
      if (!txt || isTransientOrErrorValue(txt)) continue
      if (txt.startsWith('=')) formulaCount++
      if (!/^-?(?:0|[1-9]\d*)(?:[.,]\d+)?$/.test(txt)) textCount++
      nonEmpty++
      if (c === targetCol) hasTarget = true
    }

    // Prefer a real multi-column text header row over single-cell centered banner titles
    if (nonEmpty >= 2 && textCount >= 2 && formulaCount === 0) {
      return r
    }
    if (fallbackSingleColHeader === null && hasTarget && nonEmpty >= 1) {
      fallbackSingleColHeader = r
    }
  }

  return fallbackSingleColHeader ?? 0
}

export interface FullSheetPromptOptions {
  customInstruction?: string | undefined
  explicitRefValues?: string[] | undefined
  isLiveDtCell?: ((r: number, c: number) => boolean) | undefined
  outputMode?: 'value' | 'formula' | undefined
}

/**
 * Build a comprehensive 2D full-sheet prompt containing vertical column values,
 * horizontal row values, titles/banners, column headers, neighbor few-shot rows,
 * and the full populated table grid for =DT / =DT() / =DT(...).
 */
export function buildFullSheetDtPrompt(
  worksheet: any,
  row: number,
  col: number,
  options?: FullSheetPromptOptions,
): { prompt: string; targetHeader: string; hasContext: boolean } {
  const isFormulaMode = options?.outputMode === 'formula'
  const { values, formulas, populatedRows, maxPopCol } = extractPopulatedSheetCells(worksheet)
  const effectiveMaxCols = Math.max(col + 1, maxPopCol + 1, 1)
  const maxCols = Math.min(
    40,
    Math.max(
      effectiveMaxCols,
      typeof worksheet.getMaxColumns === 'function' ? Math.min(40, worksheet.getMaxColumns()) : 26,
    ),
  )
  const headerRow = detectHeaderRow(worksheet, row, col, maxCols)

  const readCleanCell = (r: number, c: number): string => values.get(`${r}:${c}`) ?? ''

  // 1. Collect headers across columns
  const headersByCol = new Map<number, string>()
  const colSet = new Set<number>()
  for (let c = 0; c < Math.max(col + 1, maxPopCol + 1); c++) {
    const hdr = row > headerRow ? readCleanCell(headerRow, c) : ''
    if (hdr) {
      headersByCol.set(c, hdr)
      colSet.add(c)
    } else if (
      c === col ||
      populatedRows.some((r) => values.has(`${r}:${c}`) || formulas.has(`${r}:${c}`))
    ) {
      headersByCol.set(c, `Cột ${colIndexToLetter(c)}`)
      colSet.add(c)
    }
  }
  const populatedCols = Array.from(colSet).sort((a, b) => a - b)

  const targetAddr = `${colIndexToLetter(col)}${row + 1}`
  const targetHeader = headersByCol.get(col) || `Cột ${colIndexToLetter(col)}`

  // Identify primary row-label column (first column with label on the target row or sheet)
  const labelCol = populatedCols[0] ?? 0

  // 2. Collect top banner/title lines above headerRow
  const bannerLines: string[] = []
  for (const r of populatedRows) {
    if (r >= headerRow) break
    const rowItems: string[] = []
    for (const c of populatedCols) {
      const v = readCleanCell(r, c)
      if (v) rowItems.push(v)
    }
    if (rowItems.length > 0) {
      bannerLines.push(`Dòng ${r + 1}: ${rowItems.join(' | ')}`)
    }
  }

  // 3. Collect ALL populated vertical values in target column `col`
  const verticalColumnLines: string[] = []
  let verticalChars = 0
  for (const r of populatedRows) {
    if (r === row || r === headerRow) continue
    const val = readCleanCell(r, col)
    if (!val) continue
    const rowLabel = labelCol !== col ? readCleanCell(r, labelCol) : ''
    const labelSuffix = rowLabel ? ` (${rowLabel})` : ''
    const entry = `- ${colIndexToLetter(col)}${r + 1}${labelSuffix}: ${val}`
    if (verticalChars + entry.length > 2600) break
    verticalColumnLines.push(entry)
    verticalChars += entry.length
  }

  // 4. Collect horizontal current row data (all columns in `row` except `col`)
  const currentRowPairs: string[] = []
  let currentChars = 0
  for (const c of populatedCols) {
    if (c === col) continue
    const val = readCleanCell(row, c)
    const cellFormula = formulas.get(`${row}:${c}`)
    if (!val && !cellFormula) continue
    const label = headersByCol.get(c) || `Cột ${colIndexToLetter(c)}`
    const addr = `${colIndexToLetter(c)}${row + 1}`
    const entry = isFormulaMode
      ? `- ${addr} (${label}) [${describeCellMeta(worksheet, row, c, val, cellFormula)}]: ${val || cellFormula}`
      : `- ${label}: ${val}`
    if (currentChars + entry.length > 2200) break
    currentRowPairs.push(entry)
    currentChars += entry.length
  }

  // 5. Collect neighboring few-shot rows for row-wise pattern tasks
  const firstDataRow = row > headerRow ? headerRow + 1 : 0
  const maxRowsBound =
    populatedRows.length > 0 ? populatedRows[populatedRows.length - 1]! + 1 : row + 1
  const candidateRows: number[] = []
  for (let d = 1; d <= 12; d++) {
    if (row - d >= firstDataRow) candidateRows.push(row - d)
    if (row + d < maxRowsBound) candidateRows.push(row + d)
  }

  const formatRowInputs = (r: number): string => {
    const items: string[] = []
    for (const c of populatedCols) {
      if (c === col) continue
      const v = readCleanCell(r, c)
      if (!v) continue
      const label = headersByCol.get(c) || `Cột ${colIndexToLetter(c)}`
      items.push(
        isFormulaMode ? `${colIndexToLetter(c)}${r + 1} (${label}): ${v}` : `${label}: ${v}`,
      )
      if (items.length >= 10) break
    }
    return items.join(' | ')
  }

  const fewShotRows: Array<{ rowIdx: number; text: string }> = []
  let fewShotChars = 0
  for (const r of candidateRows) {
    const inputs = formatRowInputs(r)
    const targetVal = readCleanCell(r, col)
    const targetExFormula = formulas.get(`${r}:${col}`)
    if (!inputs || (!targetVal && !targetExFormula)) continue
    if (fewShotRows.length >= 6) break
    const exampleOutcome =
      isFormulaMode && targetExFormula
        ? `${colIndexToLetter(col)}${r + 1} công thức ${targetExFormula}${targetVal ? ` (kq: ${targetVal})` : ''}`
        : `${targetHeader}: ${targetVal}`
    const line = `Dòng ${r + 1}: [${inputs}] => ${exampleOutcome}`
    if (fewShotChars + line.length <= 2400) {
      fewShotRows.push({ rowIdx: r, text: line })
      fewShotChars += line.length
    }
  }
  fewShotRows.sort((a, b) => a.rowIdx - b.rowIdx)

  // 6. Build full sparse 2D table snapshot (captures titles, data rows, notes, bottom footnotes, cross-column totals)
  const fullGridLines: string[] = []
  let fullGridChars = 0
  const maxGridBudget = 7500
  const allRowsToRender = Array.from(new Set([...populatedRows, row])).sort((a, b) => a - b)

  for (const r of allRowsToRender) {
    const cellsInRow: string[] = []
    for (const c of populatedCols) {
      if (r === row && c === col) {
        cellsInRow.push(`${colIndexToLetter(c)}${r + 1}=<CẦN ĐIỀN>`)
        continue
      }
      const v = readCleanCell(r, c)
      if (!v) continue
      cellsInRow.push(`${colIndexToLetter(c)}${r + 1}=${v}`)
    }
    if (cellsInRow.length === 0) continue
    const rowTag =
      r === headerRow && row > headerRow ? ' [TIÊU ĐỀ]' : r === row ? ' [DÒNG MỤC TIÊU]' : ''
    const line = `Dòng ${r + 1}${rowTag}: ${cellsInRow.join(' | ')}`
    if (fullGridChars + line.length > maxGridBudget) {
      fullGridLines.push('... (các dòng còn lại được rút gọn)')
      break
    }
    fullGridLines.push(line)
    fullGridChars += line.length
  }

  const tableStructure = populatedCols
    .map((c) => `${colIndexToLetter(c)} (${headersByCol.get(c) ?? colIndexToLetter(c)})`)
    .slice(0, 30)
    .join(' | ')

  const sheetHasAnyOtherData =
    values.size > (values.has(`${row}:${col}`) ? 1 : 0) ||
    currentRowPairs.length > 0 ||
    verticalColumnLines.length > 0 ||
    bannerLines.length > 0 ||
    fewShotRows.length > 0

  const customInstr = options?.customInstruction?.trim()
  const sheetName = typeof worksheet.getName === 'function' ? worksheet.getName() : 'Sheet1'

  const sections: string[] = [
    isFormulaMode
      ? customInstr
        ? `Ô mục tiêu cần sinh công thức: ${targetAddr} (Hàng ${row + 1}, Cột ${colIndexToLetter(col)}, Tiêu đề cột: "${targetHeader}").\nYêu cầu người dùng từ hàm =DT(...): "${customInstr}".\nHãy phân tích đầy đủ yêu cầu trên kết hợp với tiêu đề các cột, nhãn mô tả cùng hàng ${row + 1}, kiểu/định dạng các ô lân cận, dữ liệu theo cột dọc ${colIndexToLetter(col)} và quy luật toàn bảng tính để chuyển đổi thành DUY NHẤT một công thức Excel hợp lệ bắt đầu bằng '=' cho ô ${targetAddr}.\nQuy tắc bắt buộc:\n+ Chỉ trả về duy nhất chuỗi công thức bắt đầu bằng dấu '=', không thêm bất kỳ văn bản giải thích nào, không bọc trong markdown code block.\n+ Phân tích đầy đủ tất cả các điều kiện lọc logic trong yêu cầu (ví dụ: 'người dân tộc' có nghĩa là cột Dân tộc khác 'Kinh' -> '<>Kinh'; 'tên Thịnh' -> '*Thịnh*'; 'nam' -> 'Nam').\n+ Luôn sử dụng hàm đa điều kiện (COUNTIFS, SUMIFS, AVERAGEIFS, IF kết hợp AND/OR,...) để công thức có tính mở rộng khi bảng tính thay đổi.\n+ Khóa dòng dữ liệu bằng dấu $ chính xác theo phạm vi bảng (ví dụ: D$7:D$50).\n+ Dùng tên hàm Excel tiếng Anh chuẩn, dấu phẩy ',' ngăn cách tham số, không tự tham chiếu ô ${targetAddr}, không dùng hàm =DT.`
        : `Ô mục tiêu cần sinh công thức: ${targetAddr} (Hàng ${row + 1}, Cột ${colIndexToLetter(col)}, Tiêu đề cột: "${targetHeader}").\nHãy phân tích tiêu đề các cột, nhãn mô tả cùng hàng ${row + 1}, kiểu/định dạng các ô lân cận, dữ liệu theo cột dọc ${colIndexToLetter(col)} và quy luật toàn bảng tính để suy luận DUY NHẤT một công thức Excel hợp lệ bắt đầu bằng '=' cho ô ${targetAddr}.\nQuy tắc bắt buộc:\n+ Chỉ trả về duy nhất chuỗi công thức bắt đầu bằng dấu '=', không thêm bất kỳ văn bản giải thích nào, không bọc trong markdown code block.\n+ Phân tích đầy đủ tất cả các điều kiện lọc logic trong yêu cầu/nhãn ô (ví dụ: 'người dân tộc' có nghĩa là cột Dân tộc khác 'Kinh' -> '<>Kinh'; 'tên Thịnh' -> '*Thịnh*'; 'nam' -> 'Nam').\n+ Luôn sử dụng hàm đa điều kiện (COUNTIFS, SUMIFS, AVERAGEIFS, IF kết hợp AND/OR,...) để công thức có tính mở rộng khi bảng tính thay đổi.\n+ Khóa dòng dữ liệu bằng dấu $ chính xác theo phạm vi bảng (ví dụ: D$7:D$50).\n+ Dùng tên hàm Excel tiếng Anh chuẩn, dấu phẩy ',' ngăn cách tham số, không tự tham chiếu ô ${targetAddr}, không dùng hàm =DT.`
      : customInstr
        ? `Thực hiện yêu cầu cho ô ${targetAddr} (cột "${targetHeader}"): "${customInstr}". Hãy đọc hiểu TOÀN BỘ bảng tính bên dưới (cả cột dọc ${colIndexToLetter(col)}, hàng ngang ${row + 1}, tiêu đề và ghi chú) để đưa ra kết quả chính xác nhất. Chỉ trả về giá trị cần điền vào ô, không giải thích thêm.`
        : `Dựa vào dữ liệu của dòng hiện tại và quy luật của bảng tính, hãy đóng vai trò chuyên gia để tạo kết quả chính xác nhất cho cột ${targetHeader}. Chỉ trả về giá trị cần điền vào ô, không giải thích thêm.\nĐồng thời hãy đọc hiểu TOÀN BỘ bảng tính (cả theo cột dọc ${colIndexToLetter(col)}, hàng ngang ${row + 1}, tiêu đề, các dòng dữ liệu và ghi chú nếu có) để tự suy luận ô ${targetAddr} cần điền nội dung gì (có thể là tính tổng, trung bình, đếm, nhận xét, phân loại, trích xuất hay bất kỳ nội dung phù hợp nào theo ngữ cảnh bảng).`,
  ]

  if (options?.explicitRefValues && options.explicitRefValues.length > 0) {
    sections.push(`[Giá trị từ ô tham chiếu]:\n${options.explicitRefValues.join('\n')}`)
  }

  if (bannerLines.length > 0) {
    sections.push(
      `[Tiêu đề / Thông tin chung của trang tính "${sheetName}"]:\n${bannerLines.join('\n')}`,
    )
  }

  if (tableStructure) {
    sections.push(`[Cấu trúc bảng tính]:\n${tableStructure}`)
  }

  if (currentRowPairs.length > 0) {
    sections.push(
      isFormulaMode
        ? `[Vị trí & các ô cùng hàng hiện tại (Hàng ${row + 1} - Ô đích: ${targetAddr})]:\n${currentRowPairs.join('\n')}`
        : `[Dữ liệu dòng hiện tại (Dòng ${row + 1})]:\n${currentRowPairs.join('\n')}`,
    )
  }

  if (verticalColumnLines.length > 0) {
    sections.push(
      `[Toàn bộ dữ liệu cùng cột ${colIndexToLetter(col)} ("${targetHeader}")]:\n${verticalColumnLines.join('\n')}`,
    )
  }

  if (fewShotRows.length > 0) {
    sections.push(
      `[Các dòng ví dụ lân cận (Quy luật tham chiếu)]:\n${fewShotRows.map((x) => x.text).join('\n')}`,
    )
  }

  if (fullGridLines.length > 0) {
    sections.push(`[Toàn bộ bảng tính ("${sheetName}")]:\n${fullGridLines.join('\n')}`)
  } else {
    sections.push(`[Vị trí ô cần điền]: ${targetAddr}, cột "${targetHeader}".`)
  }

  return {
    prompt: sections.join('\n\n'),
    targetHeader,
    hasContext: sheetHasAnyOtherData || Boolean(customInstr),
  }
}

/**
 * Build formula-generation context prompt for zero-arg =DT / =DT().
 */
export function buildFormulaGenerationPrompt(
  worksheet: any,
  row: number,
  col: number,
  options?: Omit<FullSheetPromptOptions, 'outputMode'>,
): { prompt: string; targetHeader: string; hasContext: boolean } {
  return buildFullSheetDtPrompt(worksheet, row, col, {
    ...options,
    outputMode: 'formula',
  })
}

/**
 * Backward-compatible alias for buildFullSheetDtPrompt.
 */
export function buildHeaderDrivenDtPrompt(
  worksheet: any,
  row: number,
  col: number,
  options?: FullSheetPromptOptions,
): { prompt: string; targetHeader: string; hasContext: boolean } {
  return buildFullSheetDtPrompt(worksheet, row, col, options)
}

/**
 * Build the Gemini prompt for either mode:
 * - `zero-arg` (`=DT` or `=DT()`): `'formula-gen'` mode generating an executable Excel formula.
 * - `args` (`=DT("...")`, `=DT(A2)`, ...): `'prompt'` mode executing the user request and
 *   returning a typed result directly into the cell while preserving its `=DT(...)` formula.
 */
export function prepareDtEvaluationPrompt(
  worksheet: any,
  row: number,
  col: number,
  formula: string,
  options?: {
    resolveSheetByName?: (name: string) => any
    isLiveDtCell?: (r: number, c: number) => boolean
  },
): { prompt: string; kind: 'formula-gen' | 'prompt'; error?: string } {
  const mode = parseDtFormulaMode(formula)
  if (!mode) {
    return { prompt: '', kind: 'formula-gen', error: '[Lỗi: Công thức =DT không hợp lệ]' }
  }

  if (mode.kind === 'zero-arg') {
    const built = buildFormulaGenerationPrompt(worksheet, row, col, {
      isLiveDtCell: options?.isLiveDtCell,
    })
    if (!built.hasContext) {
      return {
        prompt: '',
        kind: 'formula-gen',
        error: '[Lỗi: Bảng tính chưa có dữ liệu ngữ cảnh để tạo công thức cho =DT]',
      }
    }
    return { prompt: built.prompt, kind: 'formula-gen' }
  }

  const literalParts: string[] = []
  const explicitRefs: string[] = []
  let hasExplicitRef = false

  for (const seg of mode.segments) {
    if (seg.type === 'literal') {
      literalParts.push(seg.value)
    } else if (seg.type === 'ref') {
      hasExplicitRef = true
      const targetSheet =
        seg.sheet && options?.resolveSheetByName
          ? (options.resolveSheetByName(seg.sheet) ?? worksheet)
          : worksheet
      const coords = parseA1Reference(seg.value)
      const prefix = seg.sheet ? `${seg.sheet}!${seg.value}` : seg.value
      if (coords) {
        const val = readRangeScalar(targetSheet.getRange(coords.row, coords.col, 1, 1)).trim()
        if (val) {
          explicitRefs.push(`${prefix}: ${val}`)
          literalParts.push(`${prefix} (${val})`)
        } else {
          explicitRefs.push(prefix)
          literalParts.push(prefix)
        }
      } else {
        explicitRefs.push(prefix)
        literalParts.push(prefix)
      }
    }
  }

  const singleLiteralVerbatim =
    mode.segments.length === 1 && mode.segments[0]?.type === 'literal'
      ? mode.segments[0].value
      : null
  const instruction =
    singleLiteralVerbatim !== null
      ? singleLiteralVerbatim.trim()
        ? singleLiteralVerbatim
        : ''
      : literalParts.join(', ').trim()

  if (!instruction && !hasExplicitRef) {
    return {
      prompt: '',
      kind: 'prompt',
      error: '[Lỗi: Công thức =DT("...") chưa có nội dung yêu cầu]',
    }
  }

  const built = buildFullSheetDtPrompt(worksheet, row, col, {
    customInstruction: instruction || undefined,
    explicitRefValues: explicitRefs.length > 0 ? explicitRefs : undefined,
    isLiveDtCell: options?.isLiveDtCell,
    outputMode: 'value',
  })

  return { prompt: built.prompt, kind: 'prompt' }
}

/**
 * Scan a worksheet for cells containing =DT, =DT(), or =DT(...) formulas.
 */
export function scanWorksheetDtCells(
  worksheet: any,
): Array<{ row: number; col: number; formula: string }> {
  const found: Array<{ row: number; col: number; formula: string }> = []
  const matrix =
    typeof worksheet.getCellMatrix === 'function'
      ? worksheet.getCellMatrix()
      : typeof worksheet.getSheet === 'function' &&
          typeof worksheet.getSheet()?.getCellMatrix === 'function'
        ? worksheet.getSheet().getCellMatrix()
        : null

  if (matrix && typeof matrix.forValue === 'function') {
    matrix.forValue((r: number, c: number, cell: any) => {
      if (!cell || typeof cell !== 'object') return
      const candidate =
        typeof cell.f === 'string' ? cell.f : typeof cell.v === 'string' ? cell.v : ''
      if (candidate && isDtFormula(candidate)) {
        found.push({ row: r, col: c, formula: candidate.trim() })
      }
    })
    return found
  }

  const maxRows = Math.min(
    250,
    typeof worksheet.getMaxRows === 'function' ? worksheet.getMaxRows() : 100,
  )
  const maxCols = Math.min(
    40,
    typeof worksheet.getMaxColumns === 'function' ? worksheet.getMaxColumns() : 26,
  )
  for (let r = 0; r < maxRows; r++) {
    for (let c = 0; c < maxCols; c++) {
      const range = worksheet.getRange(r, c, 1, 1)
      const f = typeof range.getFormula === 'function' ? range.getFormula() : ''
      const candidate = f || readRangeScalar(range)
      if (candidate && isDtFormula(candidate)) {
        found.push({ row: r, col: c, formula: candidate.trim() })
      }
    }
  }
  return found
}

/**
 * Install the DT custom formula into Univer's formula engine, protect live display
 * via SheetInterceptorService, and track reactive whole-sheet dependencies.
 */
export function installDtFunction(runtime: UniverRuntime): { dispose(): void } {
  const releaseUndoHook = acquireDtUndoPrototypeHook()

  const liveCells = new Map<string, LiveDtCellEntry>()
  const internalWritingCells = new Set<string>()
  const preDtCellSnapshots = new Map<string, Record<string, any>>()
  const discoveredSheets = new Set<string>()
  let debounceTimer: ReturnType<typeof setTimeout> | null = null
  const dirtySheets = new Set<string>()
  let undoRedoDepth = 0
  let disposed = false
  const dtQueue = createConcurrencyQueue(MAX_CONCURRENT_GEMINI_REQUESTS)
  const abortController = new AbortController()

  const makeKey = (sheetId: string, row: number, col: number) => `${sheetId}:${row}:${col}`

  const injector = (runtime.univer as any)?.__getInjector?.()
  let commandService: ICommandService | null = null
  try {
    const resolved = injector?.get?.(ICommandService)
    if (resolved && typeof resolved.beforeCommandExecuted === 'function') {
      commandService = resolved
    }
  } catch {
    commandService = null
  }

  const cancelPendingReactiveRefresh = () => {
    if (debounceTimer) {
      clearTimeout(debounceTimer)
      debounceTimer = null
    }
    dirtySheets.clear()
  }

  const isUndoRedoEvent = (event?: any, explicitOptions?: any): boolean => {
    if (undoRedoDepth > 0) return true
    const id = event?.id
    if (id === UNDO_COMMAND_ID || id === REDO_COMMAND_ID) return true
    const trigger = event?.params?.trigger
    if (trigger === UNDO_COMMAND_ID || trigger === REDO_COMMAND_ID) return true
    const opts = explicitOptions ?? event?.options
    if (opts?.fromUndoRedo) return true
    const stack = (commandService as any)?._commandExecutionStack
    if (
      Array.isArray(stack) &&
      stack.some((item: any) => item?.id === UNDO_COMMAND_ID || item?.id === REDO_COMMAND_ID)
    ) {
      return true
    }
    return false
  }

  const cellHasDtFormula = (cell: any): boolean => {
    if (!cell || typeof cell !== 'object') return false
    const candidate =
      typeof cell.f === 'string' ? cell.f : typeof cell.v === 'string' ? cell.v : undefined
    return Boolean(candidate && isDtFormula(candidate))
  }

  const captureCellSnapshot = (worksheet: any, row: number, col: number): Record<string, any> => {
    try {
      const matrixCell =
        worksheet?._worksheet?.getCellMatrix?.()?.getValue?.(row, col) ??
        worksheet?.getCellMatrix?.()?.getValue?.(row, col) ??
        worksheet?.getRange?.(row, col, 1, 1)?.getCellData?.()
      if (matrixCell && typeof matrixCell === 'object') {
        const cloned = JSON.parse(JSON.stringify(matrixCell))
        return {
          f: cloned.f ?? null,
          si: cloned.si ?? null,
          p: cloned.p ?? null,
          v: cloned.v ?? null,
          t: cloned.t ?? null,
          s: cloned.s ?? null,
          custom: cloned.custom ?? null,
        }
      }
      const range = worksheet?.getRange?.(row, col, 1, 1)
      const f = typeof range?.getFormula === 'function' ? range.getFormula() : ''
      const rawVal = typeof range?.getValue === 'function' ? range.getValue() : undefined
      const v = rawVal && typeof rawVal === 'object' && 'v' in rawVal ? (rawVal as any).v : rawVal
      return {
        f: f ? f : null,
        si: null,
        p: null,
        v: v !== undefined && v !== '' ? v : null,
        t: null,
        s: null,
        custom: null,
      }
    } catch {
      return { f: null, si: null, p: null, v: null, t: null, s: null, custom: null }
    }
  }

  const getUndoRedoStacks = (
    worksheet: any,
    preferredService?: any,
  ): {
    service: any
    unitId: string
    undoStack: any[]
    redoStack: any[] | null
  } | null => {
    try {
      const service = preferredService ?? injector?.get?.(IUndoRedoService)
      if (!service) return null
      let unitId: string | undefined =
        runtime.univerAPI.getActiveWorkbook()?.getId?.() ??
        worksheet?.getWorkbook?.()?.getUnitId?.() ??
        worksheet?._workbook?.getUnitId?.()
      if (!unitId && service._undoStacks instanceof Map) {
        for (const k of service._undoStacks.keys()) {
          if (typeof k === 'string' && !k.startsWith('__')) {
            unitId = k
            break
          }
        }
      }
      if (!unitId) return null
      const undoStack: any[] | null =
        typeof service._getUndoStack === 'function'
          ? service._getUndoStack(unitId, true)
          : service._undoStacks instanceof Map
            ? (service._undoStacks.get(unitId) ?? null)
            : null
      const redoStack: any[] | null =
        typeof service._getRedoStack === 'function'
          ? service._getRedoStack(unitId, false)
          : service._redoStacks instanceof Map
            ? (service._redoStacks.get(unitId) ?? null)
            : null
      if (!Array.isArray(undoStack)) return null
      return {
        service,
        unitId,
        undoStack,
        redoStack: Array.isArray(redoStack) ? redoStack : null,
      }
    } catch {
      return null
    }
  }

  const mutationTouchesCell = (
    mutations: any[] | undefined,
    sheetId: string,
    row: number,
    col: number,
  ): boolean => {
    if (!Array.isArray(mutations)) return false
    return mutations.some(
      (m) =>
        m?.id === SET_RANGE_VALUES_MUTATION &&
        (!m.params?.subUnitId || m.params.subUnitId === sheetId) &&
        m.params?.cellValue?.[row] &&
        col in m.params.cellValue[row],
    )
  }

  const itemOnlyTouchesSingleCell = (
    item: any,
    sheetId: string,
    row: number,
    col: number,
  ): boolean => {
    const mutations = [...(item?.undoMutations ?? []), ...(item?.redoMutations ?? [])]
    let found = false
    for (const m of mutations) {
      if (m?.id !== SET_RANGE_VALUES_MUTATION) continue
      if (m.params?.subUnitId && m.params.subUnitId !== sheetId) return false
      const cv = m.params?.cellValue
      if (!cv || typeof cv !== 'object') continue
      const rowKeys = Object.keys(cv)
      if (rowKeys.length !== 1 || Number(rowKeys[0]) !== row) return false
      const colKeys = Object.keys(cv[row] ?? {})
      if (colKeys.length !== 1 || Number(colKeys[0]) !== col) return false
      found = true
    }
    return found
  }

  const coalesceDtUndoHistory = (
    worksheet: any,
    sheetId: string,
    row: number,
    col: number,
    payload: { f: string; v?: string | number | null; t?: CellValueType | null },
    capture: InternalDtWriteCapture,
    depthBefore: number,
  ) => {
    const key = makeKey(sheetId, row, col)
    const stacks = getUndoRedoStacks(worksheet, capture.service)
    if (!stacks) {
      if (!isDtFormula(payload.f ?? '')) {
        preDtCellSnapshots.delete(key)
      }
      return
    }

    const { service, undoStack } = stacks
    let aiUndoItem = capture.capturedItem
    if (!aiUndoItem && undoStack.length > depthBefore) {
      aiUndoItem = undoStack.pop()
    }

    // Extract the redo cell representation produced for the AI output
    let newRedoCell: Record<string, any> = {
      f: payload.f,
      v: payload.v ?? null,
      t: payload.t ?? null,
      si: null,
      p: null,
    }
    if (Array.isArray(aiUndoItem?.redoMutations)) {
      for (const m of aiUndoItem.redoMutations) {
        if (
          m?.id === SET_RANGE_VALUES_MUTATION &&
          (!m.params?.subUnitId || m.params.subUnitId === sheetId) &&
          m.params?.cellValue?.[row]?.[col] !== undefined
        ) {
          newRedoCell = JSON.parse(JSON.stringify(m.params.cellValue[row][col]))
          break
        }
      }
    }

    // Locate the user's =DT entry undo item on the stack (from newest to oldest)
    let targetIdx = -1
    for (let i = undoStack.length - 1; i >= 0; i--) {
      const candidate = undoStack[i]
      if (
        mutationTouchesCell(candidate?.redoMutations, sheetId, row, col) ||
        mutationTouchesCell(candidate?.undoMutations, sheetId, row, col)
      ) {
        targetIdx = i
        break
      }
    }

    if (targetIdx >= 0) {
      const userDtItem = undoStack[targetIdx]

      // 1. Update redoMutations so Redo applies the final AI result/formula directly
      if (Array.isArray(userDtItem.redoMutations)) {
        for (const m of userDtItem.redoMutations) {
          if (
            m?.id === SET_RANGE_VALUES_MUTATION &&
            (!m.params?.subUnitId || m.params.subUnitId === sheetId) &&
            m.params?.cellValue?.[row] &&
            col in m.params.cellValue[row]
          ) {
            m.params.cellValue[row][col] = newRedoCell
          }
        }
      }

      // 2. Ensure undoMutations restores the original pre-=DT value (never an intermediate =DT string)
      if (Array.isArray(userDtItem.undoMutations)) {
        for (const m of userDtItem.undoMutations) {
          if (
            m?.id === SET_RANGE_VALUES_MUTATION &&
            (!m.params?.subUnitId || m.params.subUnitId === sheetId) &&
            m.params?.cellValue?.[row] &&
            col in m.params.cellValue[row]
          ) {
            const existingUndoCell = m.params.cellValue[row][col]
            if (cellHasDtFormula(existingUndoCell)) {
              const fallbackSnapshot = preDtCellSnapshots.get(key) ?? {
                f: null,
                si: null,
                p: null,
                v: null,
                t: null,
                s: null,
                custom: null,
              }
              m.params.cellValue[row][col] = JSON.parse(JSON.stringify(fallbackSnapshot))
            } else if (!preDtCellSnapshots.has(key) && existingUndoCell) {
              preDtCellSnapshots.set(key, JSON.parse(JSON.stringify(existingUndoCell)))
            }
          }
        }
      }

      // Collapse any older adjacent single-cell =DT undo item for the same cell
      for (let i = targetIdx - 1; i >= 0; i--) {
        const older = undoStack[i]
        if (!itemOnlyTouchesSingleCell(older, sheetId, row, col)) break
        const olderRedoCell = older.redoMutations?.find(
          (m: any) => m?.id === SET_RANGE_VALUES_MUTATION,
        )?.params?.cellValue?.[row]?.[col]
        if (!cellHasDtFormula(olderRedoCell)) break
        const olderUndoCell = older.undoMutations?.find(
          (m: any) => m?.id === SET_RANGE_VALUES_MUTATION,
        )?.params?.cellValue?.[row]?.[col]
        if (olderUndoCell && !cellHasDtFormula(olderUndoCell)) {
          for (const m of userDtItem.undoMutations ?? []) {
            if (
              m?.id === SET_RANGE_VALUES_MUTATION &&
              (!m.params?.subUnitId || m.params.subUnitId === sheetId) &&
              m.params?.cellValue?.[row] &&
              col in m.params.cellValue[row]
            ) {
              m.params.cellValue[row][col] = JSON.parse(JSON.stringify(olderUndoCell))
            }
          }
        }
        undoStack.splice(i, 1)
        targetIdx -= 1
      }
    } else if (aiUndoItem && preDtCellSnapshots.has(key)) {
      // Fallback: if no prior user item was on stack, rewrite aiUndoItem's undo target to pre-=DT state
      const preSnapshot = preDtCellSnapshots.get(key)!
      if (Array.isArray(aiUndoItem.undoMutations)) {
        for (const m of aiUndoItem.undoMutations) {
          if (
            m?.id === SET_RANGE_VALUES_MUTATION &&
            (!m.params?.subUnitId || m.params.subUnitId === sheetId) &&
            m.params?.cellValue?.[row] &&
            col in m.params.cellValue[row]
          ) {
            m.params.cellValue[row][col] = JSON.parse(JSON.stringify(preSnapshot))
          }
        }
      }
      undoStack.push(aiUndoItem)
    }

    if (!isDtFormula(payload.f ?? '')) {
      preDtCellSnapshots.delete(key)
    }

    service._updateStatus?.()
  }

  const lookupLiveCell: DtLiveLookup = (sheetId, row, col) => {
    if (!sheetId || row == null || col == null) return undefined
    const entry = liveCells.get(makeKey(sheetId, row, col))
    if (!entry) return undefined
    if (entry.status === 'loading') return entry.loadingText ?? DT_LOADING_TEXT
    if (entry.status === 'error') return entry.rawResult
    return entry.parsedValue
  }

  // 1. Register DtFunction in Univer's IFunctionService and syntax description in IDescriptionService
  const functionService = runtime.univer.__getInjector().get(IFunctionService)
  const dtExecutor = new DtFunction('DT', lookupLiveCell)
  functionService.registerExecutors(dtExecutor)

  let descriptionDisposable: { dispose(): void } | null = null
  try {
    const descriptionService = runtime.univer.__getInjector().get(IDescriptionService)
    if (descriptionService && typeof descriptionService.registerDescriptions === 'function') {
      descriptionDisposable = descriptionService.registerDescriptions([DT_FUNCTION_INFO])
    }
  } catch {
    descriptionDisposable = null
  }

  // 2. Keep display synced with live AI values above formula-cached-fallback (priority 9997)
  const interceptorService = runtime.univer.__getInjector().get(SheetInterceptorService)
  const interceptorDisposable = interceptorService.intercept(INTERCEPTOR_POINT.CELL_CONTENT, {
    priority: 9998,
    handler: (cell, location, next) => {
      const key = makeKey(location.subUnitId, location.row, location.col)
      const entry = liveCells.get(key)
      if (!entry) return next(cell)
      const rawFormula = location.rawData?.f
      if (typeof rawFormula === 'string' && !isDtFormula(rawFormula)) {
        return next(cell)
      }
      if (entry.status === 'loading') {
        return next({
          ...cell,
          v: entry.loadingText ?? DT_LOADING_TEXT,
          t: CellValueType.STRING,
        })
      }
      return next({
        ...cell,
        v: entry.parsedValue,
        t: entry.cellType,
      })
    },
  })

  const writeCellSafely = (
    worksheet: any,
    sheetId: string,
    row: number,
    col: number,
    payload: { f: string; v?: string | number | null; t?: CellValueType | null },
  ) => {
    const key = makeKey(sheetId, row, col)
    const stacksBefore = getUndoRedoStacks(worksheet)
    const depthBefore = stacksBefore ? stacksBefore.undoStack.length : 0
    const capture: InternalDtWriteCapture = { capturedItem: null, service: null }

    internalWritingCells.add(key)
    activeDtWriteCapture = capture
    try {
      try {
        worksheet.getRange(row, col, 1, 1).setValue(payload as any)
      } finally {
        activeDtWriteCapture = null
      }
      coalesceDtUndoHistory(worksheet, sheetId, row, col, payload, capture, depthBefore)
    } finally {
      activeDtWriteCapture = null
      internalWritingCells.delete(key)
    }
  }

  const getContextHash = (
    worksheet: any,
    sheetId: string,
    row: number,
    col: number,
    formula: string,
  ) =>
    computeFullSheetContextHash(worksheet, row, col, formula, {
      isLiveDtCell: (r, c) => liveCells.has(makeKey(sheetId, r, c)),
      resolveRefValue: (targetSheetName, a1Ref) => {
        const wb = runtime.univerAPI.getActiveWorkbook()
        const targetSheet = targetSheetName
          ? (wb?.getSheetByName(targetSheetName) ?? worksheet)
          : worksheet
        const coords = parseA1Reference(a1Ref)
        if (!coords) return ''
        return readRangeScalar(targetSheet.getRange(coords.row, coords.col, 1, 1)).trim()
      },
    })

  const evaluateDtCell = async (
    worksheet: any,
    row: number,
    col: number,
    rawFormula: string,
  ): Promise<void> => {
    if (disposed) return
    const sheetId: string = worksheet.getSheetId()
    const key = makeKey(sheetId, row, col)
    const effectiveFormula = normalizeDtFormula(rawFormula)
    const existing = liveCells.get(key)
    const contextHash = getContextHash(worksheet, sheetId, row, col, effectiveFormula)
    if (
      existing &&
      existing.status === 'loading' &&
      existing.formula === effectiveFormula &&
      existing.contextHash === contextHash
    ) {
      return
    }
    const generation = (existing?.generation ?? 0) + 1

    const prepared = prepareDtEvaluationPrompt(worksheet, row, col, effectiveFormula, {
      resolveSheetByName: (name) => runtime.univerAPI.getActiveWorkbook()?.getSheetByName(name),
      isLiveDtCell: (r, c) => liveCells.has(makeKey(sheetId, r, c)),
    })

    const isFormulaMode = prepared.kind === 'formula-gen'
    const loadingText = isFormulaMode ? DT_FORMULA_LOADING_TEXT : DT_LOADING_TEXT
    const targetAddr = `${colIndexToLetter(col)}${row + 1}`

    let resolvePending!: (val: string | number) => void
    const pendingPromise = new Promise<string | number>((resolve) => {
      resolvePending = resolve
    })

    const entry: LiveDtCellEntry = {
      sheetId,
      row,
      col,
      formula: effectiveFormula,
      contextHash,
      rawResult: existing?.rawResult ?? loadingText,
      parsedValue: loadingText,
      cellType: CellValueType.STRING,
      status: 'loading',
      generation,
      loadingText,
      pendingPromise,
    }
    liveCells.set(key, entry)

    try {
      if (prepared.error !== undefined) {
        const errMsg = prepared.error
        await Promise.resolve()
        if (disposed) {
          resolvePending(loadingText)
          return
        }
        const currentAfterTick = liveCells.get(key)
        if (!currentAfterTick || currentAfterTick.generation !== generation) {
          resolvePending(currentAfterTick?.parsedValue ?? errMsg)
          return
        }
        currentAfterTick.status = errMsg ? 'error' : 'ready'
        currentAfterTick.rawResult = errMsg
        currentAfterTick.parsedValue = errMsg
        currentAfterTick.cellType = CellValueType.STRING
        currentAfterTick.pendingPromise = null
        writeCellSafely(worksheet, sheetId, row, col, {
          f: effectiveFormula,
          v: errMsg,
          t: CellValueType.STRING,
        })
        resolvePending(errMsg)
        return
      }

      const aiResponse = await callGeminiForPrompt(prepared.prompt, {
        enqueue: dtQueue,
        signal: abortController.signal,
        systemPrompt: isFormulaMode ? DT_FORMULA_GEN_SYSTEM_PROMPT : DT_VALUE_SYSTEM_PROMPT,
      }).catch(() => '')
      if (disposed) {
        resolvePending(loadingText)
        return
      }

      const current = liveCells.get(key)
      if (!current || current.generation !== generation) {
        resolvePending(current?.parsedValue ?? aiResponse)
        return
      }

      if (isFormulaMode) {
        const isSupportedFunction =
          typeof functionService?.hasExecutor === 'function' && functionService.hasExecutor('SUM')
            ? (name: string) => functionService.hasExecutor(name)
            : undefined
        const parsedFormula = parseGeneratedFormulaResponse(aiResponse, {
          targetAddr,
          isSupportedFunction,
        })
        if (!parsedFormula.ok) {
          current.status = 'error'
          current.rawResult = parsedFormula.error
          current.parsedValue = parsedFormula.error
          current.cellType = CellValueType.STRING
          current.pendingPromise = null
          writeCellSafely(worksheet, sheetId, row, col, {
            f: effectiveFormula,
            v: parsedFormula.error,
            t: CellValueType.STRING,
          })
          resolvePending(parsedFormula.error)
          return
        }

        // Replace =DT / =DT() with the validated spreadsheet formula and recalculate outside the formula cycle
        liveCells.delete(key)
        writeCellSafely(worksheet, sheetId, row, col, {
          f: parsedFormula.formula,
          v: null,
          t: null,
        })
        try {
          runtime.univerAPI.getFormula?.()?.executeCalculation?.()
        } catch {
          // Ignore if formula calculation facade is unavailable (e.g. unit mocks)
        }
        resolvePending(parsedFormula.formula)
        return
      }

      // Prompt mode (=DT("...")): keep the cell's =DT(...) formula and store typed AI result
      const { parsedValue, cellType, isError } = parseDtCellResult(aiResponse)
      current.status = isError ? 'error' : 'ready'
      current.rawResult = aiResponse
      current.parsedValue = parsedValue
      current.cellType = cellType
      current.pendingPromise = null
      writeCellSafely(worksheet, sheetId, row, col, {
        f: effectiveFormula,
        v: parsedValue,
        t: cellType,
      })
      resolvePending(parsedValue)
    } catch (e: any) {
      const errMsg = `[Lỗi AI: ${e?.message || String(e)}]`
      const current = liveCells.get(key)
      if (current && current.generation === generation) {
        current.status = 'error'
        current.rawResult = errMsg
        current.parsedValue = errMsg
        current.cellType = CellValueType.STRING
        current.pendingPromise = null
        writeCellSafely(worksheet, sheetId, row, col, {
          f: effectiveFormula,
          v: errMsg,
          t: CellValueType.STRING,
        })
      }
      resolvePending(errMsg)
    }
  }

  const ensureSheetDiscovered = (worksheet: any) => {
    const sheetId: string = worksheet.getSheetId()
    if (discoveredSheets.has(sheetId)) return
    discoveredSheets.add(sheetId)
    for (const item of scanWorksheetDtCells(worksheet)) {
      const key = makeKey(sheetId, item.row, item.col)
      if (liveCells.has(key)) continue
      const range = worksheet.getRange(item.row, item.col, 1, 1)
      const currentScalar = readRangeScalar(range).trim()
      const formula = normalizeDtFormula(item.formula)
      const { parsedValue, cellType, isError } = parseDtCellResult(currentScalar)
      liveCells.set(key, {
        sheetId,
        row: item.row,
        col: item.col,
        formula,
        // Deliberately mark unknown cached hash on initial discovery so the next relevant data edit refreshes it
        contextHash: '__discovered__',
        rawResult: currentScalar,
        parsedValue: isDtFormula(currentScalar) ? '' : parsedValue,
        cellType,
        status: isError ? 'error' : 'ready',
        generation: 0,
        pendingPromise: null,
      })
    }
  }

  const flushReactiveReevaluations = () => {
    if (disposed || isUndoRedoEvent()) return
    const wb = runtime.univerAPI.getActiveWorkbook()
    if (!wb) return

    const sheetsToCheck = Array.from(dirtySheets)
    dirtySheets.clear()

    for (const sheetId of sheetsToCheck) {
      const worksheet = wb.getSheetBySheetId(sheetId)
      if (worksheet) ensureSheetDiscovered(worksheet)
    }

    for (const entry of Array.from(liveCells.values())) {
      const entryWorksheet = wb.getSheetBySheetId(entry.sheetId)
      if (!entryWorksheet) continue

      const touchesDirtySheet =
        sheetsToCheck.includes(entry.sheetId) ||
        (() => {
          const mode = parseDtFormulaMode(entry.formula)
          if (mode?.kind !== 'args') return false
          return mode.segments.some((s) => s.type === 'ref' && s.sheet)
        })()

      if (!touchesDirtySheet) continue

      // Verify the cell still holds a =DT formula before refreshing
      const range = entryWorksheet.getRange(entry.row, entry.col, 1, 1)
      const actualFormula =
        (typeof range.getFormula === 'function' ? range.getFormula() : '') || readRangeScalar(range)
      if (!actualFormula || (!isDtFormula(actualFormula) && !entry.formula)) {
        liveCells.delete(makeKey(entry.sheetId, entry.row, entry.col))
        continue
      }
      if (
        actualFormula &&
        !isDtFormula(actualFormula) &&
        actualFormula !== String(entry.parsedValue)
      ) {
        // User overwrote cell directly; stop tracking unless formula still starts with =DT
        const rawF = typeof range.getFormula === 'function' ? range.getFormula() : ''
        if (!rawF || !isDtFormula(rawF)) {
          liveCells.delete(makeKey(entry.sheetId, entry.row, entry.col))
          continue
        }
      }

      const nextHash = getContextHash(
        entryWorksheet,
        entry.sheetId,
        entry.row,
        entry.col,
        entry.formula,
      )
      if (nextHash !== entry.contextHash) {
        void evaluateDtCell(entryWorksheet, entry.row, entry.col, entry.formula)
      }
    }
  }

  const scheduleReactiveRefresh = (sheetId: string) => {
    if (isUndoRedoEvent()) return
    dirtySheets.add(sheetId)
    if (debounceTimer) clearTimeout(debounceTimer)
    debounceTimer = setTimeout(() => {
      debounceTimer = null
      flushReactiveReevaluations()
    }, REACTIVE_DEBOUNCE_MS)
  }

  const recordPreDtSnapshotsFromEvent = (event: any, explicitOptions?: any) => {
    if (disposed || isUndoRedoEvent(event, explicitOptions)) return
    const opts = explicitOptions ?? event?.options
    if (
      opts?.fromFormula ||
      opts?.onlyLocal ||
      opts?.applyFormulaCalculationResult ||
      opts?.fromChangeset
    ) {
      return
    }
    const wb = runtime.univerAPI.getActiveWorkbook()
    if (!wb) return

    if (event?.id === SET_RANGE_VALUES_MUTATION) {
      const params = event.params as { subUnitId?: string; cellValue?: unknown } | undefined
      const cellValue = params?.cellValue
      if (!cellValue || typeof cellValue !== 'object') return
      const worksheet = params?.subUnitId
        ? wb.getSheetBySheetId(params.subUnitId)
        : wb.getActiveSheet()
      if (!worksheet) return
      const sheetId: string = worksheet.getSheetId()

      for (const [rowStr, cols] of Object.entries(cellValue as Record<string, any>)) {
        const row = Number(rowStr)
        if (!Number.isInteger(row) || row < 0 || typeof cols !== 'object' || !cols) continue
        for (const [colStr, cell] of Object.entries(cols as Record<string, any>)) {
          const col = Number(colStr)
          if (!Number.isInteger(col) || col < 0) continue
          const cellKey = makeKey(sheetId, row, col)
          if (internalWritingCells.has(cellKey)) continue
          if (cellHasDtFormula(cell)) {
            if (!preDtCellSnapshots.has(cellKey)) {
              const snap = captureCellSnapshot(worksheet, row, col)
              if (!cellHasDtFormula(snap)) {
                preDtCellSnapshots.set(cellKey, snap)
              }
            }
          }
        }
      }
    } else if (event?.id === SET_RANGE_VALUES_COMMAND) {
      const params = event.params as
        | {
            subUnitId?: string
            range?: { startRow: number; endRow: number; startColumn: number; endColumn: number }
            value?: any
          }
        | undefined
      if (!params?.value) return
      const worksheet = params?.subUnitId
        ? wb.getSheetBySheetId(params.subUnitId)
        : wb.getActiveSheet()
      if (!worksheet) return
      const sheetId: string = worksheet.getSheetId()
      if (params.range && cellHasDtFormula(params.value)) {
        const { startRow, endRow, startColumn, endColumn } = params.range
        for (let r = startRow; r <= endRow; r++) {
          for (let c = startColumn; c <= endColumn; c++) {
            const cellKey = makeKey(sheetId, r, c)
            if (internalWritingCells.has(cellKey) || preDtCellSnapshots.has(cellKey)) continue
            const snap = captureCellSnapshot(worksheet, r, c)
            if (!cellHasDtFormula(snap)) {
              preDtCellSnapshots.set(cellKey, snap)
            }
          }
        }
      }
    }
  }

  // Track Undo/Redo boundaries and pre-=DT cell states via ICommandService and Univer facade events
  const beforeCmdServiceSub = commandService?.beforeCommandExecuted?.((commandInfo, options) => {
    if (disposed) return
    if (commandInfo.id === UNDO_COMMAND_ID || commandInfo.id === REDO_COMMAND_ID) {
      undoRedoDepth += 1
      cancelPendingReactiveRefresh()
      return
    }
    recordPreDtSnapshotsFromEvent(commandInfo, options)
  })

  const afterCmdServiceSub = commandService?.onCommandExecuted?.((commandInfo) => {
    if (commandInfo.id === UNDO_COMMAND_ID || commandInfo.id === REDO_COMMAND_ID) {
      undoRedoDepth = Math.max(0, undoRedoDepth - 1)
    }
  })

  const facadeBeforeCmdDisposable = runtime.univerAPI.Event?.BeforeCommandExecute
    ? runtime.univerAPI.addEvent(runtime.univerAPI.Event.BeforeCommandExecute, (event: any) => {
        if (disposed) return
        if (event?.id === UNDO_COMMAND_ID || event?.id === REDO_COMMAND_ID) {
          cancelPendingReactiveRefresh()
          return
        }
        recordPreDtSnapshotsFromEvent(event)
      })
    : null

  const beforeUndoDisposable = runtime.univerAPI.Event?.BeforeUndo
    ? runtime.univerAPI.addEvent(runtime.univerAPI.Event.BeforeUndo, () => {
        if (!commandService) undoRedoDepth += 1
        cancelPendingReactiveRefresh()
      })
    : null

  const afterUndoDisposable = runtime.univerAPI.Event?.Undo
    ? runtime.univerAPI.addEvent(runtime.univerAPI.Event.Undo, () => {
        if (!commandService) undoRedoDepth = Math.max(0, undoRedoDepth - 1)
      })
    : null

  const beforeRedoDisposable = runtime.univerAPI.Event?.BeforeRedo
    ? runtime.univerAPI.addEvent(runtime.univerAPI.Event.BeforeRedo, () => {
        if (!commandService) undoRedoDepth += 1
        cancelPendingReactiveRefresh()
      })
    : null

  const afterRedoDisposable = runtime.univerAPI.Event?.Redo
    ? runtime.univerAPI.addEvent(runtime.univerAPI.Event.Redo, () => {
        if (!commandService) undoRedoDepth = Math.max(0, undoRedoDepth - 1)
      })
    : null

  // 3. Watch mutations on cells (both =DT entries and source data changes across sheets)
  const commandDisposable = runtime.univerAPI.addEvent(
    runtime.univerAPI.Event.CommandExecuted,
    (event: any) => {
      if (disposed) return

      const options = event.options as
        | {
            fromFormula?: boolean
            onlyLocal?: boolean
            applyFormulaCalculationResult?: boolean
            fromChangeset?: boolean
            fromUndoRedo?: boolean
          }
        | undefined
      if (
        options?.fromFormula ||
        options?.onlyLocal ||
        options?.applyFormulaCalculationResult ||
        options?.fromChangeset
      ) {
        return
      }

      const wb = runtime.univerAPI.getActiveWorkbook()
      if (!wb) return

      // Block re-triggering =DT or calling Gemini API when cell changes originate from Undo or Redo
      if (isUndoRedoEvent(event, options)) {
        cancelPendingReactiveRefresh()
        if (event.id in ROW_COLUMN_MUTATIONS) {
          const subUnitId = (event.params as { subUnitId?: string } | undefined)?.subUnitId
          if (subUnitId) {
            discoveredSheets.delete(subUnitId)
            for (const key of Array.from(liveCells.keys())) {
              if (key.startsWith(`${subUnitId}:`)) liveCells.delete(key)
            }
          }
          return
        }
        if (event.id === SET_RANGE_VALUES_MUTATION) {
          const params = event.params as { subUnitId?: string; cellValue?: unknown } | undefined
          const cellValue = params?.cellValue
          if (!cellValue || typeof cellValue !== 'object') return
          const worksheet = params?.subUnitId
            ? wb.getSheetBySheetId(params.subUnitId)
            : wb.getActiveSheet()
          if (!worksheet) return
          const sheetId: string = worksheet.getSheetId()
          let shouldRecalculate = false

          for (const [rowStr, cols] of Object.entries(cellValue as Record<string, any>)) {
            const row = Number(rowStr)
            if (!Number.isInteger(row) || row < 0 || typeof cols !== 'object' || !cols) continue
            for (const [colStr, cell] of Object.entries(cols as Record<string, any>)) {
              const col = Number(colStr)
              if (!Number.isInteger(col) || col < 0) continue
              const cellKey = makeKey(sheetId, row, col)
              preDtCellSnapshots.delete(cellKey)
              if (
                cell &&
                typeof cell === 'object' &&
                typeof cell.f === 'string' &&
                isDtFormula(cell.f) &&
                cell.v !== undefined &&
                cell.v !== null &&
                !isTransientOrErrorValue(String(cell.v))
              ) {
                const scalarStr = String(cell.v)
                const { parsedValue, cellType } =
                  typeof cell.v === 'number'
                    ? { parsedValue: cell.v, cellType: CellValueType.NUMBER }
                    : parseDtCellResult(scalarStr)
                liveCells.set(cellKey, {
                  sheetId,
                  row,
                  col,
                  formula: normalizeDtFormula(cell.f),
                  contextHash: '__restored__',
                  rawResult: scalarStr,
                  parsedValue,
                  cellType,
                  status: 'ready',
                  generation: 0,
                  pendingPromise: null,
                })
                continue
              }
              // Cancel any active or loading =DT tracking for the undone/redone cell
              liveCells.delete(cellKey)
              if (
                cell &&
                typeof cell === 'object' &&
                typeof cell.f === 'string' &&
                cell.f.startsWith('=') &&
                !isDtFormula(cell.f)
              ) {
                shouldRecalculate = true
              }
            }
          }

          if (shouldRecalculate) {
            try {
              runtime.univerAPI.getFormula?.()?.executeCalculation?.()
            } catch {
              // Ignore if formula calculation facade is unavailable
            }
          }
        }
        return
      }

      if (event.id in ROW_COLUMN_MUTATIONS) {
        const subUnitId = (event.params as { subUnitId?: string } | undefined)?.subUnitId
        if (subUnitId) {
          discoveredSheets.delete(subUnitId)
          for (const key of Array.from(liveCells.keys())) {
            if (key.startsWith(`${subUnitId}:`)) liveCells.delete(key)
          }
          scheduleReactiveRefresh(subUnitId)
        }
        return
      }

      if (event.id !== SET_RANGE_VALUES_MUTATION) return
      const params = event.params as { subUnitId?: string; cellValue?: unknown } | undefined
      const cellValue = params?.cellValue
      if (!cellValue || typeof cellValue !== 'object') return

      const worksheet = params?.subUnitId
        ? wb.getSheetBySheetId(params.subUnitId)
        : wb.getActiveSheet()
      if (!worksheet) return
      const sheetId: string = worksheet.getSheetId()

      let sawNonDtMutation = false

      for (const [rowStr, cols] of Object.entries(cellValue as Record<string, any>)) {
        const row = Number(rowStr)
        if (!Number.isInteger(row) || row < 0 || typeof cols !== 'object' || !cols) continue
        for (const [colStr, cell] of Object.entries(cols as Record<string, any>)) {
          const col = Number(colStr)
          if (!Number.isInteger(col) || col < 0) continue

          const cellKey = makeKey(sheetId, row, col)
          if (internalWritingCells.has(cellKey)) continue

          const rawCandidate =
            cell && typeof cell === 'object'
              ? typeof cell.f === 'string'
                ? cell.f
                : typeof cell.v === 'string'
                  ? cell.v
                  : undefined
              : undefined

          if (rawCandidate && isDtFormula(rawCandidate)) {
            const trimmed = normalizeDtFormula(rawCandidate)
            const existing = liveCells.get(cellKey)
            // Ignore echo writes or duplicate formula writes while already loading
            if (existing && existing.formula === trimmed) {
              if (existing.status === 'loading') {
                continue
              }
              if (
                cell &&
                typeof cell === 'object' &&
                existing.status === 'ready' &&
                cell.v === existing.parsedValue
              ) {
                continue
              }
            }
            void evaluateDtCell(worksheet, row, col, rawCandidate.trim())
          } else {
            if (liveCells.has(cellKey)) {
              liveCells.delete(cellKey)
            }
            preDtCellSnapshots.delete(cellKey)
            sawNonDtMutation = true
          }
        }
      }

      if (sawNonDtMutation) {
        scheduleReactiveRefresh(sheetId)
      }
    },
  )

  // 4. Fallback trigger when user finishes inline editing a =DT cell
  const editEndDisposable = runtime.univerAPI.Event?.SheetEditEnded
    ? runtime.univerAPI.addEvent(runtime.univerAPI.Event.SheetEditEnded, (event?: any) => {
        if (disposed || isUndoRedoEvent(event)) return
        if (event && event.isConfirm === false) return
        const activeWorkbook = runtime.univerAPI.getActiveWorkbook()
        if (!activeWorkbook) return
        const worksheet = event?.worksheet ?? activeWorkbook.getActiveSheet()
        if (!worksheet) return
        const activeRange = activeWorkbook.getActiveRange()
        const row = typeof event?.row === 'number' ? event.row : activeRange?.getRow()
        const col = typeof event?.column === 'number' ? event.column : activeRange?.getColumn()
        if (typeof row !== 'number' || typeof col !== 'number') return
        const range = worksheet.getRange(row, col, 1, 1)
        const formulaText =
          (typeof range.getFormula === 'function' ? range.getFormula() : '') ||
          readRangeScalar(range)
        const sheetId: string = worksheet.getSheetId()
        const cellKey = makeKey(sheetId, row, col)

        if (formulaText && isDtFormula(formulaText)) {
          const existing = liveCells.get(cellKey)
          const normalized = normalizeDtFormula(formulaText)
          if (existing && existing.status === 'loading' && existing.formula === normalized) {
            return
          }
          const nextHash = getContextHash(worksheet, sheetId, row, col, normalized)
          if (!existing || existing.formula !== normalized || existing.contextHash !== nextHash) {
            void evaluateDtCell(worksheet, row, col, formulaText.trim())
          }
        }
      })
    : null

  return {
    dispose() {
      disposed = true
      abortController.abort()
      dtQueue.clear()
      releaseUndoHook()
      cancelPendingReactiveRefresh()
      beforeCmdServiceSub?.dispose?.()
      afterCmdServiceSub?.dispose?.()
      facadeBeforeCmdDisposable?.dispose?.()
      beforeUndoDisposable?.dispose?.()
      afterUndoDisposable?.dispose?.()
      beforeRedoDisposable?.dispose?.()
      afterRedoDisposable?.dispose?.()
      commandDisposable?.dispose()
      editEndDisposable?.dispose()
      interceptorDisposable?.dispose()
      liveCells.clear()
      preDtCellSnapshots.clear()
      descriptionDisposable?.dispose?.()
      functionService.unregisterExecutors('DT' as any)
    },
  }
}
