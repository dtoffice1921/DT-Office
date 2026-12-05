import { afterEach, describe, expect, it, vi } from 'vitest'
import {
  CellValueType,
  IUndoRedoService,
  IUniverInstanceService,
  LocaleType,
  LogLevel,
  Univer,
  UniverInstanceType,
} from '@univerjs/core'
import { FUniver } from '@univerjs/core/facade'
import { IFunctionService, UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import '@univerjs/engine-formula/facade'
import { INTERCEPTOR_POINT, SheetInterceptorService, UniverSheetsPlugin } from '@univerjs/sheets'
import '@univerjs/sheets/facade'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import '@univerjs/sheets-formula/facade'
import {
  buildFormulaGenerationPrompt,
  buildFullSheetDtPrompt,
  buildHeaderDrivenDtPrompt,
  callGeminiForPrompt,
  colIndexToLetter,
  computeFullSheetContextHash,
  createConcurrencyQueue,
  detectHeaderRow,
  DT_FORMULA_GEN_SYSTEM_PROMPT,
  DT_FORMULA_LOADING_TEXT,
  DT_FUNCTION_INFO,
  DT_LOADING_TEXT,
  DT_VALUE_SYSTEM_PROMPT,
  DtFunction,
  installDtFunction,
  isDtFormula,
  normalizeDtFormula,
  parseA1Reference,
  parseDtCellResult,
  parseDtFormula,
  parseDtFormulaArgs,
  parseDtFormulaMode,
  parseGeneratedFormulaResponse,
  prepareDtEvaluationPrompt,
} from '../src/renderer/dt-function'

describe('DT(...) Custom Formula Parser', () => {
  it('parses literal string prompt inside =DT(...)', () => {
    const formula = '=DT("Tạo 3 câu hỏi trắc nghiệm vật lý về định luật Ohm cho học sinh lớp 9")'
    const args = parseDtFormulaArgs(formula)
    expect(args).toHaveLength(1)
    expect(args[0]).toEqual({
      type: 'literal',
      value: 'Tạo 3 câu hỏi trắc nghiệm vật lý về định luật Ohm cho học sinh lớp 9',
    })

    const parsed = parseDtFormula(formula)
    expect(parsed).toEqual({
      type: 'literal',
      text: 'Tạo 3 câu hỏi trắc nghiệm vật lý về định luật Ohm cho học sinh lớp 9',
    })
  })

  it('parses cell reference inside =DT(A2)', () => {
    const formula = '=DT(A2)'
    const args = parseDtFormulaArgs(formula)
    expect(args).toHaveLength(1)
    expect(args[0]).toEqual({
      type: 'ref',
      value: 'A2',
    })

    const parsed = parseDtFormula(formula)
    expect(parsed).toEqual({
      type: 'ref',
      ref: 'A2',
    })
  })

  it('parses absolute cell references like =DT($B$10)', () => {
    const formula = '=DT($B$10)'
    const args = parseDtFormulaArgs(formula)
    expect(args).toHaveLength(1)
    expect(args[0]).toEqual({
      type: 'ref',
      value: 'B10',
    })
  })

  it('parses multi-argument formula =DT("Chủ đề:", A2)', () => {
    const formula = '=DT("Chủ đề:", A2)'
    const args = parseDtFormulaArgs(formula)
    expect(args).toHaveLength(2)
    expect(args[0]).toEqual({ type: 'literal', value: 'Chủ đề:' })
    expect(args[1]).toEqual({ type: 'ref', value: 'A2' })

    const parsed = parseDtFormula(formula)
    expect(parsed?.type).toBe('literal')
    if (parsed && parsed.type === 'literal') {
      expect(parsed.text).toContain('Chủ đề:')
      expect(parsed.text).toContain('A2')
    }
  })

  it('parses formula with string concatenation =DT("Tóm tắt: " & B3)', () => {
    const formula = '=DT("Tóm tắt: " & B3)'
    const args = parseDtFormulaArgs(formula)
    expect(args).toHaveLength(2)
    expect(args[0]).toEqual({ type: 'literal', value: 'Tóm tắt: ' })
    expect(args[1]).toEqual({ type: 'ref', value: 'B3' })
  })

  it('parses sheet-qualified cell reference =DT(Sheet2!C5)', () => {
    const formula = '=DT(Sheet2!C5)'
    const args = parseDtFormulaArgs(formula)
    expect(args).toHaveLength(1)
    expect(args[0]).toEqual({
      type: 'ref',
      value: 'C5',
      sheet: 'Sheet2',
    })
  })

  it('correctly decodes A1 references into row/col coordinates', () => {
    expect(parseA1Reference('A1')).toEqual({ row: 0, col: 0 })
    expect(parseA1Reference('B2')).toEqual({ row: 1, col: 1 })
    expect(parseA1Reference('$C$10')).toEqual({ row: 9, col: 2 })
    expect(parseA1Reference('AA1')).toEqual({ row: 0, col: 26 })
    expect(parseA1Reference('invalid')).toBeNull()
  })

  it('returns initial loading placeholder in DtFunction.calculate', () => {
    const dt = new DtFunction('DT')
    const res = dt.calculate()
    expect(res.getValue()).toBe('Đang xử lý AI...')
  })

  it('parses unquoted Vietnamese table column prompts like =DT(Tổ, Ấp, Xã, Tỉnh)', () => {
    const formula = '=DT(Tổ, Ấp, Xã, Tỉnh)'
    const args = parseDtFormulaArgs(formula)
    expect(args).toEqual([
      { type: 'literal', value: 'Tổ' },
      { type: 'literal', value: 'Ấp' },
      { type: 'literal', value: 'Xã' },
      { type: 'literal', value: 'Tỉnh' },
    ])
  })

  it('recognizes bare =DT and =DT() zero-argument syntax and separates prompt calls structurally', () => {
    expect(isDtFormula('=DT')).toBe(true)
    expect(isDtFormula(' =dt() ')).toBe(true)
    expect(isDtFormula('=DT(  )')).toBe(true)
    expect(isDtFormula('=DT("Hỏi")')).toBe(true)
    expect(isDtFormula('=DTABLE(A1)')).toBe(false)
    expect(isDtFormula('DT')).toBe(false)
    expect(isDtFormula('=DT("a") + 1')).toBe(false)
    expect(isDtFormula('=DT("a") + DT("b")')).toBe(false)
    expect(isDtFormula('=IF(A1>0, DT(), 0)')).toBe(false)

    expect(parseDtFormulaMode('=DT')).toEqual({ kind: 'zero-arg' })
    expect(parseDtFormulaMode('=DT()')).toEqual({ kind: 'zero-arg' })
    expect(parseDtFormulaMode('=DT(  )')).toEqual({ kind: 'zero-arg' })
    // Empty string argument `=DT("")` is structurally an args-mode call, not zero-arg formula gen
    expect(parseDtFormulaMode('=DT("")')).toEqual({
      kind: 'args',
      segments: [{ type: 'literal', value: '' }],
    })
    expect(parseDtFormulaMode('=DT(A2)')).toEqual({
      kind: 'args',
      segments: [{ type: 'ref', value: 'A2' }],
    })
    expect(parseDtFormulaArgs('=DT("Tóm tắt (có dấu phẩy, ""trích dẫn"") & tiếng Việt")')).toEqual([
      { type: 'literal', value: 'Tóm tắt (có dấu phẩy, "trích dẫn") & tiếng Việt' },
    ])
    expect(parseDtFormulaMode('=DT("a") + DT("b")')).toBeNull()

    const dt = new DtFunction('DT')
    expect(dt.minParams).toBe(0)
    expect(DT_FUNCTION_INFO.description).toContain('=DT')
    expect(DT_FUNCTION_INFO.description).toContain('=DT("yêu cầu"')
  })

  it('builds header-driven context with target header, row data, and neighboring few-shot examples', () => {
    const grid: string[][] = [
      ['Họ tên', 'Tổ', 'Ấp', 'Xã', 'Địa chỉ chuẩn hóa'],
      ['Nguyễn Văn A', 'Tổ 10', 'Thượng 1', 'Phú Tân', 'Tổ 10, Ấp Thượng 1, Xã Phú Tân'],
      ['Trần Thị B', 'Tổ 2', 'Phú Mỹ Hạ', 'Phú An', '=DT'],
      ['Lê Văn C', 'Tổ 5', 'Phú Trung', 'Phú Thọ', 'Tổ 5, Ấp Phú Trung, Xã Phú Thọ'],
    ]
    const mockWorksheet = {
      getMaxRows: () => grid.length,
      getMaxColumns: () => 5,
      getRange: (r: number, c: number) => ({
        getValue: () => grid[r]?.[c] ?? '',
      }),
    }

    expect(colIndexToLetter(0)).toBe('A')
    expect(colIndexToLetter(4)).toBe('E')
    expect(detectHeaderRow(mockWorksheet, 2, 4, 5)).toBe(0)

    const built = buildHeaderDrivenDtPrompt(mockWorksheet, 2, 4)
    expect(built.hasContext).toBe(true)
    expect(built.targetHeader).toBe('Địa chỉ chuẩn hóa')
    expect(built.prompt).toContain(
      'Dựa vào dữ liệu của dòng hiện tại và quy luật của bảng tính, hãy đóng vai trò chuyên gia để tạo kết quả chính xác nhất cho cột Địa chỉ chuẩn hóa. Chỉ trả về giá trị cần điền vào ô, không giải thích thêm.',
    )
    expect(built.prompt).toContain('[Cấu trúc bảng tính]:')
    expect(built.prompt).toContain('[Các dòng ví dụ lân cận (Quy luật tham chiếu)]:')
    expect(built.prompt).toContain('Tổ 10, Ấp Thượng 1, Xã Phú Tân')
    expect(built.prompt).toContain('Tổ 5, Ấp Phú Trung, Xã Phú Thọ')
    expect(built.prompt).toContain('[Dữ liệu dòng hiện tại (Dòng 3)]:')
    expect(built.prompt).toContain('- Họ tên: Trần Thị B')
    expect(built.prompt).toContain('- Ấp: Phú Mỹ Hạ')
  })
})

describe('Full-Sheet Awareness & Live Reactive =DT Behavior', () => {
  afterEach(() => {
    vi.restoreAllMocks()
    vi.useRealTimers()
    delete (globalThis as any).window
  })

  it('extracts vertical column data, banners, headers, and bottom notes across the whole sheet', () => {
    // Reproduces school shortage table structure with banners above header and notes below totals
    const grid: string[][] = [
      ['SỞ GDĐT AN GIANG', '', '', ''],
      ['TRƯỜNG THCS VÀ THPT PHÚ TÂN', '', '', ''],
      ['', 'DANH SÁCH HS THIẾU SÁCH năm học 2026-2027', '', ''],
      ['LỚP', 'Ngữ văn, t1', 'Ngữ văn t2', 'TỔNG'],
      ['10A1', '', '', ''],
      ['10A3', '1', '3', '4'],
      ['10A4', '', '1', '1'],
      ['11A1', '1', '3', '4'],
      ['Tổng', '=DT', '=DT', '=DT'],
      ['LƯU Ý:', 'GVCN cần đặt sách vui lòng liên hệ Zalo 0915566043', '', ''],
    ]
    const mockWorksheet = {
      getName: () => 'HS thiếu sách',
      getMaxRows: () => grid.length,
      getMaxColumns: () => 4,
      getRange: (r: number, c: number) => ({
        getValue: () => grid[r]?.[c] ?? '',
      }),
    }

    expect(detectHeaderRow(mockWorksheet, 8, 1, 4)).toBe(3)
    const built = buildFullSheetDtPrompt(mockWorksheet, 8, 1)
    expect(built.hasContext).toBe(true)
    expect(built.targetHeader).toBe('Ngữ văn, t1')
    expect(built.prompt).toContain('DANH SÁCH HS THIẾU SÁCH năm học 2026-2027')
    expect(built.prompt).toContain('[Toàn bộ dữ liệu cùng cột B ("Ngữ văn, t1")]:')
    expect(built.prompt).toContain('- B6 (10A3): 1')
    expect(built.prompt).toContain('- B8 (11A1): 1')
    expect(built.prompt).toContain('[Toàn bộ bảng tính ("HS thiếu sách")]:')
    expect(built.prompt).toContain('B9=<CẦN ĐIỀN>')
    expect(built.prompt).toContain('Zalo 0915566043')
  })

  it('normalizes bare =DT and parses scalar numbers vs leading-zero text', () => {
    expect(normalizeDtFormula('=DT')).toBe('=DT()')
    expect(normalizeDtFormula(' =dt ')).toBe('=DT()')
    expect(normalizeDtFormula('=DT(A2)')).toBe('=DT(A2)')

    expect(parseDtCellResult('41')).toEqual({
      parsedValue: 41,
      cellType: CellValueType.NUMBER,
      isError: false,
    })
    expect(parseDtCellResult('1.5')).toEqual({
      parsedValue: 1.5,
      cellType: CellValueType.NUMBER,
      isError: false,
    })
    expect(parseDtCellResult('0915566043')).toEqual({
      parsedValue: '0915566043',
      cellType: CellValueType.STRING,
      isError: false,
    })
    expect(parseDtCellResult('[Lỗi: Quota]')).toEqual({
      parsedValue: '[Lỗi: Quota]',
      cellType: CellValueType.STRING,
      isError: true,
    })
  })

  it('changes context hash when related data edits while ignoring sibling =DT cells', () => {
    const grid: string[][] = [
      ['Lớp', 'Văn', 'Toán'],
      ['10A1', '2', '3'],
      ['Tổng', '5', '6'],
    ]
    const mockWorksheet = {
      getMaxRows: () => grid.length,
      getMaxColumns: () => 3,
      getRange: (r: number, c: number) => ({
        getValue: () => grid[r]?.[c] ?? '',
      }),
    }

    const isSiblingDt = (_r: number, c: number) => _r === 2 && c >= 1
    const h1 = computeFullSheetContextHash(mockWorksheet, 2, 1, '=DT()', {
      isLiveDtCell: isSiblingDt,
    })

    // Sibling =DT cell C3 changing must NOT change B3's hash (prevents cascade loop)
    grid[2]![2] = '99'
    const hAfterSibling = computeFullSheetContextHash(mockWorksheet, 2, 1, '=DT()', {
      isLiveDtCell: isSiblingDt,
    })
    expect(hAfterSibling).toBe(h1)

    // Source cell B2 changing MUST invalidate B3's context hash
    grid[1]![1] = '10'
    const hAfterSource = computeFullSheetContextHash(mockWorksheet, 2, 1, '=DT()', {
      isLiveDtCell: isSiblingDt,
    })
    expect(hAfterSource).not.toBe(h1)
  })

  it('throttles concurrent Gemini requests and retries transient 429 rate-limit errors', async () => {
    const queue = createConcurrencyQueue(2)
    let active = 0
    let maxActive = 0
    await Promise.all(
      Array.from({ length: 6 }, () =>
        queue(async () => {
          active += 1
          maxActive = Math.max(maxActive, active)
          await new Promise((r) => setTimeout(r, 15))
          active -= 1
        }),
      ),
    )
    expect(maxActive).toBeLessThanOrEqual(2)

    let attempts = 0
    ;(globalThis as any).window = {
      desktopApi: {
        getAiSettings: async () => ({ providers: { gemini: { apiKey: 'test-key' } } }),
        aiChat: async () => {
          attempts += 1
          if (attempts === 1) {
            return { ok: false, error: 'HTTP 429 RESOURCE_EXHAUSTED: rate limit exceeded' }
          }
          return { ok: true, content: '48' }
        },
      },
    }

    const result = await callGeminiForPrompt('Tính tổng', { retryDelaysMs: [0] })
    expect(attempts).toBe(2)
    expect(result).toBe('48')
  })

  it('cleans and validates formula responses returned by Gemini', () => {
    expect(parseGeneratedFormulaResponse('=(B2+C2)/2')).toEqual({
      ok: true,
      formula: '=(B2+C2)/2',
    })
    expect(parseGeneratedFormulaResponse('```excel\n=IF(D2>=8, "Giỏi", "Khá")\n```')).toEqual({
      ok: true,
      formula: '=IF(D2>=8, "Giỏi", "Khá")',
    })
    expect(parseGeneratedFormulaResponse('"=SUM(B6:B24)"')).toEqual({
      ok: true,
      formula: '=SUM(B6:B24)',
    })
    expect(parseGeneratedFormulaResponse('Công thức gợi ý:\n=AVERAGE(B2:C2)')).toEqual({
      ok: true,
      formula: '=AVERAGE(B2:C2)',
    })
    expect(parseGeneratedFormulaResponse('Đây là chữ bình thường').ok).toBe(false)
    expect(parseGeneratedFormulaResponse('=DT()').ok).toBe(false)
    expect(parseGeneratedFormulaResponse('=IFERROR(DT(), 0)').ok).toBe(false)
    expect(parseGeneratedFormulaResponse('=SUM(B2:B5').ok).toBe(false)
    expect(parseGeneratedFormulaResponse('=A1+').ok).toBe(false)
    expect(parseGeneratedFormulaResponse('[Lỗi: API timeout]').ok).toBe(false)

    // Self-reference check and supported-function validation
    expect(parseGeneratedFormulaResponse('=SUM(D2:D5)', { targetAddr: 'D2' }).ok).toBe(false)
    expect(
      parseGeneratedFormulaResponse('=SUM(B2:C2)', {
        targetAddr: 'D2',
        isSupportedFunction: (name) => name === 'SUM',
      }),
    ).toEqual({ ok: true, formula: '=SUM(B2:C2)' })
    expect(
      parseGeneratedFormulaResponse('=FAKEFUNC(B2:C2)', {
        targetAddr: 'D2',
        isSupportedFunction: (name) => name === 'SUM',
      }).ok,
    ).toBe(false)
  })

  it('builds formula-generation prompt with coordinates, column headers, and row cell formats', () => {
    const grid = [
      ['Họ tên', 'Toán', 'Văn', 'Điểm TB'],
      ['Nguyễn Văn A', '8.5', '7.5', '=DT'],
      ['Trần Thị B', '9.0', '8.0', ''],
    ]
    const formats = new Map<string, string>([
      ['1:1', '0.0'],
      ['1:2', '0.0'],
    ])
    const mockWorksheet = {
      getName: () => 'Bảng điểm',
      getMaxRows: () => grid.length,
      getMaxColumns: () => 4,
      getRange: (r: number, c: number) => ({
        getValue: () => grid[r]?.[c] ?? '',
        getNumberFormat: () => formats.get(`${r}:${c}`) ?? 'General',
      }),
    }

    const built = buildFormulaGenerationPrompt(mockWorksheet, 1, 3)
    expect(built.hasContext).toBe(true)
    expect(built.targetHeader).toBe('Điểm TB')
    expect(built.prompt).toContain('D2')
    expect(built.prompt).toContain('[Cấu trúc bảng tính]:')
    expect(built.prompt).toContain('B (Toán) | C (Văn) | D (Điểm TB)')
    expect(built.prompt).toContain('B2 (Toán) [number, fmt: 0.0]: 8.5')
    expect(built.prompt).toContain('C2 (Văn) [number, fmt: 0.0]: 7.5')
  })

  it('replaces =DT with generated Excel formula and triggers Formula Engine immediately', async () => {
    vi.useFakeTimers()

    const backingCells = new Map<string, { f?: string; v?: any; t?: CellValueType }>([
      ['0:0', { v: 'Họ tên' }],
      ['0:1', { v: 'Toán' }],
      ['0:2', { v: 'Văn' }],
      ['0:3', { v: 'Điểm TB' }],
      ['1:0', { v: 'Nguyễn Văn A' }],
      ['1:1', { v: 9 }],
      ['1:2', { v: 7 }],
    ])

    let commandListener: any = null
    let interceptorHandler: any = null
    let executeCalculationCount = 0

    const mockWorksheet = {
      getSheetId: () => 'sheet-1',
      getName: () => 'Sheet1',
      getMaxRows: () => 5,
      getMaxColumns: () => 4,
      getRange: (r: number, c: number) => ({
        getValue: () => backingCells.get(`${r}:${c}`)?.v ?? '',
        getFormula: () => backingCells.get(`${r}:${c}`)?.f ?? '',
        setValue: (payload: any) => {
          const next = typeof payload === 'object' && payload !== null ? payload : { v: payload }
          backingCells.set(`${r}:${c}`, next)
          commandListener?.({
            id: 'sheet.mutation.set-range-values',
            params: {
              subUnitId: 'sheet-1',
              cellValue: { [r]: { [c]: next } },
            },
          })
        },
      }),
    }

    let capturedSystemPrompt = ''
    let capturedUserPrompt = ''
    let resolveAi!: (res: any) => void
    ;(globalThis as any).window = {
      desktopApi: {
        getAiSettings: async () => ({ providers: { gemini: { apiKey: 'k' } } }),
        aiChat: (payload: any) => {
          capturedSystemPrompt = payload.system
          capturedUserPrompt = payload.user
          return new Promise((resolve) => {
            resolveAi = resolve
          })
        },
      },
    }

    const mockRuntime: any = {
      univer: {
        __getInjector: () => ({
          get: (token: any) => {
            if (token === IFunctionService) {
              return { registerExecutors: () => {}, unregisterExecutors: () => {} }
            }
            if (token === SheetInterceptorService) {
              return {
                intercept: (point: any, cfg: any) => {
                  if (point === INTERCEPTOR_POINT.CELL_CONTENT) interceptorHandler = cfg.handler
                  return { dispose: () => {} }
                },
              }
            }
            return {}
          },
        }),
      },
      univerAPI: {
        Event: { CommandExecuted: 'CommandExecuted', SheetEditEnded: 'SheetEditEnded' },
        addEvent: (evt: string, cb: (e: any) => void) => {
          if (evt === 'CommandExecuted') commandListener = cb
          return { dispose: () => {} }
        },
        getFormula: () => ({
          executeCalculation: () => {
            executeCalculationCount += 1
            // Simulate Formula Engine calculating =(B2+C2)/2 -> 8
            const d2 = backingCells.get('1:3')
            if (d2?.f === '=(B2+C2)/2') {
              d2.v = (Number(backingCells.get('1:1')?.v) + Number(backingCells.get('1:2')?.v)) / 2
            }
          },
        }),
        getActiveWorkbook: () => ({
          getActiveSheet: () => mockWorksheet,
          getSheetBySheetId: () => mockWorksheet,
          getSheetByName: () => mockWorksheet,
        }),
      },
    }

    const controller = installDtFunction(mockRuntime)

    // Enter =DT into D2 (row 1, col 3)
    mockWorksheet.getRange(1, 3).setValue({ f: '=DT', v: '#NAME?' })

    // While waiting for Gemini, cell displays smooth loading badge
    const loadingIntercepted = interceptorHandler(
      { v: '#NAME?' },
      { subUnitId: 'sheet-1', row: 1, col: 3, rawData: { f: '=DT()' } },
      (c: any) => c,
    )
    expect(loadingIntercepted.v).toBe(DT_FORMULA_LOADING_TEXT)

    // Wait a tick for async callGeminiForPrompt invocation
    await Promise.resolve()
    await Promise.resolve()
    expect(capturedSystemPrompt).toBe(DT_FORMULA_GEN_SYSTEM_PROMPT)
    expect(capturedUserPrompt).toContain('D2')

    // Gemini responds with spreadsheet formula =(B2+C2)/2
    resolveAi({ ok: true, content: '=(B2+C2)/2' })
    await vi.runAllTimersAsync()

    // =DT is replaced by =(B2+C2)/2 and Formula Engine executed immediately
    expect(backingCells.get('1:3')?.f).toBe('=(B2+C2)/2')
    expect(backingCells.get('1:3')?.v).toBe(8)
    expect(executeCalculationCount).toBe(1)

    // Subsequent edits to B2 do NOT invoke Gemini again because D2 is now a native formula
    mockWorksheet.getRange(1, 1).setValue({ v: 10 })
    await vi.runAllTimersAsync()
    expect(backingCells.get('1:3')?.f).toBe('=(B2+C2)/2')

    controller.dispose()
  })

  it('executes parameterized =DT("...") in prompt mode, preserves formula, writes typed result, and refreshes on data edits', async () => {
    vi.useFakeTimers()

    const backingCells = new Map<string, { f?: string; v?: any; t?: CellValueType }>([
      ['0:0', { v: 'Lớp' }],
      ['0:1', { v: 'Thiếu sách' }],
      ['1:0', { v: '10A3' }],
      ['1:1', { v: 2 }],
      ['2:0', { v: 'Nhận xét' }],
    ])

    let commandListener: any = null
    let interceptorHandler: any = null
    let executeCalculationCount = 0

    const mockWorksheet = {
      getSheetId: () => 'sheet-1',
      getName: () => 'Sheet1',
      getMaxRows: () => 5,
      getMaxColumns: () => 3,
      getRange: (r: number, c: number) => ({
        getValue: () => backingCells.get(`${r}:${c}`)?.v ?? '',
        getFormula: () => backingCells.get(`${r}:${c}`)?.f ?? '',
        setValue: (payload: any) => {
          const next = typeof payload === 'object' && payload !== null ? payload : { v: payload }
          backingCells.set(`${r}:${c}`, next)
          commandListener?.({
            id: 'sheet.mutation.set-range-values',
            params: {
              subUnitId: 'sheet-1',
              cellValue: { [r]: { [c]: next } },
            },
          })
        },
      }),
    }

    const aiCalls: Array<{ system: string; user: string }> = []
    ;(globalThis as any).window = {
      desktopApi: {
        getAiSettings: async () => ({ providers: { gemini: { apiKey: 'k' } } }),
        aiChat: async (payload: any) => {
          aiCalls.push({ system: payload.system, user: payload.user })
          const b2Val = Number(backingCells.get('1:1')?.v ?? 0)
          return { ok: true, content: String(b2Val * 10) }
        },
      },
    }

    const mockRuntime: any = {
      univer: {
        __getInjector: () => ({
          get: (token: any) => {
            if (token === IFunctionService) {
              return {
                registerExecutors: () => {},
                unregisterExecutors: () => {},
              }
            }
            if (token === SheetInterceptorService) {
              return {
                intercept: (point: any, cfg: any) => {
                  if (point === INTERCEPTOR_POINT.CELL_CONTENT) interceptorHandler = cfg.handler
                  return { dispose: () => {} }
                },
              }
            }
            return {}
          },
        }),
      },
      univerAPI: {
        Event: { CommandExecuted: 'CommandExecuted', SheetEditEnded: 'SheetEditEnded' },
        addEvent: (evt: string, cb: (e: any) => void) => {
          if (evt === 'CommandExecuted') commandListener = cb
          return { dispose: () => {} }
        },
        getFormula: () => ({
          executeCalculation: () => {
            executeCalculationCount += 1
          },
        }),
        getActiveWorkbook: () => ({
          getActiveSheet: () => mockWorksheet,
          getSheetBySheetId: () => mockWorksheet,
          getSheetByName: () => mockWorksheet,
        }),
      },
    }

    const controller = installDtFunction(mockRuntime)

    // 1. User types parameterized =DT("Nhân 10 giá trị (làm tròn, tiếng Việt)", B2) into B3 (row 2, col 1)
    const formula = '=DT("Nhân 10 giá trị (làm tròn, tiếng Việt)", B2)'
    mockWorksheet.getRange(2, 1).setValue({ f: formula, v: '#NAME?' })

    const loadingIntercepted = interceptorHandler(
      { v: '#NAME?' },
      { subUnitId: 'sheet-1', row: 2, col: 1, rawData: { f: formula } },
      (c: any) => c,
    )
    expect(loadingIntercepted.v).toBe(DT_LOADING_TEXT)

    await vi.runAllTimersAsync()

    // Verifies prompt mode uses DT_VALUE_SYSTEM_PROMPT, passes verbatim instruction, preserves formula, and writes typed number
    expect(aiCalls).toHaveLength(1)
    expect(aiCalls[0]?.system).toBe(DT_VALUE_SYSTEM_PROMPT)
    expect(aiCalls[0]?.user).toContain('Nhân 10 giá trị (làm tròn, tiếng Việt)')
    expect(aiCalls[0]?.user).toContain('B2')
    expect(backingCells.get('2:1')?.f).toBe(formula)
    expect(backingCells.get('2:1')?.v).toBe(20)
    expect(backingCells.get('2:1')?.t).toBe(CellValueType.NUMBER)
    expect(executeCalculationCount).toBe(0)
    // Neighboring cells untouched
    expect(backingCells.get('1:1')?.v).toBe(2)

    // 2. Subsequent edits to B2 reactively update B3 while still preserving the =DT(...) formula
    mockWorksheet.getRange(1, 1).setValue({ v: 5 })
    await vi.runAllTimersAsync()
    expect(aiCalls).toHaveLength(2)
    expect(backingCells.get('2:1')?.f).toBe(formula)
    expect(backingCells.get('2:1')?.v).toBe(50)

    controller.dispose()
  })

  it('keeps =DT cell unchanged and surfaces clear error when AI returns invalid or unsupported formula in zero-arg mode', async () => {
    vi.useFakeTimers()

    const backingCells = new Map<string, { f?: string; v?: any; t?: CellValueType }>([
      ['0:0', { v: 'Họ tên' }],
      ['0:1', { v: 'Điểm' }],
      ['1:0', { v: 'An' }],
      ['1:1', { v: 9 }],
    ])

    let commandListener: any = null
    let executeCalculationCount = 0

    const mockWorksheet = {
      getSheetId: () => 'sheet-1',
      getName: () => 'Sheet1',
      getMaxRows: () => 4,
      getMaxColumns: () => 3,
      getRange: (r: number, c: number) => ({
        getValue: () => backingCells.get(`${r}:${c}`)?.v ?? '',
        getFormula: () => backingCells.get(`${r}:${c}`)?.f ?? '',
        setValue: (payload: any) => {
          const next = typeof payload === 'object' && payload !== null ? payload : { v: payload }
          backingCells.set(`${r}:${c}`, next)
          commandListener?.({
            id: 'sheet.mutation.set-range-values',
            params: { subUnitId: 'sheet-1', cellValue: { [r]: { [c]: next } } },
          })
        },
      }),
    }

    ;(globalThis as any).window = {
      desktopApi: {
        getAiSettings: async () => ({ providers: { gemini: { apiKey: 'k' } } }),
        aiChat: async () => ({ ok: true, content: '=UNSUPPORTED_FN(B2)' }),
      },
    }

    const mockRuntime: any = {
      univer: {
        __getInjector: () => ({
          get: (token: any) => {
            if (token === IFunctionService) {
              return {
                registerExecutors: () => {},
                unregisterExecutors: () => {},
                hasExecutor: (name: string) => name === 'SUM',
              }
            }
            if (token === SheetInterceptorService) {
              return { intercept: () => ({ dispose: () => {} }) }
            }
            return {}
          },
        }),
      },
      univerAPI: {
        Event: { CommandExecuted: 'CommandExecuted', SheetEditEnded: 'SheetEditEnded' },
        addEvent: (evt: string, cb: (e: any) => void) => {
          if (evt === 'CommandExecuted') commandListener = cb
          return { dispose: () => {} }
        },
        getFormula: () => ({
          executeCalculation: () => {
            executeCalculationCount += 1
          },
        }),
        getActiveWorkbook: () => ({
          getActiveSheet: () => mockWorksheet,
          getSheetBySheetId: () => mockWorksheet,
          getSheetByName: () => mockWorksheet,
        }),
      },
    }

    const controller = installDtFunction(mockRuntime)
    mockWorksheet.getRange(1, 2).setValue({ f: '=DT()', v: '' })
    await vi.runAllTimersAsync()

    // Invalid/unsupported AI formula must NOT replace =DT() and must report a clear error
    expect(backingCells.get('1:2')?.f).toBe('=DT()')
    expect(String(backingCells.get('1:2')?.v)).toContain('không được hỗ trợ')
    expect(executeCalculationCount).toBe(0)

    // Empty-quoted prompt =DT("") must report prompt error instead of switching to formula-gen mode
    const emptyPromptCheck = prepareDtEvaluationPrompt(mockWorksheet, 1, 2, '=DT("")')
    expect(emptyPromptCheck.kind).toBe('prompt')
    expect(emptyPromptCheck.error).toContain('chưa có nội dung yêu cầu')

    controller.dispose()
  })

  it('prevents infinite microtask loop when Univer emits fromFormula/onlyLocal mutations and keeps calculateCustom non-blocking while loading', async () => {
    vi.useFakeTimers()

    const backingCells = new Map<string, { f?: string; v?: any; t?: CellValueType }>([
      ['0:0', { v: 'Họ tên' }],
      ['0:1', { v: 'Toán' }],
      ['0:2', { v: 'Văn' }],
      ['0:3', { v: 'Tổng' }],
      ['1:0', { v: 'An' }],
      ['1:1', { v: 8 }],
      ['1:2', { v: 9 }],
    ])

    let commandListener: any = null
    let editEndListener: ((event?: any) => void) | null = null as ((event?: any) => void) | null
    let registeredExecutor: DtFunction | null = null
    let setValueCalls = 0

    const mockWorksheet = {
      getSheetId: () => 'sheet-1',
      getName: () => 'Sheet1',
      getMaxRows: () => 5,
      getMaxColumns: () => 4,
      getRange: (r: number, c: number) => ({
        getValue: () => backingCells.get(`${r}:${c}`)?.v ?? '',
        getFormula: () => backingCells.get(`${r}:${c}`)?.f ?? '',
        setValue: (payload: any) => {
          setValueCalls += 1
          const next = typeof payload === 'object' && payload !== null ? payload : { v: payload }
          backingCells.set(`${r}:${c}`, next)
          commandListener?.({
            id: 'sheet.mutation.set-range-values',
            params: {
              subUnitId: 'sheet-1',
              cellValue: { [r]: { [c]: next } },
            },
          })
          // Simulate @univerjs/sheets-formula UpdateFormulaController scheduling a deferred
          // microtask SetRangeValuesMutation with { onlyLocal: true, fromFormula: true } and no `v`
          if (typeof next.f === 'string' && next.f.startsWith('=')) {
            queueMicrotask(() => {
              commandListener?.({
                id: 'sheet.mutation.set-range-values',
                options: { onlyLocal: true, fromFormula: true },
                params: {
                  subUnitId: 'sheet-1',
                  cellValue: { [r]: { [c]: { f: next.f } } },
                },
              })
            })
          }
        },
      }),
    }

    let aiCallCount = 0
    let resolveAi!: (res: any) => void
    ;(globalThis as any).window = {
      desktopApi: {
        getAiSettings: async () => ({ providers: { gemini: { apiKey: 'k' } } }),
        aiChat: () => {
          aiCallCount += 1
          return new Promise((resolve) => {
            resolveAi = resolve
          })
        },
      },
    }

    let executeCalculationCount = 0
    const mockRuntime: any = {
      univer: {
        __getInjector: () => ({
          get: (token: any) => {
            if (token === IFunctionService) {
              return {
                registerExecutors: (fn: DtFunction) => {
                  registeredExecutor = fn
                },
                unregisterExecutors: () => {},
              }
            }
            if (token === SheetInterceptorService) {
              return {
                intercept: () => ({ dispose: () => {} }),
              }
            }
            return {}
          },
        }),
      },
      univerAPI: {
        Event: { CommandExecuted: 'CommandExecuted', SheetEditEnded: 'SheetEditEnded' },
        addEvent: (evt: string, cb: (e: any) => void) => {
          if (evt === 'CommandExecuted') commandListener = cb
          if (evt === 'SheetEditEnded') editEndListener = cb
          return { dispose: () => {} }
        },
        getFormula: () => ({
          executeCalculation: () => {
            executeCalculationCount += 1
          },
        }),
        getActiveWorkbook: () => ({
          getActiveSheet: () => mockWorksheet,
          getActiveRange: () => ({ getRow: () => 1, getColumn: () => 3 }),
          getSheetBySheetId: () => mockWorksheet,
          getSheetByName: () => mockWorksheet,
        }),
      },
    }

    const controller = installDtFunction(mockRuntime)

    // User types =dt into D2; SheetEditEnded also fires right after commit
    mockWorksheet.getRange(1, 3).setValue({ f: '=dt', v: '' })
    editEndListener?.()

    // Flush microtasks (simulating UpdateFormulaController's fromFormula:true emission)
    await Promise.resolve()
    await Promise.resolve()
    await Promise.resolve()

    // Must not loop on setValue or spawn extra AI calls while loading
    expect(setValueCalls).toBe(1)
    expect(aiCallCount).toBe(1)

    // DtFunction.calculateCustom must resolve immediately (non-blocking) with loading text
    registeredExecutor!.setRefInfo('u1', 'sheet-1', 1, 3)
    await expect(registeredExecutor!.calculateCustom()).resolves.toBe(DT_FORMULA_LOADING_TEXT)

    // Complete Gemini response -> replaces =dt with =SUM(B2:C2) and runs Formula Engine
    resolveAi({ ok: true, content: '=SUM(B2:C2)' })
    await vi.runAllTimersAsync()

    expect(aiCallCount).toBe(1)
    expect(backingCells.get('1:3')?.f).toBe('=SUM(B2:C2)')
    expect(executeCalculationCount).toBe(1)

    controller.dispose()
  })

  it('merges user =dt entry and AI replacement into a single atomic Undo step and blocks re-triggering on Undo/Redo', async () => {
    const univer = new Univer({
      locale: LocaleType.EN_US,
      locales: { [LocaleType.EN_US]: {} },
      logLevel: LogLevel.ERROR,
    })
    univer.registerPlugin(UniverFormulaEnginePlugin)
    univer.registerPlugin(UniverSheetsPlugin)
    univer.registerPlugin(UniverSheetsFormulaPlugin)

    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: 'wb-undo-test',
      sheetOrder: ['sheet-1'],
      sheets: {
        'sheet-1': {
          id: 'sheet-1',
          name: 'Sheet1',
          rowCount: 60,
          columnCount: 10,
          cellData: {
            0: { 0: { v: 'Khoản mục' }, 2: { v: 'Số tiền' }, 3: { v: 'Bằng chữ' } },
            49: {
              0: { v: 'Tổng thanh toán' },
              2: { v: 500000, t: CellValueType.NUMBER },
              3: { v: 'Giá trị gốc ban đầu', t: CellValueType.STRING },
            },
          },
        },
      },
    })

    const univerAPI = FUniver.newAPI(univer)
    const injector = (univer as any).__getInjector()
    const undoRedoService = injector.get(IUndoRedoService) as any
    injector.get(IUniverInstanceService).focusUnit('wb-undo-test')

    let aiCallCount = 0
    ;(globalThis as any).window = {
      desktopApi: {
        getAiSettings: async () => ({ providers: { gemini: { apiKey: 'k' } } }),
        aiChat: async () => {
          aiCallCount += 1
          return { ok: true, content: 'Năm trăm nghìn đồng' }
        },
      },
    }

    const runtime = { univer, univerAPI } as any
    const controller = installDtFunction(runtime)

    try {
      const wb = univerAPI.getActiveWorkbook()!
      const sheet = wb.getActiveSheet()!

      // Verify initial state of D50 (row 49, col 3) and empty undo stack
      expect(sheet.getRange(49, 3, 1, 1).getValue()).toBe('Giá trị gốc ban đầu')
      expect(undoRedoService._undoStacks.get('wb-undo-test')?.length ?? 0).toBe(0)

      // 1. User types =dt("C50, số tiền bằng chữ") into D50 (prompt mode)
      sheet.getRange(49, 3, 1, 1).setValue({ f: '=dt("C50, số tiền bằng chữ")' } as any)

      // Wait for async Gemini evaluation to complete
      await new Promise((r) => setTimeout(r, 30))

      expect(aiCallCount).toBe(1)
      expect(sheet.getRange(49, 3, 1, 1).getFormula()).toBe('=dt("C50, số tiền bằng chữ")')
      expect(sheet.getRange(49, 3, 1, 1).getValue()).toBe('Năm trăm nghìn đồng')

      // Must be coalesced into a SINGLE history transaction on the Undo stack
      const undoStack = undoRedoService._undoStacks.get('wb-undo-test') ?? []
      expect(undoStack).toHaveLength(1)

      // 2. Press Undo ONCE (Cmd+Z): D50 must immediately revert to 'Giá trị gốc ban đầu'
      // without stopping at intermediate loading state and without re-triggering Gemini API
      await univerAPI.undo()
      await new Promise((r) => setTimeout(r, 30))

      expect(sheet.getRange(49, 3, 1, 1).getValue()).toBe('Giá trị gốc ban đầu')
      expect(sheet.getRange(49, 3, 1, 1).getFormula()).toBe('')
      expect(aiCallCount).toBe(1)
      expect(undoRedoService._undoStacks.get('wb-undo-test')?.length ?? 0).toBe(0)
      expect(undoRedoService._redoStacks.get('wb-undo-test')?.length ?? 0).toBe(1)

      // 3. Press Redo ONCE (Cmd+Shift+Z): D50 restores the =dt(...) formula and AI result without calling API again
      await univerAPI.redo()
      await new Promise((r) => setTimeout(r, 30))

      expect(sheet.getRange(49, 3, 1, 1).getFormula()).toBe('=dt("C50, số tiền bằng chữ")')
      expect(sheet.getRange(49, 3, 1, 1).getValue()).toBe('Năm trăm nghìn đồng')
      expect(aiCallCount).toBe(1)

      // 4. Press Undo again: returns to original state in 1 step
      await univerAPI.undo()
      await new Promise((r) => setTimeout(r, 30))

      expect(sheet.getRange(49, 3, 1, 1).getValue()).toBe('Giá trị gốc ban đầu')
      expect(sheet.getRange(49, 3, 1, 1).getFormula()).toBe('')
      expect(aiCallCount).toBe(1)
    } finally {
      controller.dispose()
      univer.dispose()
    }
  })

  it('replaces bare =DT with validated formula in real Univer with single atomic Undo/Redo', async () => {
    const univer = new Univer({
      locale: LocaleType.EN_US,
      locales: { [LocaleType.EN_US]: {} },
      logLevel: LogLevel.ERROR,
    })
    univer.registerPlugin(UniverFormulaEnginePlugin)
    univer.registerPlugin(UniverSheetsPlugin)
    univer.registerPlugin(UniverSheetsFormulaPlugin)

    univer.createUnit(UniverInstanceType.UNIVER_SHEET, {
      id: 'wb-formula-gen-undo',
      sheetOrder: ['sheet-1'],
      sheets: {
        'sheet-1': {
          id: 'sheet-1',
          name: 'Sheet1',
          rowCount: 10,
          columnCount: 5,
          cellData: {
            0: { 0: { v: 'Toán' }, 1: { v: 'Văn' }, 2: { v: 'Tổng' } },
            1: {
              0: { v: 8, t: CellValueType.NUMBER },
              1: { v: 7, t: CellValueType.NUMBER },
              2: { v: 0, t: CellValueType.NUMBER },
            },
          },
        },
      },
    })

    const univerAPI = FUniver.newAPI(univer)
    const injector = (univer as any).__getInjector()
    const undoRedoService = injector.get(IUndoRedoService) as any
    injector.get(IUniverInstanceService).focusUnit('wb-formula-gen-undo')

    let aiCallCount = 0
    ;(globalThis as any).window = {
      desktopApi: {
        getAiSettings: async () => ({ providers: { gemini: { apiKey: 'test-key' } } }),
        aiChat: async () => {
          aiCallCount += 1
          return { ok: true, content: '=SUM(A2:B2)' }
        },
      },
    }

    const controller = installDtFunction({ univer, univerAPI } as any)
    try {
      const sheet = univerAPI.getActiveWorkbook()!.getActiveSheet()!
      const calcDone = new Promise<void>((resolve) => {
        const sub = univerAPI.getFormula().calculationEnd(() => {
          if (sheet.getRange(1, 2, 1, 1).getFormula() === '=SUM(A2:B2)') {
            sub?.dispose?.()
            resolve()
          }
        })
      })
      sheet.getRange(1, 2, 1, 1).setValue({ f: '=DT' } as any)
      await Promise.race([calcDone, new Promise((r) => setTimeout(r, 2000))])
      await new Promise((r) => setTimeout(r, 30))

      expect(aiCallCount).toBe(1)
      expect(sheet.getRange(1, 2, 1, 1).getFormula()).toBe('=SUM(A2:B2)')
      expect(sheet.getRange(1, 2, 1, 1).getValue()).toBe(15)
      expect(undoRedoService._undoStacks.get('wb-formula-gen-undo') ?? []).toHaveLength(1)

      await univerAPI.undo()
      await new Promise((r) => setTimeout(r, 30))
      expect(sheet.getRange(1, 2, 1, 1).getFormula()).toBe('')
      expect(sheet.getRange(1, 2, 1, 1).getValue()).toBe(0)
      expect(aiCallCount).toBe(1)

      await univerAPI.redo()
      await new Promise((r) => setTimeout(r, 30))
      expect(sheet.getRange(1, 2, 1, 1).getFormula()).toBe('=SUM(A2:B2)')
      expect(aiCallCount).toBe(1)
    } finally {
      controller.dispose()
      univer.dispose()
    }
  })

  it('never triggers =dt evaluation or Gemini API calls when cell mutations originate from Undo or Redo', async () => {
    vi.useFakeTimers()

    const backingCells = new Map<string, { f?: string; v?: any; t?: CellValueType }>([
      ['0:0', { v: 'Số tiền' }],
      ['1:0', { v: 100000 }],
    ])

    let commandListener: any = null
    let aiCallCount = 0

    const mockWorksheet = {
      getSheetId: () => 'sheet-1',
      getName: () => 'Sheet1',
      getMaxRows: () => 5,
      getMaxColumns: () => 3,
      getRange: (r: number, c: number) => ({
        getValue: () => backingCells.get(`${r}:${c}`)?.v ?? '',
        getFormula: () => backingCells.get(`${r}:${c}`)?.f ?? '',
        setValue: (payload: any) => {
          const next = typeof payload === 'object' && payload !== null ? payload : { v: payload }
          backingCells.set(`${r}:${c}`, next)
        },
      }),
    }

    ;(globalThis as any).window = {
      desktopApi: {
        getAiSettings: async () => ({ providers: { gemini: { apiKey: 'k' } } }),
        aiChat: async () => {
          aiCallCount += 1
          return { ok: true, content: '=A2*2' }
        },
      },
    }

    const mockRuntime: any = {
      univer: {
        __getInjector: () => ({
          get: (token: any) => {
            if (token === IFunctionService) {
              return { registerExecutors: () => {}, unregisterExecutors: () => {} }
            }
            if (token === SheetInterceptorService) {
              return { intercept: () => ({ dispose: () => {} }) }
            }
            return {}
          },
        }),
      },
      univerAPI: {
        Event: { CommandExecuted: 'CommandExecuted', SheetEditEnded: 'SheetEditEnded' },
        addEvent: (evt: string, cb: (e: any) => void) => {
          if (evt === 'CommandExecuted') commandListener = cb
          return { dispose: () => {} }
        },
        getActiveWorkbook: () => ({
          getActiveSheet: () => mockWorksheet,
          getSheetBySheetId: () => mockWorksheet,
          getSheetByName: () => mockWorksheet,
        }),
      },
    }

    const controller = installDtFunction(mockRuntime)

    // Emit SET_RANGE_VALUES_MUTATION with =dt(...) triggered by UndoCommand and RedoCommand
    commandListener?.({
      id: 'sheet.mutation.set-range-values',
      params: {
        subUnitId: 'sheet-1',
        trigger: 'univer.command.undo',
        cellValue: { 1: { 1: { f: '=dt(A2, số tiền bằng chữ)' } } },
      },
    })
    commandListener?.({
      id: 'sheet.mutation.set-range-values',
      params: {
        subUnitId: 'sheet-1',
        trigger: 'univer.command.redo',
        cellValue: { 1: { 1: { f: '=dt(A2, số tiền bằng chữ)' } } },
      },
    })

    await vi.runAllTimersAsync()
    expect(aiCallCount).toBe(0)

    controller.dispose()
  })
})
