import { describe, expect, it, vi } from 'vitest'
import {
  isCupsPrinterAvailable,
  listSystemPrinters,
  parseCupsUserLpoptionsDefault,
  parseLpoptionsDefaultUri,
  parseLpstatDefault,
  parseLpstatDisabledPrinters,
  parseWindowsCimPrinters,
  parseWindowsDefaultPrinterReg,
} from '../src/print-printers'
import { refreshPrinterSelection, resolvePrinterSelection } from '../src/print-selection'

describe('lpstat parsers', () => {
  it('parses the CUPS default destination (English, localized with known queues, and lpoptions URI)', () => {
    expect(parseLpstatDefault('system default destination: HP_LaserJet_Pro\n')).toBe(
      'HP_LaserJet_Pro',
    )
    expect(
      parseLpstatDefault(
        'đích mặc định hệ thống: Canon_LBP3310_3\n',
        new Set(['Canon_LBP3310', 'Canon_LBP3310_3']),
      ),
    ).toBe('Canon_LBP3310_3')
    expect(parseLpstatDefault('không có đích mặc định hệ thống nào\n', new Set(['Canon_LBP3310']))).toBeNull()
    expect(
      parseLpoptionsDefaultUri(
        'copies=1 printer-type=2265156 printer-uri-supported=ipp://localhost/printers/Canon_LBP3310_3',
      ),
    ).toBe('Canon_LBP3310_3')
    expect(parseCupsUserLpoptionsDefault('Default Canon_LBP3310_3\n')).toBe('Canon_LBP3310_3')
    expect(parseLpstatDefault('')).toBeNull()
  })

  it('extracts disabled queues from lpstat -p', () => {
    const out = [
      'printer HP_LaserJet is idle.  enabled since Mon Nov 20 10:00:00 2026',
      'printer Old_Printer disabled since Mon Nov 20 09:00:00 2026 -',
      '\tPaused',
      'printer Office_MFP now printing Office_MFP-1.  enabled since Mon Nov 20 10:01:00 2026',
    ].join('\n')
    expect(parseLpstatDisabledPrinters(out)).toEqual(new Set(['Old_Printer']))
  })

  it('checks CUPS IPP state and reasons without false positives on warnings', () => {
    const noneDisabled = new Set<string>()
    expect(isCupsPrinterAvailable({ 'printer-state': '3', 'printer-state-reasons': 'none' }, noneDisabled, 'HP')).toBe(true)
    expect(isCupsPrinterAvailable({ 'printer-state': '3', 'printer-state-reasons': 'toner-low-warning' }, noneDisabled, 'HP')).toBe(true)
    expect(isCupsPrinterAvailable({ 'printer-state': '5', 'printer-state-reasons': 'none' }, noneDisabled, 'HP')).toBe(false)
    expect(isCupsPrinterAvailable({ 'printer-state': '3', 'printer-state-reasons': 'offline-report,media-low-warning' }, noneDisabled, 'HP')).toBe(false)
    expect(isCupsPrinterAvailable({ 'printer-state': '3' }, new Set(['HP']), 'HP')).toBe(false)
  })
})

describe('Windows printer parsers', () => {
  it('parses HKCU Windows Device registry value including names with spaces or commas', () => {
    const regOut = [
      'HKEY_CURRENT_USER\\Software\\Microsoft\\Windows NT\\CurrentVersion\\Windows',
      '    Device    REG_SZ    Microsoft Print to PDF,winspool,Ne01:',
      '',
    ].join('\r\n')
    expect(parseWindowsDefaultPrinterReg(regOut)).toBe('Microsoft Print to PDF')

    const commaName = '    Device    REG_SZ    Acme, Inc. Laser,winspool,Ne02:\r\n'
    expect(parseWindowsDefaultPrinterReg(commaName)).toBe('Acme, Inc. Laser')
    expect(parseWindowsDefaultPrinterReg('ERROR: The system was unable to find the specified registry key or value.')).toBeNull()
  })

  it('parses single-object and array Win32_Printer CIM JSON', () => {
    const single = JSON.stringify({
      Name: 'Microsoft Print to PDF',
      Default: true,
      WorkOffline: false,
      PrinterStatus: 3,
    })
    expect(parseWindowsCimPrinters(single)).toEqual([
      { name: 'Microsoft Print to PDF', isDefault: true, available: true },
    ])

    const list = JSON.stringify([
      { Name: 'USB_Printer', Default: false, WorkOffline: true, PrinterStatus: 3 },
      { Name: 'Net_Printer', Default: true, WorkOffline: false, PrinterStatus: 7 },
    ])
    expect(parseWindowsCimPrinters(list)).toEqual([
      { name: 'USB_Printer', isDefault: false, available: false },
      { name: 'Net_Printer', isDefault: true, available: false },
    ])
    expect(parseWindowsCimPrinters('not json')).toEqual([])
  })
})

describe('listSystemPrinters', () => {
  it('identifies the macOS CUPS default printer and marks availability', async () => {
    const execFileFn = vi.fn((cmd: string, args: string[], opts: unknown, cb: (err: Error | null, stdout: string) => void) => {
      expect((opts as { env: Record<string, string> }).env.LC_ALL).toBe('C')
      if (cmd === '/usr/bin/lpoptions') {
        cb(null, 'printer-uri-supported=ipp://localhost/printers/Canon_MF')
        return
      }
      expect(cmd).toBe('/usr/bin/lpstat')
      if (args[0] === '-d') cb(null, 'system default destination: Canon_MF\n')
      else cb(null, 'printer Canon_MF is idle.  enabled since Mon\nprinter Offline_Q disabled since Mon\n')
    }) as never

    const result = await listSystemPrinters(
      async () => [
        { name: 'Offline_Q', displayName: 'Offline Queue' },
        { name: 'Canon_MF', displayName: 'Canon MF' },
      ],
      { platform: 'darwin', execFileFn },
    )

    expect(result).toEqual({
      defaultPrinterName: 'Canon_MF',
      defaultPrinterAvailable: true,
      printers: [
        { name: 'Offline_Q', displayName: 'Offline Queue', available: false },
        { name: 'Canon_MF', displayName: 'Canon MF', isDefault: true, available: true },
      ],
    })
  })

  it('reports defaultPrinterAvailable=false when the macOS default printer is stopped', async () => {
    const execFileFn = vi.fn((_cmd: string, args: string[], _opts: unknown, cb: (err: Error | null, stdout: string) => void) => {
      if (args[0] === '-d') cb(null, 'system default destination: Canon_MF\n')
      else cb(null, 'printer Canon_MF disabled since Mon\n')
    }) as never

    const result = await listSystemPrinters(
      async () => [{ name: 'Canon_MF', displayName: 'Canon MF' }],
      { platform: 'darwin', execFileFn },
    )

    expect(result.defaultPrinterName).toBe('Canon_MF')
    expect(result.defaultPrinterAvailable).toBe(false)
    expect(result.printers[0]?.isDefault).toBe(true)
    expect(result.printers[0]?.available).toBe(false)
  })

  it('detects the Windows default printer via registry and CIM with windowsHide', async () => {
    const execFileFn = vi.fn((cmd: string, _args: string[], opts: unknown, cb: (err: Error | null, stdout: string) => void) => {
      expect((opts as { windowsHide?: boolean }).windowsHide).toBe(true)
      if (cmd === 'reg') {
        cb(null, '    Device    REG_SZ    microsoft print to pdf,winspool,Ne01:\r\n')
      } else {
        cb(
          null,
          JSON.stringify([
            { Name: 'Microsoft Print to PDF', Default: true, WorkOffline: false, PrinterStatus: 3 },
            { Name: 'Office Printer', Default: false, WorkOffline: true, PrinterStatus: 3 },
          ]),
        )
      }
    }) as never

    const result = await listSystemPrinters(
      async () => [
        { name: 'Microsoft Print to PDF', displayName: 'Microsoft Print to PDF' },
        { name: 'Office Printer', displayName: 'Office Printer' },
      ],
      { platform: 'win32', execFileFn },
    )

    expect(result).toEqual({
      defaultPrinterName: 'Microsoft Print to PDF',
      defaultPrinterAvailable: true,
      printers: [
        {
          name: 'Microsoft Print to PDF',
          displayName: 'Microsoft Print to PDF',
          isDefault: true,
          available: true,
        },
        {
          name: 'Office Printer',
          displayName: 'Office Printer',
          available: false,
        },
      ],
    })
  })

  it('falls back to Win32_Printer when the Windows registry key is absent', async () => {
    const execFileFn = vi.fn((cmd: string, _args: string[], _opts: unknown, cb: (err: Error | null, stdout: string) => void) => {
      if (cmd === 'reg') cb(new Error('not found'), '')
      else {
        cb(
          null,
          JSON.stringify({ Name: 'Brother HL', Default: true, WorkOffline: false, PrinterStatus: 3 }),
        )
      }
    }) as never

    const result = await listSystemPrinters(
      async () => [{ name: 'Brother HL', displayName: 'Brother HL' }],
      { platform: 'win32', execFileFn },
    )

    expect(result.defaultPrinterName).toBe('Brother HL')
    expect(result.defaultPrinterAvailable).toBe(true)
  })
})

describe('resolvePrinterSelection & refreshPrinterSelection', () => {
  const SYSTEM = '\u0000system-dialog'

  it('preselects the available OS default printer', () => {
    expect(
      resolvePrinterSelection({
        defaultPrinterName: 'HP',
        defaultPrinterAvailable: true,
        printers: [
          { name: 'Canon', displayName: 'Canon', available: true },
          { name: 'HP', displayName: 'HP', isDefault: true, available: true },
        ],
      }),
    ).toEqual({ selectedDevice: 'HP', noticeKind: 'none' })
  })

  it('surfaces unavailable default printer and lets user pick another', () => {
    expect(
      resolvePrinterSelection({
        defaultPrinterName: 'HP',
        defaultPrinterAvailable: false,
        printers: [{ name: 'Canon', displayName: 'Canon', available: true }],
      }),
    ).toEqual({
      selectedDevice: '',
      noticeKind: 'default-unavailable',
      unavailableDefaultName: 'HP',
    })
  })

  it('distinguishes no default printer vs no printers at all', () => {
    expect(
      resolvePrinterSelection({
        defaultPrinterName: null,
        defaultPrinterAvailable: false,
        printers: [{ name: 'Canon', displayName: 'Canon', available: true }],
      }),
    ).toEqual({ selectedDevice: '', noticeKind: 'no-default' })

    expect(
      resolvePrinterSelection({
        defaultPrinterName: null,
        defaultPrinterAvailable: false,
        printers: [],
      }),
    ).toEqual({ selectedDevice: '', noticeKind: 'no-printers' })
  })

  it('keeps an explicitly chosen available printer on manual refresh, otherwise resolves default', () => {
    const inv = {
      defaultPrinterName: 'HP',
      defaultPrinterAvailable: true,
      printers: [
        { name: 'HP', displayName: 'HP', isDefault: true, available: true },
        { name: 'Canon', displayName: 'Canon', available: true },
      ],
    }
    expect(refreshPrinterSelection(inv, 'Canon', SYSTEM)).toEqual({
      selectedDevice: 'Canon',
      noticeKind: 'none',
    })
    expect(refreshPrinterSelection(inv, SYSTEM, SYSTEM)).toEqual({
      selectedDevice: SYSTEM,
      noticeKind: 'none',
    })
    expect(refreshPrinterSelection(inv, 'RemovedPrinter', SYSTEM)).toEqual({
      selectedDevice: 'HP',
      noticeKind: 'none',
    })
  })
})
