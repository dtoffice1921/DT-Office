import { describe, expect, it, vi } from 'vitest'

import {
  detectCupsDuplexCapabilities,
  parseIppSidesSupported,
  parseLpOptions,
  parsePpdDuplexConstraints,
  parseWindowsPrinterCapabilitiesJson,
  queryPrinterCapabilities,
  queryPrinterOptions,
} from '../src/printer-options'
import {
  isDuplexAllowedForSelection,
  matchStandardPageSize,
  targetPrinterPaperIn,
} from '../src/print-selection'
import { lpArgumentsFor } from '../src/print-cups'
import { printJobOptions, resolveCupsDuplexJob, resolveCupsPrintJob } from '../src/print-job'

// the shape a real driver reports (an HP laser queue's -l output, trimmed)
const HP_QUEUE = `ColorModel/Color Mode: Gray *RGB
cupsPrintQuality/Quality: *Normal
PageSize/Media Size: 4x6 8.5x13.5 *A4 A5 B5 Letter Custom.WIDTHxHEIGHT
MediaType/MediaType: stationery stationery-heavyweight cardstock labels *any
HPCustomMediaTray/Custom Tray: *None Tray1 Tray2
`

describe('parseLpOptions', () => {
  it('reads name, translation, values and the starred default', () => {
    const groups = parseLpOptions(HP_QUEUE)
    expect(groups.map((g) => g.name)).toEqual([
      'ColorModel',
      'cupsPrintQuality',
      'PageSize',
      'MediaType',
      'HPCustomMediaTray',
    ])
    const color = groups[0]!
    expect(color.translation).toBe('Color Mode')
    expect(color.values).toEqual(['Gray', 'RGB'])
    expect(color.defaultValue).toBe('RGB')
    const quality = groups[1]!
    // a lone default is both the value list and the default
    expect(quality.values).toEqual(['Normal'])
    expect(quality.defaultValue).toBe('Normal')
  })

  it('keeps only charset-clean names and values', () => {
    const groups = parseLpOptions(
      ['Good/Good Name: alpha *beta gamma<x>', 'bad name/Injected: ok', 'Empty/: nogo'].join('\n'),
    )
    // the space-bearing name line is dropped whole; a bad value token inside a
    // good line is skipped without losing its siblings
    expect(groups.map((g) => g.name)).toEqual(['Good'])
    expect(groups[0]!.values).toEqual(['alpha', 'beta'])
    expect(groups[0]!.defaultValue).toBe('beta')
  })

  it('skips lines without a value list', () => {
    expect(parseLpOptions('OnlyAName/NoValues:\n')).toEqual([])
  })
})

describe('queryPrinterOptions', () => {
  it('resolves the parsed groups and swallows failures to empty', async () => {
    const execOk = ((_p: string, _a: string[], cb: (e: Error | null, o: string) => void) => {
      cb(null, HP_QUEUE)
    }) as never
    await expect(queryPrinterOptions('HP', execOk)).resolves.toHaveLength(5)
    const execFail = ((_p: string, _a: string[], cb: (e: Error, o: string) => void) => {
      cb(new Error('No such file or directory'), '')
    }) as never
    await expect(queryPrinterOptions('mangled', execFail)).resolves.toEqual([])
  })

  it('asks lpoptions for exactly the queue', async () => {
    const exec = vi.fn((_p: string, _a: string[], cb: (e: Error | null, o: string) => void) => {
      cb(null, '')
    }) as never
    await queryPrinterOptions('HP_Laser', exec)
    expect(exec).toHaveBeenCalledWith(
      '/usr/bin/lpoptions',
      ['-p', 'HP_Laser', '-l'],
      expect.any(Function),
    )
  })
})

describe('driver options through the job', () => {
  it('printJobOptions carries charset-clean picks and drops the rest', () => {
    const job = printJobOptions({
      deviceName: 'HP',
      driverOptions: [
        { name: 'cupsPrintQuality', value: 'High' },
        { name: 'bad name', value: 'x' },
        { name: 'ColorModel', value: 'Gray<x>' },
        'not-an-object',
      ],
    })
    expect(job.driverOptions).toEqual([{ name: 'cupsPrintQuality', value: 'High' }])
  })

  it('lpArgumentsFor appends the picks as -o name=value', () => {
    expect(
      lpArgumentsFor({
        deviceName: 'HP',
        driverOptions: [
          { name: 'cupsPrintQuality', value: 'High' },
          { name: 'ColorModel', value: 'Gray' },
        ],
      }),
    ).toEqual(['-d', 'HP', '-o', 'cupsPrintQuality=High', '-o', 'ColorModel=Gray'])
  })
})

const CANON_USB_LPOPTIONS = `PageSize/Page Size: Letter Letter_MAX Legal Legal_MAX *A4 A4_MAX A5 B5 Envelope_C5 Custom.WIDTHxHEIGHT
MediaType/Paper Type: *PlainPaper PlainLPaper HEAVY1 HEAVY2 ohp LABELS Envelope
BindEdge/Binding Location: *Left Top
CNDuplex/Print Style: *False True
`

const CANON_PPD_SNIPPET = `
*UIConstraints: *PageSize A5 *CNDuplex True
*NonUIConstraints: *CNDuplex True *PageSize Envelope_C5
*%CNUIConflict: *PageSize(B5):*CNDuplex(True)
*UIConstraints: *MediaType HEAVY2 *CNDuplex True
*%CNUIConflict: *CNDuplex(True):*MediaType(ohp)
*UIConstraints: *Duplex DuplexNoTumble *PageSize Monarch
`

describe('parsePpdDuplexConstraints', () => {
  it('extracts PageSize and MediaType constraints for Canon CNDuplex and standard Duplex', () => {
    const c = parsePpdDuplexConstraints(CANON_PPD_SNIPPET)
    expect(c.disabledPageSizes).toEqual(expect.arrayContaining(['A5', 'Envelope_C5', 'B5', 'Monarch']))
    expect(c.disabledMediaTypes).toEqual(expect.arrayContaining(['HEAVY2', 'ohp']))
  })
})

describe('parseIppSidesSupported and detectCupsDuplexCapabilities', () => {
  it('parses IPP sides-supported lines', () => {
    expect(parseIppSidesSupported('sides-supported (1setOf keyword) = one-sided')).toEqual(['simplex'])
    expect(
      parseIppSidesSupported(
        'sides-supported (1setOf keyword) = one-sided,two-sided-long-edge,two-sided-short-edge',
      ),
    ).toEqual(['simplex', 'longEdge', 'shortEdge'])
  })

  it('detects Canon CNDuplex + BindEdge, standard Duplex, IPP fallback, and unsupported queues', () => {
    const canonCaps = detectCupsDuplexCapabilities(
      parseLpOptions(CANON_USB_LPOPTIONS),
      ['simplex'],
      parsePpdDuplexConstraints(CANON_PPD_SNIPPET),
    )
    expect(canonCaps.duplexSupported).toBe(true)
    expect(canonCaps.duplexMechanism).toBe('cups-cnduplex')
    expect(canonCaps.supportedDuplexModes).toEqual(['simplex', 'longEdge', 'shortEdge'])
    expect(canonCaps.defaultPageSize).toBe('A4')
    expect(canonCaps.options.map((o) => o.name)).toEqual(['MediaType'])

    const stdCaps = detectCupsDuplexCapabilities(
      parseLpOptions('Duplex/2-Sided Printing: *None DuplexNoTumble DuplexTumble'),
    )
    expect(stdCaps.duplexSupported).toBe(true)
    expect(stdCaps.duplexMechanism).toBe('cups-sides')
    expect(stdCaps.supportedDuplexModes).toEqual(['simplex', 'longEdge', 'shortEdge'])

    const ippDuplexCaps = detectCupsDuplexCapabilities([], ['simplex', 'longEdge'])
    expect(ippDuplexCaps.duplexSupported).toBe(true)
    expect(ippDuplexCaps.duplexMechanism).toBe('cups-sides')
    expect(ippDuplexCaps.supportedDuplexModes).toEqual(['simplex', 'longEdge'])

    const ippOneSidedCaps = detectCupsDuplexCapabilities([], ['simplex'])
    expect(ippOneSidedCaps.duplexSupported).toBe(false)
    expect(ippOneSidedCaps.duplexMechanism).toBe('none')
    expect(ippOneSidedCaps.supportedDuplexModes).toEqual(['simplex'])
  })
})

describe('parseWindowsPrinterCapabilitiesJson', () => {
  it('parses CanDuplex and PaperSizes JSON from PowerShell', () => {
    expect(
      parseWindowsPrinterCapabilitiesJson('{"valid":true,"canDuplex":true,"paperSizes":["A4","Letter"]}'),
    ).toEqual({ valid: true, canDuplex: true, paperSizes: ['A4', 'Letter'] })
    expect(parseWindowsPrinterCapabilitiesJson('not json')).toBeNull()
  })
})

describe('queryPrinterCapabilities', () => {
  it('queries macOS Canon CAPT USB queue with CNDuplex and PPD constraints', async () => {
    const execMock = vi.fn((cmd: string, _args: string[], _opts: unknown, cb: (e: Error | null, o: string) => void) => {
      if (cmd.endsWith('lpoptions')) cb(null, CANON_USB_LPOPTIONS)
      else cb(null, 'sides-supported (keyword) = one-sided')
    }) as never
    const caps = await queryPrinterCapabilities('Canon_LBP3310', {
      platform: 'darwin',
      execFileFn: execMock,
      readFileFn: async () => CANON_PPD_SNIPPET,
    })
    expect(caps.duplexSupported).toBe(true)
    expect(caps.duplexMechanism).toBe('cups-cnduplex')
    expect(caps.duplexConstraints?.disabledPageSizes).toContain('A5')
    expect(caps.duplexConstraints?.disabledMediaTypes).toContain('ohp')
  })

  it('reports unsupported for IPP queue advertising only one-sided', async () => {
    const execMock = vi.fn((cmd: string, _args: string[], _opts: unknown, cb: (e: Error | null, o: string) => void) => {
      if (cmd.endsWith('lpoptions')) cb(null, '')
      else cb(null, 'sides-supported (keyword) = one-sided\n')
    }) as never
    const caps = await queryPrinterCapabilities('Canon_LBP3310_3', {
      platform: 'darwin',
      execFileFn: execMock,
      readFileFn: async () => '',
    })
    expect(caps.duplexSupported).toBe(false)
    expect(caps.duplexMechanism).toBe('none')
    expect(caps.supportedDuplexModes).toEqual(['simplex'])
  })

  it('queries Windows PrinterSettings CanDuplex=true and CanDuplex=false', async () => {
    const winOk = vi.fn((_cmd: string, _args: string[], _opts: unknown, cb: (e: Error | null, o: string) => void) => {
      cb(null, '{"valid":true,"canDuplex":true,"paperSizes":["A4","Letter"]}')
    }) as never
    const capsOk = await queryPrinterCapabilities('Canon LBP3310', {
      platform: 'win32',
      execFileFn: winOk,
    })
    expect(capsOk).toEqual({
      duplexSupported: true,
      supportedDuplexModes: ['simplex', 'longEdge', 'shortEdge'],
      duplexMechanism: 'win32',
      pageSizes: ['A4', 'Letter'],
      options: [],
    })

    const winNo = vi.fn((_cmd: string, _args: string[], _opts: unknown, cb: (e: Error | null, o: string) => void) => {
      cb(null, '{"valid":true,"canDuplex":false,"paperSizes":["A4"]}')
    }) as never
    const capsNo = await queryPrinterCapabilities('Canon LBP3310', {
      platform: 'win32',
      execFileFn: winNo,
    })
    expect(capsNo.duplexSupported).toBe(false)
    expect(capsNo.duplexMechanism).toBe('none')
  })
})

describe('matchStandardPageSize and isDuplexAllowedForSelection', () => {
  it('matches paper dimensions in inches to driver page sizes and enforces PPD constraints', () => {
    const caps = detectCupsDuplexCapabilities(
      parseLpOptions(CANON_USB_LPOPTIONS),
      [],
      parsePpdDuplexConstraints(CANON_PPD_SNIPPET),
    )
    expect(matchStandardPageSize(8.27, 11.69, caps.pageSizes)).toBe('A4')
    expect(matchStandardPageSize(11.69, 8.27, caps.pageSizes)).toBe('A4')
    expect(matchStandardPageSize(5.83, 8.27, caps.pageSizes)).toBe('A5')

    expect(isDuplexAllowedForSelection(caps, 'A4', 'PlainPaper')).toEqual({
      allowed: true,
      reason: 'ok',
    })
    expect(isDuplexAllowedForSelection(caps, 'A5', 'PlainPaper')).toEqual({
      allowed: false,
      reason: 'paper-size-unsupported',
      detail: 'A5',
    })
    expect(isDuplexAllowedForSelection(caps, 'A4', 'ohp')).toEqual({
      allowed: false,
      reason: 'media-type-unsupported',
      detail: 'ohp',
    })
    expect(
      isDuplexAllowedForSelection(
        { duplexSupported: false, supportedDuplexModes: ['simplex'], duplexMechanism: 'none', options: [] },
        'A4',
        'PlainPaper',
      ),
    ).toEqual({ allowed: false, reason: 'printer-unsupported' })
  })
})

describe('resolveCupsDuplexJob', () => {
  it('binds cups-cnduplex for supported jobs and rejects two-sided on unsupported/constrained jobs', async () => {
    const caps = detectCupsDuplexCapabilities(
      parseLpOptions(CANON_USB_LPOPTIONS),
      [],
      parsePpdDuplexConstraints(CANON_PPD_SNIPPET),
    )
    const allowed = await resolveCupsDuplexJob(
      { silent: true, deviceName: 'Canon_LBP3310', duplexMode: 'longEdge', pageSizeIn: { width: 8.27, height: 11.69 } },
      async () => caps,
    )
    expect(allowed).toEqual({
      ok: true,
      job: {
        silent: true,
        deviceName: 'Canon_LBP3310',
        duplexMode: 'longEdge',
        duplexMechanism: 'cups-cnduplex',
      },
    })

    const blockedSize = await resolveCupsDuplexJob(
      { silent: true, deviceName: 'Canon_LBP3310', duplexMode: 'shortEdge', pageSizeIn: { width: 5.83, height: 8.27 } },
      async () => caps,
    )
    expect(blockedSize.ok).toBe(false)

    const blockedQueue = await resolveCupsDuplexJob(
      { silent: true, deviceName: 'Canon_LBP3310_3', duplexMode: 'longEdge' },
      async () => ({
        duplexSupported: false,
        supportedDuplexModes: ['simplex'],
        duplexMechanism: 'none',
        options: [],
      }),
    )
    expect(blockedQueue.ok).toBe(false)

    const withPaper = await resolveCupsPrintJob(
      { silent: true, deviceName: 'Canon_LBP3310', duplexMode: 'simplex', pageSizeIn: { width: 8.5, height: 11 } },
      async () => caps,
    )
    expect(withPaper).toEqual({
      ok: true,
      defaultPageSize: 'A4',
      job: {
        silent: true,
        deviceName: 'Canon_LBP3310',
        duplexMode: 'simplex',
        duplexMechanism: 'cups-cnduplex',
      },
    })
  })
})

describe('targetPrinterPaperIn', () => {
  it('returns the queue default paper for Letter<->A4 mismatches and ignores matching/unrelated sizes', () => {
    expect(targetPrinterPaperIn({ width: 8.5, height: 11.0 }, 'A4')).toEqual({ width: 8.27, height: 11.69 })
    expect(targetPrinterPaperIn({ width: 11.0, height: 8.5 }, 'A4_MAX')).toEqual({ width: 8.27, height: 11.69 })
    expect(targetPrinterPaperIn({ width: 8.27, height: 11.69 }, 'Letter')).toEqual({ width: 8.5, height: 11.0 })
    expect(targetPrinterPaperIn({ width: 8.27, height: 11.69 }, 'A4')).toBeNull()
    expect(targetPrinterPaperIn({ width: 11.69, height: 8.27 }, 'A4')).toBeNull()
    expect(targetPrinterPaperIn({ width: 5.83, height: 8.27 }, 'A4')).toBeNull()
    expect(targetPrinterPaperIn({ width: 8.5, height: 11.0 }, null)).toBeNull()
  })
})
