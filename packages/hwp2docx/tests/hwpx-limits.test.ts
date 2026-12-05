import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import {
  convertHwpxToDocx,
  HwpConvertError,
  MAX_HWPX_PART_BYTES,
} from '../src/index'

function forgeDeclaredSize(archive: Uint8Array, entry: string, size: number): Uint8Array {
  const bytes = archive.slice()
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const name = new TextEncoder().encode(entry)
  const matches = (offset: number) => name.every((byte, i) => bytes[offset + i] === byte)
  for (let i = 0; i + 30 + name.length <= bytes.length; i += 1) {
    if (
      view.getUint32(i, true) === 0x04034b50 &&
      view.getUint16(i + 26, true) === name.length &&
      matches(i + 30)
    ) {
      view.setUint32(i + 22, size, true)
    }
    if (
      view.getUint32(i, true) === 0x02014b50 &&
      view.getUint16(i + 28, true) === name.length &&
      matches(i + 46)
    ) {
      view.setUint32(i + 24, size, true)
    }
  }
  return bytes
}

async function buildMinimalHwpx(extraPart?: { name: string; bytes: Uint8Array }): Promise<Uint8Array> {
  const zip = new JSZip()
  zip.file('mimetype', 'application/hwp+zip')
  zip.file(
    'Contents/header.xml',
    '<?xml version="1.0" encoding="UTF-8"?><hh:head xmlns:hh="http://www.hancom.co.kr/hwpml/2011/head"></hh:head>',
  )
  zip.file(
    'Contents/section0.xml',
    '<?xml version="1.0" encoding="UTF-8"?><hs:sec xmlns:hs="http://www.hancom.co.kr/hwpml/2011/section" xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph"><hp:p><hp:run><hp:t>hello</hp:t></hp:run></hp:p></hs:sec>',
  )
  if (extraPart) zip.file(extraPart.name, extraPart.bytes)
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
}

describe('hwpx zip-gate limits', () => {
  it('accepts a normal HWPX archive', async () => {
    const hwpx = await buildMinimalHwpx()
    const res = await convertHwpxToDocx(hwpx)
    expect(res.docx.byteLength).toBeGreaterThan(0)
  })

  it('rejects a declared oversized entry before JSZip.loadAsync', async () => {
    const hwpx = await buildMinimalHwpx()
    const forged = forgeDeclaredSize(hwpx, 'Contents/section0.xml', MAX_HWPX_PART_BYTES + 1)
    await expect(convertHwpxToDocx(forged)).rejects.toThrow(new HwpConvertError('unreadable'))
  })

  it('rejects a lying part whose compressed payload inflates past declared size', async () => {
    const hwpx = await buildMinimalHwpx({
      name: 'BinData/bomb.bin',
      bytes: new Uint8Array(256 * 1024),
    })
    const lying = forgeDeclaredSize(hwpx, 'BinData/bomb.bin', 32)
    await expect(convertHwpxToDocx(lying)).rejects.toThrow(new HwpConvertError('unreadable'))
  })
})
