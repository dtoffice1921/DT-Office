/**
 * macOS Vision OCR helper for pdf2docx (see src/ocr.ts).
 *
 * Reads a PNG from stdin, writes recognized lines as JSON to stdout:
 *   {"paper":0.93,"lines":[{"t":"text","c":0.83,"b":[x0,y0,x1,y1],"chars":[{"t":"字","b":[...]}]}]}
 * "paper" is the near-white pixel share (photo-vs-document signal).
 * Boxes are normalized 0–1, origin bottom-left, y up (Vision's native space,
 * which matches PDF page space directly).
 *
 * argv[1] (optional): comma-separated recognition language hints, e.g.
 * "vi-VT,en-US" or "zh-Hans,en-US". Defaults to ["vi-VT", "en-US"] with auto-detect.
 *
 * Build: swiftc -O vision-ocr.swift -o vision-ocr
 */
import AppKit
import Foundation
import Vision
import CoreVideo

let stdinData = FileHandle.standardInput.readDataToEndOfFile()
guard let img = NSImage(data: stdinData),
      let rawCg = img.cgImage(forProposedRect: nil, context: nil, hints: nil) else {
    FileHandle.standardError.write("cannot decode input image\n".data(using: .utf8)!)
    exit(2)
}

let w = rawCg.width
let h = rawCg.height
guard w > 0, h > 0 else {
    FileHandle.standardError.write("invalid image dimensions\n".data(using: .utf8)!)
    exit(2)
}

// Normalize image to standard 32-bit RGBA with 64-byte row alignment
// to avoid Vision "Failed to create CVPixelBuffer" error on non-standard CGImages.
let bytesPerRow = ((w * 4 + 63) / 64) * 64
var pixelData = [UInt8](repeating: 255, count: bytesPerRow * h)
let cs = CGColorSpaceCreateDeviceRGB()
guard let ctx = CGContext(
    data: &pixelData,
    width: w,
    height: h,
    bitsPerComponent: 8,
    bytesPerRow: bytesPerRow,
    space: cs,
    bitmapInfo: CGImageAlphaInfo.premultipliedLast.rawValue
) else {
    FileHandle.standardError.write("cannot create bitmap context\n".data(using: .utf8)!)
    exit(2)
}

// White-fill first so transparent areas do not become black
ctx.setFillColor(CGColor(red: 1, green: 1, blue: 1, alpha: 1))
ctx.fill(CGRect(x: 0, y: 0, width: w, height: h))
ctx.draw(rawCg, in: CGRect(x: 0, y: 0, width: w, height: h))

guard let cleanCg = ctx.makeImage() else {
    FileHandle.standardError.write("cannot make normalized image\n".data(using: .utf8)!)
    exit(2)
}

let request = VNRecognizeTextRequest()
request.recognitionLevel = .accurate
request.usesLanguageCorrection = true
if #available(macOS 13.0, *) {
    request.automaticallyDetectsLanguage = true
}

if CommandLine.arguments.count > 1, !CommandLine.arguments[1].isEmpty {
    request.recognitionLanguages = CommandLine.arguments[1].split(separator: ",").map(String.init)
} else {
    // Default language hints: prioritize Vietnamese and English
    request.recognitionLanguages = ["vi-VT", "en-US"]
}

let handler = VNImageRequestHandler(cgImage: cleanCg, options: [:])
do {
    try handler.perform([request])
} catch {
    // Fallback: try CVPixelBuffer if direct CGImage fails
    var pb: CVPixelBuffer?
    let attrs: [CFString: Any] = [
        kCVPixelBufferCGImageCompatibilityKey: true,
        kCVPixelBufferCGBitmapContextCompatibilityKey: true
    ]
    let st = CVPixelBufferCreate(kCFAllocatorDefault, w, h, kCVPixelFormatType_32BGRA, attrs as CFDictionary, &pb)
    if st == kCVReturnSuccess, let pixelBuf = pb {
        CVPixelBufferLockBaseAddress(pixelBuf, [])
        if let base = CVPixelBufferGetBaseAddress(pixelBuf) {
            let stride = CVPixelBufferGetBytesPerRow(pixelBuf)
            let pbCtx = CGContext(
                data: base,
                width: w,
                height: h,
                bitsPerComponent: 8,
                bytesPerRow: stride,
                space: cs,
                bitmapInfo: CGImageAlphaInfo.premultipliedFirst.rawValue | CGBitmapInfo.byteOrder32Little.rawValue
            )
            pbCtx?.setFillColor(CGColor(red: 1, green: 1, blue: 1, alpha: 1))
            pbCtx?.fill(CGRect(x: 0, y: 0, width: w, height: h))
            pbCtx?.draw(rawCg, in: CGRect(x: 0, y: 0, width: w, height: h))
        }
        CVPixelBufferUnlockBaseAddress(pixelBuf, [])
        let pbHandler = VNImageRequestHandler(cvPixelBuffer: pixelBuf, options: [:])
        do {
            try pbHandler.perform([request])
        } catch {
            FileHandle.standardError.write("recognition failed: \(error)\n".data(using: .utf8)!)
            exit(3)
        }
    } else {
        FileHandle.standardError.write("recognition failed: \(error)\n".data(using: .utf8)!)
        exit(3)
    }
}

/// Calculate paper-tone share from the pre-rasterized pixelData
func calculatePaperShare() -> Double {
    let stride = max(1, (w * h) / 200_000)
    var paper = 0, total = 0
    var i = 0
    while i < w * h {
        let y = i / w
        let x = i % w
        let o = y * bytesPerRow + x * 4
        let r = pixelData[o]
        let g = pixelData[o + 1]
        let b = pixelData[o + 2]
        if min(r, min(g, b)) >= 200 { paper += 1 }
        total += 1
        i += stride
    }
    return total > 0 ? Double(paper) / Double(total) : 1.0
}

func rect(_ b: CGRect) -> [Double] {
    [Double(b.minX), Double(b.minY), Double(b.maxX), Double(b.maxY)]
}

var lines: [[String: Any]] = []
for obs in request.results ?? [] {
    guard let cand = obs.topCandidates(1).first, !cand.string.isEmpty else { continue }
    var chars: [[String: Any]] = []
    let s = cand.string
    var idx = s.startIndex
    while idx < s.endIndex {
        let next = s.index(after: idx)
        if let charBox = try? cand.boundingBox(for: idx ..< next)?.boundingBox {
            chars.append(["t": String(s[idx ..< next]), "b": rect(charBox)])
        } else {
            chars.append(["t": String(s[idx ..< next]), "b": [0.0, 0.0, 0.0, 0.0]])
        }
        idx = next
    }
    lines.append([
        "t": s,
        "c": Double(cand.confidence),
        "b": rect(obs.boundingBox),
        "chars": chars,
    ])
}

let out = try JSONSerialization.data(withJSONObject: [
    "lines": lines,
    "paper": calculatePaperShare(),
] as [String: Any])
FileHandle.standardOutput.write(out)
