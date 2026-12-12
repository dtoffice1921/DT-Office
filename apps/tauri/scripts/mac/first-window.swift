// Launch an app binary and report how long it takes until it shows its first
// on-screen window, then keep it running so the caller can measure memory.
//
//   first-window <executable> [args...]
//   prints: "<pid> <milliseconds>" (or "<pid> timeout") on stdout
//
// Uses CGWindowListCopyWindowInfo, which needs no Accessibility or Screen
// Recording permission for owner PIDs and bounds.
import CoreGraphics
import Foundation

let args = CommandLine.arguments
guard args.count >= 2 else {
    FileHandle.standardError.write("usage: first-window <executable> [args...]\n".data(using: .utf8)!)
    exit(2)
}

let process = Process()
process.executableURL = URL(fileURLWithPath: args[1])
process.arguments = Array(args.dropFirst(2))
process.standardOutput = FileHandle.nullDevice
process.standardError = FileHandle.nullDevice

let started = Date()
do {
    try process.run()
} catch {
    FileHandle.standardError.write("cannot launch: \(error)\n".data(using: .utf8)!)
    exit(1)
}
let pid = process.processIdentifier

func hasWindow(_ pid: pid_t) -> Bool {
    guard let list = CGWindowListCopyWindowInfo([.optionOnScreenOnly], kCGNullWindowID) as? [[String: Any]] else {
        return false
    }
    return list.contains { info in
        let owner = info[kCGWindowOwnerPID as String] as? Int32
        let layer = info[kCGWindowLayer as String] as? Int ?? -1
        let bounds = info[kCGWindowBounds as String] as? [String: CGFloat] ?? [:]
        let big = (bounds["Width"] ?? 0) > 200 && (bounds["Height"] ?? 0) > 200
        return owner == pid && layer == 0 && big
    }
}

let deadline = Date().addingTimeInterval(60)
while Date() < deadline {
    if hasWindow(pid) {
        let ms = Int(Date().timeIntervalSince(started) * 1000)
        print("\(pid) \(ms)")
        exit(0)
    }
    usleep(20_000)
}
print("\(pid) timeout")
