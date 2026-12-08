import AppKit
import Foundation

// Envoie les touches multimédias système (NX_KEYTYPE_*) sur macOS.
// Usage : mediakey playpause|next|previous

let codes: [String: Int32] = ["playpause": 16, "next": 17, "previous": 18]

guard CommandLine.arguments.count > 1, let code = codes[CommandLine.arguments[1]] else {
    FileHandle.standardError.write("usage: mediakey playpause|next|previous\n".data(using: .utf8)!)
    exit(2)
}

func post(down: Bool) {
    let flags = down ? 0x0A00 : 0x0B00
    let data1 = (Int(code) << 16) | flags
    guard let event = NSEvent.otherEvent(
        with: .systemDefined,
        location: .zero,
        modifierFlags: [],
        timestamp: 0,
        windowNumber: 0,
        context: nil,
        subtype: 8,
        data1: data1,
        data2: -1
    ), let cgEvent = event.cgEvent else { return }
    cgEvent.post(tap: .cghidEventTap)
}

post(down: true)
usleep(20_000)
post(down: false)
