// Watches one Word document window (even when other windows cover it) and prints
// a line for every frame Word draws that changed: wall-clock ms, how many of 20
// bands of the page area changed (a tab switch changes most, the blinking cursor
// one), and PANE if the task pane changed. Used by `npm run bench -- --screen`
// to measure when a tab really shows on screen.
// Usage: wincap <seconds> <task pane width in points> <window title prefix>
import Foundation
import AppKit
import ScreenCaptureKit
import CoreMedia
import CoreVideo

let seconds = Double(CommandLine.arguments.count > 1 ? CommandLine.arguments[1] : "60") ?? 60
let paneWidth = Double(CommandLine.arguments.count > 2 ? CommandLine.arguments[2] : "350") ?? 350
let titlePrefix = CommandLine.arguments.count > 3 ? CommandLine.arguments[3] : "wta-bench"

final class Out: NSObject, SCStreamOutput {
  var scale: Double = 2
  var lastBands = [UInt64]()
  var lastPane: UInt64 = 0
  func stream(_ stream: SCStream, didOutputSampleBuffer sb: CMSampleBuffer, of type: SCStreamOutputType) {
    guard type == .screen, let pb = CMSampleBufferGetImageBuffer(sb) else { return }
    // Only frames with new content.
    if let atts = CMSampleBufferGetSampleAttachmentsArray(sb, createIfNecessary: false) as? [[SCStreamFrameInfo: Any]],
       let raw = atts.first?[.status] as? Int, let st = SCFrameStatus(rawValue: raw), st != .complete { return }
    let now = Date().timeIntervalSince1970 * 1000
    CVPixelBufferLockBaseAddress(pb, .readOnly)
    defer { CVPixelBufferUnlockBaseAddress(pb, .readOnly) }
    let w = CVPixelBufferGetWidth(pb), h = CVPixelBufferGetHeight(pb)
    let bpr = CVPixelBufferGetBytesPerRow(pb)
    guard let base = CVPixelBufferGetBaseAddress(pb)?.assumingMemoryBound(to: UInt8.self) else { return }
    let paneX = max(0, w - Int(paneWidth * scale))
    // Skip the title bar and ribbon (top 260 points) and the status bar (bottom 30).
    let top = min(h - 1, Int(260 * scale)), bottom = max(top + 1, h - Int(30 * scale))
    func sig(_ x0: Int, _ x1: Int, _ y0: Int, _ y1: Int) -> UInt64 {
      var hash: UInt64 = 1469598103934665603
      var y = y0
      while y < y1 {
        var x = x0
        let row = base + y * bpr
        while x < x1 {
          let p = row + x * 4
          hash = (hash ^ UInt64(p[0] >> 3)) &* 1099511628211
          hash = (hash ^ UInt64(p[1] >> 3)) &* 1099511628211
          x += 3
        }
        y += 3
      }
      return hash
    }
    // The page area in 20 bands: a tab switch changes most of them, the blinking
    // text cursor only one.
    let bands = 20
    var docBands = [UInt64]()
    for b in 0..<bands {
      let y0 = top + (bottom - top) * b / bands, y1 = top + (bottom - top) * (b + 1) / bands
      docBands.append(sig(0, paneX, y0, y1))
    }
    let pane = sig(paneX, w, top, bottom)
    var changed = 0
    if lastBands.count == bands { for b in 0..<bands where docBands[b] != lastBands[b] { changed += 1 } } else { changed = bands }
    if changed > 0 || pane != lastPane {
      print(String(format: "%.1f %d %@", now, changed, pane != lastPane ? "PANE" : "-"))
      fflush(stdout)
      lastBands = docBands; lastPane = pane
    }
  }
}

_ = NSApplication.shared
NSApp.setActivationPolicy(.prohibited)
let out = Out()
var streamRef: SCStream?
Task {
  do {
    let content = try await SCShareableContent.excludingDesktopWindows(false, onScreenWindowsOnly: false)
    let wins = content.windows.filter { $0.owningApplication?.applicationName == "Microsoft Word" && $0.windowLayer == 0 && $0.frame.width > 600 && ($0.title ?? "").hasPrefix(titlePrefix) }
    guard let win = wins.max(by: { $0.frame.width * $0.frame.height < $1.frame.width * $1.frame.height }) else {
      print("NO WORD WINDOW"); exit(2)
    }
    let filter = SCContentFilter(desktopIndependentWindow: win)
    let cfg = SCStreamConfiguration()
    out.scale = Double(filter.pointPixelScale)
    cfg.width = Int(win.frame.width * out.scale)
    cfg.height = Int(win.frame.height * out.scale)
    cfg.minimumFrameInterval = CMTime(value: 1, timescale: 120)
    cfg.pixelFormat = kCVPixelFormatType_32BGRA
    cfg.showsCursor = false
    cfg.queueDepth = 8
    print("WINDOW \(win.windowID) \(win.title ?? "") \(win.frame) scale \(out.scale)"); fflush(stdout)
    let s = SCStream(filter: filter, configuration: cfg, delegate: nil)
    try s.addStreamOutput(out, type: .screen, sampleHandlerQueue: DispatchQueue(label: "cap"))
    try await s.startCapture()
    streamRef = s
  } catch {
    print("ERROR \(error)"); exit(1)
  }
}
DispatchQueue.main.asyncAfter(deadline: .now() + seconds) {
  streamRef?.stopCapture { _ in exit(0) }
  DispatchQueue.main.asyncAfter(deadline: .now() + 1) { exit(0) }
}
RunLoop.main.run()
