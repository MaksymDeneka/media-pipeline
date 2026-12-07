import AppKit
import SwiftUI

struct ProfileFileDragSource: NSViewRepresentable {
    let file: URL
    let isRound: Bool
    let onSelect: () -> Void
    let onCopy: () -> Void

    func makeNSView(context: Context) -> ProfileFileDragView {
        let view = ProfileFileDragView()
        view.setAccessibilityElement(false)
        view.toolTip = "Drag the processed copy"
        return view
    }

    func updateNSView(_ view: ProfileFileDragView, context: Context) {
        view.file = file
        view.isRound = isRound
        view.onSelect = onSelect
        view.onCopy = onCopy
    }
}

final class ProfileFileDragView: NSView, NSDraggingSource {
    var file: URL?
    var isRound = false
    var onSelect: () -> Void = {}
    var onCopy: () -> Void = {}
    private var press: NSEvent?

    override var mouseDownCanMoveWindow: Bool { false }

    override func acceptsFirstMouse(for event: NSEvent?) -> Bool { true }

    override func resetCursorRects() {
        super.resetCursorRects()
        addCursorRect(bounds, cursor: .openHand)
    }

    override func hitTest(_ point: NSPoint) -> NSView? {
        guard super.hitTest(point) != nil, contains(convert(point, from: superview)) else { return nil }
        if let event = NSApp?.currentEvent,
           event.type == .rightMouseDown || (event.type == .leftMouseDown && event.modifierFlags.contains(.control)) {
            return nil
        }
        return self
    }

    override func mouseDown(with event: NSEvent) {
        press = event
    }

    override func mouseDragged(with event: NSEvent) {
        guard let press, let file else { return }
        let start = press.locationInWindow
        let point = event.locationInWindow
        guard hypot(point.x - start.x, point.y - start.y) >= 4 else { return }
        self.press = nil
        guard FileManager.default.isReadableFile(atPath: file.path) else { return }

        let localPoint = convert(point, from: nil)
        let iconSize: CGFloat = 48
        let frame = NSRect(
            x: localPoint.x - iconSize / 2, y: localPoint.y - iconSize / 2, width: iconSize, height: iconSize
        )
        let item = NSDraggingItem(pasteboardWriter: file as NSURL)
        item.setDraggingFrame(frame, contents: NSWorkspace.shared.icon(forFile: file.path))
        beginDraggingSession(with: [item], event: event, source: self)
    }

    override func mouseUp(with event: NSEvent) {
        guard let press else { return }
        self.press = nil
        guard contains(convert(event.locationInWindow, from: nil)) else { return }
        if press.modifierFlags.contains(.command) {
            onCopy()
        } else {
            onSelect()
        }
    }

    func draggingSession(_ session: NSDraggingSession, sourceOperationMaskFor context: NSDraggingContext) -> NSDragOperation {
        .copy
    }

    private func contains(_ point: NSPoint) -> Bool {
        isRound ? NSBezierPath(ovalIn: bounds).contains(point) : bounds.contains(point)
    }
}
