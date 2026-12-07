import AppKit
import XCTest
@testable import MediaPipelineMac

@MainActor
final class ProfileFileDragViewTests: XCTestCase {
    func testReadyImageAcceptsTheFirstMousePressAndKeepsClickActions() {
        let view = ProfileFileDragView(frame: NSRect(x: 0, y: 0, width: 60, height: 60))
        var actions: [String] = []
        view.onSelect = { actions.append("select") }
        view.onCopy = { actions.append("copy") }

        let center = NSPoint(x: 30, y: 30)
        let press = mouseEvent(.leftMouseDown, at: center)
        XCTAssertTrue(view.acceptsFirstMouse(for: press))
        view.mouseDown(with: press)
        view.mouseUp(with: mouseEvent(.leftMouseUp, at: center))
        view.mouseDown(with: mouseEvent(.leftMouseDown, at: center, modifiers: .command))
        view.mouseUp(with: mouseEvent(.leftMouseUp, at: center))
        XCTAssertEqual(actions, ["select", "copy"])
    }

    func testRoundAvatarDoesNotClaimClicksOnTheBannerOutsideItsCircle() {
        let superview = NSView(frame: NSRect(x: 0, y: 0, width: 100, height: 100))
        let view = ProfileFileDragView(frame: NSRect(x: 10, y: 10, width: 60, height: 60))
        view.isRound = true
        superview.addSubview(view)

        XCTAssertTrue(view.hitTest(NSPoint(x: 40, y: 40)) === view)
        XCTAssertNil(view.hitTest(NSPoint(x: 11, y: 11)))
    }

    private func mouseEvent(
        _ type: NSEvent.EventType, at point: NSPoint, modifiers: NSEvent.ModifierFlags = []
    ) -> NSEvent {
        NSEvent.mouseEvent(
            with: type, location: point, modifierFlags: modifiers, timestamp: 0, windowNumber: 0,
            context: nil, eventNumber: 0, clickCount: 1, pressure: 1
        )!
    }
}
