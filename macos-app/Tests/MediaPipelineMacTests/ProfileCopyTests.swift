import XCTest
@testable import MediaPipelineMac

final class ProfileCopyTests: XCTestCase {
    func testOnlyTheRequestedProfileImageCanDragTheReadyFile() {
        let pairID = UUID()
        let itemID = UUID()
        let avatar = ProfileImageSelection(pairID: pairID, role: .avatar)
        let banner = ProfileImageSelection(pairID: pairID, role: .banner)
        let otherPair = ProfileImageSelection(pairID: UUID(), role: .avatar)
        let output = URL(fileURLWithPath: "/tmp/processed.png")
        var copy = SavedMediaCopy(
            itemID: itemID, status: .preparing(preset: "image-clean", workspace: "LC"), profileImage: avatar
        )

        XCTAssertNil(copy.readyFile(for: avatar, itemID: itemID))
        copy.status = .ready(output, copied: false)
        XCTAssertEqual(copy.readyFile(for: avatar, itemID: itemID), output)
        XCTAssertNil(copy.readyFile(for: banner, itemID: itemID))
        XCTAssertNil(copy.readyFile(for: otherPair, itemID: itemID))
        XCTAssertNil(copy.readyFile(for: avatar, itemID: UUID()))
    }
}
