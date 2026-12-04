import XCTest
@testable import MacCareCore

final class CleanerTests: XCTestCase {
    private var base: URL!
    private var root: URL { base.appendingPathComponent("root") }
    private var destination: URL { base.appendingPathComponent("moved") }

    override func setUpWithError() throws {
        base = FileManager.default.temporaryDirectory.appendingPathComponent(UUID().uuidString)
        try FileManager.default.createDirectory(at: root.appendingPathComponent("app"), withIntermediateDirectories: true)
        try Data("x".utf8).write(to: root.appendingPathComponent("app/old.bin"))
    }

    override func tearDownWithError() throws {
        try FileManager.default.removeItem(at: base)
    }

    private func collect(apply: Bool, cutoff: Date = Date().addingTimeInterval(60)) -> CleanOutcome {
        Cleaner.collect(root: root, destination: destination, olderThan: cutoff, apply: apply, cancel: CancelFlag())
    }

    private func exists(_ url: URL) -> Bool { FileManager.default.fileExists(atPath: url.path) }

    func testPreviewMovesNothing() {
        XCTAssertEqual(collect(apply: false).count, 1)
        XCTAssertTrue(exists(root.appendingPathComponent("app/old.bin")))
    }

    func testApplyKeepsRelativePath() {
        XCTAssertEqual(collect(apply: true).count, 1)
        XCTAssertTrue(exists(destination.appendingPathComponent("app/old.bin")))
    }

    func testRecentFilesStay() {
        XCTAssertEqual(collect(apply: true, cutoff: Date().addingTimeInterval(-3600)).count, 0)
    }

    func testLinksAreNotFollowed() throws {
        let outside = base.appendingPathComponent("outside")
        try FileManager.default.createDirectory(at: outside, withIntermediateDirectories: true)
        try Data("keep".utf8).write(to: outside.appendingPathComponent("keep.txt"))
        try FileManager.default.createSymbolicLink(at: root.appendingPathComponent("link"), withDestinationURL: outside)
        _ = collect(apply: true)
        XCTAssertTrue(exists(outside.appendingPathComponent("keep.txt")))
    }

    func testReadOnlyTasksAreMarked() {
        XCTAssertFalse(MaintenanceTask.health.modifiesSystem)
        XCTAssertTrue(MaintenanceTask.caches.modifiesSystem)
    }
}
