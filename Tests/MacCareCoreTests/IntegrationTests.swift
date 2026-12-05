import XCTest
@testable import MacCareCore

/// Runs the real tasks. Only on CI, where the machine is disposable.
final class IntegrationTests: XCTestCase {
    private func onlyOnCI() throws {
        try XCTSkipUnless(ProcessInfo.processInfo.environment["GITHUB_ACTIONS"] == "true", "CI only")
    }

    private func run(_ task: MaintenanceTask, apply: Bool) {
        let start = Date()
        let result = task.run(apply: apply, cancel: CancelFlag())
        print("== \(task.rawValue) apply=\(apply): \(result.status.rawValue) (\(Int(Date().timeIntervalSince(start))) s) \(result.summary)")
        result.details.prefix(25).forEach { print("     \($0)") }
        XCTAssertNotEqual(result.status, .failed, task.rawValue)
    }

    func testEveryTaskInPreview() throws {
        try onlyOnCI()
        MaintenanceTask.allCases.forEach { run($0, apply: false) }
    }

    func testRealCleanup() throws {
        try onlyOnCI()
        let caches = Checks.home.appendingPathComponent("Library/Caches/maccare-test")
        try FileManager.default.createDirectory(at: caches, withIntermediateDirectories: true)
        let file = caches.appendingPathComponent("old.bin")
        try Data(count: 4096).write(to: file)
        try FileManager.default.setAttributes([.modificationDate: Date(timeIntervalSinceNow: -30 * 86400)], ofItemAtPath: file.path)
        let history = History()
        let id = Maintenance.execute([.caches, .logs], apply: true, cancel: CancelFlag(), history: history, report: { task, result in
            print("== \(task.rawValue): \(result.status.rawValue) \(result.summary)")
        })
        XCTAssertFalse(FileManager.default.fileExists(atPath: file.path))
        let outcome = try history.restore(id)
        print("restored \(outcome.restored), kept \(outcome.kept)")
        XCTAssertTrue(FileManager.default.fileExists(atPath: file.path))
        try FileManager.default.removeItem(at: caches)
    }

    func testCommandCanBeCancelled() {
        let flag = CancelFlag()
        DispatchQueue.global().asyncAfter(deadline: .now() + 0.5) { flag.cancel() }
        let start = Date()
        XCTAssertTrue(runCommand("/bin/sleep", ["30"], cancel: flag).interrupted)
        XCTAssertLessThan(Date().timeIntervalSince(start), 10)
    }
}
