import XCTest
@testable import MacCareCore

/// Each test works in its own disposable home folder, inside the real one (no symbolic link on the way).
class SandboxCase: XCTestCase {
    var home: URL!
    var history: History { History(data: home.appendingPathComponent("Library/Application Support/MacCare")) }

    override func setUpWithError() throws {
        home = FileManager.default.homeDirectoryForCurrentUser.appendingPathComponent("maccare-test-\(UUID().uuidString)")
        try FileManager.default.createDirectory(at: home, withIntermediateDirectories: true)
    }

    override func tearDownWithError() throws {
        try? FileManager.default.removeItem(at: home)
    }

    func path(_ relative: String) -> String { home.appendingPathComponent(relative).path }
    func exists(_ relative: String) -> Bool { Disk.exists(path(relative)) }

    @discardableResult
    func write(_ relative: String, _ data: Data = Data("x".utf8), age: Double = 0) throws -> String {
        let url = home.appendingPathComponent(relative)
        try FileManager.default.createDirectory(at: url.deletingLastPathComponent(), withIntermediateDirectories: true)
        try data.write(to: url)
        if age > 0 { try FileManager.default.setAttributes([.modificationDate: Date(timeIntervalSinceNow: -age * 86400)], ofItemAtPath: url.path) }
        return url.path
    }

    func link(_ relative: String, to target: String) throws {
        try FileManager.default.createSymbolicLink(atPath: path(relative), withDestinationPath: path(target))
    }

    func random(_ count: Int) -> Data { Data((0..<count).map { _ in UInt8.random(in: 0...255) }) }
}

final class HistoryTests: SandboxCase {
    private func clean(_ tasks: [MaintenanceTask] = [.caches]) -> String {
        Maintenance.execute(tasks, apply: true, cancel: CancelFlag(), home: home, history: history)
    }

    func testCleanThenRestoreSeveralFolders() throws {
        try write("Library/Caches/app/deep/old", Data("content".utf8), age: 40)
        try write("Library/Logs/app/old.log", age: 40)
        try write("Library/Developer/Xcode/DerivedData/p/old.o", age: 40)
        try write("Library/Caches/app/recent")
        try write("Library/Caches/com.apple.thing/old", age: 40)
        let id = clean([.caches, .logs, .derivedData])
        XCTAssertFalse(exists("Library/Caches/app/deep/old"))
        XCTAssertTrue(exists("Library/Caches/app/recent"))
        XCTAssertTrue(exists("Library/Caches/com.apple.thing/old"))
        XCTAssertEqual(history.heldFiles(id).count, 3)
        XCTAssertEqual(try history.entry(id).results.count, 3)
        let outcome = try history.restore(id)
        XCTAssertEqual(outcome.restored, 3)
        XCTAssertEqual(outcome.kept, 0)
        XCTAssertEqual(try String(contentsOfFile: path("Library/Caches/app/deep/old"), encoding: .utf8), "content")
        XCTAssertTrue(history.heldFiles(id).isEmpty)
    }

    func testRestoreNeverOverwrites() throws {
        try write("Library/Caches/a", Data("old".utf8), age: 40)
        let id = clean()
        try write("Library/Caches/a", Data("new".utf8))
        XCTAssertEqual(try history.restore(id).kept, 1)
        XCTAssertEqual(try String(contentsOfFile: path("Library/Caches/a"), encoding: .utf8), "new")
        XCTAssertEqual(history.heldFiles(id).count, 1)
    }

    func testRestoreRefusesAFolderTurnedIntoALink() throws {
        try write("Library/Caches/app/a", age: 40)
        let id = clean()
        try FileManager.default.createDirectory(atPath: path("outside"), withIntermediateDirectories: true)
        try? FileManager.default.removeItem(atPath: path("Library/Caches/app"))
        try link("Library/Caches/app", to: "outside")
        XCTAssertEqual(try history.restore(id).kept, 1)
        XCTAssertEqual(try FileManager.default.contentsOfDirectory(atPath: path("outside")), [])
    }

    func testPurgeAfterSevenDaysOnly() throws {
        try write("Library/Caches/a", age: 40)
        let id = clean()
        XCTAssertEqual(history.purgeExpired(now: Date(timeIntervalSinceNow: 6 * 86400)), 0)
        XCTAssertEqual(history.purgeExpired(now: Date(timeIntervalSinceNow: 8 * 86400)), 1)
        XCTAssertTrue(history.heldFiles(id).isEmpty)
    }

    func testPreviewMovesNothingAndForgedIdentifiersAreRefused() throws {
        try write("Library/Caches/a", age: 40)
        let id = Maintenance.execute([.caches], apply: false, cancel: CancelFlag(), home: home, history: history)
        XCTAssertTrue(exists("Library/Caches/a"))
        XCTAssertThrowsError(try history.restore("../x"))
        XCTAssertThrowsError(try history.purge(".."))
        XCTAssertTrue(history.heldFiles(id).isEmpty)
    }

    func testNothingMovesWhenTheRecordCannotBeWritten() throws {
        try write("Library/Caches/a", age: 40)
        try write("blocked")
        _ = Maintenance.execute([.caches], apply: true, cancel: CancelFlag(), home: home, history: History(data: home.appendingPathComponent("blocked")))
        XCTAssertTrue(exists("Library/Caches/a"))
    }
}

final class DiskTests: SandboxCase {
    func testTotalsLinksAndForget() throws {
        try write("d/big/sub/large", random(3_000_000))
        try write("d/small")
        try link("d/alias", to: "d/big")
        try FileManager.default.linkItem(atPath: path("d/big/sub/large"), toPath: path("d/hard"))
        let found = Disk.scan(path("d"))
        XCTAssertEqual(found.files, 2)
        XCTAssertGreaterThanOrEqual(found.root.size, 3_000_000)
        XCTAssertLessThan(found.root.size, 4_000_000)
        let items = Disk.items(found.root)
        XCTAssertEqual(items.reduce(0) { $0 + $1.size }, found.root.size)
        for item in items where !item.isRest { Disk.forget(item, in: found.root) }
        XCTAssertGreaterThanOrEqual(found.root.size, 0)
    }

    /// The scanner must agree with the system tool "du" on a tree with odd names and several levels.
    func testAgreesWithDu() throws {
        for index in 0..<200 {
            try write("t/d\(index % 7)/é e \(index % 3)/f\(index).bin", random(1_000 + index * 997))
        }
        try write("t/big", random(5_000_000))
        try link("t/loop", to: "t")
        let found = Disk.scan(path("t"))
        XCTAssertEqual(found.files, 201)
        let output = runCommand("/usr/bin/du", ["-sk", path("t")], cancel: CancelFlag())
        let du = Int64(output.text.split(separator: "\t").first.flatMap { Int64($0) } ?? 0) * 1024
        // du also counts the folders and the link themselves.
        XCTAssertLessThanOrEqual(found.root.size, du)
        XCTAssertGreaterThan(found.root.size, du * 95 / 100)
        let folder = try XCTUnwrap(found.root.children.first { $0.name == "d0" })
        XCTAssertTrue(Disk.exists(folder.path))
        XCTAssertTrue(folder.children.allSatisfy { Disk.exists($0.path) })
        XCTAssertEqual(Disk.items(found.root).first { !$0.isFolder }?.name, "big")
    }

    func testParallelMeasureAndCancel() throws {
        for index in 0..<30 {
            try write("Applications/A\(index).app/Contents/Info.plist",
                      PropertyListSerialization.data(fromPropertyList: ["CFBundleIdentifier": "t.a\(index)"], format: .xml, options: 0))
        }
        let listed = Apps.installed(folders: [path("Applications")], measure: false)
        XCTAssertEqual(listed.count, 30)
        XCTAssertTrue(listed.allSatisfy { $0.size == 0 })
        XCTAssertTrue(Apps.measure(listed).allSatisfy { $0.size > 0 })
        let flag = CancelFlag()
        flag.cancel()
        XCTAssertTrue(Apps.measure(listed, cancel: flag).allSatisfy { $0.size == 0 })
    }

    func testCancelAndUnreadable() throws {
        let flag = CancelFlag()
        flag.cancel()
        XCTAssertTrue(Disk.scan(home.path, cancel: flag).cancelled)
        try FileManager.default.createDirectory(atPath: path("locked"), withIntermediateDirectories: true, attributes: [.posixPermissions: 0])
        XCTAssertEqual(Disk.scan(home.path).inaccessible, 1)
        try FileManager.default.setAttributes([.posixPermissions: 0o700], ofItemAtPath: path("locked"))
    }

    func testTreemap() {
        let rects = Disk.treemap([60, 30, 20, 10, 5, 1, 0], width: 600, height: 400)
        XCTAssertEqual(rects.count, 6)
        XCTAssertEqual(rects.reduce(0) { $0 + $1.width * $1.height }, 240_000, accuracy: 1)
        XCTAssertTrue(rects.allSatisfy { $0.x + $0.width <= 600.01 && $0.y + $0.height <= 400.01 })
        XCTAssertTrue(Disk.treemap([0], width: 10, height: 10).isEmpty)
    }
}

final class FileTests: SandboxCase {
    func testOnlyIdenticalContentsOutsidePackages() throws {
        var data = random(2_000_000)
        let a = try write("Documents/a", data)
        let b = try write("Documents/sub/b", data)
        try write("Pictures/Lib.photoslibrary/originals/copy", data)
        try write("Documents/.hidden/copy", data)
        data[data.count - 1] ^= 1
        try write("Documents/c", data)
        try FileManager.default.linkItem(atPath: a, toPath: path("Documents/hard"))
        let found = Files.duplicates(in: Files.userFolders(home: home))
        XCTAssertEqual(found.groups.count, 1)
        XCTAssertEqual(found.groups.first?.paths.count, 2)
        XCTAssertTrue(found.groups.first?.paths.contains(b) ?? false)
    }

    func testWhatCanBeTrashed() throws {
        try write("Documents/a")
        try write(".ssh/key")
        try write("Library/x")
        try write("Pictures/Lib.photoslibrary/originals/p")
        try link("shortcut", to: "Documents")
        for refused in ["Documents", ".ssh/key", "Library/x", "Pictures/Lib.photoslibrary/originals/p", "shortcut/a", "missing", "Documents/../Library/x"] {
            XCTAssertFalse(Files.trashable(path(refused), home: home), refused)
        }
        XCTAssertFalse(Files.trashable(home.path, home: home))
        XCTAssertFalse(Files.trashable("/etc/hosts", home: home))
        XCTAssertTrue(Files.trashable(path("Documents/a"), home: home))
    }

    func testLastCopyIsKept() throws {
        let data = random(1_100_000)
        let a = try write("Documents/maccare-copy-a", data)
        let b = try write("Documents/maccare-copy-b", data)
        try FileManager.default.linkItem(atPath: a, toPath: path("Documents/hard"))
        try Files.removeDuplicate(b, group: [a, b], home: home)
        XCTAssertFalse(Disk.exists(b))
        XCTAssertThrowsError(try Files.removeDuplicate(a, group: [a, b], home: home))
        XCTAssertThrowsError(try Files.removeDuplicate(a, group: [a, path("Documents/hard")], home: home))
        try write("Documents/changed", random(1_100_000))
        XCTAssertThrowsError(try Files.removeDuplicate(a, group: [a, path("Documents/changed")], home: home))
        XCTAssertTrue(Disk.exists(a))
    }
}

final class AppTests: SandboxCase {
    private func make(_ name: String, _ id: String) throws -> InstalledApp {
        let data = try PropertyListSerialization.data(fromPropertyList: ["CFBundleIdentifier": id], format: .xml, options: 0)
        try write("Applications/\(name).app/Contents/Info.plist", data)
        return Apps.installed(folders: [path("Applications")]).first { $0.name == name }!
    }

    func testLeftoversAreExactAndCautious() throws {
        let app = try make("Demo", "org.test.demo")
        try write("Library/Application Support/org.test.demo/file")
        try write("Library/Preferences/org.test.demo.plist")
        try write("Library/Application Support/Demo/file")
        try write("Library/Caches/org.test.demo2/file")
        XCTAssertEqual(Apps.leftovers(of: app, home: home, others: [app]).count, 2)
        let twin = try make("Demo copy", "org.test.demo")
        XCTAssertTrue(Apps.leftovers(of: app, home: home, others: [app, twin]).isEmpty)
        for bad in ["", "..", "nodot", "a/../b.c", "com.apple.finder"] {
            let odd = InstalledApp(path: app.path, name: "x", bundleID: bad, version: "", size: 0)
            XCTAssertTrue(Apps.leftovers(of: odd, home: home, others: []).isEmpty, bad)
        }
    }

    func testRefusalsAndUninstall() throws {
        let app = try make("Gone", "org.test.gone")
        XCTAssertGreaterThan(app.size, 0)
        XCTAssertNotNil(Apps.refusal(app, running: true))
        XCTAssertNotNil(Apps.refusal(InstalledApp(path: "/System/Applications/Mail.app", name: "Mail", bundleID: "com.apple.mail", version: "", size: 0), running: false))
        let data = try write("Library/Preferences/org.test.gone.plist")
        XCTAssertEqual(Apps.uninstall(app, data: [data], running: false).status, .success)
        XCTAssertFalse(Disk.exists(app.path))
        XCTAssertFalse(Disk.exists(data))
        XCTAssertEqual(Apps.uninstall(app, data: [], running: false).status, .failed)
    }

    func testDisabledListFormats() {
        let parsed = Apps.parseDisabled("""
            disabled services = {
                "a.b" => disabled
                "c.d" => enabled
                "e.f" => true
                "g.h" => false
            }
        """)
        XCTAssertEqual(parsed, ["a.b": true, "c.d": false, "e.f": true, "g.h": false])
    }

    func testForeignItemsCannotBeSwitched() {
        let item = LaunchItem(label: "x.y", file: "/Library/LaunchDaemons/x.y.plist", command: "", canToggle: false, enabled: true)
        XCTAssertThrowsError(try Apps.setLaunchItem(item, enabled: false))
    }
}

final class AnalysisTests: XCTestCase {
    func testNothingKnownNothingSaid() {
        XCTAssertTrue(Analysis.recommend(Facts()).isEmpty)
    }

    func testEverythingWrong() {
        var facts = Facts()
        facts.freeSpace = 5; facts.totalSpace = 100; facts.updates = 2
        facts.fileVault = false; facts.firewall = false; facts.gatekeeper = false; facts.integrity = false
        facts.batteryCondition = "Service Recommended"; facts.uptimeDays = 30
        facts.caches = 300_000_000; facts.logs = 200_000_000; facts.derivedData = 2_000_000_000
        facts.trash = 900_000_000; facts.backups = 9_000_000_000; facts.launchItems = 12
        let found = Analysis.recommend(facts)
        XCTAssertEqual(found.count, 14)
        XCTAssertEqual(found.map(\.severity), found.map(\.severity).sorted(by: >))
        XCTAssertEqual(Set(found.filter(\.selected).map(\.key)), ["caches", "logs"])
    }

    func testHealthyValues() {
        var facts = Facts()
        facts.freeSpace = 60; facts.totalSpace = 100; facts.updates = 0
        facts.fileVault = true; facts.firewall = true; facts.gatekeeper = true; facts.integrity = true
        facts.batteryCondition = "Normal"; facts.uptimeDays = 1
        facts.caches = 0; facts.logs = 0; facts.derivedData = 0; facts.trash = 0; facts.backups = 0; facts.launchItems = 1
        XCTAssertTrue(Analysis.recommend(facts).isEmpty)
    }

    func testFailedCheckIsListedAndLeavesNoValue() {
        let checks: [Analysis.Check] = [
            ("ok", { facts, _ in facts.uptimeDays = 20 }),
            ("broken", { facts, _ in facts.gatekeeper = false; throw HistoryError("nope") })
        ]
        let found = Analysis.analyze(checks)
        XCTAssertEqual(found.checked, 1)
        XCTAssertEqual(found.unavailable.count, 1)
        XCTAssertEqual(found.recommendations.map(\.key), ["uptime"])
    }

    func testUpdateOutput() throws {
        XCTAssertEqual(try Analysis.countUpdates("No new software available."), 0)
        XCTAssertEqual(try Analysis.countUpdates("Software Update found\n* Label: a\n\tTitle: a\n* Label: b\n"), 2)
        XCTAssertThrowsError(try Analysis.countUpdates("something else"))
    }

    func testRealAnalysisOnCI() throws {
        try XCTSkipUnless(ProcessInfo.processInfo.environment["GITHUB_ACTIONS"] == "true", "CI only")
        let checks = Analysis.checks(home: Checks.home)
        let found = Analysis.analyze(checks) { _, _, title in print("check: \(title)") }
        print("checked \(found.checked)/\(found.total)")
        found.unavailable.forEach { print("  unavailable: \($0)") }
        found.recommendations.forEach { print("  [\($0.severity)] \($0.title)") }
        XCTAssertEqual(found.checked + found.unavailable.count, found.total)
        XCTAssertGreaterThanOrEqual(found.checked, 8)
    }
}
