import SwiftUI
import AppKit
import MacCareCore

/// End-to-end self test of the packaged application. It moves and removes files, so it only starts
/// on a disposable GitHub runner with MACCARE_SMOKE set to an output folder.
enum Smoke {
    static var folder: URL? {
        let environment = ProcessInfo.processInfo.environment
        guard environment["GITHUB_ACTIONS"] == "true", let path = environment["MACCARE_SMOKE"], !path.isEmpty else { return nil }
        return URL(fileURLWithPath: path)
    }

    static func say(_ message: String) {
        print("SMOKE \(message)")
        fflush(stdout)
    }

    static func check(_ condition: Bool, _ message: String) {
        say("\(condition ? "OK  " : "FAIL") \(message)")
        if !condition { exit(1) }
    }

    static func write(_ url: URL, size: Int, byte: UInt8 = 1, age: Double = 0) throws {
        try FileManager.default.createDirectory(at: url.deletingLastPathComponent(), withIntermediateDirectories: true)
        try Data(repeating: byte, count: size).write(to: url)
        if age > 0 { try FileManager.default.setAttributes([.modificationDate: Date(timeIntervalSinceNow: -age * 86400)], ofItemAtPath: url.path) }
    }

    @MainActor
    static func settle(_ model: Model) async {
        var quiet = 0
        for _ in 0..<6000 {
            try? await Task.sleep(nanoseconds: 100_000_000)
            quiet = model.running ? 0 : quiet + 1
            if quiet >= 8 { return }
        }
        check(false, "work did not finish: \(model.status)")
    }

    @MainActor
    static func shot(_ name: String, in output: URL) async {
        try? await Task.sleep(nanoseconds: 1_000_000_000)
        guard let window = NSApp.windows.first(where: { $0.isVisible && $0.contentView != nil }), let view = window.contentView,
              let image = view.bitmapImageRepForCachingDisplay(in: view.bounds) else {
            say("no window to draw for \(name)")
            return
        }
        view.cacheDisplay(in: view.bounds, to: image)
        try? image.representation(using: .png, properties: [:])?.write(to: output.appendingPathComponent(name + ".png"))
        _ = runCommand("/usr/sbin/screencapture", ["-x", "-o", "-l\(window.windowNumber)", output.appendingPathComponent(name + "-screen.png").path],
                       cancel: CancelFlag(), timeout: 20)
    }

    /// Presses the button of the pending confirmation, as the person would.
    @MainActor
    static func accept(_ model: Model, choice: Int = 0) async {
        guard let confirmation = model.pending, choice < confirmation.choices.count else {
            check(false, "a confirmation was expected: \(model.status)")
            return
        }
        model.pending = nil
        try? await Task.sleep(nanoseconds: 500_000_000)
        confirmation.choices[choice].action()
        await settle(model)
    }

    @MainActor
    static func run(_ model: Model, output: URL) async {
        do {
            try FileManager.default.createDirectory(at: output, withIntermediateDirectories: true)
            NSApp.activate(ignoringOtherApps: true)
            try await scenario(model, output: output)
            say("DONE")
            exit(0)
        } catch {
            check(false, "unexpected error: \(error)")
        }
    }

    @MainActor
    static func scenario(_ model: Model, output: URL) async throws {
        let home = model.home
        let cache = home.appendingPathComponent("Library/Caches/maccare-smoke/old.bin")
        try write(cache, size: 320_000_000, age: 30)
        let base = home.appendingPathComponent("Documents/maccare-smoke")
        try? FileManager.default.removeItem(at: base)
        try write(base.appendingPathComponent("one.bin"), size: 3_000_000, byte: 7)
        try write(base.appendingPathComponent("two.bin"), size: 3_000_000, byte: 7)
        try write(base.appendingPathComponent("films/film.mov"), size: 12_000_000, byte: 2)
        try write(base.appendingPathComponent("unwanted.bin"), size: 6_000_000, byte: 3)
        let agent = home.appendingPathComponent("Library/LaunchAgents/local.maccare.smoke.plist")
        try FileManager.default.createDirectory(at: agent.deletingLastPathComponent(), withIntermediateDirectories: true)
        try PropertyListSerialization.data(fromPropertyList: ["Label": "local.maccare.smoke", "ProgramArguments": ["/usr/bin/true"]],
                                           format: .xml, options: 0).write(to: agent)
        let bundle = home.appendingPathComponent("Applications/MacCareSmoke.app")
        try FileManager.default.createDirectory(at: bundle.appendingPathComponent("Contents"), withIntermediateDirectories: true)
        try PropertyListSerialization.data(fromPropertyList: ["CFBundleIdentifier": "local.smoke.demo", "CFBundleShortVersionString": "1.0"],
                                           format: .xml, options: 0).write(to: bundle.appendingPathComponent("Contents/Info.plist"))
        let support = home.appendingPathComponent("Library/Application Support/local.smoke.demo/settings")
        try write(support, size: 100)

        await settle(model)
        await model.analyze()
        say("analysis: \(model.status)")
        model.analysis?.recommendations.forEach { say("  [\($0.severity)] \($0.title)") }
        model.analysis?.unavailable.forEach { say("  not checked: \($0)") }
        await shot("home", in: output)
        check(model.included.contains("caches"), "old caches are recommended and ticked")

        model.cleanSelection()
        check(model.pending != nil, "cleanup asks before acting")
        await shot("confirm", in: output)
        model.pending = nil
        check(Disk.exists(cache.path), "cancelling keeps the file")
        model.cleanSelection()
        await accept(model)
        check(!Disk.exists(cache.path), "grouped cleanup moved the old cache")
        await shot("tools", in: output)

        model.page = .history
        await settle(model)
        await shot("history", in: output)
        guard let entry = model.history.entries().first(where: { !model.history.heldFiles($0.id).isEmpty }) else {
            check(false, "history keeps the cleaned files")
            return
        }
        await model.restore(entry.id)
        say(model.status)
        check(Disk.exists(cache.path), "restore brings the file back")

        // Clean again, then free the space for good.
        model.request([.caches], apply: true)
        await accept(model)
        model.page = .history
        await settle(model)
        guard let second = model.entries.first(where: { model.held[$0.id] != nil }) else {
            check(false, "second cleanup is in the history")
            return
        }
        model.askPurge(second.id)
        check(Disk.exists((try model.history.quarantine(second.id)).path), "purge asks first")
        await accept(model)
        check(model.held[second.id] == nil && !Disk.exists(cache.path), "purge frees the space: \(model.status)")

        // Every task, in simulation, from the advanced page.
        model.request(MaintenanceTask.allCases, apply: false)
        await settle(model)
        check(MaintenanceTask.allCases.allSatisfy { model.log.contains("■ \($0.title) :") }, "every task reports in simulation")
        check(!model.log.contains(": Échec"), "no task fails in simulation")

        // Cancelling an analysis.
        let analysing = Task { await model.analyze() }
        try await Task.sleep(nanoseconds: 500_000_000)
        model.stop()
        await analysing.value
        check(model.analysis?.cancelled == true, "analysis can be cancelled: \(model.status)")

        model.page = .apps
        await settle(model)
        var started = Date()
        await model.loadApps(.applications)
        say("applications listed and measured in \(Int(Date().timeIntervalSince(started))) s")
        started = Date()
        let big = Disk.scan("/Applications")
        say("/Applications: \(big.files) files, \(formatSize(big.root.size)), \(Int(Date().timeIntervalSince(started))) s")
        check(model.apps.allSatisfy { $0.size > 0 }, "every application has a size")
        check(model.apps.contains { $0.name == "MacCareSmoke" }, "applications are listed (\(model.apps.count))")
        model.search = "MacCareSmoke"
        await shot("apps", in: output)
        model.askUninstall(model.apps.first { $0.name == "MacCareSmoke" }!)
        check(model.pending?.choices.count == 2, "uninstall offers the data separately")
        await accept(model, choice: 1)
        say(model.status)
        check(!Disk.exists(bundle.path) && !Disk.exists(support.deletingLastPathComponent().path), "application and data went to the Trash")

        model.search = "maccare.smoke"
        await model.loadApps(.startup)
        func item() -> LaunchItem { model.launchItems.first { $0.label == "local.maccare.smoke" }! }
        check(item().enabled, "agent starts enabled")
        model.toggle(item())
        say(model.status)
        check(!item().enabled, "agent disabled through launchd")
        await shot("startup", in: output)
        model.toggle(item())
        check(item().enabled, "agent enabled again")
        model.search = ""

        model.page = .disk
        await model.scanFolder(base.path)
        say(model.status)
        check(model.items.first?.name == "films", "biggest folder first")
        await shot("disk", in: output)
        model.show(model.items[0].node!)
        check(model.node?.name == "films", "entering a folder")
        model.up()
        let unwanted = model.items.first { $0.name == "unwanted.bin" }!
        model.askTrash(unwanted)
        await accept(model)
        check(!Disk.exists(unwanted.path), "file moved to the Trash: \(model.status)")

        await model.findDuplicates()
        say(model.status)
        guard let group = model.duplicates?.first(where: { $0.paths.contains { $0.hasSuffix("maccare-smoke/two.bin") } }) else {
            check(false, "duplicates found")
            return
        }
        await shot("duplicates", in: output)
        let two = group.paths.first { $0.hasSuffix("two.bin") }!
        let one = group.paths.first { $0.hasSuffix("one.bin") }!
        model.askRemove(two, group)
        await accept(model)
        check(!Disk.exists(two), "one copy removed")
        model.askRemove(one, group)
        await accept(model)
        check(Disk.exists(one), "the last copy is kept: \(model.status)")

        let task = Task { await model.scanFolder(home.path) }
        try await Task.sleep(nanoseconds: 100_000_000)
        let wasRunning = model.running
        if wasRunning { model.stop() }
        await task.value
        say("cancel (was running: \(wasRunning)): \(model.status)")

        try? FileManager.default.removeItem(at: agent)
        try? FileManager.default.removeItem(at: base)
    }
}
