import Foundation

public struct InstalledApp: Identifiable, Sendable {
    public let path: String
    public let name: String
    public let bundleID: String
    public let version: String
    public var size: Int64
    public var id: String { path }
    public var isProtected: Bool { bundleID.hasPrefix("com.apple.") || bundleID == "local.maccare" }
}

public struct LaunchItem: Identifiable, Sendable {
    public let label: String
    public let file: String
    public let command: String
    /// Only the user's own agents can be switched without an administrator password.
    public let canToggle: Bool
    public let enabled: Bool
    public var id: String { file }
}

public enum Apps {
    public static func defaultFolders(home: URL) -> [String] { ["/Applications", home.appendingPathComponent("Applications").path] }

    static func plist(_ path: String) -> [String: Any]? {
        guard let data = FileManager.default.contents(atPath: path) else { return nil }
        return (try? PropertyListSerialization.propertyList(from: data, format: nil)) as? [String: Any]
    }

    static func application(_ path: String) -> InstalledApp? {
        guard let info = plist(path + "/Contents/Info.plist") else { return nil }
        let name = ((path as NSString).lastPathComponent as NSString).deletingPathExtension
        return InstalledApp(path: path, name: name, bundleID: info["CFBundleIdentifier"] as? String ?? "",
                            version: info["CFBundleShortVersionString"] as? String ?? "", size: 0)
    }

    /// Applications in the given folders and their direct sub-folders. Links are ignored.
    public static func installed(folders: [String], measure sizes: Bool = true, cancel: CancelFlag = CancelFlag()) -> [InstalledApp] {
        var found: [InstalledApp] = []
        func visit(_ folder: String, depth: Int) {
            for name in (try? FileManager.default.contentsOfDirectory(atPath: folder)) ?? [] where !name.hasPrefix(".") {
                if cancel.isCancelled { return }
                let path = (folder as NSString).appendingPathComponent(name)
                guard let value = Disk.info(path), Disk.isDirectory(value) else { continue }
                if name.hasSuffix(".app") {
                    guard let app = application(path) else { continue }
                    found.append(app)
                } else if depth == 0 {
                    visit(path, depth: 1)
                }
            }
        }
        folders.forEach { visit($0, depth: 0) }
        if sizes { return measure(found, cancel: cancel) }
        return sorted(found)
    }

    static func sorted(_ apps: [InstalledApp]) -> [InstalledApp] {
        apps.sorted { $0.size != $1.size ? $0.size > $1.size : $0.name < $1.name }
    }

    /// Measures several applications at once. An application not measured (cancelled) keeps a size of 0.
    public static func measure(_ apps: [InstalledApp], cancel: CancelFlag = CancelFlag(),
                               each: (@Sendable (String, Int64, Int) -> Void)? = nil) -> [InstalledApp] {
        let lock = NSLock()
        var result = apps
        var done = 0
        DispatchQueue.concurrentPerform(iterations: apps.count) { index in
            if cancel.isCancelled { return }
            let scan = Disk.scan(apps[index].path, cancel: cancel)
            if scan.cancelled { return }
            lock.lock()
            result[index].size = scan.root.size
            done += 1
            let count = done
            lock.unlock()
            each?(apps[index].path, scan.root.size, count)
        }
        return sorted(result)
    }

    /// Data folders named exactly after the application's identifier. Nothing is guessed from its name.
    public static func leftovers(of app: InstalledApp, home: URL, others: [InstalledApp]) -> [String] {
        let id = app.bundleID
        guard !app.isProtected, id.range(of: "^[A-Za-z0-9][A-Za-z0-9_-]*(\\.[A-Za-z0-9_-]+)+$", options: .regularExpression) != nil,
              !others.contains(where: { $0.path != app.path && $0.bundleID.lowercased() == id.lowercased() })
        else { return [] }
        let library = home.appendingPathComponent("Library")
        let candidates = ["Application Support/\(id)", "Caches/\(id)", "Containers/\(id)", "Logs/\(id)", "HTTPStorages/\(id)",
                          "WebKit/\(id)", "Preferences/\(id).plist", "Saved Application State/\(id).savedState"]
        return candidates.map { library.appendingPathComponent($0).path }.filter { Disk.exists($0) && !Disk.isLink($0) }
    }

    public static func refusal(_ app: InstalledApp, running: Bool) -> String? {
        if app.isProtected { return "Application protégée : MacCare ne la retire pas." }
        if !app.path.hasSuffix(".app") || Disk.isLink(app.path) || app.path.hasPrefix("/System/") { return "Emplacement protégé." }
        if running { return "Quittez d'abord \(app.name)." }
        return nil
    }

    /// Moves the application, and optionally its data, to the Trash. Data is untouched if the application cannot be moved.
    public static func uninstall(_ app: InstalledApp, data: [String], running: Bool) -> TaskResult {
        if let reason = refusal(app, running: running) { return TaskResult(.skipped, reason) }
        do {
            try FileManager.default.trashItem(at: URL(fileURLWithPath: app.path), resultingItemURL: nil)
        } catch {
            return TaskResult(.failed, "Impossible de déplacer \(app.name). Glissez-la dans la Corbeille depuis le Finder.", [error.localizedDescription])
        }
        var failures: [String] = []
        for path in data {
            do { try FileManager.default.trashItem(at: URL(fileURLWithPath: path), resultingItemURL: nil) }
            catch { failures.append("Resté en place : \(path)") }
        }
        let moved = data.count - failures.count
        return TaskResult(failures.isEmpty ? .success : .warning,
                          "\(app.name) mise à la Corbeille, avec \(moved) élément(s) de données.", failures)
    }

    /// Reads the output of "launchctl print-disabled". Returns label -> disabled.
    public static func parseDisabled(_ text: String) -> [String: Bool] {
        var found: [String: Bool] = [:]
        for line in text.split(separator: "\n") {
            let parts = line.components(separatedBy: "=>")
            if parts.count != 2 { continue }
            let label = parts[0].trimmingCharacters(in: .whitespaces).trimmingCharacters(in: CharacterSet(charactersIn: "\""))
            switch parts[1].trimmingCharacters(in: .whitespaces) {
            case "disabled", "true": found[label] = true
            case "enabled", "false": found[label] = false
            default: break
            }
        }
        return found
    }

    public static func launchItems(home: URL, cancel: CancelFlag = CancelFlag()) -> [LaunchItem] {
        let user = home.appendingPathComponent("Library/LaunchAgents").path
        let output = runCommand("/bin/launchctl", ["print-disabled", "gui/\(getuid())"], cancel: cancel, timeout: 30)
        let disabled = parseDisabled(output.text)
        var found: [LaunchItem] = []
        for folder in [user, "/Library/LaunchAgents", "/Library/LaunchDaemons"] {
            for name in ((try? FileManager.default.contentsOfDirectory(atPath: folder)) ?? []).sorted() where name.hasSuffix(".plist") {
                let file = (folder as NSString).appendingPathComponent(name)
                let info = plist(file) ?? [:]
                let label = info["Label"] as? String ?? String(name.dropLast(6))
                let command = info["Program"] as? String ?? (info["ProgramArguments"] as? [String])?.joined(separator: " ") ?? "commande illisible"
                let own = folder == user
                let off = (own ? disabled[label] : nil) ?? (info["Disabled"] as? Bool ?? false)
                found.append(LaunchItem(label: label, file: file, command: command, canToggle: own && validLabel(label), enabled: !off))
            }
        }
        return found
    }

    static func validLabel(_ label: String) -> Bool {
        !label.hasPrefix("com.apple.") && label.range(of: "^[A-Za-z0-9_][A-Za-z0-9._ -]*$", options: .regularExpression) != nil
    }

    /// Reversible: launchd remembers the choice; the file is not modified. Applies at the next login.
    public static func setLaunchItem(_ item: LaunchItem, enabled: Bool) throws {
        guard item.canToggle, validLabel(item.label) else { throw HistoryError("Cet élément ne peut pas être modifié ici.") }
        let output = runCommand("/bin/launchctl", [enabled ? "enable" : "disable", "gui/\(getuid())/\(item.label)"], cancel: CancelFlag(), timeout: 30)
        if output.code != 0 { throw HistoryError("launchctl a refusé la modification : \(output.lines.first ?? "code \(output.code)")") }
    }
}
