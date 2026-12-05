import Foundation

public enum MaintenanceTask: String, CaseIterable, Identifiable, Sendable {
    case health, systemUpdates, security, brew, caches, logs, derivedData, largeFiles, processes, startup

    public var id: String { rawValue }

    public var title: String {
        switch self {
        case .health: return "Bilan de santé"
        case .systemUpdates: return "Chercher les mises à jour macOS"
        case .security: return "Vérifier les protections"
        case .brew: return "Mettre à jour Homebrew"
        case .caches: return "Nettoyer les caches"
        case .logs: return "Nettoyer les anciens journaux"
        case .derivedData: return "Nettoyer les données de compilation Xcode"
        case .largeFiles: return "Trouver les gros fichiers"
        case .processes: return "Processus les plus actifs"
        case .startup: return "Éléments lancés automatiquement"
        }
    }

    public var explanation: String {
        switch self {
        case .health: return "Espace disque, état SMART, batterie, durée depuis le démarrage."
        case .systemUpdates: return "Liste les mises à jour. L'installation se fait dans Réglages Système."
        case .security: return "FileVault, Gatekeeper, protection de l'intégrité et coupe-feu."
        case .brew: return "La simulation liste les paquets en retard."
        case .caches: return "Fichiers de plus de 7 jours mis de côté, restaurables. Fermez vos applications."
        case .logs: return "Journaux de plus de 30 jours mis de côté, restaurables."
        case .derivedData: return "DerivedData de plus de 7 jours mis de côté, restaurable. Fermez Xcode."
        case .largeFiles: return "Les 20 plus gros fichiers de votre dossier personnel, hors Bibliothèque et fichiers cachés."
        case .processes: return "Les plus gros consommateurs de processeur et de mémoire."
        case .startup: return "Agents et démons installés par des applications."
        }
    }

    public var modifiesSystem: Bool { self == .brew || cleanTarget != nil }

    /// Folder (relative to the home folder) and age of the files a cleanup task puts aside.
    public var cleanTarget: (folder: String, days: Int)? {
        switch self {
        case .caches: return ("Library/Caches", 7)
        case .logs: return ("Library/Logs", 30)
        case .derivedData: return ("Library/Developer/Xcode/DerivedData", 7)
        default: return nil
        }
    }

    /// `quarantine` receives the cleaned files; without it a cleanup cannot be applied.
    public func run(apply: Bool, cancel: CancelFlag, home: URL = Checks.home, quarantine: URL? = nil) -> TaskResult {
        if cancel.isCancelled { return TaskResult(.skipped, "Annulé.") }
        let result: TaskResult
        switch self {
        case .health: result = Checks.health(cancel)
        case .systemUpdates: result = Checks.systemUpdates(cancel)
        case .security: result = Checks.security(cancel)
        case .brew: result = Checks.brew(apply: apply, cancel: cancel)
        case .caches, .logs, .derivedData: result = Checks.clean(self, home: home, quarantine: quarantine, apply: apply, cancel: cancel)
        case .largeFiles: result = Checks.largeFiles(cancel)
        case .processes: result = Checks.processes(cancel)
        case .startup: result = Checks.startup()
        }
        return cancel.isCancelled ? TaskResult(.skipped, "Annulé.", result.details) : result
    }
}

public enum Checks {
    public static let home = FileManager.default.homeDirectoryForCurrentUser

    static func health(_ cancel: CancelFlag) -> TaskResult {
        var details: [String] = []
        var alerts = 0
        var unavailable = 0
        if let space = diskSpace() {
            let percent = Int(100 * Double(space.free) / Double(max(space.total, 1)))
            if percent < 10 { alerts += 1 }
            details.append("Espace libre : \(formatSize(space.free)) sur \(formatSize(space.total)) (\(percent) %)")
        } else {
            unavailable += 1
            details.append("Espace disque : indisponible")
        }
        let disk = runCommand("/usr/sbin/diskutil", ["info", "/"], cancel: cancel, timeout: 60)
        if let line = disk.lines.first(where: { $0.contains("SMART Status") }) {
            if line.contains("Failing") { alerts += 1 }
            // "Not Supported" means nothing was checked: never count it as healthy.
            else if !line.contains("Verified") { unavailable += 1 }
            details.append(line.trimmingCharacters(in: .whitespaces))
        } else {
            unavailable += 1
            details.append("État SMART : indisponible")
        }
        let power = runCommand("/usr/sbin/system_profiler", ["SPPowerDataType"], cancel: cancel, timeout: 60)
        let battery = power.lines.filter { $0.contains("Cycle Count") || $0.contains("Condition") || $0.contains("Maximum Capacity") }
        if battery.isEmpty {
            details.append("Batterie : aucune information (Mac de bureau ?)")
        } else {
            if battery.contains(where: { $0.contains("Condition") && !$0.contains("Normal") }) { alerts += 1 }
            details += battery.map { $0.trimmingCharacters(in: .whitespaces) }
        }
        details.append("Démarré depuis : \(Int(ProcessInfo.processInfo.systemUptime / 86400)) jour(s)")
        let status: Status = alerts > 0 || unavailable > 0 ? .warning : .success
        return TaskResult(status, "\(alerts) alerte(s), \(unavailable) contrôle(s) indisponible(s).", details)
    }

    static func diskSpace() -> (free: Int64, total: Int64)? {
        let keys: Set<URLResourceKey> = [.volumeAvailableCapacityForImportantUsageKey, .volumeTotalCapacityKey]
        guard let values = try? home.resourceValues(forKeys: keys),
              let free = values.volumeAvailableCapacityForImportantUsage,
              let total = values.volumeTotalCapacity
        else { return nil }
        return (free, Int64(total))
    }

    static func systemUpdates(_ cancel: CancelFlag) -> TaskResult {
        let output = runCommand("/usr/sbin/softwareupdate", ["--list"], cancel: cancel, timeout: 300)
        if output.code != 0 || output.interrupted { return TaskResult(.warning, "La recherche n'a pas abouti.", output.lines) }
        if output.text.contains("No new software available") { return TaskResult(.success, "Aucune mise à jour proposée.") }
        return TaskResult(.warning, "Consultez la liste, puis Réglages Système > Général > Mise à jour de logiciels.", output.lines)
    }

    static func security(_ cancel: CancelFlag) -> TaskResult {
        let checks: [(String, String, [String], String)] = [
            ("FileVault", "/usr/bin/fdesetup", ["status"], "FileVault is On"),
            ("Gatekeeper", "/usr/sbin/spctl", ["--status"], "assessments enabled"),
            ("Intégrité du système", "/usr/bin/csrutil", ["status"], "status: enabled"),
            ("Coupe-feu", "/usr/libexec/ApplicationFirewall/socketfilterfw", ["--getglobalstate"], "enabled")
        ]
        var details: [String] = []
        var alerts = 0
        for (name, path, arguments, expected) in checks {
            let output = runCommand(path, arguments, cancel: cancel, timeout: 30)
            let good = output.code == 0 && output.text.contains(expected)
            if !good { alerts += 1 }
            details.append("\(good ? "OK " : "[!]") \(name) : \(output.lines.first ?? "indisponible")")
        }
        return TaskResult(alerts == 0 ? .success : .warning, "\(alerts) point(s) à vérifier.", details)
    }

    static func brew(apply: Bool, cancel: CancelFlag) -> TaskResult {
        let candidates = ["/opt/homebrew/bin/brew", "/usr/local/bin/brew"]
        guard let path = candidates.first(where: { FileManager.default.isExecutableFile(atPath: $0) }) else {
            return TaskResult(.skipped, "Homebrew n'est pas installé.")
        }
        let output = runCommand(path, apply ? ["upgrade"] : ["outdated"], cancel: cancel, timeout: 1800)
        if output.code != 0 || output.interrupted { return TaskResult(.warning, "Homebrew n'a pas terminé correctement.", output.lines) }
        if apply { return TaskResult(.success, "Mise à jour terminée.", output.lines) }
        return TaskResult(.preview, "\(output.lines.count) ligne(s) signalée(s) par Homebrew.", output.lines)
    }

    static func clean(_ task: MaintenanceTask, home: URL, quarantine: URL?, apply: Bool, cancel: CancelFlag) -> TaskResult {
        guard let target = task.cleanTarget else { return TaskResult(.failed, "Tâche inattendue.") }
        if apply && quarantine == nil { return TaskResult(.failed, "Aucun dossier de mise de côté.") }
        let cutoff = Date().addingTimeInterval(-Double(target.days) * 86400)
        let outcome = Cleaner.collect(root: home.appendingPathComponent(target.folder),
                                      destination: quarantine?.appendingPathComponent(task.rawValue) ?? home,
                                      olderThan: cutoff, apply: apply, cancel: cancel)
        let size = formatSize(outcome.bytes)
        if !apply { return TaskResult(.preview, "\(outcome.count) fichier(s) (\(size)) seraient mis de côté.") }
        let note = "Restaurables \(History.keepDays) jours depuis Historique ; la place est libérée ensuite ou sur demande."
        return TaskResult(outcome.failed > 0 ? .warning : .success, "\(outcome.count) fichier(s) (\(size)) mis de côté, \(outcome.failed) échec(s).", [note])
    }

    static func largeFiles(_ cancel: CancelFlag) -> TaskResult {
        let keys: [URLResourceKey] = [.isRegularFileKey, .totalFileAllocatedSizeKey]
        let options: FileManager.DirectoryEnumerationOptions = [.skipsHiddenFiles, .skipsPackageDescendants]
        guard let walker = FileManager.default.enumerator(at: home, includingPropertiesForKeys: keys, options: options) else {
            return TaskResult(.failed, "Dossier personnel illisible.")
        }
        var files: [(path: String, bytes: Int64)] = []
        while let url = walker.nextObject() as? URL {
            if cancel.isCancelled { break }
            if walker.level == 1 && url.lastPathComponent == "Library" {
                walker.skipDescendants()
                continue
            }
            guard let values = try? url.resourceValues(forKeys: Set(keys)), values.isRegularFile == true else { continue }
            let size = Int64(values.totalFileAllocatedSize ?? 0)
            if size > 100_000_000 { files.append((url.path, size)) }
        }
        let top = files.sorted { $0.bytes > $1.bytes }.prefix(20)
        let details = top.map { "\(formatSize($0.bytes))  \($0.path)" }
        return TaskResult(.success, "\(files.count) fichier(s) de plus de 100 Mo dans les dossiers accessibles.", details)
    }

    static func processes(_ cancel: CancelFlag) -> TaskResult {
        var details: [String] = []
        var failures = 0
        for (title, flag) in [("Processeur (% CPU, % mémoire)", "-r"), ("Mémoire (% CPU, % mémoire)", "-m")] {
            let output = runCommand("/bin/ps", ["-A", flag, "-o", "%cpu=,%mem=,comm="], cancel: cancel, timeout: 30)
            if output.code != 0 { failures += 1 }
            details.append(title)
            details += output.lines.prefix(8)
        }
        return TaskResult(failures == 0 ? .success : .warning, "Instantané des processus.", details)
    }

    static func startup() -> TaskResult {
        let folders = [home.appendingPathComponent("Library/LaunchAgents").path, "/Library/LaunchAgents", "/Library/LaunchDaemons"]
        var details: [String] = []
        var count = 0
        for folder in folders {
            let names = ((try? FileManager.default.contentsOfDirectory(atPath: folder)) ?? []).filter { $0.hasSuffix(".plist") }.sorted()
            count += names.count
            details.append(folder)
            details += names.map { "  \($0)" }
        }
        details.append("Ouverture à la connexion : Réglages Système > Général > Ouverture.")
        return TaskResult(.success, "\(count) agent(s) ou démon(s) trouvés.", details)
    }
}

public enum Maintenance {
    /// Runs tasks in order and records them. The record is written before anything is moved,
    /// so files stay restorable even if the application is stopped half-way.
    @discardableResult
    public static func execute(_ tasks: [MaintenanceTask], apply: Bool, cancel: CancelFlag, home: URL = Checks.home,
                               history: History = History(), starting: ((Int, MaintenanceTask) -> Void)? = nil,
                               report: ((MaintenanceTask, TaskResult) -> Void)? = nil) -> String {
        let id = History.newID()
        var entry = HistoryEntry(id: id, date: Date(), applied: apply, results: [], origins: [:])
        if apply {
            for task in tasks {
                if let target = task.cleanTarget { entry.origins[task.rawValue] = home.appendingPathComponent(target.folder).path }
            }
        }
        let recorded = (try? history.record(entry)) != nil
        for (index, task) in tasks.enumerated() {
            if cancel.isCancelled { break }
            starting?(index, task)
            let result: TaskResult
            if apply && task.cleanTarget != nil && !recorded {
                result = TaskResult(.failed, "Historique impossible à écrire : rien n'a été déplacé.")
            } else {
                result = task.run(apply: apply, cancel: cancel, home: home, quarantine: try? history.quarantine(id))
            }
            entry.results.append(HistoryResult(title: task.title, status: result.status.rawValue, summary: result.summary))
            try? history.record(entry)
            report?(task, result)
        }
        return id
    }
}
