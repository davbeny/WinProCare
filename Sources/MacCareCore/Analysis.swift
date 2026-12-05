import Foundation

public enum RecommendationAction: Equatable, Sendable {
    case none, disk, startup
    case task(MaintenanceTask)
    case settings(String)
}

public struct Recommendation: Identifiable, Sendable {
    public let key: String
    public let severity: Int
    public let title: String
    public let why: String
    public let risk: String
    public var gain: Int64 = 0
    public var action: RecommendationAction = .none
    /// Can be part of the grouped cleanup; `selected` is its initial state.
    public var cleanup = false
    public var selected = false
    public var id: String { key }
}

/// What was measured. nil means "not measured": it never produces nor hides a verdict.
public struct Facts: Sendable {
    public var freeSpace: Int64?, totalSpace: Int64?
    public var updates: Int?
    public var fileVault: Bool?, firewall: Bool?, gatekeeper: Bool?, integrity: Bool?
    public var batteryCondition: String?
    public var uptimeDays: Int?
    public var caches: Int64?, logs: Int64?, derivedData: Int64?, trash: Int64?, backups: Int64?
    public var launchItems: Int?
    public init() {}
}

public struct Analysis: Sendable {
    public var recommendations: [Recommendation] = []
    public var others = 0
    public var checked = 0
    public var total = 0
    public var unavailable: [String] = []
    public var cancelled = false

    public static func recommend(_ facts: Facts) -> [Recommendation] {
        var found: [Recommendation] = []
        if let free = facts.freeSpace, let total = facts.totalSpace, total > 0 {
            let percent = Int(100 * free / total)
            if percent < 20 {
                found.append(Recommendation(key: "space", severity: percent < 10 ? 3 : 2, title: "Le disque se remplit",
                    why: "Il reste \(formatSize(free)) (\(percent) %).", risk: "Aucun : explorer le disque ne supprime rien.", action: .disk))
            }
        }
        if let count = facts.updates, count > 0 {
            found.append(Recommendation(key: "updates", severity: 3, title: "\(count) mise(s) à jour macOS proposée(s)",
                why: "Elles peuvent corriger des failles de sécurité.", risk: "Sauvegardez avant. L'installation se fait dans Réglages Système.",
                action: .settings("x-apple.systempreferences:com.apple.Software-Update-Settings.extension")))
        }
        let security = "x-apple.systempreferences:com.apple.settings.PrivacySecurity.extension"
        if facts.gatekeeper == false {
            found.append(Recommendation(key: "gatekeeper", severity: 3, title: "Gatekeeper est désactivé",
                why: "Les applications non vérifiées peuvent s'ouvrir sans contrôle.", risk: "Aucune action automatique.", action: .settings(security)))
        }
        if facts.integrity == false {
            found.append(Recommendation(key: "integrity", severity: 3, title: "La protection de l'intégrité du système n'est pas pleinement active",
                why: "macOS est moins protégé contre les modifications.", risk: "Se réactive depuis le mode de récupération."))
        }
        if facts.fileVault == false {
            found.append(Recommendation(key: "filevault", severity: 2, title: "FileVault est désactivé",
                why: "En cas de vol, vos données sont moins protégées.", risk: "Conservez la clé de secours.", action: .settings(security)))
        }
        if facts.firewall == false {
            found.append(Recommendation(key: "firewall", severity: 2, title: "Le coupe-feu de macOS est désactivé",
                why: "Votre box ou un autre outil peuvent déjà vous protéger.", risk: "Aucune action automatique.", action: .settings(security)))
        }
        if let condition = facts.batteryCondition, condition != "Normal" {
            found.append(Recommendation(key: "battery", severity: 2, title: "La batterie demande attention",
                why: "macOS indique : \(condition).", risk: "Information."))
        }
        if let size = facts.caches, size >= 200_000_000 {
            found.append(Recommendation(key: "caches", severity: 2, title: "\(formatSize(size)) de caches anciens",
                why: "Fichiers de plus de 7 jours, hors caches d'Apple. Ils se reconstituent au besoin.",
                risk: "Faible. Restaurables 7 jours depuis Historique ; la place est libérée ensuite ou sur demande.",
                gain: size, action: .task(.caches), cleanup: true, selected: true))
        }
        if let size = facts.logs, size >= 100_000_000 {
            found.append(Recommendation(key: "logs", severity: 1, title: "\(formatSize(size)) d'anciens journaux",
                why: "Journaux de plus de 30 jours.", risk: "Faible. Restaurables 7 jours depuis Historique.",
                gain: size, action: .task(.logs), cleanup: true, selected: true))
        }
        if let size = facts.derivedData, size >= 1_000_000_000 {
            found.append(Recommendation(key: "derived", severity: 1, title: "\(formatSize(size)) de données de compilation Xcode",
                why: "Xcode les reconstruit. Fermez Xcode avant.", risk: "Faible : la prochaine compilation sera plus longue. Restaurables 7 jours.",
                gain: size, action: .task(.derivedData), cleanup: true))
        }
        if let size = facts.backups, size >= 5_000_000_000 {
            found.append(Recommendation(key: "backups", severity: 1, title: "\(formatSize(size)) de sauvegardes d'iPhone ou d'iPad",
                why: "Gérez-les depuis le Finder, appareil branché.", risk: "MacCare ne les supprime jamais."))
        }
        if let size = facts.trash, size >= 500_000_000 {
            found.append(Recommendation(key: "trash", severity: 1, title: "La Corbeille contient \(formatSize(size))",
                why: "Videz-la depuis le Finder après vérification.", risk: "MacCare ne vide pas la Corbeille à votre place."))
        }
        if let days = facts.uptimeDays, days >= 14 {
            found.append(Recommendation(key: "uptime", severity: 1, title: "Pas redémarré depuis \(days) jours",
                why: "Un redémarrage libère des ressources et termine certaines mises à jour.", risk: "Enregistrez votre travail avant."))
        }
        if let count = facts.launchItems, count >= 8 {
            found.append(Recommendation(key: "startup", severity: 1, title: "\(count) agents se lancent avec votre session",
                why: "En désactiver certains peut alléger le Mac.", risk: "Réversible à tout moment.", action: .startup))
        }
        return found.enumerated().sorted {
            ($0.element.severity, $0.element.gain, -$0.offset) > ($1.element.severity, $1.element.gain, -$1.offset)
        }.map(\.element)
    }

    public typealias Check = (title: String, run: (inout Facts, CancelFlag) throws -> Void)

    static func command(_ path: String, _ arguments: [String], _ cancel: CancelFlag, timeout: TimeInterval = 60) throws -> String {
        let output = runCommand(path, arguments, cancel: cancel, timeout: timeout)
        if output.interrupted { throw HistoryError("pas de réponse à temps.") }
        if output.code != 0 { throw HistoryError(output.lines.first ?? "code \(output.code)") }
        return output.text
    }

    /// true / false when the answer is explicit, otherwise the check counts as not done.
    static func state(_ text: String, on: String, off: String) throws -> Bool {
        if text.contains(off) { return false }
        if text.contains(on) { return true }
        throw HistoryError("réponse non reconnue.")
    }

    static func folderSize(_ url: URL, _ cancel: CancelFlag) throws -> Int64 {
        if !Disk.exists(url.path) { return 0 }
        _ = try FileManager.default.contentsOfDirectory(atPath: url.path)
        return Disk.scan(url.path, cancel: cancel).root.size
    }

    public static func countUpdates(_ text: String) throws -> Int {
        if text.contains("No new software available") { return 0 }
        let count = text.split(separator: "\n").filter { $0.trimmingCharacters(in: .whitespaces).hasPrefix("* ") }.count
        if count == 0 { throw HistoryError("réponse non reconnue.") }
        return count
    }

    public static func checks(home: URL) -> [Check] {
        let library = home.appendingPathComponent("Library")
        func old(_ task: MaintenanceTask, _ cancel: CancelFlag) -> Int64 {
            let target = task.cleanTarget!
            return Cleaner.collect(root: home.appendingPathComponent(target.folder), destination: home, olderThan:
                Date().addingTimeInterval(-Double(target.days) * 86400), apply: false, cancel: cancel).bytes
        }
        return [
            ("Espace disque", { facts, _ in
                guard let space = Checks.diskSpace() else { throw HistoryError("indisponible.") }
                facts.freeSpace = space.free
                facts.totalSpace = space.total
            }),
            ("Mises à jour macOS", { facts, cancel in
                facts.updates = try countUpdates(command("/usr/sbin/softwareupdate", ["--list"], cancel, timeout: 120))
            }),
            ("FileVault", { facts, cancel in
                facts.fileVault = try state(command("/usr/bin/fdesetup", ["status"], cancel), on: "FileVault is On", off: "FileVault is Off")
            }),
            ("Coupe-feu", { facts, cancel in
                facts.firewall = try state(command("/usr/libexec/ApplicationFirewall/socketfilterfw", ["--getglobalstate"], cancel), on: "enabled", off: "disabled")
            }),
            ("Gatekeeper", { facts, cancel in
                // "spctl --status" exits with an error code when assessments are disabled: read the text.
                let output = runCommand("/usr/sbin/spctl", ["--status"], cancel: cancel, timeout: 30)
                facts.gatekeeper = try state(output.text, on: "assessments enabled", off: "assessments disabled")
            }),
            ("Intégrité du système", { facts, cancel in
                let text = try command("/usr/bin/csrutil", ["status"], cancel)
                facts.integrity = try state(text, on: "status: enabled.", off: text.contains("status: enabled.") ? "\u{0}" : "status:")
            }),
            ("Batterie", { facts, cancel in
                let text = try command("/usr/sbin/system_profiler", ["SPPowerDataType"], cancel)
                let line = text.split(separator: "\n").first { $0.contains("Condition:") }
                facts.batteryCondition = line.map { $0.components(separatedBy: ":").last!.trimmingCharacters(in: .whitespaces) }
            }),
            ("Durée depuis le démarrage", { facts, _ in facts.uptimeDays = Int(ProcessInfo.processInfo.systemUptime / 86400) }),
            ("Caches", { facts, cancel in facts.caches = old(.caches, cancel) }),
            ("Journaux", { facts, cancel in facts.logs = old(.logs, cancel) }),
            ("Données Xcode", { facts, cancel in facts.derivedData = old(.derivedData, cancel) }),
            ("Corbeille", { facts, cancel in facts.trash = try folderSize(home.appendingPathComponent(".Trash"), cancel) }),
            ("Sauvegardes d'appareils", { facts, cancel in
                facts.backups = try folderSize(library.appendingPathComponent("Application Support/MobileSync/Backup"), cancel)
            }),
            ("Lancements automatiques", { facts, cancel in
                facts.launchItems = Apps.launchItems(home: home, cancel: cancel).filter { $0.canToggle && $0.enabled }.count
            })
        ]
    }

    public static func analyze(_ checks: [Check], cancel: CancelFlag = CancelFlag(), progress: ((Int, Int, String) -> Void)? = nil) -> Analysis {
        var result = Analysis()
        var facts = Facts()
        result.total = checks.count
        for (index, check) in checks.enumerated() {
            if cancel.isCancelled { break }
            progress?(index, checks.count, check.title)
            var attempt = facts
            do {
                try check.run(&attempt, cancel)
                if cancel.isCancelled { break }
                facts = attempt
                result.checked += 1
            } catch {
                result.unavailable.append("\(check.title) : \(error.localizedDescription)")
            }
        }
        result.cancelled = cancel.isCancelled
        let all = recommend(facts)
        result.recommendations = Array(all.prefix(5))
        result.others = all.count - result.recommendations.count
        return result
    }
}
