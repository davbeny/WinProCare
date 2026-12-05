import SwiftUI
import AppKit
import MacCareCore

enum Page: String, CaseIterable, Identifiable {
    case home = "Accueil", apps = "Applications", disk = "Disque", history = "Historique", tools = "Outils avancés"
    var id: String { rawValue }
}

struct Choice: Identifiable {
    let id = UUID()
    let label: String
    let action: () -> Void
}

struct Confirmation {
    let title: String
    let message: String
    let choices: [Choice]
}

enum AppsMode { case applications, startup }

struct Held {
    let count: Int
    let size: Int64
}

@MainActor
final class Model: ObservableObject {
    @Published var page = Page.home
    @Published var running = false
    @Published var status = "Prêt."
    @Published var progress = 0.0
    @Published var pending: Confirmation?

    @Published var analysis: Analysis?
    @Published var included: Set<String> = []

    @Published var appsMode = AppsMode.applications
    @Published var apps: [InstalledApp] = []
    @Published var launchItems: [LaunchItem] = []
    @Published var search = ""

    @Published var node: DiskNode?
    @Published var items: [DiskItem] = []
    @Published var diskNote = "Lecture seule tant que vous ne demandez rien. Cliquez sur un dossier pour y entrer."
    @Published var duplicates: [DuplicateGroup]?
    @Published var removed: Set<String> = []
    private var scan: DiskScan?

    @Published var entries: [HistoryEntry] = []
    @Published var held: [String: Held] = [:]

    @Published var selected: Set<MaintenanceTask> = [.health, .security, .caches]
    @Published var simulate = true
    @Published var log = ""

    private var cancel = CancelFlag()
    let home = Checks.home
    let history = History()

    func stop() {
        cancel.cancel()
        status = "Annulation en cours…"
    }

    func report(_ message: String, _ fraction: Double?) {
        if !running { return }
        status = message
        if let fraction { progress = fraction }
    }

    /// Runs `work` away from the interface. Returns nil if something else is already running.
    private func perform<T>(_ message: String, _ work: @escaping @Sendable (CancelFlag) -> T) async -> T? {
        if running { return nil }
        let flag = CancelFlag()
        cancel = flag
        running = true
        status = message
        progress = 0
        let value = await Task.detached(priority: .userInitiated) { work(flag) }.value
        running = false
        progress = 1
        return value
    }

    private nonisolated func post(_ message: String, _ fraction: Double?) {
        Task { @MainActor in self.report(message, fraction) }
    }

    func purgeExpired() { history.purgeExpired() }

    // MARK: analysis

    func analyze() async {
        analysis = nil
        let home = home
        guard let found = await perform("Analyse…", { flag in
            Analysis.analyze(Analysis.checks(home: home), cancel: flag) { index, total, title in
                self.post("Analyse : \(title)", Double(index) / Double(total))
            }
        }) else { return }
        analysis = found
        included = Set(found.recommendations.filter(\.selected).map(\.key))
        status = found.cancelled ? "Analyse annulée : résultats incomplets." : "\(found.checked) contrôle(s) sur \(found.total) effectué(s)."
    }

    var chosen: [Recommendation] { analysis?.recommendations.filter { $0.cleanup && included.contains($0.key) } ?? [] }

    func cleanSelection() {
        let tasks = chosen.compactMap { recommendation -> MaintenanceTask? in
            if case .task(let task) = recommendation.action { return task }
            return nil
        }
        request(tasks, apply: true, notice: chosen.map { "\($0.title) : \($0.risk)" }.joined(separator: "\n"))
    }

    // MARK: tasks

    func request(_ tasks: [MaintenanceTask], apply: Bool, notice: String = "") {
        if tasks.isEmpty { return }
        let changing = tasks.filter(\.modifiesSystem)
        if !apply || changing.isEmpty {
            Task { await execute(tasks, apply: apply) }
            return
        }
        let details = changing.map { "• \($0.title) : \($0.explanation)" }.joined(separator: "\n")
        pending = Confirmation(title: "Ces tâches vont modifier votre Mac", message: details + (notice.isEmpty ? "" : "\n\n" + notice),
                               choices: [Choice(label: "Continuer") { Task { await self.execute(tasks, apply: true) } }])
    }

    func execute(_ tasks: [MaintenanceTask], apply: Bool) async {
        if running { return }
        page = .tools
        log = apply ? "" : "SIMULATION : aucune modification.\n"
        let home = home, history = history
        let finished: Void? = await perform("Démarrage…", { flag in
            _ = Maintenance.execute(tasks, apply: apply, cancel: flag, home: home, history: history, starting: { index, task in
                self.post("\(index + 1)/\(tasks.count) : \(task.title)", Double(index) / Double(tasks.count))
            }, report: { task, result in
                var text = "\n■ \(task.title) : \(result.status.rawValue)\n\(result.summary)\n"
                text += result.details.map { "    \($0)\n" }.joined()
                DispatchQueue.main.async { self.log += text }
            })
        })
        if finished == nil { return }
        status = cancel.isCancelled ? "Annulé." : "Terminé."
        if apply && analysis != nil { status += " Relancez l'analyse pour actualiser l'accueil." }
    }

    func save() {
        let panel = NSSavePanel()
        panel.nameFieldStringValue = "Rapport MacCare.txt"
        guard panel.runModal() == .OK, let url = panel.url else { return }
        do {
            try log.write(to: url, atomically: true, encoding: .utf8)
            status = "Rapport enregistré."
        } catch {
            status = "Échec de l'enregistrement : \(error.localizedDescription)"
        }
    }

    // MARK: applications

    func loadApps(_ mode: AppsMode) async {
        appsMode = mode
        let home = home
        if mode == .applications {
            guard let found = await perform("Lecture des applications…", { flag in
                Apps.installed(folders: Apps.defaultFolders(home: home), measure: false, cancel: flag)
            }) else { return }
            // Names are shown at once; sizes fill in as they are measured.
            apps = found
            guard let measured = await perform("Mesure des tailles…", { flag in
                Apps.measure(found, cancel: flag) { path, size, count in
                    Task { @MainActor in
                        if let index = self.apps.firstIndex(where: { $0.path == path }) { self.apps[index].size = size }
                        self.report("Mesure des tailles : \(count)/\(found.count)", Double(count) / Double(max(found.count, 1)))
                    }
                }
            }) else { return }
            apps = measured
            if cancel.isCancelled {
                status = "Mesure interrompue : certaines tailles manquent."
                return
            }
        } else {
            guard let found = await perform("Lecture des lancements automatiques…", { Apps.launchItems(home: home, cancel: $0) }) else { return }
            launchItems = found
        }
        status = "Prêt."
    }

    private func isRunning(_ app: InstalledApp) -> Bool {
        !app.bundleID.isEmpty && !NSRunningApplication.runningApplications(withBundleIdentifier: app.bundleID).isEmpty
    }

    func askUninstall(_ app: InstalledApp) {
        if let reason = Apps.refusal(app, running: isRunning(app)) {
            status = reason
            return
        }
        let data = Apps.leftovers(of: app, home: home, others: apps)
        var message = "\(app.path)\nElle ira dans la Corbeille."
        var choices = [Choice(label: "Application seule") { Task { await self.uninstall(app, data: []) } }]
        if !data.isEmpty {
            message += "\n\nDonnées trouvées (réglages compris) :\n" + data.joined(separator: "\n")
            choices.append(Choice(label: "Application et données") { Task { await self.uninstall(app, data: data) } })
        }
        pending = Confirmation(title: "Désinstaller \(app.name) ?", message: message, choices: choices)
    }

    func uninstall(_ app: InstalledApp, data: [String]) async {
        let running = isRunning(app)
        let history = history
        guard let result = await perform("Désinstallation de \(app.name)…", { _ -> TaskResult in
            let result = Apps.uninstall(app, data: data, running: running)
            try? history.record(HistoryEntry(id: History.newID(), date: Date(), applied: true,
                results: [HistoryResult(title: "Applications", status: result.status.rawValue, summary: result.summary)], origins: [:]))
            return result
        }) else { return }
        if !Disk.exists(app.path) { apps.removeAll { $0.path == app.path } }
        status = result.summary
    }

    func toggle(_ item: LaunchItem) {
        do {
            try Apps.setLaunchItem(item, enabled: !item.enabled)
            launchItems = Apps.launchItems(home: home)
            status = "\(item.label) : \(item.enabled ? "désactivé" : "activé") à partir de la prochaine ouverture de session."
        } catch {
            status = error.localizedDescription
        }
    }

    // MARK: disk

    func scanFolder(_ path: String) async {
        duplicates = nil
        node = nil
        items = []
        guard let found = await perform("Analyse du disque…", { flag in
            Disk.scan(path, cancel: flag) { self.post("Analyse du disque : \($0) fichiers…", nil) }
        }) else { return }
        if found.cancelled {
            status = "Analyse annulée."
            return
        }
        scan = found
        status = "\(found.files) fichiers analysés, \(found.inaccessible) dossier(s) inaccessible(s), \(found.skippedVolumes) autre(s) volume(s) ignoré(s)."
        diskNote = "Espace réellement occupé. " + status
        show(found.root)
    }

    func chooseFolder() {
        let panel = NSOpenPanel()
        panel.canChooseDirectories = true
        panel.canChooseFiles = false
        guard panel.runModal() == .OK, let url = panel.url else { return }
        Task { await scanFolder(url.path) }
    }

    func show(_ folder: DiskNode) {
        node = folder
        items = Disk.items(folder)
    }

    func up() {
        if let parent = node?.parent { show(parent) }
    }

    func reveal(_ path: String) {
        NSWorkspace.shared.activateFileViewerSelecting([URL(fileURLWithPath: path)])
    }

    func askTrash(_ item: DiskItem) {
        pending = Confirmation(title: "Mettre à la Corbeille ?", message: "\(item.path)\n\(formatSize(item.size))",
                               choices: [Choice(label: "Mettre à la Corbeille") { self.trash(item) }])
    }

    func trash(_ item: DiskItem) {
        do {
            try Files.moveToTrash(item.path, home: home)
            if let node {
                Disk.forget(item, in: node)
                show(node)
            }
            status = "Mis à la Corbeille : \(item.path)"
        } catch {
            status = error.localizedDescription
        }
    }

    func findDuplicates() async {
        duplicates = []
        removed = []
        let home = home
        guard let found = await perform("Recherche des doublons…", { flag in
            let value = Files.duplicates(in: Files.userFolders(home: home), cancel: flag) { index, total in
                self.post("Comparaison des fichiers", Double(index) / Double(max(total, 1)))
            }
            return (value.groups, value.unreadable, flag.isCancelled)
        }) else { return }
        duplicates = found.0
        status = found.2 ? "Recherche annulée : résultats incomplets."
            : "\(found.0.count) groupe(s) de doublons, \(formatSize(found.0.reduce(0) { $0 + $1.wasted })) en double, \(found.1) élément(s) illisible(s)."
        diskNote = status + " Dossiers personnels, fichiers d'au moins 1 Mo, hors fichiers cachés, paquets et fichiers restés dans iCloud."
    }

    func askRemove(_ path: String, _ group: DuplicateGroup) {
        pending = Confirmation(title: "Mettre cette copie à la Corbeille ?", message: path,
                               choices: [Choice(label: "Mettre à la Corbeille") { Task { await self.remove(path, group) } }])
    }

    func remove(_ path: String, _ group: DuplicateGroup) async {
        let home = home
        guard let failure = await perform("Vérification de la copie…", { _ -> String? in
            do { try Files.removeDuplicate(path, group: group.paths, home: home) } catch { return error.localizedDescription }
            return nil
        }) else { return }
        if failure == nil { removed.insert(path) }
        status = failure ?? "Mis à la Corbeille : \(path)"
    }

    // MARK: history

    /// Counting kept files can take a while after a large cleanup: never on the interface thread.
    func loadHistory() async {
        let history = history
        guard let found = await perform("Lecture de l'historique…", { _ -> ([HistoryEntry], [String: Held]) in
            let entries = history.entries()
            var held: [String: Held] = [:]
            for entry in entries where !entry.origins.isEmpty {
                let files = history.heldFiles(entry.id)
                if !files.isEmpty { held[entry.id] = Held(count: files.count, size: files.reduce(0) { $0 + $1.size }) }
            }
            return (entries, held)
        }) else { return }
        (entries, held) = found
        status = "Prêt."
    }

    func restore(_ id: String) async {
        let history = history
        guard let message = await perform("Restauration…", { _ -> String in
            do {
                let outcome = try history.restore(id)
                return "\(outcome.restored) fichier(s) restauré(s), \(outcome.kept) laissé(s) de côté."
            } catch {
                return error.localizedDescription
            }
        }) else { return }
        await loadHistory()
        status = message
    }

    func askPurge(_ id: String) {
        pending = Confirmation(title: "Supprimer définitivement ces fichiers ?", message: "Ils ne pourront plus être restaurés.",
                               choices: [Choice(label: "Supprimer") { Task { await self.purge(id) } }])
    }

    func purge(_ id: String) async {
        let history = history
        guard let message = await perform("Suppression…", { _ -> String in
            do {
                try history.purge(id)
                return "Espace libéré."
            } catch {
                return error.localizedDescription
            }
        }) else { return }
        await loadHistory()
        status = message
    }
}
