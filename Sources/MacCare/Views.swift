import SwiftUI
import AppKit
import MacCareCore

struct Card<Content: View>: View {
    var accent: Color = .clear
    @ViewBuilder let content: Content

    var body: some View {
        VStack(alignment: .leading, spacing: 5) { content }
            .padding(12)
            .frame(maxWidth: .infinity, alignment: .leading)
            .background(Color.primary.opacity(0.05))
            .overlay(alignment: .leading) { accent.frame(width: 5) }
            .clipShape(RoundedRectangle(cornerRadius: 10))
    }
}

struct HomeView: View {
    @ObservedObject var model: Model

    var body: some View {
        VStack(alignment: .leading, spacing: 12) {
            HStack(spacing: 16) {
                Button("Analyser mon Mac") { Task { await model.analyze() } }
                    .buttonStyle(.borderedProminent)
                    .controlSize(.large)
                Text("L'analyse ne modifie rien. Elle propose au plus cinq actions, avec leur gain et leur risque.")
                    .foregroundColor(.secondary)
            }
            ScrollView {
                VStack(spacing: 10) {
                    if let found = model.analysis { results(found) }
                }
            }
        }
    }

    @ViewBuilder
    private func results(_ found: Analysis) -> some View {
        Card {
            Text("\(found.recommendations.filter { $0.severity == 3 }.count) point(s) important(s)  ·  \(formatSize(found.recommendations.filter(\.cleanup).reduce(0) { $0 + $1.gain })) récupérables")
                .font(.title2.bold())
            if found.recommendations.contains(where: \.cleanup) {
                Text("Seuls les nettoyages restaurables et à faible risque sont cochés d'office.").foregroundColor(.secondary)
                Button("Nettoyer la sélection (\(formatSize(model.chosen.reduce(0) { $0 + $1.gain })))") { model.cleanSelection() }
                    .buttonStyle(.borderedProminent)
                    .disabled(model.chosen.isEmpty)
            }
        }
        ForEach(found.recommendations) { item in
            Card(accent: item.severity == 3 ? .red : item.severity == 2 ? .orange : .blue) {
                Text(["", "FACULTATIF", "CONSEILLÉ", "IMPORTANT"][item.severity]).font(.caption).foregroundColor(.secondary)
                Text(item.title).font(.headline)
                Text(item.why)
                Text("Risque : \(item.risk)").foregroundColor(.secondary)
                HStack {
                    if item.cleanup {
                        Toggle("Inclure", isOn: Binding(
                            get: { model.included.contains(item.key) },
                            set: { if $0 { model.included.insert(item.key) } else { model.included.remove(item.key) } }))
                    }
                    action(item)
                }
            }
        }
        if found.recommendations.isEmpty { Card { Text("Rien d'urgent parmi les points contrôlés.").font(.headline) } }
        if found.others > 0 { Text("\(found.others) autre(s) suggestion(s) moins prioritaire(s).").foregroundColor(.secondary) }
        if !found.unavailable.isEmpty {
            Card {
                Text("Non vérifié (à ne pas considérer comme sain) :").font(.headline)
                ForEach(found.unavailable, id: \.self) { Text($0).foregroundColor(.secondary) }
            }
        }
    }

    @ViewBuilder
    private func action(_ item: Recommendation) -> some View {
        switch item.action {
        case .none:
            EmptyView()
        case .task(let task):
            Button("Voir le détail") { model.request([task], apply: false) }
            Button("Appliquer") { model.request([task], apply: true, notice: "Risque : " + item.risk) }
        case .disk:
            Button("Explorer le disque") {
                model.page = .disk
                Task { await model.scanFolder(model.home.path) }
            }
        case .startup:
            Button("Gérer le démarrage") {
                model.page = .apps
                Task { await model.loadApps(.startup) }
            }
        case .settings(let address):
            Button("Ouvrir les Réglages Système") {
                if let url = URL(string: address) { NSWorkspace.shared.open(url) }
            }
        }
    }
}

struct AppsView: View {
    @ObservedObject var model: Model

    private var shownApps: [InstalledApp] {
        model.apps.filter { model.search.isEmpty || $0.name.localizedCaseInsensitiveContains(model.search) }
    }
    private var shownItems: [LaunchItem] {
        model.launchItems.filter { model.search.isEmpty || $0.label.localizedCaseInsensitiveContains(model.search) }
    }

    var body: some View {
        VStack(alignment: .leading, spacing: 8) {
            HStack {
                Button("Applications") { Task { await model.loadApps(.applications) } }
                Button("Démarrage") { Task { await model.loadApps(.startup) } }
                TextField("Rechercher", text: $model.search).textFieldStyle(.roundedBorder)
            }
            Text(model.appsMode == .applications
                 ? "\(shownApps.count) application(s). La désinstallation passe par la Corbeille ; les applications d'Apple sont protégées."
                 : "\(shownItems.count) élément(s). Seuls vos agents se désactivent ici, de façon réversible. Les « éléments d'ouverture » sont dans Réglages Système > Général > Ouverture.")
                .foregroundColor(.secondary)
            ScrollView {
                LazyVStack(spacing: 6) {
                    if model.appsMode == .applications {
                        ForEach(shownApps) { app in
                            Card {
                                HStack {
                                    Image(nsImage: NSWorkspace.shared.icon(forFile: app.path)).resizable().frame(width: 32, height: 32)
                                    VStack(alignment: .leading) {
                                        Text(app.name).font(.headline)
                                        Text("\(formatSize(app.size))  ·  version \(app.version)  ·  \(app.bundleID)")
                                            .font(.caption).foregroundColor(.secondary).lineLimit(1)
                                    }
                                    Spacer()
                                    if app.isProtected { Text("protégée").foregroundColor(.secondary) }
                                    else { Button("Désinstaller") { model.askUninstall(app) } }
                                }
                            }
                        }
                    } else {
                        ForEach(shownItems) { item in
                            Card {
                                HStack {
                                    VStack(alignment: .leading) {
                                        Text("\(item.label)  ·  \(item.enabled ? "activé" : "désactivé")").font(.headline).lineLimit(1)
                                        Text(item.command).font(.caption).foregroundColor(.secondary).lineLimit(1)
                                    }
                                    Spacer()
                                    if item.canToggle { Button(item.enabled ? "Désactiver" : "Activer") { model.toggle(item) } }
                                    else { Text("administrateur").foregroundColor(.secondary) }
                                }
                            }
                        }
                    }
                }
            }
        }
        .task {
            if model.apps.isEmpty && model.appsMode == .applications { await model.loadApps(.applications) }
        }
    }
}

struct TreemapView: View {
    @ObservedObject var model: Model
    private let colors: [Color] = [.blue, .purple, .teal, .orange, .pink, .green]

    var body: some View {
        GeometryReader { area in
            let shown = Array(model.items.filter { $0.size > 0 }.prefix(30))
            let rects = Disk.treemap(shown.map(\.size), width: area.size.width, height: area.size.height)
            ZStack(alignment: .topLeading) {
                ForEach(rects, id: \.index) { rect in
                    let item = shown[rect.index]
                    VStack(alignment: .leading) {
                        if rect.width > 70 && rect.height > 36 {
                            Text(item.name).lineLimit(1)
                            Text(formatSize(item.size)).lineLimit(1)
                        }
                    }
                    .font(.caption)
                    .foregroundColor(.white)
                    .padding(rect.width > 12 && rect.height > 12 ? 5 : 0)
                    .frame(width: max(rect.width - 2, 0), height: max(rect.height - 2, 0), alignment: .topLeading)
                    .background(item.isFolder ? colors[rect.index % colors.count] : Color.gray)
                    .clipped()
                    .contentShape(Rectangle())
                    .help("\(item.name)\n\(formatSize(item.size))")
                    .onTapGesture { if let folder = item.node { model.show(folder) } }
                    .offset(x: rect.x, y: rect.y)
                }
            }
        }
    }
}

struct DiskView: View {
    @ObservedObject var model: Model

    var body: some View {
        VStack(alignment: .leading, spacing: 8) {
            HStack {
                Button("Analyser mon dossier") { Task { await model.scanFolder(model.home.path) } }.buttonStyle(.borderedProminent)
                Button("Applications") { Task { await model.scanFolder("/Applications") } }
                Button("Choisir un dossier…") { model.chooseFolder() }
                Button("Chercher les doublons") { Task { await model.findDuplicates() } }
                Spacer()
                Button("Dossier parent") { model.up() }.disabled(model.duplicates != nil || model.node?.parent == nil)
            }
            if model.duplicates == nil, let node = model.node {
                Text("\(node.path)  ·  \(formatSize(node.size))").font(.headline).lineLimit(1)
            }
            Text(model.diskNote).foregroundColor(.secondary)
            if let groups = model.duplicates { duplicateList(groups) } else { explorer }
        }
    }

    private var explorer: some View {
        HStack(spacing: 12) {
            ScrollView {
                LazyVStack(spacing: 4) {
                    ForEach(Array(model.items.prefix(100))) { item in row(item) }
                }
            }
            .frame(width: 420)
            TreemapView(model: model)
        }
    }

    private func row(_ item: DiskItem) -> some View {
        HStack(spacing: 4) {
            Button {
                if let folder = item.node { model.show(folder) }
            } label: {
                VStack(alignment: .leading, spacing: 3) {
                    HStack {
                        Image(systemName: item.isFolder ? "folder.fill" : "doc")
                        Text(item.name).lineLimit(1)
                        Spacer()
                        Text(formatSize(item.size)).bold()
                    }
                    ProgressView(value: min(1, Double(item.size) / Double(max(model.node?.size ?? 1, 1))))
                }
                .contentShape(Rectangle())
                .padding(6)
                .background(Color.primary.opacity(0.05))
                .cornerRadius(6)
            }
            .buttonStyle(.plain)
            if !item.isRest {
                Button { model.reveal(item.path) } label: { Image(systemName: "magnifyingglass") }.help("Montrer dans le Finder")
                Button { model.askTrash(item) } label: { Image(systemName: "trash") }
                    .help("Mettre à la Corbeille")
                    .disabled(!Files.trashable(item.path, home: model.home))
            }
        }
    }

    private func duplicateList(_ groups: [DuplicateGroup]) -> some View {
        ScrollView {
            LazyVStack(spacing: 8) {
                ForEach(Array(groups.prefix(100))) { group in
                    Card {
                        Text("\(group.paths.count) copies identiques de \(formatSize(group.size))").font(.headline)
                        ForEach(group.paths, id: \.self) { path in
                            HStack {
                                Text(path).lineLimit(1).truncationMode(.middle).textSelection(.enabled)
                                Spacer()
                                Button { model.reveal(path) } label: { Image(systemName: "magnifyingglass") }
                                Button(model.removed.contains(path) ? "Dans la Corbeille" : "Mettre à la Corbeille") { model.askRemove(path, group) }
                                    .disabled(model.removed.contains(path) || !Files.trashable(path, home: model.home))
                            }
                        }
                    }
                }
            }
        }
    }
}

struct HistoryView: View {
    @ObservedObject var model: Model

    var body: some View {
        VStack(alignment: .leading, spacing: 8) {
            Text("Les fichiers nettoyés par MacCare sont restaurables ici pendant \(History.keepDays) jours. La Corbeille se restaure depuis le Finder.")
                .foregroundColor(.secondary)
            ScrollView {
                LazyVStack(spacing: 8) {
                    if model.entries.isEmpty { Text("Aucune opération pour le moment.").foregroundColor(.secondary) }
                    ForEach(model.entries) { entry in card(entry) }
                }
            }
        }
        .onAppear { model.loadHistory() }
    }

    private func card(_ entry: HistoryEntry) -> some View {
        let held = model.history.heldFiles(entry.id)
        return Card {
            Text("\(entry.date.formatted(date: .abbreviated, time: .shortened))  ·  \(entry.applied ? "Appliqué" : "Simulation")").font(.headline)
            ForEach(Array(entry.results.enumerated()), id: \.offset) { Text("\($0.element.title) : \($0.element.summary)") }
            if !held.isEmpty {
                Text("\(held.count) fichier(s) restaurables (\(formatSize(held.reduce(0) { $0 + $1.size }))).").foregroundColor(.secondary)
                HStack {
                    Button("Restaurer les fichiers") { model.restore(entry.id) }.buttonStyle(.borderedProminent)
                    Button("Libérer l'espace maintenant") { model.askPurge(entry.id) }
                }
            }
        }
    }
}

struct ToolsView: View {
    @ObservedObject var model: Model

    var body: some View {
        HSplitView {
            List(MaintenanceTask.allCases) { task in
                Toggle(isOn: Binding(
                    get: { model.selected.contains(task) },
                    set: { if $0 { model.selected.insert(task) } else { model.selected.remove(task) } })) {
                    VStack(alignment: .leading, spacing: 2) {
                        Text(task.title).font(.headline)
                        Text(task.explanation).font(.caption).foregroundColor(.secondary)
                        Text(task.modifiesSystem ? "Modifie le Mac" : "Lecture seule")
                            .font(.caption2).foregroundColor(task.modifiesSystem ? .orange : .green)
                    }
                }
                .padding(.vertical, 4)
            }
            .frame(minWidth: 340, idealWidth: 380, maxWidth: 460)

            VStack(alignment: .leading, spacing: 12) {
                ScrollView {
                    Text(model.log.isEmpty ? "Choisissez des tâches puis cliquez sur Lancer." : model.log)
                        .font(.system(.body, design: .monospaced))
                        .textSelection(.enabled)
                        .frame(maxWidth: .infinity, alignment: .leading)
                }
                HStack {
                    Toggle("Simulation (aucune modification)", isOn: $model.simulate)
                    Spacer()
                    Button("Enregistrer le rapport") { model.save() }.disabled(model.log.isEmpty)
                    Button("Lancer") {
                        model.request(MaintenanceTask.allCases.filter { model.selected.contains($0) }, apply: !model.simulate)
                    }
                    .buttonStyle(.borderedProminent)
                    .disabled(model.selected.isEmpty)
                }
            }
            .padding(.leading, 10)
            .frame(minWidth: 480)
        }
    }
}
