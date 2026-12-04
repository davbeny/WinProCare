import SwiftUI
import AppKit
import MacCareCore

@main
struct MacCareApp: App {
    var body: some Scene {
        WindowGroup("MacCare") {
            ContentView().frame(minWidth: 900, minHeight: 600)
        }
    }
}

@MainActor
final class Model: ObservableObject {
    @Published var selected: Set<MaintenanceTask> = [.health, .security, .caches]
    @Published var simulate = true
    @Published var running = false
    @Published var status = "Prêt."
    @Published var progress = 0.0
    @Published var log = ""
    private var cancel = CancelFlag()

    func stop() {
        cancel.cancel()
        status = "Annulation en cours…"
    }

    func start() {
        let tasks = MaintenanceTask.allCases.filter { selected.contains($0) }
        guard !tasks.isEmpty, !running else { return }
        let apply = !simulate
        let flag = CancelFlag()
        cancel = flag
        running = true
        log = apply ? "" : "SIMULATION : aucune modification.\n"
        progress = 0
        Task {
            var problems = 0
            for (index, task) in tasks.enumerated() {
                status = "\(index + 1)/\(tasks.count) : \(task.title)"
                let result = await Task.detached { task.run(apply: apply, cancel: flag) }.value
                if result.status == .failed || result.status == .warning { problems += 1 }
                log += "\n■ \(task.title) : \(result.status.rawValue)\n\(result.summary)\n"
                log += result.details.map { "    \($0)\n" }.joined()
                progress = Double(index + 1) / Double(tasks.count)
            }
            status = flag.isCancelled ? "Annulé." : "Terminé. \(problems) tâche(s) à vérifier."
            running = false
        }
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
}

struct ContentView: View {
    @StateObject private var model = Model()
    @State private var confirming = false

    var body: some View {
        HSplitView {
            List(MaintenanceTask.allCases) { task in
                Toggle(isOn: Binding(
                    get: { model.selected.contains(task) },
                    set: { on in
                        if on { model.selected.insert(task) } else { model.selected.remove(task) }
                    })) {
                    VStack(alignment: .leading, spacing: 2) {
                        Text(task.title).font(.headline)
                        Text(task.explanation).font(.caption).foregroundColor(.secondary)
                        Text(task.modifiesSystem ? "Modifie le Mac" : "Lecture seule")
                            .font(.caption2).foregroundColor(task.modifiesSystem ? .orange : .green)
                    }
                }
                .padding(.vertical, 4)
            }
            .disabled(model.running)
            .frame(minWidth: 340, idealWidth: 380)

            VStack(alignment: .leading, spacing: 12) {
                ScrollView {
                    Text(model.log.isEmpty ? "Choisissez des tâches puis cliquez sur Lancer." : model.log)
                        .font(.system(.body, design: .monospaced))
                        .textSelection(.enabled)
                        .frame(maxWidth: .infinity, alignment: .leading)
                }
                Text(model.status)
                ProgressView(value: model.progress)
                HStack {
                    Toggle("Simulation", isOn: $model.simulate).disabled(model.running)
                    Spacer()
                    Button("Enregistrer le rapport") { model.save() }.disabled(model.running || model.log.isEmpty)
                    Button("Annuler") { model.stop() }.disabled(!model.running)
                    Button("Lancer") {
                        if !model.simulate && model.selected.contains(where: { $0.modifiesSystem }) {
                            confirming = true
                        } else {
                            model.start()
                        }
                    }
                    .buttonStyle(.borderedProminent)
                    .disabled(model.running || model.selected.isEmpty)
                }
            }
            .padding()
            .frame(minWidth: 480)
        }
        .confirmationDialog("Ces tâches vont modifier votre Mac. Continuer ?", isPresented: $confirming) {
            Button("Continuer") { model.start() }
            Button("Annuler", role: .cancel) {}
        }
    }
}
