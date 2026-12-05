import SwiftUI
import AppKit
import MacCareCore

@main
struct MacCareApp: App {
    @StateObject private var model = Model()

    var body: some Scene {
        WindowGroup("MacCare") {
            ContentView(model: model)
                .frame(minWidth: 940, minHeight: 620)
                .task {
                    model.purgeExpired()
                    if let folder = Smoke.folder { await Smoke.run(model, output: folder) }
                }
        }
    }
}

struct ContentView: View {
    @ObservedObject var model: Model

    var body: some View {
        VStack(spacing: 10) {
            Picker("", selection: $model.page) {
                ForEach(Page.allCases) { Text($0.rawValue).tag($0) }
            }
            .pickerStyle(.segmented)
            .labelsHidden()
            .frame(maxWidth: 620)
            .disabled(model.running)

            Group {
                switch model.page {
                case .home: HomeView(model: model)
                case .apps: AppsView(model: model)
                case .disk: DiskView(model: model)
                case .history: HistoryView(model: model)
                case .tools: ToolsView(model: model)
                }
            }
            .disabled(model.running)
            .frame(maxWidth: .infinity, maxHeight: .infinity, alignment: .top)

            HStack {
                VStack(alignment: .leading, spacing: 4) {
                    Text(model.status).lineLimit(2)
                    ProgressView(value: model.progress)
                }
                Button("Annuler") { model.stop() }.disabled(!model.running)
            }
        }
        .padding()
        .alert(model.pending?.title ?? "", isPresented: Binding(
            get: { model.pending != nil },
            set: { if !$0 { model.pending = nil } }), presenting: model.pending) { confirmation in
            ForEach(confirmation.choices) { choice in
                Button(choice.label, role: .destructive) { choice.action() }
            }
            Button("Annuler", role: .cancel) {}
        } message: { Text($0.message) }
    }
}
