import Foundation

public final class CancelFlag: @unchecked Sendable {
    private let lock = NSLock()
    private var value = false
    public init() {}
    public func cancel() { lock.lock(); value = true; lock.unlock() }
    public var isCancelled: Bool { lock.lock(); defer { lock.unlock() }; return value }
}

public enum Status: String, Sendable {
    case success = "Réussi"
    case warning = "À vérifier"
    case failed = "Échec"
    case skipped = "Ignoré"
    case preview = "Simulation"
}

public struct TaskResult: Sendable {
    public let status: Status
    public let summary: String
    public let details: [String]
    public init(_ status: Status, _ summary: String, _ details: [String] = []) {
        self.status = status
        self.summary = summary
        self.details = details
    }
}

public func formatSize(_ bytes: Int64) -> String {
    ByteCountFormatter.string(fromByteCount: bytes, countStyle: .file)
}

public struct CommandOutput: Sendable {
    public let code: Int32
    public let text: String
    public let interrupted: Bool
    public var lines: [String] {
        text.split(separator: "\n").map(String.init).filter { !$0.trimmingCharacters(in: .whitespaces).isEmpty }
    }
}

/// Runs a program directly (no shell). Output goes to a temporary file so a chatty tool cannot block.
public func runCommand(_ path: String, _ arguments: [String], cancel: CancelFlag, timeout: TimeInterval = 600) -> CommandOutput {
    let manager = FileManager.default
    let file = manager.temporaryDirectory.appendingPathComponent("maccare-\(UUID().uuidString).txt")
    manager.createFile(atPath: file.path, contents: nil)
    defer { try? manager.removeItem(at: file) }
    do {
        let handle = try FileHandle(forWritingTo: file)
        defer { try? handle.close() }
        let process = Process()
        process.executableURL = URL(fileURLWithPath: path)
        process.arguments = arguments
        process.standardOutput = handle
        process.standardError = handle
        process.standardInput = FileHandle.nullDevice
        try process.run()
        let deadline = Date().addingTimeInterval(timeout)
        var interrupted = false
        while process.isRunning {
            if cancel.isCancelled || Date() > deadline {
                interrupted = true
                process.terminate()
                break
            }
            Thread.sleep(forTimeInterval: 0.1)
        }
        process.waitUntilExit()
        let data = (try? Data(contentsOf: file)) ?? Data()
        return CommandOutput(code: process.terminationStatus, text: String(decoding: data, as: UTF8.self), interrupted: interrupted)
    } catch {
        return CommandOutput(code: -1, text: error.localizedDescription, interrupted: false)
    }
}
