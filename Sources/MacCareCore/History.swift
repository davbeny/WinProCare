import Foundation

public struct HistoryResult: Codable, Sendable {
    public let title: String
    public let status: String
    public let summary: String

    public init(title: String, status: String, summary: String) {
        self.title = title
        self.status = status
        self.summary = summary
    }
}

public struct HistoryEntry: Codable, Identifiable, Sendable {
    public let id: String
    public let date: Date
    public let applied: Bool
    public var results: [HistoryResult]
    /// Quarantine sub-folder -> folder the files came from.
    public var origins: [String: String]

    public init(id: String, date: Date, applied: Bool, results: [HistoryResult], origins: [String: String]) {
        self.id = id
        self.date = date
        self.applied = applied
        self.results = results
        self.origins = origins
    }
}

public struct HistoryError: LocalizedError {
    let message: String
    public var errorDescription: String? { message }
    public init(_ message: String) { self.message = message }
}

public struct HeldFile: Sendable {
    public let key: String
    public let relative: String
    public let size: Int64
}

/// Records what was done and keeps cleaned files for a few days so they can be put back.
public struct History: Sendable {
    public static let keepDays = 7
    public let data: URL

    public static var defaultData: URL {
        FileManager.default.homeDirectoryForCurrentUser.appendingPathComponent("Library/Application Support/MacCare")
    }

    public init(data: URL = History.defaultData) { self.data = data }

    public static func newID(_ date: Date = Date()) -> String {
        let format = DateFormatter()
        format.locale = Locale(identifier: "en_US_POSIX")
        format.dateFormat = "yyyyMMdd-HHmmss"
        return format.string(from: date) + "-" + String(format: "%06d", Int.random(in: 0..<1_000_000))
    }

    public static func isValid(_ id: String) -> Bool {
        id.range(of: "^[0-9]{8}-[0-9]{6}-[0-9]{6}$", options: .regularExpression) != nil
    }

    private var records: URL { data.appendingPathComponent("history") }

    public func quarantine(_ id: String) throws -> URL {
        guard History.isValid(id) else { throw HistoryError("Identifiant d'opération invalide.") }
        return data.appendingPathComponent("quarantine").appendingPathComponent(id)
    }

    public func record(_ entry: HistoryEntry) throws {
        guard History.isValid(entry.id) else { throw HistoryError("Identifiant d'opération invalide.") }
        try FileManager.default.createDirectory(at: records, withIntermediateDirectories: true)
        try JSONEncoder().encode(entry).write(to: records.appendingPathComponent(entry.id + ".json"), options: .atomic)
    }

    public func entry(_ id: String) throws -> HistoryEntry {
        guard History.isValid(id) else { throw HistoryError("Identifiant d'opération invalide.") }
        return try JSONDecoder().decode(HistoryEntry.self, from: Data(contentsOf: records.appendingPathComponent(id + ".json")))
    }

    public func entries(limit: Int = 50) -> [HistoryEntry] {
        let names = (try? FileManager.default.contentsOfDirectory(atPath: records.path)) ?? []
        return names.filter { $0.hasSuffix(".json") }.sorted(by: >).prefix(limit).compactMap { try? entry(String($0.dropLast(5))) }
    }

    public func heldFiles(_ id: String) -> [HeldFile] {
        guard let root = try? quarantine(id), let entry = try? entry(id) else { return [] }
        var found: [HeldFile] = []
        for key in entry.origins.keys.sorted() {
            let folder = root.appendingPathComponent(key).path
            guard let walker = FileManager.default.enumerator(atPath: folder) else { continue }
            while let relative = walker.nextObject() as? String {
                if walker.fileAttributes?[.type] as? FileAttributeType == .typeRegular {
                    found.append(HeldFile(key: key, relative: relative, size: (walker.fileAttributes?[.size] as? Int64) ?? 0))
                }
            }
        }
        return found
    }

    /// Puts quarantined files back. Never overwrites and never goes through a symbolic link.
    public func restore(_ id: String) throws -> (restored: Int, kept: Int) {
        let entry = try entry(id)
        let root = try quarantine(id)
        var restored = 0
        var kept = 0
        for file in heldFiles(id) {
            guard let origin = entry.origins[file.key], origin.hasPrefix("/") else { kept += 1; continue }
            let parts = file.relative.split(separator: "/").map(String.init)
            if parts.isEmpty || parts.contains("..") { kept += 1; continue }
            var target = URL(fileURLWithPath: origin)
            var linked = false
            for (index, part) in parts.enumerated() {
                target.appendPathComponent(part)
                if index < parts.count - 1 && Disk.isLink(target.path) { linked = true }
            }
            if linked || Disk.exists(target.path) { kept += 1; continue }
            do {
                try FileManager.default.createDirectory(at: target.deletingLastPathComponent(), withIntermediateDirectories: true)
                try FileManager.default.moveItem(at: root.appendingPathComponent(file.key).appendingPathComponent(file.relative), to: target)
                restored += 1
            } catch {
                kept += 1
            }
        }
        if kept == 0 { try? FileManager.default.removeItem(at: root) }
        return (restored, kept)
    }

    /// Deletes the quarantined files of one run for good: this is when space is really freed.
    public func purge(_ id: String) throws {
        let root = try quarantine(id)
        if Disk.isLink(root.path) { throw HistoryError("Dossier de mise de côté inattendu.") }
        if Disk.exists(root.path) { try FileManager.default.removeItem(at: root) }
    }

    @discardableResult
    public func purgeExpired(now: Date = Date()) -> Int {
        let limit = now.addingTimeInterval(-Double(History.keepDays) * 86400)
        var count = 0
        for entry in entries(limit: 10_000) where entry.date < limit {
            guard let root = try? quarantine(entry.id), Disk.exists(root.path), (try? purge(entry.id)) != nil else { continue }
            count += 1
        }
        return count
    }
}
