import CryptoKit
import Foundation

public struct DuplicateGroup: Identifiable, Sendable {
    public let size: Int64
    public let paths: [String]
    public var id: String { paths.first ?? "" }
    public var wasted: Int64 { size * Int64(max(paths.count - 1, 0)) }
}

public enum Files {
    static let mainFolders = ["Desktop", "Documents", "Downloads", "Movies", "Music", "Pictures", "Public", "Applications", "Library"]
    static let packageExtensions: Set<String> = [
        "app", "photoslibrary", "musiclibrary", "tvlibrary", "imovielibrary", "fcpbundle", "aplibrary", "logicx", "band",
        "bundle", "framework", "plugin", "kext", "pkg", "rtfd", "sparsebundle", "xcodeproj", "xcworkspace", "playground"
    ]

    static func isPackage(_ name: String) -> Bool { packageExtensions.contains((name as NSString).pathExtension.lowercased()) }

    public static func userFolders(home: URL) -> [String] {
        ["Desktop", "Documents", "Downloads", "Movies", "Music", "Pictures"]
            .map { home.appendingPathComponent($0).path }
            .filter { Disk.info($0).map(Disk.isDirectory) ?? false }
    }

    static func digest(_ path: String, firstOnly: Bool, cancel: CancelFlag) -> Data? {
        let descriptor = open(path, O_RDONLY | O_NOFOLLOW)
        if descriptor < 0 { return nil }
        let handle = FileHandle(fileDescriptor: descriptor, closeOnDealloc: true)
        var hasher = SHA256()
        var done = false
        var failed = false
        while !done && !failed && !cancel.isCancelled {
            autoreleasepool {
                do {
                    guard let chunk = try handle.read(upToCount: firstOnly ? 65_536 : 1_048_576), !chunk.isEmpty else { done = true; return }
                    hasher.update(data: chunk)
                    if firstOnly { done = true }
                } catch {
                    failed = true
                }
            }
        }
        return done ? Data(hasher.finalize()) : nil
    }

    /// Identical files in personal folders. Hidden items, packages (photo libraries, applications…)
    /// and cloud files that are not downloaded are left alone.
    public static func duplicates(in roots: [String], minimum: Int64 = 1_000_000, cancel: CancelFlag = CancelFlag(),
                                  progress: ((Int, Int) -> Void)? = nil) -> (groups: [DuplicateGroup], unreadable: Int) {
        var bySize: [Int64: [String]] = [:]
        var seen = Set<String>()
        var unreadable = 0
        var pending = roots
        while let folder = pending.popLast() {
            if cancel.isCancelled { break }
            guard let names = try? FileManager.default.contentsOfDirectory(atPath: folder) else { unreadable += 1; continue }
            for name in names where !name.hasPrefix(".") {
                let path = (folder as NSString).appendingPathComponent(name)
                guard let value = Disk.info(path) else { continue }
                if Disk.isDirectory(value) {
                    if !isPackage(name) { pending.append(path) }
                } else if Disk.isRegular(value) && Int64(value.st_size) >= minimum && value.st_flags & Disk.datalessFlag == 0 {
                    if seen.insert("\(value.st_dev):\(value.st_ino)").inserted { bySize[Int64(value.st_size), default: []].append(path) }
                }
            }
        }
        let candidates = bySize.filter { $0.value.count > 1 }
        let total = candidates.reduce(0) { $0 + $1.value.count }
        var index = 0
        var groups: [DuplicateGroup] = []
        for (size, paths) in candidates {
            var starts: [Data: [String]] = [:]
            for path in paths {
                if cancel.isCancelled { break }
                index += 1
                progress?(index, total)
                if let key = digest(path, firstOnly: true, cancel: cancel) { starts[key, default: []].append(path) }
                else if !cancel.isCancelled { unreadable += 1 }
            }
            for similar in starts.values where similar.count > 1 {
                var whole: [Data: [String]] = [:]
                for path in similar {
                    if let key = digest(path, firstOnly: false, cancel: cancel) { whole[key, default: []].append(path) }
                    else if !cancel.isCancelled { unreadable += 1 }
                }
                groups += whole.values.filter { $0.count > 1 }.map { DuplicateGroup(size: size, paths: $0.sorted()) }
            }
        }
        return (groups.sorted { $0.wasted > $1.wasted }, unreadable)
    }

    /// Only visible personal files: not the Library, not main folders, nothing inside a package, no links.
    public static func trashable(_ path: String, home: URL) -> Bool {
        let prefix = home.path + "/"
        guard path.hasPrefix(prefix) else { return false }
        let parts = String(path.dropFirst(prefix.count)).split(separator: "/", omittingEmptySubsequences: false).map(String.init)
        if parts.contains(where: { $0.isEmpty || $0.hasPrefix(".") }) || parts[0] == "Library" { return false }
        if parts.count == 1 && mainFolders.contains(parts[0]) { return false }
        if parts.dropLast().contains(where: isPackage) { return false }
        var current = home.path
        for part in parts {
            current = (current as NSString).appendingPathComponent(part)
            if !Disk.exists(current) || Disk.isLink(current) { return false }
        }
        return true
    }

    public static func moveToTrash(_ path: String, home: URL) throws {
        guard trashable(path, home: home) else { throw HistoryError("MacCare ne déplace pas cet élément.") }
        try FileManager.default.trashItem(at: URL(fileURLWithPath: path), resultingItemURL: nil)
    }

    /// Moves one copy to the Trash only if another, different file with the same content still exists.
    public static func removeDuplicate(_ path: String, group: [String], home: URL) throws {
        let cancel = CancelFlag()
        guard let mine = Disk.info(path), let content = digest(path, firstOnly: false, cancel: cancel) else {
            throw HistoryError("Fichier illisible : conservé.")
        }
        let another = group.contains { other in
            guard other != path, let value = Disk.info(other), Disk.isRegular(value),
                  value.st_ino != mine.st_ino || value.st_dev != mine.st_dev, value.st_size == mine.st_size else { return false }
            return digest(other, firstOnly: false, cancel: cancel) == content
        }
        guard another else { throw HistoryError("Aucune autre copie identique : fichier conservé.") }
        try moveToTrash(path, home: home)
    }
}
