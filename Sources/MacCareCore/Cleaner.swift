import Foundation

public struct CleanOutcome: Sendable {
    public var count = 0
    public var bytes: Int64 = 0
    public var failed = 0
}

public enum Cleaner {
    /// Measures (apply = false) or moves old regular files into `destination`, keeping their relative paths.
    /// Symbolic links are never followed nor moved. Apple's own caches are left alone.
    public static func collect(root: URL, destination: URL, olderThan cutoff: Date, apply: Bool, cancel: CancelFlag) -> CleanOutcome {
        var outcome = CleanOutcome()
        let manager = FileManager.default
        let base = root.resolvingSymlinksInPath()
        if (try? root.resourceValues(forKeys: [.isSymbolicLinkKey]).isSymbolicLink) == true { return outcome }
        let keys: [URLResourceKey] = [.isRegularFileKey, .isSymbolicLinkKey, .contentModificationDateKey, .fileSizeKey]
        guard let walker = manager.enumerator(at: base, includingPropertiesForKeys: keys) else { return outcome }
        while let url = walker.nextObject() as? URL {
            if cancel.isCancelled { break }
            if walker.level == 1 && url.lastPathComponent.hasPrefix("com.apple.") {
                walker.skipDescendants()
                continue
            }
            guard let values = try? url.resourceValues(forKeys: Set(keys)),
                  values.isSymbolicLink != true,
                  values.isRegularFile == true,
                  let modified = values.contentModificationDate,
                  modified < cutoff
            else { continue }
            let size = Int64(values.fileSize ?? 0)
            if apply {
                let parts = url.resolvingSymlinksInPath().pathComponents.dropFirst(base.pathComponents.count)
                let target = parts.reduce(destination) { $0.appendingPathComponent($1) }
                do {
                    try manager.createDirectory(at: target.deletingLastPathComponent(), withIntermediateDirectories: true)
                    try manager.moveItem(at: url, to: target)
                } catch {
                    outcome.failed += 1
                    continue
                }
            }
            outcome.count += 1
            outcome.bytes += size
        }
        return outcome
    }
}
