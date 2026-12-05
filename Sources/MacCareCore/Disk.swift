import Foundation

public final class DiskNode: @unchecked Sendable {
    public let name: String
    public private(set) weak var parent: DiskNode?
    public internal(set) var size: Int64 = 0
    public internal(set) var files = 0
    public internal(set) var children: [DiskNode] = []
    var largest: [(size: Int64, name: String)] = []

    init(_ name: String, parent: DiskNode? = nil) {
        self.name = name
        self.parent = parent
    }

    public var path: String {
        guard let parent else { return name }
        return (parent.path as NSString).appendingPathComponent(name)
    }
}

public struct DiskItem: Identifiable, Sendable {
    public let name: String
    public let path: String
    public let size: Int64
    public let files: Int
    public let node: DiskNode?
    public let isRest: Bool
    public var isFolder: Bool { node != nil }
    public var id: String { isRest ? path + "/\u{0}rest" : path }
}

public struct DiskScan: Sendable {
    public let root: DiskNode
    public var files = 0
    public var inaccessible = 0
    public var skippedVolumes = 0
    public var cancelled = false
}

public struct TreemapRect: Sendable {
    public let index: Int
    public let x, y, width, height: Double
}

/// Read-only disk explorer. One volume, links never followed.
public enum Disk {
    static let keptPerFolder = 20
    static let keptMinimum: Int64 = 1_000_000
    /// File flag of cloud files whose content is not on this Mac.
    static let datalessFlag: UInt32 = 0x4000_0000

    static func info(_ path: String) -> stat? {
        var value = stat()
        return lstat(path, &value) == 0 ? value : nil
    }

    static func isDirectory(_ value: stat) -> Bool { value.st_mode & S_IFMT == S_IFDIR }
    static func isRegular(_ value: stat) -> Bool { value.st_mode & S_IFMT == S_IFREG }
    public static func exists(_ path: String) -> Bool { info(path) != nil }
    public static func isLink(_ path: String) -> Bool { info(path).map { $0.st_mode & S_IFMT == S_IFLNK } ?? false }

    /// Sizes are the space really used on disk; hard links are counted once.
    /// Uses fts, the traversal behind "du": much faster than listing and examining each path through Foundation.
    public static func scan(_ path: String, cancel: CancelFlag = CancelFlag(), progress: ((Int) -> Void)? = nil) -> DiskScan {
        var result = DiskScan(root: DiskNode(path))
        guard let top = info(path), isDirectory(top), let copy = strdup(path) else {
            result.inaccessible = 1
            return result
        }
        defer { free(copy) }
        var arguments: [UnsafeMutablePointer<CChar>?] = [copy, nil]
        guard let tree = fts_open(&arguments, FTS_PHYSICAL | FTS_NOCHDIR, nil) else {
            result.inaccessible = 1
            return result
        }
        defer { fts_close(tree) }
        var stack: [DiskNode] = []
        var seen = Set<UInt64>()
        var visited = 0

        func name(_ entry: UnsafeMutablePointer<FTSENT>) -> String {
            String(cString: entry.pointee.fts_path + Int(entry.pointee.fts_pathlen) - Int(entry.pointee.fts_namelen))
        }
        /// The folder on top of the stack is complete: add it to its parent.
        func close() {
            guard let node = stack.popLast() else { return }
            if node.largest.count > keptPerFolder {
                node.largest = Array(node.largest.sorted { $0.size > $1.size }.prefix(keptPerFolder))
            }
            node.parent?.size += node.size
            node.parent?.files += node.files
        }

        while let entry = fts_read(tree) {
            visited += 1
            if visited % 256 == 0 && cancel.isCancelled { break }
            switch Int32(entry.pointee.fts_info) {
            case FTS_D:
                guard let parent = stack.last else {
                    stack.append(result.root)
                    continue
                }
                if entry.pointee.fts_statp.pointee.st_dev != top.st_dev {
                    result.skippedVolumes += 1
                    fts_set(tree, entry, FTS_SKIP)
                    // A skipped folder is still reported once more when leaving it.
                    stack.append(DiskNode(""))
                    continue
                }
                let node = DiskNode(name(entry), parent: parent)
                parent.children.append(node)
                stack.append(node)
            case FTS_DP:
                close()
            case FTS_DNR:
                result.inaccessible += 1
                close()
            case FTS_F:
                guard let node = stack.last else { continue }
                let value = entry.pointee.fts_statp.pointee
                if value.st_nlink > 1 && !seen.insert(UInt64(value.st_ino)).inserted { continue }
                let size = Int64(value.st_blocks) * 512
                node.size += size
                node.files += 1
                result.files += 1
                if size >= keptMinimum { node.largest.append((size, name(entry))) }
                if result.files % 5000 == 0 { progress?(result.files) }
            case FTS_ERR:
                result.inaccessible += 1
            default:
                break
            }
        }
        result.cancelled = cancel.isCancelled
        while !stack.isEmpty { close() }
        return result
    }

    /// Direct content of a folder, biggest first. Small files are grouped in one "rest" entry.
    public static func items(_ node: DiskNode) -> [DiskItem] {
        let base = node.path
        var found = node.children.map { DiskItem(name: $0.name, path: $0.path, size: $0.size, files: $0.files, node: $0, isRest: false) }
        found += node.largest.map {
            DiskItem(name: $0.name, path: (base as NSString).appendingPathComponent($0.name), size: $0.size, files: 1, node: nil, isRest: false)
        }
        let restSize = node.size - found.reduce(0) { $0 + $1.size }
        let restFiles = node.files - found.reduce(0) { $0 + $1.files }
        if restFiles > 0 {
            found.append(DiskItem(name: "Autres fichiers (\(restFiles))", path: base, size: restSize, files: restFiles, node: nil, isRest: true))
        }
        return found.sorted { $0.size > $1.size }
    }

    /// Takes a removed entry out of the tree and updates the totals of its parents.
    public static func forget(_ item: DiskItem, in node: DiskNode) {
        if item.isRest { return }
        if let child = item.node {
            node.children.removeAll { $0 === child }
        } else {
            node.largest.removeAll { $0.name == item.name }
        }
        var current: DiskNode? = node
        while let value = current {
            value.size -= item.size
            value.files -= item.files
            current = value.parent
        }
    }

    private static func worst(_ areas: ArraySlice<Double>, _ side: Double) -> Double {
        let total = areas.reduce(0, +)
        return max(side * side * areas.max()! / (total * total), total * total / (side * side * areas.min()!))
    }

    /// Squarified treemap. `values` sorted from biggest to smallest.
    public static func treemap(_ values: [Int64], width: Double, height: Double) -> [TreemapRect] {
        let positive = values.filter { $0 > 0 }.map(Double.init)
        if positive.isEmpty || width <= 0 || height <= 0 { return [] }
        let scale = width * height / positive.reduce(0, +)
        let areas = positive.map { $0 * scale }
        var x = 0.0, y = 0.0, w = width, h = height
        var start = 0
        var result: [TreemapRect] = []
        while start < areas.count {
            let side = min(w, h)
            var end = start + 1
            while end < areas.count && worst(areas[start...end], side) <= worst(areas[start..<end], side) { end += 1 }
            let thickness = areas[start..<end].reduce(0, +) / side
            var offset = 0.0
            for index in start..<end {
                let length = areas[index] / thickness
                if w >= h {
                    result.append(TreemapRect(index: index, x: x, y: y + offset, width: thickness, height: length))
                } else {
                    result.append(TreemapRect(index: index, x: x + offset, y: y, width: length, height: thickness))
                }
                offset += length
            }
            if w >= h {
                x += thickness
                w = max(0.001, w - thickness)
            } else {
                y += thickness
                h = max(0.001, h - thickness)
            }
            start = end
        }
        return result
    }
}
