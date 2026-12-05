"""Read-only disk explorer and treemap. One file system, links never followed."""
import os
import stat

KEPT_PER_FOLDER = 20
KEPT_MINIMUM = 1024 * 1024


class Node:
    __slots__ = ("name", "parent", "size", "files", "children", "largest")

    def __init__(self, name, parent=None):
        self.name, self.parent = name, parent
        self.size = self.files = 0
        self.children, self.largest = [], []

    @property
    def path(self):
        return self.name if self.parent is None else os.path.join(self.parent.path, self.name)


class Item:
    def __init__(self, name, path, size, files, node=None, rest=False):
        self.name, self.path, self.size, self.files = name, path, size, files
        self.node, self.rest = node, rest

    @property
    def is_folder(self):
        return self.node is not None


class Scan:
    def __init__(self, root):
        self.root = root
        self.files = self.inaccessible = self.skipped_mounts = 0
        self.cancelled = False


def scan(path, cancel=None, progress=None):
    """Sizes are the space really used on disk; hard links are counted once."""
    path = os.path.abspath(path)
    device = os.lstat(path).st_dev
    result = Scan(Node(path))
    pending = [(result.root, path)]
    order = []
    seen = set()
    while pending:
        if cancel is not None and cancel.is_set():
            result.cancelled = True
            break
        node, folder = pending.pop()
        order.append(node)
        try:
            with os.scandir(folder) as iterator:
                for entry in iterator:
                    try:
                        info = entry.stat(follow_symlinks=False)
                    except OSError:
                        continue
                    if stat.S_ISDIR(info.st_mode):
                        if info.st_dev != device:
                            result.skipped_mounts += 1
                            continue
                        child = Node(entry.name, node)
                        node.children.append(child)
                        pending.append((child, entry.path))
                    elif stat.S_ISREG(info.st_mode):
                        if info.st_nlink > 1:
                            if info.st_ino in seen:
                                continue
                            seen.add(info.st_ino)
                        size = info.st_blocks * 512
                        node.size += size
                        node.files += 1
                        result.files += 1
                        if size >= KEPT_MINIMUM:
                            node.largest.append((size, entry.name))
                        if progress and result.files % 5000 == 0:
                            progress(result.files)
        except OSError:
            result.inaccessible += 1
        if len(node.largest) > KEPT_PER_FOLDER:
            node.largest = sorted(node.largest, reverse=True)[:KEPT_PER_FOLDER]
    # Children were appended after their parent: walk backwards to accumulate.
    for node in reversed(order):
        if node.parent is not None:
            node.parent.size += node.size
            node.parent.files += node.files
    return result


def items(node):
    """Direct content of a folder, biggest first. Small files are grouped in one "rest" entry."""
    found = [Item(c.name, c.path, c.size, c.files, node=c) for c in node.children]
    base = node.path
    found += [Item(name, os.path.join(base, name), size, 1) for size, name in node.largest]
    rest_size = node.size - sum(i.size for i in found)
    rest_files = node.files - sum(i.files for i in found)
    if rest_files > 0:
        found.append(Item("Autres fichiers (%d)" % rest_files, base, rest_size, rest_files, rest=True))
    return sorted(found, key=lambda i: i.size, reverse=True)


def forget(node, item):
    """Takes a removed entry out of the tree and updates the totals of its parents."""
    if item.rest:
        return
    if item.is_folder:
        node.children.remove(item.node)
    else:
        node.largest = [(s, n) for s, n in node.largest if n != item.name]
    while node is not None:
        node.size -= item.size
        node.files -= item.files
        node = node.parent


def _worst(areas, side):
    total = sum(areas)
    return max(side * side * max(areas) / (total * total), total * total / (side * side * min(areas)))


def treemap(values, width, height):
    """Squarified treemap. values sorted from biggest to smallest; returns (index, x, y, w, h)."""
    positive = [v for v in values if v > 0]
    if not positive or width <= 0 or height <= 0:
        return []
    scale = width * height / float(sum(positive))
    areas = [v * scale for v in positive]
    x = y = 0.0
    w, h = float(width), float(height)
    start = 0
    result = []
    while start < len(areas):
        side = min(w, h)
        end = start + 1
        while end < len(areas) and _worst(areas[start:end + 1], side) <= _worst(areas[start:end], side):
            end += 1
        thickness = sum(areas[start:end]) / side
        offset = 0.0
        for index in range(start, end):
            length = areas[index] / thickness
            if w >= h:
                result.append((index, x, y + offset, thickness, length))
            else:
                result.append((index, x + offset, y, length, thickness))
            offset += length
        if w >= h:
            x += thickness
            w = max(0.001, w - thickness)
        else:
            y += thickness
            h = max(0.001, h - thickness)
        start = end
    return result
