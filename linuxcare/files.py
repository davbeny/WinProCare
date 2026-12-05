"""Duplicate search and "move to the trash", limited to the user's own files."""
import hashlib
import os
import re
import shutil
import stat

from . import history
from .core import SUCCESS, Result, run, walk_files

DEFAULT_FOLDERS = ("Documents", "Images", "Pictures", "Musique", "Music", "Vidéos", "Videos",
                   "Bureau", "Desktop", "Téléchargements", "Downloads")


def home_directory():
    return os.path.expanduser("~")


def user_folders(home=None):
    """The personal folders declared by the desktop (user-dirs.dirs), plus the usual names."""
    home = home or home_directory()
    names = [os.path.join(home, n) for n in DEFAULT_FOLDERS]
    try:
        with open(os.path.join(home, ".config", "user-dirs.dirs"), encoding="utf-8") as handle:
            for match in re.finditer(r'^XDG_\w+_DIR="\$HOME/([^"]+)"', handle.read(), re.M):
                names.append(os.path.join(home, match.group(1)))
    except OSError:
        pass
    found = []
    for name in names:
        path = os.path.normpath(name)
        if path != os.path.normpath(home) and os.path.isdir(path) and not os.path.islink(path) and path not in found:
            found.append(path)
    return found


def digest(path, first=0):
    value = hashlib.sha256()
    flags = os.O_RDONLY | getattr(os, "O_NOFOLLOW", 0) | os.O_NONBLOCK
    with os.fdopen(os.open(path, flags), "rb") as handle:
        if not stat.S_ISREG(os.fstat(handle.fileno()).st_mode):
            raise OSError("Ce n'est pas un fichier ordinaire.")
        if first:
            value.update(handle.read(first))
        else:
            for block in iter(lambda: handle.read(1024 * 1024), b""):
                value.update(block)
    return value.hexdigest()


class Group:
    def __init__(self, size, paths):
        self.size, self.paths = size, paths

    @property
    def wasted(self):
        return self.size * (len(self.paths) - 1)


def duplicates(roots=None, minimum=1024 * 1024, cancel=None, progress=None):
    """Same size, then same beginning, then same SHA-256 of the whole content."""
    by_size, inodes = {}, set()
    for root in roots if roots is not None else user_folders():
        skip = lambda folder, name: name.startswith(".")
        for path, info in walk_files(root, cancel, skip=skip):
            if info.st_size >= minimum and (info.st_dev, info.st_ino) not in inodes:
                inodes.add((info.st_dev, info.st_ino))  # a hard link is not a duplicate
                by_size.setdefault(info.st_size, []).append(path)
    candidates = [(size, paths) for size, paths in by_size.items() if len(paths) > 1]
    groups, unreadable = [], 0
    for index, (size, paths) in enumerate(candidates):
        if cancel is not None and cancel.is_set():
            break
        if progress:
            progress(index + 1, len(candidates))
        for first in (65536, 0):
            hashes = {}
            for path in paths:
                if cancel is not None and cancel.is_set():
                    break
                try:
                    hashes.setdefault(digest(path, first), []).append(path)
                except OSError:
                    unreadable += 1
            same = [p for p in hashes.values() if len(p) > 1]
            if first:
                paths = [path for subset in same for path in subset]
            else:
                groups += [Group(size, sorted(subset)) for subset in same]
    groups.sort(key=lambda g: g.wasted, reverse=True)
    return groups, unreadable


def trashable(path, home=None):
    """Only visible files and sub-folders of the home folder; never its main folders, never through a link."""
    home = os.path.normpath(home or home_directory())
    if not path or not os.path.isabs(path):
        return False
    full = os.path.normpath(path)
    if not full.startswith(home + os.sep):
        return False
    parts = os.path.relpath(full, home).split(os.sep)
    if any(part.startswith(".") for part in parts):
        return False
    if len(parts) < 2 and os.path.isdir(full):
        return False
    if os.path.islink(full) or not os.path.lexists(full):
        return False
    return os.path.realpath(full) == os.path.join(os.path.realpath(home), *parts)


def move_to_trash(path, home=None, data=None):
    if not trashable(path, home):
        raise ValueError("Refusé : seuls vos fichiers personnels visibles peuvent être mis à la corbeille.")
    if not shutil.which("gio"):
        raise OSError("La commande gio est absente : corbeille indisponible.")
    outcome = run(["gio", "trash", "--", path], timeout=300)
    if not outcome.ok or os.path.lexists(path):
        raise OSError("Mise à la corbeille impossible : %s" % " ".join(outcome.lines))
    history.record([("Disque", Result(SUCCESS, "Mis à la corbeille : %s" % path))], True, data)


def remove_duplicate(path, group, home=None, data=None):
    """Trashes one copy, only while another identical copy still exists."""
    wanted = digest(path)
    for other in group:
        if other == path or not os.path.isfile(other) or os.path.islink(other):
            continue
        if os.path.samefile(other, path):
            continue
        if digest(other) == wanted:
            return move_to_trash(path, home, data)
    raise ValueError("Aucune autre copie identique : fichier conservé.")
