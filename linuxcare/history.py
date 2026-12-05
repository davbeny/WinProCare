"""History of what was done, and the quarantine that makes cache cleanup reversible."""
import json
import os
import re
import shutil
import stat
import time

KEEP_DAYS = 7
RUN_ID = re.compile(r"^\d{8}-\d{6}-\d{6}$")


def data_directory():
    base = os.environ.get("XDG_DATA_HOME") or os.path.join(os.path.expanduser("~"), ".local", "share")
    return os.path.join(base, "linuxcare")


def cache_directory():
    return os.environ.get("XDG_CACHE_HOME") or os.path.join(os.path.expanduser("~"), ".cache")


def new_id():
    now = time.time()
    return "%s-%06d" % (time.strftime("%Y%m%d-%H%M%S", time.localtime(now)), int(now % 1 * 1000000))


def check_id(run_id):
    if not RUN_ID.match(run_id or ""):
        raise ValueError("Identifiant d'opération invalide.")
    return run_id


def quarantine_path(run_id, data=None):
    return os.path.join(data or data_directory(), "quarantine", check_id(run_id))


def record(results, applied, data=None, run_id=None, origin=None):
    """results: list of (title, Result). origin: folder the quarantined files came from."""
    data = data or data_directory()
    run_id = check_id(run_id or new_id())
    folder = os.path.join(data, "history")
    os.makedirs(folder, mode=0o700, exist_ok=True)
    entry = {"id": run_id, "applied": bool(applied), "origin": origin,
             "results": [{"title": t, "status": r.status, "summary": r.summary} for t, r in results]}
    with open(os.path.join(folder, run_id + ".json"), "w", encoding="utf-8") as handle:
        json.dump(entry, handle, ensure_ascii=False, indent=1)
    return run_id


def forget(run_id, data=None):
    """Removes the record of a run that changed nothing."""
    try:
        os.remove(os.path.join(data or data_directory(), "history", check_id(run_id) + ".json"))
    except FileNotFoundError:
        pass


def held_files(run_id, data=None):
    root = quarantine_path(run_id, data)
    for folder, directories, files in os.walk(root, followlinks=False):
        for name in files + [d for d in directories if os.path.islink(os.path.join(folder, d))]:
            path = os.path.join(folder, name)
            info = os.lstat(path)
            if stat.S_ISREG(info.st_mode):
                yield os.path.relpath(path, root), info.st_size


def entries(data=None, limit=50):
    folder = os.path.join(data or data_directory(), "history")
    try:
        names = sorted((n for n in os.listdir(folder) if n.endswith(".json")), reverse=True)
    except OSError:
        return []
    found = []
    for name in names[:limit]:
        try:
            with open(os.path.join(folder, name), encoding="utf-8") as handle:
                entry = json.load(handle)
            files = list(held_files(entry["id"], data))
        except (OSError, ValueError, KeyError, TypeError):
            continue
        entry["held_count"] = len(files)
        entry["held_size"] = sum(size for _, size in files)
        found.append(entry)
    return found


def entry(run_id, data=None):
    path = os.path.join(data or data_directory(), "history", check_id(run_id) + ".json")
    with open(path, encoding="utf-8") as handle:
        return json.load(handle)


def restore(run_id, data=None):
    """Puts quarantined files back. Never overwrites and never goes through a symbolic link."""
    origin = entry(run_id, data).get("origin")
    if not origin or not os.path.isabs(origin):
        raise ValueError("Cette opération ne peut pas être annulée.")
    root = quarantine_path(run_id, data)
    origin = os.path.normpath(origin)
    restored = kept = 0
    for relative, _size in list(held_files(run_id, data)):
        target = os.path.normpath(os.path.join(origin, relative))
        parent = os.path.dirname(target)
        inside = target.startswith(origin + os.sep)
        # realpath differs from the plain path as soon as one folder on the way is a link.
        linked = os.path.realpath(parent) != os.path.normpath(os.path.join(os.path.realpath(origin), os.path.relpath(parent, origin)))
        if not inside or linked or os.path.lexists(target):
            kept += 1
            continue
        try:
            os.makedirs(parent, exist_ok=True)
            shutil.move(os.path.join(root, relative), target)
            restored += 1
        except OSError:
            kept += 1
    if kept == 0:
        shutil.rmtree(root, ignore_errors=True)
    return restored, kept


def purge(run_id, data=None):
    """Deletes the quarantined files of one run for good: this is when space is really freed."""
    root = quarantine_path(run_id, data)
    if os.path.islink(root):
        raise ValueError("Dossier de mise de côté inattendu.")
    if os.path.isdir(root):
        shutil.rmtree(root)  # rmtree removes links themselves, never their targets


def purge_expired(data=None, now=None):
    folder = os.path.join(data or data_directory(), "quarantine")
    now = now or time.time()
    try:
        names = os.listdir(folder)
    except OSError:
        return 0
    count = 0
    for name in names:
        if not RUN_ID.match(name):
            continue
        created = time.mktime(time.strptime(name[:15], "%Y%m%d-%H%M%S"))
        if now - created > KEEP_DAYS * 86400:
            purge(name, data)
            count += 1
    return count
