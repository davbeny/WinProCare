"""Shared helpers: results, commands, and a careful file collector."""
import os
import shutil
import signal
import stat
import subprocess
import tempfile
import threading
import time

SUCCESS, WARNING, FAILED, SKIPPED, PREVIEW = "Réussi", "À vérifier", "Échec", "Ignoré", "Simulation"


class Result:
    def __init__(self, status, summary, details=None):
        self.status = status
        self.summary = summary
        self.details = list(details or [])


class Command:
    def __init__(self, code, text, interrupted=False):
        self.code = code
        self.text = text
        self.interrupted = interrupted

    @property
    def lines(self):
        return [line.rstrip() for line in self.text.splitlines() if line.strip()]

    @property
    def ok(self):
        return self.code == 0 and not self.interrupted


def run(args, cancel=None, timeout=600, privileged=False):
    """Runs a program without a shell. Privileged commands go through pkexec and are never interrupted."""
    cancel = cancel or threading.Event()
    args = list(args)
    elevate = privileged and os.geteuid() != 0
    if elevate:
        if not shutil.which("pkexec"):
            return Command(127, "pkexec est introuvable : droits administrateur impossibles.")
        args = ["pkexec", "/usr/bin/env", "LC_ALL=C.UTF-8"] + args
    env = dict(os.environ, LC_ALL="C.UTF-8", DEBIAN_FRONTEND="noninteractive")
    with tempfile.TemporaryFile() as output:
        try:
            process = subprocess.Popen(args, stdin=subprocess.DEVNULL, stdout=output,
                                       stderr=subprocess.STDOUT, env=env, start_new_session=True)
        except OSError as error:
            return Command(127, str(error))
        deadline = time.monotonic() + timeout
        interrupted = False
        while process.poll() is None:
            # Stopping a package manager half way can break the system: let privileged work finish.
            if not privileged and (cancel.is_set() or time.monotonic() > deadline):
                interrupted = True
                try:
                    os.killpg(process.pid, signal.SIGKILL)
                except ProcessLookupError:
                    pass
                break
            time.sleep(0.05)
        process.wait()
        output.seek(0)
        return Command(process.returncode, output.read().decode("utf-8", "replace"), interrupted)


def format_size(size):
    value = float(size)
    for unit in ("o", "Ko", "Mo", "Go"):
        if value < 1024:
            return "%.0f %s" % (value, unit) if unit == "o" else "%.1f %s" % (value, unit)
        value /= 1024
    return "%.1f To" % value


def walk_files(root, cancel=None, skip=None):
    """Yields (path, stat) for regular files. Symbolic links are never followed or returned."""
    if os.path.islink(root):
        return
    for folder, directories, files in os.walk(root, followlinks=False):
        if cancel is not None and cancel.is_set():
            return
        if skip:
            directories[:] = [d for d in directories if not skip(folder, d)]
        for name in files:
            path = os.path.join(folder, name)
            try:
                info = os.lstat(path)
            except OSError:
                continue
            if stat.S_ISREG(info.st_mode):
                yield path, info


def collect(root, destination, older_than, apply, cancel=None):
    """Measures (apply=False) or moves old files into destination, keeping relative paths."""
    count = size = failed = 0
    for path, info in walk_files(root, cancel):
        if info.st_mtime >= older_than:
            continue
        if apply:
            target = os.path.join(destination, os.path.relpath(path, root))
            try:
                os.makedirs(os.path.dirname(target), exist_ok=True)
                shutil.move(path, target)
            except OSError:
                failed += 1
                continue
        count += 1
        size += info.st_size
    return count, size, failed
