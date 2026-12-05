import argparse
import threading

from . import __version__
from .core import FAILED
from .tasks import TASKS


def main(argv=None):
    parser = argparse.ArgumentParser(prog="linuxcare", description="Maintenance prudente pour Ubuntu et Debian.")
    parser.add_argument("--version", action="version", version=__version__)
    parser.add_argument("--cli", action="store_true", help="mode ligne de commande")
    parser.add_argument("--task", help="tâches séparées par des virgules")
    parser.add_argument("--apply", action="store_true", help="exécuter réellement (sinon simulation)")
    options = parser.parse_args(argv)
    if not (options.cli or options.task):
        from .gui import main as gui
        return gui()
    if not options.task:
        for task in TASKS:
            print("%-12s %s" % (task.key, task.title))
        return 0
    wanted = [name.strip() for name in options.task.split(",") if name.strip()]
    unknown = set(wanted) - {task.key for task in TASKS}
    if unknown:
        parser.error("tâche(s) inconnue(s) : " + ", ".join(sorted(unknown)))
    failures = 0
    cancel = threading.Event()
    for task in TASKS:
        if task.key in wanted:
            result = task.execute(options.apply, cancel)
            failures += result.status == FAILED
            print("\n■ %s : %s\n%s" % (task.title, result.status, result.summary))
            for line in result.details:
                print("    " + line)
    return 1 if failures else 0
