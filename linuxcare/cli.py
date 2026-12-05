import argparse
import threading

from . import __version__, analysis, history
from .core import FAILED
from .tasks import TASKS, execute_all


def main(argv=None):
    parser = argparse.ArgumentParser(prog="linuxcare", description="Maintenance prudente pour Ubuntu et Debian.")
    parser.add_argument("--version", action="version", version=__version__)
    parser.add_argument("--cli", action="store_true", help="mode ligne de commande")
    parser.add_argument("--task", help="tâches séparées par des virgules")
    parser.add_argument("--apply", action="store_true", help="exécuter réellement (sinon simulation)")
    parser.add_argument("--analyze", action="store_true", help="analyser sans rien modifier")
    parser.add_argument("--history", action="store_true", help="lister les opérations passées")
    parser.add_argument("--restore", metavar="ID", help="remettre les fichiers mis de côté")
    options = parser.parse_args(argv)
    if options.analyze:
        found = analysis.analyze()
        for item in found.recommendations:
            print("[%d] %s\n    %s\n    Risque : %s" % (item.severity, item.title, item.why, item.risk))
        print("%d contrôle(s) sur %d effectué(s), %d autre(s) suggestion(s)." % (found.checked, found.total, found.others))
        for line in found.unavailable:
            print("  non vérifié - " + line)
        return 0
    if options.history:
        for item in history.entries():
            held = "  %d fichier(s) restaurables" % item["held_count"] if item["held_count"] else ""
            print("%s  %s%s" % (item["id"], "appliqué" if item["applied"] else "simulation", held))
            for result in item["results"]:
                print("    %s : %s" % (result["title"], result["summary"]))
        return 0
    if options.restore:
        try:
            restored, kept = history.restore(options.restore)
        except (OSError, ValueError) as error:
            print("Restauration impossible : %s" % error)
            return 1
        print("%d fichier(s) restauré(s), %d laissé(s) de côté." % (restored, kept))
        return 0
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
    history.purge_expired()
    def show(task, result):
        print("\n■ %s : %s\n%s" % (task.title, result.status, result.summary))
        for line in result.details:
            print("    " + line)
    results = execute_all([t for t in TASKS if t.key in wanted], options.apply, threading.Event(), report=show)
    failures = sum(result.status == FAILED for _, result in results)
    return 1 if failures else 0
