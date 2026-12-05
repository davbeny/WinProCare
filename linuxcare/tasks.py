"""Maintenance tasks for Ubuntu, Debian and derivatives."""
import glob
import heapq
import os
import shutil
import time

from . import history
from .core import (FAILED, PREVIEW, SKIPPED, SUCCESS, WARNING, Result, collect, format_size, run, walk_files)


class Task:
    def __init__(self, key, title, description, modifies, admin, default, function):
        self.key, self.title, self.description = key, title, description
        self.modifies, self.admin, self.default, self.function = modifies, admin, default, function

    def execute(self, apply, cancel):
        if cancel.is_set():
            return Result(SKIPPED, "Annulé.")
        try:
            result = self.function(apply and self.modifies, cancel)
        except Exception as error:  # one broken check must not stop the others
            result = Result(FAILED, "%s : %s" % (type(error).__name__, error))
        if cancel.is_set() and not getattr(result, "quarantine", None):
            return Result(SKIPPED, "Annulé.", result.details)
        return result


def health(apply, cancel):
    details, alerts = [], 0
    usage = shutil.disk_usage("/")
    percent = 100 * usage.free // usage.total
    alerts += percent < 10
    details.append("Espace libre sur / : %s sur %s (%d %%)" % (format_size(usage.free), format_size(usage.total), percent))
    unavailable = 0
    try:
        with open("/proc/meminfo") as handle:
            memory = {line.split(":")[0]: int(line.split()[1]) * 1024 for line in handle}
        details.append("Mémoire disponible : %s sur %s" % (format_size(memory["MemAvailable"]), format_size(memory["MemTotal"])))
        with open("/proc/uptime") as handle:
            details.append("Démarré depuis : %d jour(s)" % (float(handle.read().split()[0]) // 86400))
    except (OSError, KeyError, ValueError):
        unavailable += 1
        details.append("Mémoire ou durée de fonctionnement : indisponible")
    reboot = os.path.exists("/var/run/reboot-required")
    alerts += reboot
    details.append("Redémarrage demandé." if reboot else "Aucun fichier de demande de redémarrage.")
    units = run(["systemctl", "--failed", "--no-legend", "--plain"], cancel, 30)
    if units.ok:
        alerts += bool(units.lines)
        details.append("Services en échec : %d" % len(units.lines))
        details += ["  " + line for line in units.lines]
    else:
        unavailable += 1
        details.append("Services systemd : contrôle indisponible")
    for battery in glob.glob("/sys/class/power_supply/BAT*"):
        try:
            prefix = "energy" if os.path.exists(battery + "/energy_full") else "charge"
            with open("%s/%s_full" % (battery, prefix)) as full, open("%s/%s_full_design" % (battery, prefix)) as design:
                health_percent = 100 * int(full.read()) // int(design.read())
            alerts += health_percent < 60
            details.append("Batterie : %d %% de la capacité d'origine" % health_percent)
        except (OSError, ValueError, ZeroDivisionError):
            unavailable += 1
            details.append("Batterie : capacité indisponible")
    status = WARNING if alerts or unavailable else SUCCESS
    return Result(status, "%d alerte(s), %d contrôle(s) indisponible(s)." % (alerts, unavailable), details)


def read_text(path):
    try:
        with open(path) as handle:
            return handle.read()
    except OSError:
        return None


def security(apply, cancel):
    details, alerts = [], 0
    firewall = read_text("/etc/ufw/ufw.conf")
    if firewall is None:
        alerts += 1
        details.append("[!] Coupe-feu UFW non installé ou illisible (un autre pare-feu n'est pas détecté)")
    else:
        enabled = any(line.strip().lower() == "enabled=yes" for line in firewall.splitlines())
        alerts += not enabled
        details.append("OK  UFW activé dans sa configuration" if enabled else "[!] UFW désactivé")
    apparmor = (read_text("/sys/module/apparmor/parameters/enabled") or "").strip()
    alerts += apparmor != "Y"
    details.append("OK  AppArmor actif" if apparmor == "Y" else "[!] AppArmor inactif ou non détecté")
    config = run(["apt-config", "dump", "APT::Periodic::Unattended-Upgrade"], cancel, 30)
    automatic = config.ok and '"1"' in config.text and os.path.exists("/usr/bin/unattended-upgrade")
    alerts += not automatic
    details.append("OK  Mises à jour de sécurité automatiques" if automatic else "[!] Mises à jour automatiques non détectées")
    return Result(WARNING if alerts else SUCCESS, "%d point(s) à vérifier." % alerts, details)


def simulate_apt(action, prefix, cancel):
    output = run(["apt-get", "-s", action], cancel, 300)
    return output, [line for line in output.lines if line.startswith(prefix)]


def updates(apply, cancel):
    if not shutil.which("apt-get"):
        return Result(SKIPPED, "APT est introuvable.")
    if not apply:
        output, packages = simulate_apt("upgrade", "Inst ", cancel)
        if not output.ok:
            return Result(WARNING, "APT n'a pas pu simuler la mise à jour.", output.lines[-15:])
        security_count = sum("-security" in line.lower() for line in packages)
        return Result(PREVIEW, "%d paquet(s) à mettre à jour, dont %d de sécurité (listes locales, non actualisées)."
                      % (len(packages), security_count), packages)
    output = run(["/bin/sh", "-c", "apt-get update --error-on=any && apt-get -y -o Dpkg::Options::=--force-confdef "
                  "-o Dpkg::Options::=--force-confold upgrade"], cancel, privileged=True)
    if not output.ok:
        return Result(FAILED, "La mise à jour a échoué (code %d)." % output.code, output.lines[-30:])
    note = " Redémarrage demandé." if os.path.exists("/var/run/reboot-required") else ""
    return Result(SUCCESS, "Mise à jour terminée." + note, output.lines[-30:])


def autoremove(apply, cancel):
    if not shutil.which("apt-get"):
        return Result(SKIPPED, "APT est introuvable.")
    output, packages = simulate_apt("autoremove", "Remv ", cancel)
    if not output.ok:
        return Result(WARNING, "APT n'a pas pu simuler la suppression.", output.lines[-15:])
    if not packages:
        return Result(SUCCESS, "Aucun paquet devenu inutile.")
    if not apply:
        return Result(PREVIEW, "%d paquet(s) seraient désinstallés." % len(packages), packages)
    done = run(["apt-get", "-y", "autoremove"], cancel, privileged=True)
    if not done.ok:
        return Result(FAILED, "La désinstallation a échoué (code %d)." % done.code, done.lines[-30:])
    return Result(SUCCESS, "%d paquet(s) désinstallés." % len(packages), packages)


def apt_cache(apply, cancel):
    if not shutil.which("apt-get"):
        return Result(SKIPPED, "APT est introuvable.")
    size = sum(info.st_size for path, info in walk_files("/var/cache/apt/archives") if path.endswith(".deb"))
    if not apply:
        return Result(PREVIEW, "%s de paquets téléchargés seraient supprimés." % format_size(size))
    done = run(["apt-get", "clean"], cancel, privileged=True)
    if not done.ok:
        return Result(FAILED, "Le nettoyage a échoué (code %d)." % done.code, done.lines)
    return Result(SUCCESS, "Cache APT vidé (%s)." % format_size(size))


def journal(apply, cancel):
    if not shutil.which("journalctl"):
        return Result(SKIPPED, "journalctl est introuvable.")
    if not apply:
        usage = run(["journalctl", "--disk-usage"], cancel, 60)
        return Result(PREVIEW if usage.ok else WARNING, "Les journaux de plus de 30 jours seraient supprimés.", usage.lines)
    done = run(["journalctl", "--vacuum-time=30d"], cancel, privileged=True)
    if not done.ok:
        return Result(FAILED, "Le nettoyage a échoué (code %d)." % done.code, done.lines[-15:])
    return Result(SUCCESS, "Anciens journaux supprimés.", done.lines[-15:])


def flatpak(apply, cancel):
    if not shutil.which("flatpak"):
        return Result(SKIPPED, "Flatpak n'est pas installé.")
    args = ["flatpak", "update", "--noninteractive"] if apply else ["flatpak", "remote-ls", "--updates"]
    output = run(args, cancel, 1800)
    if not output.ok:
        return Result(WARNING, "Flatpak n'a pas terminé correctement.", output.lines[-30:])
    return Result(SUCCESS if apply else PREVIEW, "Flatpak a terminé." if apply else "%d ligne(s) signalée(s)." % len(output.lines), output.lines)


def snap(apply, cancel):
    if not shutil.which("snap"):
        return Result(SKIPPED, "Snap n'est pas installé.")
    output = run(["snap", "refresh"] if apply else ["snap", "refresh", "--list"], cancel, 1800, privileged=apply)
    if not output.ok:
        return Result(WARNING, "Snap n'a pas terminé correctement.", output.lines[-30:])
    return Result(SUCCESS if apply else PREVIEW, "Snap a terminé.", output.lines)


def caches(apply, cancel):
    root = history.cache_directory()
    cutoff = time.time() - 7 * 86400
    if not apply:
        count, size, _ = collect(root, None, cutoff, False, cancel)
        return Result(PREVIEW, "%d fichier(s) (%s) seraient mis de côté." % (count, format_size(size)))
    run_id = history.new_id()
    destination = history.quarantine_path(run_id)
    os.makedirs(destination, mode=0o700)
    # Recorded before anything moves: if the program is killed half-way, the files stay restorable.
    pending = Result(WARNING, "Nettoyage interrompu avant la fin.")
    history.record([("Nettoyer le cache personnel", pending)], True, run_id=run_id, origin=root)
    count, size, failed = collect(root, destination, cutoff, True, cancel)
    if count == 0:
        shutil.rmtree(destination, ignore_errors=True)  # holds no file
        history.forget(run_id)
        return Result(WARNING if failed else SUCCESS, "Aucun fichier déplacé, %d échec(s)." % failed)
    result = Result(WARNING if failed else SUCCESS,
                    "%d fichier(s) (%s) mis de côté, %d échec(s)." % (count, format_size(size), failed),
                    ["Restaurables 7 jours depuis Historique. La place est libérée ensuite, ou sur demande."])
    result.quarantine = (run_id, root)
    return result


def large_files(apply, cancel):
    home = os.path.expanduser("~")
    found = ((info.st_blocks * 512, path) for path, info in
             walk_files(home, cancel, skip=lambda folder, name: name.startswith(".")))
    top = heapq.nlargest(20, (item for item in found if item[0] > 100 * 1024 * 1024))
    return Result(SUCCESS, "%d fichier(s) de plus de 100 Mo affiché(s) (20 au maximum, hors dossiers cachés)." % len(top),
                  ["%10s  %s" % (format_size(size), path) for size, path in top])


def processes(apply, cancel):
    details, failures = [], 0
    for title, key in (("Processeur (% CPU, % mémoire)", "-%cpu"), ("Mémoire (% CPU, % mémoire)", "-%mem")):
        output = run(["ps", "-eo", "%cpu,%mem,pid,comm", "--sort=" + key], cancel, 30)
        failures += not output.ok
        details.append(title)
        details += output.lines[:9]
    return Result(WARNING if failures else SUCCESS, "Instantané des processus.", details)


def startup(apply, cancel):
    folders = [os.path.expanduser("~/.config/autostart"), "/etc/xdg/autostart"]
    details, count = [], 0
    for folder in folders:
        names = sorted(os.path.basename(p) for p in glob.glob(folder + "/*.desktop"))
        count += len(names)
        details.append(folder)
        details += ["  " + name for name in names]
    units = run(["systemctl", "list-unit-files", "--type=service", "--state=enabled", "--no-legend", "--plain"], cancel, 60)
    details.append("Services activés")
    details += ["  " + line.split()[0] for line in units.lines] if units.ok else ["  indisponible"]
    return Result(SUCCESS if units.ok else WARNING, "%d lancement(s) automatique(s) de session." % count, details)


TASKS = [
    Task("health", "Bilan de santé", "Disque, mémoire, redémarrage demandé, services en échec, batterie.", False, False, True, health),
    Task("security", "Vérifier les protections", "UFW, AppArmor, mises à jour automatiques.", False, False, True, security),
    Task("updates", "Mettre à jour les paquets", "APT upgrade, sans supprimer de paquet.", True, True, False, updates),
    Task("flatpak", "Mettre à jour les Flatpak", "La simulation liste les mises à jour.", True, False, False, flatpak),
    Task("snap", "Mettre à jour les Snap", "La simulation liste les mises à jour.", True, True, False, snap),
    Task("caches", "Nettoyer le cache personnel", "Fichiers de plus de 7 jours mis de côté, restaurables. Fermez vos applications.", True, False, True, caches),
    Task("autoremove", "Retirer les paquets inutiles", "APT autoremove. Lisez la liste en simulation avant.", True, True, False, autoremove),
    Task("aptcache", "Vider le cache APT", "Paquets déjà téléchargés. Suppression définitive.", True, True, False, apt_cache),
    Task("journal", "Réduire les journaux système", "Supprime définitivement les entrées de plus de 30 jours.", True, True, False, journal),
    Task("largefiles", "Trouver les gros fichiers", "Dans votre dossier personnel. Lecture seule.", False, False, False, large_files),
    Task("processes", "Processus les plus actifs", "Processeur et mémoire.", False, False, False, processes),
    Task("startup", "Lancements automatiques", "Applications de session et services activés.", False, False, False, startup),
]


def execute_all(tasks, apply, cancel, progress=None, report=None, data=None):
    """Runs tasks in order, then writes one history entry (plus one per quarantine)."""
    results = []
    for index, task in enumerate(tasks):
        if progress:
            progress(index, len(tasks), task.title)
        result = task.execute(apply, cancel)
        results.append((task.title, result))
        if report:
            report(task, result)
        quarantine = getattr(result, "quarantine", None)
        if quarantine:  # written at once, so that an interrupted run can still be restored
            history.record([(task.title, result)], True, data, quarantine[0], quarantine[1])
    others = [(t, r) for t, r in results if not getattr(r, "quarantine", None)]
    if others:
        history.record(others, apply, data)
    return results
