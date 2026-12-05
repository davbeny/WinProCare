""""Analyze my computer": read-only measurements turned into a short list of plain recommendations."""
import glob
import os
import re
import shutil
import threading
import time

from . import apps, history
from .core import collect, format_size, run, walk_files

MB, GB = 1024 * 1024, 1024 ** 3


class Recommendation:
    def __init__(self, key, severity, title, why, risk, gain=0, action=None, task=None, cleanup=False, selected=False):
        self.key, self.severity, self.title, self.why, self.risk = key, severity, title, why, risk
        self.gain, self.action, self.task = gain, action, task
        # Cleanup entries can be applied together. Only reversible ones are ticked in advance.
        self.cleanup, self.selected = cleanup, selected


def recommend(facts):
    """Pure function: facts in, recommendations out. A missing fact never produces nor hides a verdict."""
    found = []
    add = lambda *a, **k: found.append(Recommendation(*a, **k))
    if "space" in facts:
        free, total = facts["space"]
        percent = 100 * free // total
        if percent < 20:
            add("space", 3 if percent < 10 else 2, "Le disque se remplit",
                "Il reste %s (%d %%)." % (format_size(free), percent), "Aucun : explorer le disque ne supprime rien.", action="disk")
    if facts.get("security_updates", 0) > 0:
        add("updates", 3, "%d mise(s) à jour de sécurité en attente" % facts["security_updates"],
            "Elles corrigent des failles connues. La mise à jour installe aussi les autres paquets en attente.",
            "Faible. Mot de passe demandé. Non annulable depuis LinuxCare.", action="task", task="updates")
    if facts.get("firewall") is False:
        add("firewall", 2, "Le coupe-feu UFW n'est pas activé",
            "Un autre pare-feu ou votre box peuvent déjà vous protéger.", "Aucune action automatique : à vous de décider.")
    if facts.get("automatic") is False:
        add("automatic", 2, "Les mises à jour de sécurité automatiques ne sont pas détectées",
            "Activez-les dans « Logiciels et mises à jour » ou avec unattended-upgrades.", "Aucune action automatique.")
    if facts.get("reboot"):
        add("reboot", 2, "Un redémarrage est demandé", "Des mises à jour ne seront actives qu'après redémarrage.",
            "Enregistrez votre travail, puis redémarrez quand vous voulez.")
    if facts.get("failed_units"):
        add("units", 2, "%d service(s) en échec" % len(facts["failed_units"]), ", ".join(facts["failed_units"][:5]),
            "Aucune action automatique.")
    if facts.get("battery", 100) < 60:
        add("battery", 2, "La batterie est usée", "Il reste %d %% de sa capacité d'origine." % facts["battery"], "Information.")
    if facts.get("caches", 0) >= 200 * MB:
        add("caches", 2, "%s de cache personnel ancien" % format_size(facts["caches"]),
            "Fichiers de cache de plus de 7 jours. Ils se reconstituent au besoin.",
            "Faible. Restaurables 7 jours depuis Historique ; la place est libérée ensuite ou sur demande.",
            facts["caches"], "task", "caches", True, True)
    if facts.get("apt_cache", 0) >= 200 * MB:
        add("aptcache", 1, "%s de paquets déjà installés" % format_size(facts["apt_cache"]),
            "Installateurs conservés par APT.", "Faible, mais définitif. Mot de passe demandé.",
            facts["apt_cache"], "task", "aptcache", True, False)
    if facts.get("journal", 0) >= 500 * MB:
        add("journal", 1, "Les journaux système occupent %s" % format_size(facts["journal"]),
            "Les entrées de plus de 30 jours peuvent être supprimées.", "Définitif. Mot de passe demandé.",
            0, "task", "journal", True, False)
    if facts.get("autoremove", 0) > 0:
        add("autoremove", 1, "%d paquet(s) devenus inutiles" % facts["autoremove"],
            "APT ne les juge plus nécessaires.", "Moyen : lisez la liste avant. Définitif.",
            0, "task", "autoremove", True, False)
    if facts.get("trash", 0) >= 500 * MB:
        add("trash", 1, "La corbeille contient %s" % format_size(facts["trash"]),
            "Videz-la depuis votre gestionnaire de fichiers.", "LinuxCare ne vide pas la corbeille à votre place.")
    if facts.get("startup", 0) >= 15:
        add("startup", 1, "%d applications se lancent à l'ouverture de session" % facts["startup"],
            "En désactiver certaines peut accélérer l'ouverture.", "Aucun : réversible à tout moment.", action="startup")
    return sorted(found, key=lambda r: (-r.severity, -r.gain))


def check_space(cancel):
    usage = shutil.disk_usage("/")
    return usage.free, usage.total


def simulate(action, prefix, cancel):
    output = run(["apt-get", "-s", action], cancel, 180)
    if not output.ok:
        raise OSError("APT n'a pas pu simuler.")
    return [line for line in output.lines if line.startswith(prefix)]


def check_security_updates(cancel):
    return sum("-security" in line.lower() for line in simulate("upgrade", "Inst ", cancel))


def check_firewall(cancel):
    with open("/etc/ufw/ufw.conf") as handle:
        return any(line.strip().lower() == "enabled=yes" for line in handle)


def check_automatic(cancel):
    config = run(["apt-config", "dump", "APT::Periodic::Unattended-Upgrade"], cancel, 30)
    if not config.ok:
        raise OSError("apt-config indisponible.")
    return '"1"' in config.text and os.path.exists("/usr/bin/unattended-upgrade")


def check_reboot(cancel):
    return os.path.exists("/var/run/reboot-required")


def check_failed_units(cancel):
    units = run(["systemctl", "--failed", "--no-legend", "--plain"], cancel, 30)
    if not units.ok:
        raise OSError("systemd indisponible.")
    return [line.split()[0] for line in units.lines]


def check_battery(cancel):
    values = []
    for battery in glob.glob("/sys/class/power_supply/BAT*"):
        prefix = "energy" if os.path.exists(battery + "/energy_full") else "charge"
        with open("%s/%s_full" % (battery, prefix)) as full, open("%s/%s_full_design" % (battery, prefix)) as design:
            values.append(100 * int(full.read()) // int(design.read()))
    return min(values) if values else 100


def check_caches(cancel):
    return collect(history.cache_directory(), None, time.time() - 7 * 86400, False, cancel)[1]


def check_apt_cache(cancel):
    if not os.path.isdir("/var/cache/apt/archives"):
        raise OSError("APT introuvable.")
    return sum(i.st_size for p, i in walk_files("/var/cache/apt/archives", cancel) if p.endswith(".deb"))


def check_journal(cancel):
    output = run(["journalctl", "--disk-usage"], cancel, 60)
    match = re.search(r"take up ([\d.]+)([KMGT]?)", output.text)
    if not output.ok or not match:
        raise OSError("journalctl indisponible.")
    return int(float(match.group(1)) * 1024 ** " KMGT".index(match.group(2) or " "))


def check_autoremove(cancel):
    return len(simulate("autoremove", "Remv ", cancel))


def check_trash(cancel):
    root = os.path.join(os.path.dirname(history.data_directory()), "Trash", "files")
    return sum(i.st_size for _, i in walk_files(root, cancel))


def check_startup(cancel):
    return sum(e.enabled for e in apps.startup_entries())


CHECKS = [
    ("space", "Espace libre", check_space),
    ("security_updates", "Mises à jour de sécurité", check_security_updates),
    ("firewall", "Coupe-feu", check_firewall),
    ("automatic", "Mises à jour automatiques", check_automatic),
    ("reboot", "Redémarrage demandé", check_reboot),
    ("failed_units", "Services système", check_failed_units),
    ("battery", "Batterie", check_battery),
    ("caches", "Cache personnel", check_caches),
    ("apt_cache", "Cache APT", check_apt_cache),
    ("journal", "Journaux système", check_journal),
    ("autoremove", "Paquets inutiles", check_autoremove),
    ("trash", "Corbeille", check_trash),
    ("startup", "Lancements automatiques", check_startup),
]


class Analysis:
    def __init__(self, recommendations, others, checked, total, unavailable, cancelled):
        self.recommendations, self.others = recommendations, others
        self.checked, self.total, self.unavailable, self.cancelled = checked, total, unavailable, cancelled


def analyze(cancel=None, progress=None, checks=None):
    cancel = cancel or threading.Event()
    checks = CHECKS if checks is None else checks
    facts, unavailable = {}, []
    for index, (key, title, function) in enumerate(checks):
        if cancel.is_set():
            break
        if progress:
            progress(index, len(checks), title)
        try:
            value = function(cancel)
            if not cancel.is_set():
                facts[key] = value
        except Exception as error:  # an unreadable check is reported, never counted as healthy
            unavailable.append("%s : %s" % (title, error))
    found = recommend(facts)
    return Analysis(found[:5], max(0, len(found) - 5), len(facts), len(checks), unavailable, cancel.is_set())
