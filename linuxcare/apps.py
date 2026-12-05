"""Installed applications (APT, Flatpak, Snap) and session startup entries."""
import glob
import os
import re
import shutil

from . import history
from .core import FAILED, SUCCESS, Result, run

PACKAGE = re.compile(r"^[a-z0-9][a-z0-9+.\-]+(:[a-z0-9\-]+)?$")
FLATPAK = re.compile(r"^[A-Za-z_][\w\-]*(\.[\w\-]+){2,}$")
SNAP = re.compile(r"^[a-z0-9][a-z0-9\-]*$")
PROTECTED = re.compile(r"^(ubuntu-(desktop.*|minimal|standard|session)|task-.*desktop|gnome-shell|gnome-session.*|gdm3|sddm|lightdm|"
                       r"plasma-desktop|plasma-workspace|network-manager|sudo|systemd.*|apt|dpkg|linux-image.*|linux-generic.*|"
                       r"grub.*|python3|python3-gi|libc6|xorg|xserver-xorg.*|linuxcare|snapd)(:.*)?$")


class App:
    def __init__(self, key, name, size, version, source):
        self.key, self.name, self.size, self.version, self.source = key, name, size, version, source


def desktop_values(path):
    """Keys of the [Desktop Entry] group of a .desktop file."""
    values, inside = {}, False
    try:
        with open(path, encoding="utf-8", errors="replace") as handle:
            for line in handle:
                line = line.strip()
                if line.startswith("["):
                    inside = line == "[Desktop Entry]"
                elif inside and "=" in line and not line.startswith("#"):
                    key, value = line.split("=", 1)
                    values.setdefault(key.strip(), value.strip())
    except OSError:
        pass
    return values


def apt_applications(cancel=None, folder="/usr/share/applications"):
    """Packages that provide a visible application in the menu."""
    names = {}
    paths = sorted(glob.glob(folder + "/*.desktop"))
    if not paths or not shutil.which("dpkg-query"):
        return []
    owners = run(["dpkg-query", "-S"] + paths, cancel, 120)
    for line in owners.lines:
        package, separator, path = line.partition(": ")
        if not separator or "," in package or not PACKAGE.match(package):
            continue
        values = desktop_values(path)
        if values.get("NoDisplay") == "true" or values.get("Type", "Application") != "Application":
            continue
        names.setdefault(package, values.get("Name[fr]") or values.get("Name") or package)
    if not names:
        return []
    details = run(["dpkg-query", "-W", "-f=${binary:Package}\t${Installed-Size}\t${Version}\n"] + sorted(names), cancel, 120)
    found = []
    for line in details.lines:
        parts = line.split("\t")
        if len(parts) == 3:
            name = names.get(parts[0]) or names.get(parts[0].split(":")[0]) or parts[0]
            found.append(App(parts[0], name, int(parts[1] or 0) * 1024, parts[2], "APT"))
    return found


def flatpak_applications(cancel=None):
    if not shutil.which("flatpak"):
        return []
    output = run(["flatpak", "list", "--app", "--columns=application,name,version"], cancel, 60)
    found = []
    for line in output.lines if output.ok else []:
        parts = line.split("\t")
        if len(parts) >= 2 and FLATPAK.match(parts[0]):
            found.append(App(parts[0], parts[1], 0, parts[2] if len(parts) > 2 else "", "Flatpak"))
    return found


def snap_applications(cancel=None):
    if not shutil.which("snap"):
        return []
    output = run(["snap", "list"], cancel, 60)
    found = []
    for line in output.lines[1:] if output.ok else []:
        parts = line.split()
        if len(parts) >= 2 and SNAP.match(parts[0]) and parts[0] not in ("snapd", "bare") and not parts[0].startswith(("core", "gnome-", "gtk-")):
            found.append(App(parts[0], parts[0], 0, parts[1], "Snap"))
    return found


def installed(cancel=None):
    found = apt_applications(cancel) + flatpak_applications(cancel) + snap_applications(cancel)
    return sorted(found, key=lambda a: (-a.size, a.name.lower()))


class Plan:
    """What uninstalling would really do. refused is the reason when it is not allowed."""

    def __init__(self, app, removed=None, refused=None):
        self.app, self.removed, self.refused = app, removed or [], refused


def uninstall_plan(app, cancel=None):
    pattern = {"APT": PACKAGE, "Flatpak": FLATPAK, "Snap": SNAP}[app.source]
    if not pattern.match(app.key):
        return Plan(app, refused="Nom de paquet invalide.")
    if app.source != "APT":
        return Plan(app, [app.key])
    output = run(["apt-get", "-s", "--no-auto-remove", "remove", "--", app.key], cancel, 300)
    removed = [line.split()[1] for line in output.lines if line.startswith("Remv ")]
    if not output.ok or not removed:
        return Plan(app, refused="APT n'a pas pu simuler la désinstallation.")
    protected = [name for name in removed if PROTECTED.match(name)]
    essential = run(["dpkg-query", "-W", "-f=${binary:Package} ${Essential} ${Priority}\n"] + removed, cancel, 60)
    protected += [line.split()[0] for line in essential.lines
                  if len(line.split()) == 3 and (line.split()[1] == "yes" or line.split()[2] == "required")]
    if protected:
        return Plan(app, removed, "Refusé : cela retirerait aussi des éléments importants du système (%s)."
                    % ", ".join(sorted(set(protected))))
    return Plan(app, removed)


def uninstall(plan, cancel=None, data=None):
    if plan.refused:
        raise ValueError(plan.refused)
    key = plan.app.key
    if plan.app.source == "APT":
        # Same options as the simulation shown to the user, whatever the APT configuration says.
        outcome = run(["apt-get", "-y", "--no-auto-remove", "remove", "--", key], cancel, privileged=True)
    elif plan.app.source == "Flatpak":
        outcome = run(["flatpak", "uninstall", "--noninteractive", "--", key], cancel, 1800)
    else:
        outcome = run(["snap", "remove", key], cancel, 1800, privileged=True)
    if outcome.ok:
        result = Result(SUCCESS, "%s désinstallé (%s)." % (plan.app.name, ", ".join(plan.removed)), outcome.lines[-20:])
    else:
        result = Result(FAILED, "La désinstallation a échoué (code %d)." % outcome.code, outcome.lines[-20:])
    history.record([("Applications", result)], True, data)
    return result


class Startup:
    def __init__(self, filename, name, command, enabled):
        self.filename, self.name, self.command, self.enabled = filename, name, command, enabled


def user_autostart():
    base = os.environ.get("XDG_CONFIG_HOME") or os.path.join(os.path.expanduser("~"), ".config")
    return os.path.join(base, "autostart")


def startup_entries(user=None, system="/etc/xdg/autostart"):
    user = user or user_autostart()
    files = {}
    for folder in (system, user):  # a user file replaces the system file of the same name
        for path in glob.glob(os.path.join(folder, "*.desktop")):
            files[os.path.basename(path)] = (path, files.get(os.path.basename(path), (None,))[0])
    found = []
    for filename, (path, base) in files.items():
        values = desktop_values(path)
        original = desktop_values(base) if base else {}
        name = values.get("Name[fr]") or values.get("Name") or original.get("Name") or filename
        command = values.get("Exec") or original.get("Exec", "")
        if values.get("NoDisplay") == "true":
            continue
        found.append(Startup(filename, name, command, values.get("Hidden") != "true"))
    return sorted(found, key=lambda e: e.name.lower())


def set_startup(filename, enabled, user=None, system="/etc/xdg/autostart", data=None):
    """Reversible and without administrator rights: a user file with the Hidden key (XDG autostart)."""
    if os.path.basename(filename) != filename or not filename.endswith(".desktop"):
        raise ValueError("Entrée invalide.")
    user = user or user_autostart()
    target = os.path.join(user, filename)
    if os.path.islink(target):
        raise ValueError("Cette entrée est un lien : elle n'est pas modifiée.")
    source = target if os.path.exists(target) else os.path.join(system, filename)
    with open(source, encoding="utf-8", errors="surrogateescape") as handle:
        lines = handle.read().splitlines()
    override = "X-LinuxCare-Override=true" in lines
    if enabled and override and os.path.exists(os.path.join(system, filename)):
        os.remove(target)  # back to the untouched system entry
    else:
        created = source != target
        result, inside, done = [], False, False
        for line in lines:
            if line.strip().startswith("["):
                if inside and not done:
                    result.append("Hidden=%s" % ("false" if enabled else "true"))
                    done = True
                inside = line.strip() == "[Desktop Entry]"
            if inside and line.split("=")[0].strip() == "Hidden":
                continue
            result.append(line)
        if not done:
            position = len(result)
            if not inside:
                position = result.index("[Desktop Entry]") + 1
            result.insert(position, "Hidden=%s" % ("false" if enabled else "true"))
        if created:
            result.insert(result.index("[Desktop Entry]") + 1, "X-LinuxCare-Override=true")
        os.makedirs(user, exist_ok=True)
        with open(target, "w", encoding="utf-8", errors="surrogateescape") as handle:
            handle.write("\n".join(result) + "\n")
    text = "%s : %s au démarrage de session" % (filename, "activé" if enabled else "désactivé")
    history.record([("Démarrage", Result(SUCCESS, text))], True, data)
