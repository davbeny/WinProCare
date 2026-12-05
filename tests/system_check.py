"""Real system checks, as an ordinary user whose administrator requests polkit grants.

Only for a disposable GitHub runner: it installs and removes software.
"""
import os
import shutil
import subprocess
import sys
import threading

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from linuxcare import analysis, apps, core, tasks  # noqa: E402

if os.environ.get("GITHUB_ACTIONS") != "true" or os.geteuid() == 0:
    sys.exit("Only on a GitHub runner, as an ordinary user.")
FAILURES = []


def check(condition, message):
    print("%s %s" % ("OK  " if condition else "FAIL", message), flush=True)
    if not condition:
        FAILURES.append(message)


def sudo(*args):
    subprocess.run(["sudo", "env", "DEBIAN_FRONTEND=noninteractive"] + list(args), check=True)


def task(key, apply):
    result = next(t for t in tasks.TASKS if t.key == key).execute(apply, threading.Event())
    print("== %s apply=%s: %s %s" % (key, apply, result.status, result.summary))
    for line in result.details[:15]:
        print("     " + line)
    return result


def find(source, key):
    return next((a for a in apps.installed() if a.source == source and a.key.split(":")[0] == key), None)


def uninstall(source, key):
    app = find(source, key)
    check(app is not None, "%s %s is listed" % (source, key))
    if app is None:
        return
    plan = apps.uninstall_plan(app)
    check(plan.refused is None, "plan for %s: %s" % (key, plan.refused or ", ".join(plan.removed)))
    if plan.refused is None:
        result = apps.uninstall(plan)
        check(result.status == core.SUCCESS, "%s: %s %s" % (key, result.summary, result.details[-5:]))
        check(find(source, key) is None, "%s is gone" % key)


for item in tasks.TASKS:
    check(task(item.key, False).status != core.FAILED, "simulation of " + item.key)

found = analysis.analyze()
print("analysis %d/%d" % (found.checked, found.total))
for line in found.unavailable:
    print("  not checked: " + line)
for item in found.recommendations:
    print("  [%d] %s" % (item.severity, item.title))
check(found.checked >= found.total - 1, "nearly every check works on a real system")

check(task("journal", True).status == core.SUCCESS, "old journal entries removed through pkexec")
check(task("aptcache", True).status == core.SUCCESS, "APT cache emptied through pkexec")

sudo("apt-get", "install", "-y", "-qq", "xterm")
uninstall("APT", "xterm")
plan = apps.uninstall_plan(apps.App("systemd", "systemd", 0, "", "APT"))
check(plan.refused is not None, "systemd is protected")

if shutil.which("snap"):
    sudo("snap", "install", "hello-world")
    uninstall("Snap", "hello-world")
    check(task("snap", True).status == core.SUCCESS, "snap refresh through pkexec")
else:
    check(False, "snap missing on this runner")

APP = "org.vim.Vim"
subprocess.run(["flatpak", "--user", "remote-add", "--if-not-exists", "flathub",
                "https://dl.flathub.org/repo/flathub.flatpakrepo"], check=True)
subprocess.run(["flatpak", "--user", "install", "--noninteractive", "-y", "flathub", APP], check=True, timeout=900)
check(task("flatpak", False).status == core.PREVIEW, "flatpak updates listed")
check(task("flatpak", True).status == core.SUCCESS, "flatpak update")
uninstall("Flatpak", APP)

print("%d failure(s)" % len(FAILURES))
sys.exit(1 if FAILURES else 0)
