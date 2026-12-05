import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import unittest
from unittest import mock

from linuxcare import analysis, apps, core, disk, files, history, tasks

MB = 1024 * 1024


def write(path, data=b"x", age=0):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "wb") as handle:
        handle.write(data)
    if age:
        stamp = time.time() - age * 86400
        os.utime(path, (stamp, stamp))
    return path


class Sandbox(unittest.TestCase):
    """A disposable home folder; trash and history go there too."""

    def setUp(self):
        # Inside the real home so that "gio trash" works (it refuses some temporary file systems).
        self.home = tempfile.mkdtemp(prefix="linuxcare-test-", dir=os.path.expanduser("~"))
        self.addCleanup(shutil.rmtree, self.home, True)
        patch = mock.patch.dict(os.environ, HOME=self.home, XDG_CACHE_HOME=self.home + "/.cache",
                                XDG_DATA_HOME=self.home + "/.local/share", XDG_CONFIG_HOME=self.home + "/.config")
        patch.start()
        self.addCleanup(patch.stop)

    def path(self, *parts):
        return os.path.join(self.home, *parts)


class QuarantineTests(Sandbox):
    def clean(self):
        task = next(t for t in tasks.TASKS if t.key == "caches")
        tasks.execute_all([task], True, threading.Event())
        return history.entries()[0]

    def test_clean_then_restore(self):
        old = write(self.path(".cache", "app", "deep", "old"), b"content", age=30)
        recent = write(self.path(".cache", "app", "recent"))
        entry = self.clean()
        self.assertFalse(os.path.exists(old))
        self.assertTrue(os.path.exists(recent))
        self.assertEqual(entry["held_count"], 1)
        self.assertEqual(history.restore(entry["id"]), (1, 0))
        with open(old, "rb") as handle:
            self.assertEqual(handle.read(), b"content")
        self.assertEqual(history.entries()[0]["held_count"], 0)

    def test_killed_half_way_stays_restorable(self):
        first = write(self.path(".cache", "a"), age=30)
        real = tasks.collect

        def killed(*args):
            real(*args)
            raise KeyboardInterrupt

        with mock.patch.object(tasks, "collect", killed), self.assertRaises(KeyboardInterrupt):
            self.clean()
        entry = history.entries()[0]
        self.assertEqual(history.restore(entry["id"]), (1, 0))
        self.assertTrue(os.path.exists(first))

    def test_nothing_to_move_leaves_no_pending_record(self):
        os.makedirs(self.path(".cache"))
        self.assertEqual(self.clean()["held_count"], 0)
        self.assertEqual(len(history.entries()), 1)

    def test_restore_odd_folder_names(self):
        names = [("end.", "a"), ("dir..", "b"), (".hidden.", ".", "c"), ("d",)]
        paths = [write(self.path(".cache", *parts), age=30) for parts in names]
        entry = self.clean()
        self.assertEqual(history.restore(entry["id"]), (len(paths), 0))
        self.assertTrue(all(os.path.exists(p) for p in paths))

    def test_restore_when_the_cache_folder_itself_is_a_link(self):
        os.makedirs(self.path("elsewhere"))
        os.symlink(self.path("elsewhere"), self.path(".cache"))
        old = write(self.path(".cache", "x", "a"), age=30)
        entry = self.clean()
        if entry["held_count"]:
            self.assertEqual(history.restore(entry["id"]), (1, 0))
        self.assertTrue(os.path.exists(old))

    def test_restore_never_overwrites(self):
        old = write(self.path(".cache", "a"), b"old", age=30)
        entry = self.clean()
        write(old, b"new")
        self.assertEqual(history.restore(entry["id"]), (0, 1))
        with open(old, "rb") as handle:
            self.assertEqual(handle.read(), b"new")

    def test_restore_refuses_a_folder_turned_into_a_link(self):
        write(self.path(".cache", "app", "a"), b"old", age=30)
        entry = self.clean()
        outside = self.path("outside")
        os.makedirs(outside)
        shutil.rmtree(self.path(".cache", "app"), ignore_errors=True)
        os.symlink(outside, self.path(".cache", "app"))
        self.assertEqual(history.restore(entry["id"]), (0, 1))
        self.assertEqual(os.listdir(outside), [])

    def test_purge_after_seven_days_only(self):
        write(self.path(".cache", "a"), age=30)
        entry = self.clean()
        self.assertEqual(history.purge_expired(now=time.time() + 6 * 86400), 0)
        self.assertEqual(history.purge_expired(now=time.time() + 8 * 86400), 1)
        self.assertEqual(history.entries()[0]["held_count"], 0)
        self.assertTrue(entry["held_count"])

    def test_purge_never_follows_links(self):
        keep = write(self.path("keep", "file"))
        root = history.quarantine_path("20200101-000000-000000")
        os.makedirs(root)
        os.symlink(self.path("keep"), os.path.join(root, "link"))
        history.purge("20200101-000000-000000")
        self.assertTrue(os.path.exists(keep))

    def test_forged_identifier(self):
        for bad in ("..", "../x", "", "20200101"):
            with self.assertRaises(ValueError):
                history.purge(bad)


class DiskTests(Sandbox):
    def test_totals_links_and_navigation(self):
        write(self.path("d", "big", "sub", "large"), os.urandom(3 * MB))
        write(self.path("d", "small"))
        os.symlink(self.path("d", "big"), self.path("d", "alias"))
        os.link(self.path("d", "big", "sub", "large"), self.path("d", "hard"))
        found = disk.scan(self.path("d"))
        self.assertEqual(found.files, 2)  # the hard link counts once, the symbolic link not at all
        self.assertGreaterEqual(found.root.size, 3 * MB)
        self.assertLess(found.root.size, 4 * MB)
        entries = disk.items(found.root)
        self.assertEqual(sum(e.size for e in entries), found.root.size)

    def test_forget_updates_parents(self):
        write(self.path("d", "a", "b", "f"), os.urandom(2 * MB))
        found = disk.scan(self.path("d"))
        a = found.root.children[0]
        item = disk.items(a)[0]
        disk.forget(a, item)
        self.assertEqual((found.root.size, found.root.files), (0, 0))

    def test_cancel(self):
        flag = threading.Event()
        flag.set()
        self.assertTrue(disk.scan(self.home, flag).cancelled)

    def test_unreadable_folder_is_counted(self):
        if os.geteuid() == 0:
            self.skipTest("root reads everything")
        os.makedirs(self.path("d", "locked"), mode=0)
        self.addCleanup(os.chmod, self.path("d", "locked"), 0o700)
        self.assertEqual(disk.scan(self.path("d")).inaccessible, 1)

    def test_treemap(self):
        rects = disk.treemap([60, 30, 20, 10, 5, 1, 0], 600, 400)
        self.assertEqual(len(rects), 6)
        self.assertAlmostEqual(sum(w * h for _, _, _, w, h in rects), 240000, delta=1)
        for _, x, y, w, h in rects:
            self.assertLessEqual(x + w, 600.01)
            self.assertLessEqual(y + h, 400.01)
        self.assertEqual(disk.treemap([0], 10, 10), [])


class FileTests(Sandbox):
    def setUp(self):
        super().setUp()
        data = bytearray(os.urandom(2 * MB))
        self.a = write(self.path("Documents", "a"), bytes(data))
        self.b = write(self.path("Documents", "sub", "b"), bytes(data))
        data[-1] ^= 1  # same size and same beginning, different end
        write(self.path("Documents", "c"), bytes(data))
        os.link(self.a, self.path("Documents", "hard"))

    def test_only_identical_contents(self):
        groups, unreadable = files.duplicates([self.path("Documents")])
        self.assertEqual((len(groups), len(groups[0].paths), unreadable), (1, 2, 0))

    def test_xdg_folders(self):
        os.makedirs(self.path("Mes photos"))
        write(self.path(".config", "user-dirs.dirs"), b'XDG_PICTURES_DIR="$HOME/Mes photos"\nXDG_DESKTOP_DIR="$HOME/"\n')
        found = files.user_folders()
        self.assertIn(self.path("Mes photos"), found)
        self.assertNotIn(self.home, found)

    def test_what_can_be_trashed(self):
        write(self.path(".ssh", "key"))
        os.symlink(self.path("Documents"), self.path("shortcut"))
        for refused in (self.home, self.path("Documents"), self.path(".ssh", "key"), "/etc/passwd",
                        self.path("Documents", "..", "..", "x"), self.path("shortcut", "a"), self.path("missing")):
            self.assertFalse(files.trashable(refused), refused)
        self.assertTrue(files.trashable(self.a))

    @unittest.skipUnless(shutil.which("gio"), "gio missing")
    def test_last_copy_is_kept(self):
        files.remove_duplicate(self.b, [self.a, self.b])
        self.assertFalse(os.path.exists(self.b))
        self.assertTrue(os.path.exists(self.path(".local", "share", "Trash", "files", "b")))
        with self.assertRaises(ValueError):
            files.remove_duplicate(self.a, [self.a, self.b])
        with self.assertRaises(ValueError):  # a hard link to itself is not another copy
            files.remove_duplicate(self.a, [self.a, self.path("Documents", "hard")])
        self.assertTrue(os.path.exists(self.a))


class StartupTests(Sandbox):
    def setUp(self):
        super().setUp()
        self.system = self.path("system")
        write(os.path.join(self.system, "s.desktop"),
              b"[Desktop Entry]\nName=Sys\nExec=/bin/true\n[Desktop Action x]\nName=other\n")

    def entry(self, name):
        return next(e for e in apps.startup_entries(system=self.system) if e.filename == name)

    def test_system_entry_disable_then_back_to_original(self):
        apps.set_startup("s.desktop", False, system=self.system)
        self.assertFalse(self.entry("s.desktop").enabled)
        self.assertEqual(self.entry("s.desktop").name, "Sys")
        with open(self.path(".config", "autostart", "s.desktop")) as handle:
            content = handle.read()
        self.assertLess(content.index("Hidden=true"), content.index("[Desktop Action x]"))
        apps.set_startup("s.desktop", True, system=self.system)
        self.assertTrue(self.entry("s.desktop").enabled)
        self.assertFalse(os.path.exists(self.path(".config", "autostart", "s.desktop")))

    def test_user_entry_is_kept(self):
        target = write(self.path(".config", "autostart", "u.desktop"), b"[Desktop Entry]\nName=Mine\nExec=x\nX-Custom=1\n")
        for enabled in (False, True):
            apps.set_startup("u.desktop", enabled, system=self.system)
            self.assertEqual(self.entry("u.desktop").enabled, enabled)
        with open(target) as handle:
            content = handle.read()
        self.assertIn("X-Custom=1", content)
        self.assertEqual(content.count("Hidden="), 1)

    def test_bad_names_and_links(self):
        with self.assertRaises(ValueError):
            apps.set_startup("../x.desktop", False, system=self.system)
        victim = write(self.path("victim"))
        os.makedirs(self.path(".config", "autostart"))
        os.symlink(victim, self.path(".config", "autostart", "l.desktop"))
        with self.assertRaises(ValueError):
            apps.set_startup("l.desktop", False, system=self.system)


class AppTests(unittest.TestCase):
    def test_invalid_names_never_reach_a_command(self):
        for name in ("-y", "a;rm", "UPPER", "../x", ""):
            self.assertIsNotNone(apps.uninstall_plan(apps.App(name, name, 0, "", "APT")).refused, name)

    @unittest.skipUnless(shutil.which("apt-get"), "APT missing")
    def test_system_packages_are_protected(self):
        plan = apps.uninstall_plan(apps.App("dpkg", "dpkg", 0, "", "APT"))
        self.assertIsNotNone(plan.refused)
        with self.assertRaises(ValueError):
            apps.uninstall(plan)

    @unittest.skipUnless(os.environ.get("LINUXCARE_REAL_APT") and os.geteuid() == 0, "disposable machine only")
    def test_real_list_and_uninstall(self):
        with tempfile.TemporaryDirectory() as data:
            found = next(a for a in apps.installed() if a.key.split(":")[0] == "xterm")
            self.assertGreater(found.size, 0)
            plan = apps.uninstall_plan(found)
            self.assertIsNone(plan.refused, plan.refused)
            self.assertIn("xterm", [p.split(":")[0] for p in plan.removed])
            self.assertEqual(apps.uninstall(plan, data=data).status, core.SUCCESS)
            self.assertNotIn("xterm", [a.key.split(":")[0] for a in apps.installed()])


@unittest.skipUnless(os.environ.get("LINUXCARE_REAL_APT") and os.geteuid() == 0, "disposable machine only")
class RealPackageTaskTests(unittest.TestCase):
    """The tasks that change the system, for real."""

    def apply(self, key):
        result = next(t for t in tasks.TASKS if t.key == key).execute(True, threading.Event())
        print("\n%s: %s %s" % (key, result.status, result.summary))
        return result

    def test_update_clean_and_autoremove(self):
        self.assertEqual(self.apply("updates").status, core.SUCCESS)
        subprocess.run(["apt-get", "install", "-y", "-qq", "sl"], check=True, capture_output=True)
        subprocess.run(["apt-mark", "auto", "sl"], check=True, capture_output=True)
        removed = self.apply("autoremove")
        self.assertEqual(removed.status, core.SUCCESS)
        state = subprocess.run(["dpkg-query", "-W", "-f", "${db:Status-Status}", "sl"], capture_output=True, text=True)
        self.assertNotEqual(state.stdout, "installed")
        self.assertEqual(self.apply("aptcache").status, core.SUCCESS)
        self.assertFalse([n for n in os.listdir("/var/cache/apt/archives") if n.endswith(".deb")])


class AnalysisTests(unittest.TestCase):
    def test_nothing_known_nothing_said(self):
        self.assertEqual(analysis.recommend({}), [])

    def test_healthy_values(self):
        self.assertEqual(analysis.recommend({"space": (50, 100), "security_updates": 0, "firewall": True, "automatic": True,
                                             "reboot": False, "failed_units": [], "battery": 90, "caches": 0, "startup": 2}), [])

    def test_order_selection_and_tasks(self):
        found = analysis.recommend({"space": (5, 100), "security_updates": 3, "firewall": False, "automatic": False,
                                    "reboot": True, "failed_units": ["a"], "battery": 30, "caches": 300 * MB,
                                    "apt_cache": 900 * MB, "journal": 900 * MB, "autoremove": 2, "trash": 900 * MB, "startup": 20})
        self.assertEqual(len(found), 13)
        self.assertEqual([r.severity for r in found], sorted((r.severity for r in found), reverse=True))
        self.assertEqual([r.key for r in found if r.selected], ["caches"])
        keys = {t.key for t in tasks.TASKS}
        self.assertTrue(all(r.task in keys for r in found if r.action == "task"))

    def test_failed_check_is_listed(self):
        def broken(cancel):
            raise OSError("nope")
        found = analysis.analyze(checks=[("reboot", "R", lambda c: True), ("battery", "B", broken)])
        self.assertEqual((found.checked, found.total, len(found.unavailable)), (1, 2, 1))

    def test_real_analysis_runs(self):
        found = analysis.analyze()
        self.assertEqual(found.checked + len(found.unavailable), found.total)
        self.assertLessEqual(len(found.recommendations), 5)


class CliTests(Sandbox):
    def cli(self, *args):
        root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        return subprocess.run([sys.executable, "-m", "linuxcare"] + list(args), capture_output=True, text=True,
                              cwd=root, timeout=300)

    def test_clean_history_restore(self):
        old = write(self.path(".cache", "a"), age=30)
        self.assertEqual(self.cli("--task", "caches").returncode, 0)
        self.assertTrue(os.path.exists(old))
        self.assertEqual(self.cli("--task", "caches", "--apply").returncode, 0)
        self.assertFalse(os.path.exists(old))
        listed = self.cli("--history").stdout
        run_id = next(line.split()[0] for line in listed.splitlines() if "restaurables" in line)
        self.assertEqual(self.cli("--restore", run_id).returncode, 0)
        self.assertTrue(os.path.exists(old))
        self.assertEqual(self.cli("--restore", "nonsense").returncode, 1)

    def test_analyze_and_errors(self):
        self.assertIn("contrôle(s)", self.cli("--analyze").stdout)
        self.assertEqual(self.cli("--task", "nope").returncode, 2)


if __name__ == "__main__":
    unittest.main()
