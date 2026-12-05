import os
import tempfile
import threading
import time
import unittest

from linuxcare import core
from linuxcare.tasks import TASKS


class CollectorTests(unittest.TestCase):
    def setUp(self):
        self.base = tempfile.TemporaryDirectory()
        self.root = os.path.join(self.base.name, "root")
        self.moved = os.path.join(self.base.name, "moved")
        os.makedirs(os.path.join(self.root, "app"))
        self.file = os.path.join(self.root, "app", "old.bin")
        with open(self.file, "w") as handle:
            handle.write("x")

    def tearDown(self):
        self.base.cleanup()

    def test_preview_moves_nothing(self):
        self.assertEqual(core.collect(self.root, None, time.time() + 60, False)[0], 1)
        self.assertTrue(os.path.exists(self.file))

    def test_apply_keeps_relative_path(self):
        core.collect(self.root, self.moved, time.time() + 60, True)
        self.assertTrue(os.path.exists(os.path.join(self.moved, "app", "old.bin")))

    def test_recent_files_stay(self):
        self.assertEqual(core.collect(self.root, self.moved, time.time() - 3600, True)[0], 0)

    def test_links_are_not_followed(self):
        outside = os.path.join(self.base.name, "outside")
        os.makedirs(outside)
        keep = os.path.join(outside, "keep")
        open(keep, "w").close()
        os.symlink(outside, os.path.join(self.root, "dirlink"))
        os.symlink(keep, os.path.join(self.root, "filelink"))
        core.collect(self.root, self.moved, time.time() + 60, True)
        self.assertTrue(os.path.exists(keep))
        self.assertTrue(os.path.islink(os.path.join(self.root, "filelink")))

    def test_linked_root_is_refused(self):
        link = os.path.join(self.base.name, "link")
        os.symlink(self.root, link)
        self.assertEqual(core.collect(link, self.moved, time.time() + 60, True)[0], 0)


class CommandTests(unittest.TestCase):
    def test_cancel(self):
        flag = threading.Event()
        threading.Timer(0.3, flag.set).start()
        start = time.monotonic()
        self.assertTrue(core.run(["sleep", "30"], flag).interrupted)
        self.assertLess(time.monotonic() - start, 5)

    def test_missing_program(self):
        self.assertFalse(core.run(["/nonexistent"]).ok)


class TaskTests(unittest.TestCase):
    def test_read_only_task_never_applies(self):
        seen = []
        task = TASKS[0]
        original = task.function
        task.function = lambda apply, cancel: seen.append(apply) or core.Result(core.SUCCESS, "")
        try:
            task.execute(True, threading.Event())
        finally:
            task.function = original
        self.assertEqual(seen, [False])

    def test_defaults_do_not_need_admin(self):
        self.assertFalse(any(t.default and t.admin for t in TASKS))

    def test_every_preview(self):
        for task in TASKS:
            with self.subTest(task.key):
                self.assertNotEqual(task.execute(False, threading.Event()).status, core.FAILED)


if __name__ == "__main__":
    unittest.main()
