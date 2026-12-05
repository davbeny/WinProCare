"""Drives the real window by clicking its buttons, in a throw-away home folder. Needs a display.

Usage: gui_smoke.py <folder for screenshots>
"""
import os
import shutil
import subprocess
import sys
import tempfile
import time

import cairo

OUT = os.path.abspath(sys.argv[1] if len(sys.argv) > 1 else "screens")
os.makedirs(OUT, exist_ok=True)
# Everything the clicks touch lives in this disposable home.
HOME = tempfile.mkdtemp(prefix="linuxcare-home-", dir=os.path.expanduser("~"))
os.environ.update(HOME=HOME, XDG_CACHE_HOME=HOME + "/.cache", XDG_DATA_HOME=HOME + "/.local/share",
                  XDG_CONFIG_HOME=HOME + "/.config")


def write(path, data):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "wb") as handle:
        handle.write(data)


old = time.time() - 30 * 86400
cache = HOME + "/.cache/app/old.bin"
with open("/dev/urandom", "rb") as random:
    block = random.read(3 * 1024 * 1024)
    big = random.read(1024 * 1024)
os.makedirs(os.path.dirname(cache))
with open(cache, "wb") as handle:
    for _ in range(210):
        handle.write(big)
os.utime(cache, (old, old))
write(HOME + "/Documents/one.bin", block)
write(HOME + "/Documents/two.bin", block)
write(HOME + "/Documents/films/film.mkv", block * 4)
write(HOME + "/Documents/unwanted.bin", block * 2)
write(HOME + "/.config/autostart/demo.desktop", b"[Desktop Entry]\nType=Application\nName=Demo\nExec=/bin/true\n")

from linuxcare.gui import Gtk, Window  # noqa: E402
from gi.repository import Gdk, GLib  # noqa: E402


def pump(seconds, until=lambda: False):
    end = time.time() + seconds
    while time.time() < end and not until():
        while Gtk.events_pending():
            Gtk.main_iteration_do(False)
        time.sleep(0.02)


def idle(window, seconds=300):
    pump(0.3)
    pump(seconds, lambda: window.worker is None)
    assert window.worker is None, "work did not finish: " + window.status.get_text()
    pump(0.5)


def find(widget, name):
    if widget.get_name() == name:
        return widget
    if isinstance(widget, Gtk.Container):
        for child in widget.get_children():
            found = find(child, name)
            if found:
                return found
    return None


def click(window, name):
    widget = find(window, name)
    assert widget is not None, "button not found: " + name
    assert widget.get_sensitive(), "button disabled: " + name
    widget.clicked()
    idle(window)
    return widget


def shot(window, name):
    # Drawn by GTK into an image: reading the X window back crashes cairo on Ubuntu 22.04.
    pump(0.5)
    surface = cairo.ImageSurface(cairo.FORMAT_ARGB32, window.get_allocated_width(), window.get_allocated_height())
    window.draw(cairo.Context(surface))
    surface.write_to_png(os.path.join(OUT, name + ".png"))


def page(window, name):
    window.stack.set_visible_child_name(name)
    idle(window)


try:
    window = Window()
    window.show_all()
    pump(1)

    # The real confirmation dialog: cancelling it must change nothing.
    def refuse():
        for top in Gtk.Window.list_toplevels():
            if isinstance(top, Gtk.MessageDialog) and top.get_visible():
                top.response(Gtk.ResponseType.CANCEL)
                return False
        return True

    click(window, "analyze")
    print("home:", window.home_status.get_text())
    shot(window, "home")
    assert find(window, "include-caches").get_active(), "the reversible cleanup is ticked"
    GLib.timeout_add(100, refuse)
    find(window, "clean-selection").clicked()
    idle(window)
    assert os.path.exists(cache), "cancelling the dialog must keep the file"

    asked = []
    window.confirm = lambda title, details: asked.append(title) or True
    click(window, "clean-selection")
    assert asked and not os.path.exists(cache), "grouped cleanup moved the cache file"
    shot(window, "cleaned")

    page(window, "history")
    shot(window, "history")
    entry = [i for i in __import__("linuxcare.history", fromlist=["x"]).entries() if i["held_count"]][0]
    click(window, "restore-" + entry["id"])
    assert os.path.exists(cache), "restore button brought the file back"
    print("restore:", window.status.get_text())

    # Clean again, then free the space for good.
    page(window, "tools")
    for key, check in window.checks.items():
        check.set_active(key == "caches")
    window.simulate.set_active(False)
    click(window, "run")
    window.simulate.set_active(True)
    assert not os.path.exists(cache)
    page(window, "history")
    entry = [i for i in __import__("linuxcare.history", fromlist=["x"]).entries() if i["held_count"]][0]
    click(window, "purge-" + entry["id"])
    assert find(window, "restore-" + entry["id"]) is None and not os.path.exists(cache)
    print("purge:", window.status.get_text())

    # Every task from the advanced page, in simulation.
    page(window, "tools")
    for check in window.checks.values():
        check.set_active(True)
    click(window, "run")
    from linuxcare.tasks import TASKS
    for task in TASKS:
        assert "■ %s :" % task.title in window.log_text(), task.key
    assert ": Échec" not in window.log_text(), window.log_text()

    # Cancelling an analysis.
    page(window, "home")
    find(window, "analyze").clicked()
    pump(0.05)
    if window.worker is not None:
        window.cancel_button.clicked()
        idle(window)
        print("cancel analysis:", window.home_status.get_text())

    page(window, "apps")
    print("apps:", window.apps_info.get_text())
    shot(window, "apps")
    window.search.set_text("zzz-nothing")
    pump(0.3)
    assert not window.app_list.get_children(), "search filters the list"
    window.search.set_text("")
    pump(0.3)
    click(window, "mode-startup")
    click(window, "toggle-demo.desktop")
    assert "Hidden=true" in open(HOME + "/.config/autostart/demo.desktop").read()
    shot(window, "startup")
    click(window, "toggle-demo.desktop")
    assert "Hidden=false" in open(HOME + "/.config/autostart/demo.desktop").read()

    page(window, "disk")
    click(window, "scan-home")
    print("disk:", window.status.get_text())
    shot(window, "disk")
    click(window, "item-Documents")
    assert window.node.name == "Documents"
    shot(window, "disk-documents")
    # A real click on the biggest rectangle of the map enters that folder.
    x, y, w, h, item = window.rects[0]
    assert item.name == "films", item.name
    event = Gdk.Event.new(Gdk.EventType.BUTTON_RELEASE)
    event.button.x, event.button.y = x + w / 2, y + h / 2
    window.click_map(window.map, event.button)
    idle(window)
    assert window.node.name == "films", "map click enters the folder"
    click(window, "up")
    if shutil.which("gio"):
        click(window, "trash-unwanted.bin")
        assert not os.path.exists(HOME + "/Documents/unwanted.bin"), window.status.get_text()
        print("trash:", window.status.get_text())

    click(window, "duplicates")
    print("duplicates:", window.status.get_text())
    shot(window, "duplicates")
    assert window.status.get_text().startswith("1 groupe"), window.status.get_text()
    if shutil.which("gio"):
        first = find(window, "dup-two.bin")
        click(window, "dup-two.bin")
        assert not os.path.exists(HOME + "/Documents/two.bin"), window.status.get_text()
        find(window, "dup-one.bin").clicked()
        idle(window)
        assert os.path.exists(HOME + "/Documents/one.bin"), "the last copy is kept"
        print("last copy:", window.status.get_text())

    page(window, "tools")
    window.run_button.clicked()
    assert window.worker is not None, "run did not start"
    idle(window)
    print("tools:", window.status.get_text())
    shot(window, "tools")

    # Cancel button during a scan of the whole system.
    page(window, "disk")
    find(window, "scan-root").clicked()
    pump(0.05)
    if window.worker is not None:
        window.cancel_button.clicked()
        idle(window)
        print("cancel:", window.status.get_text())
    width, height = window.get_size()
    area = window.screen_area()
    print("window %dx%d, work area %dx%d" % (width, height, area[0], area[1]))
    assert width <= area[0] and height <= area[1], "window larger than the screen"
    print("INTERFACE OK")
finally:
    shutil.rmtree(HOME, ignore_errors=True)
