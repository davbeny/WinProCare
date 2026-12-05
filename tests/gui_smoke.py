"""Opens the window, runs the default preview and saves a picture. Needs a display."""
import sys
import time

from linuxcare.gui import Gtk, Window
from gi.repository import Gdk


def pump(seconds, until=lambda: False):
    end = time.time() + seconds
    while time.time() < end and not until():
        while Gtk.events_pending():
            Gtk.main_iteration_do(False)
        time.sleep(0.02)


window = Window()
window.show_all()
pump(1)
window.run_button.clicked()
assert window.worker is not None, "run did not start"
pump(120, lambda: window.worker is None)
pump(1)
assert window.worker is None, "run did not finish"
print(window.status.get_text())
root = window.get_window()
picture = Gdk.pixbuf_get_from_window(root, 0, 0, root.get_width(), root.get_height())
picture.savev(sys.argv[1], "png", [], [])
