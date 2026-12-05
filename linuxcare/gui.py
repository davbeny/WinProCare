"""GTK 3 interface. Tasks run in a thread; widgets are only touched from the main loop."""
import threading

import gi
gi.require_version("Gtk", "3.0")
from gi.repository import GLib, Gtk  # noqa: E402

from .core import FAILED, WARNING  # noqa: E402
from .tasks import TASKS  # noqa: E402


class Window(Gtk.Window):
    def __init__(self):
        super().__init__(title="LinuxCare")
        self.set_default_size(1000, 660)
        self.set_border_width(12)
        self.worker = None
        self.cancel = threading.Event()
        self.checks = {}

        tasks = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=10)
        for task in TASKS:
            check = Gtk.CheckButton()
            tag = "Modifie le système" if task.modifies else "Lecture seule"
            if task.admin:
                tag += " · mot de passe administrateur en mode réel"
            label = Gtk.Label(xalign=0)
            label.set_markup("<b>%s</b>\n<small>%s</small>\n<small><i>%s</i></small>"
                             % tuple(GLib.markup_escape_text(t) for t in (task.title, task.description, tag)))
            label.set_line_wrap(True)
            label.set_max_width_chars(44)
            check.add(label)
            check.set_active(task.default)
            self.checks[task.key] = check
            tasks.pack_start(check, False, False, 0)
        self.task_box = tasks
        left = Gtk.ScrolledWindow()
        left.set_policy(Gtk.PolicyType.NEVER, Gtk.PolicyType.AUTOMATIC)
        left.set_size_request(400, -1)
        left.add(tasks)

        self.log = Gtk.TextView(editable=False, monospace=True, wrap_mode=Gtk.WrapMode.WORD_CHAR)
        self.log.set_left_margin(10)
        self.log.get_buffer().set_text("Choisissez des tâches puis cliquez sur Lancer.")
        right = Gtk.ScrolledWindow()
        right.add(self.log)

        panes = Gtk.Box(spacing=12)
        panes.pack_start(left, False, False, 0)
        panes.pack_start(right, True, True, 0)

        self.status = Gtk.Label(label="Prêt.", xalign=0)
        self.progress = Gtk.ProgressBar()
        self.simulate = Gtk.CheckButton(label="Simulation (aucune modification)")
        self.simulate.set_active(True)
        self.save_button = Gtk.Button(label="Enregistrer le rapport", sensitive=False)
        self.cancel_button = Gtk.Button(label="Annuler", sensitive=False)
        self.run_button = Gtk.Button(label="Lancer")
        self.run_button.get_style_context().add_class("suggested-action")
        self.save_button.connect("clicked", self.on_save)
        self.cancel_button.connect("clicked", self.on_cancel)
        self.run_button.connect("clicked", self.on_run)
        buttons = Gtk.Box(spacing=8)
        buttons.pack_start(self.simulate, False, False, 0)
        for button in (self.run_button, self.cancel_button, self.save_button):
            buttons.pack_end(button, False, False, 0)

        layout = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=8)
        layout.pack_start(panes, True, True, 0)
        layout.pack_start(self.status, False, False, 0)
        layout.pack_start(self.progress, False, False, 0)
        layout.pack_start(buttons, False, False, 0)
        self.add(layout)
        self.connect("delete-event", self.on_close)

    def selected(self):
        return [task for task in TASKS if self.checks[task.key].get_active()]

    def confirm(self, tasks):
        dialog = Gtk.MessageDialog(transient_for=self, modal=True, message_type=Gtk.MessageType.WARNING,
                                   buttons=Gtk.ButtonsType.OK_CANCEL, text="Ces tâches vont modifier votre système")
        dialog.format_secondary_text("\n".join("• %s : %s" % (t.title, t.description) for t in tasks))
        answer = dialog.run()
        dialog.destroy()
        return answer == Gtk.ResponseType.OK

    def on_run(self, _button):
        tasks = self.selected()
        if not tasks or self.worker:
            return
        apply = not self.simulate.get_active()
        changing = [t for t in tasks if t.modifies]
        if apply and changing and not self.confirm(changing):
            return
        self.cancel = threading.Event()
        self.log.get_buffer().set_text("" if apply else "SIMULATION : aucune modification.\n")
        self.set_busy(True)
        self.worker = threading.Thread(target=self.work, args=(tasks, apply, self.cancel), daemon=True)
        self.worker.start()

    def work(self, tasks, apply, cancel):
        problems = 0
        for index, task in enumerate(tasks):
            GLib.idle_add(self.show_progress, "%d/%d : %s" % (index + 1, len(tasks), task.title), index / len(tasks))
            result = task.execute(apply, cancel)
            problems += result.status in (FAILED, WARNING)
            text = "\n■ %s : %s\n%s\n" % (task.title, result.status, result.summary)
            GLib.idle_add(self.append, text + "".join("    %s\n" % line for line in result.details))
        message = "Annulé." if cancel.is_set() else "Terminé. %d tâche(s) à vérifier." % problems
        GLib.idle_add(self.finish, message)

    def show_progress(self, text, fraction):
        self.status.set_text(text)
        self.progress.set_fraction(fraction)
        return False

    def append(self, text):
        buffer = self.log.get_buffer()
        buffer.insert(buffer.get_end_iter(), text)
        return False

    def finish(self, message):
        self.worker = None
        self.set_busy(False)
        self.show_progress(message, 1.0)
        return False

    def set_busy(self, busy):
        self.task_box.set_sensitive(not busy)
        self.simulate.set_sensitive(not busy)
        self.run_button.set_sensitive(not busy)
        self.cancel_button.set_sensitive(busy)
        self.save_button.set_sensitive(not busy)

    def on_cancel(self, _button):
        self.cancel.set()
        self.cancel_button.set_sensitive(False)
        self.status.set_text("Annulation… une opération administrateur en cours se termine d'abord.")

    def on_save(self, _button):
        dialog = Gtk.FileChooserDialog(title="Enregistrer le rapport", transient_for=self, action=Gtk.FileChooserAction.SAVE)
        dialog.add_buttons("Annuler", Gtk.ResponseType.CANCEL, "Enregistrer", Gtk.ResponseType.OK)
        dialog.set_do_overwrite_confirmation(True)
        dialog.set_current_name("rapport-linuxcare.txt")
        if dialog.run() == Gtk.ResponseType.OK:
            buffer = self.log.get_buffer()
            try:
                with open(dialog.get_filename(), "w", encoding="utf-8") as handle:
                    handle.write(buffer.get_text(buffer.get_start_iter(), buffer.get_end_iter(), False))
                self.status.set_text("Rapport enregistré.")
            except OSError as error:
                self.status.set_text("Échec de l'enregistrement : %s" % error)
        dialog.destroy()

    def on_close(self, *_args):
        if self.worker:
            self.status.set_text("Une tâche est en cours : annulez-la ou attendez la fin.")
            return True
        Gtk.main_quit()
        return False


def main():
    ok, _ = Gtk.init_check(None)
    if not ok:
        print("Aucun affichage graphique. Utilisez : linuxcare --cli")
        return 2
    window = Window()
    window.show_all()
    Gtk.main()
    return 0
