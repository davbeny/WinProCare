"""GTK 3 interface. Work runs in a thread; widgets are only touched from the main loop."""
import os
import subprocess
import threading

import gi
gi.require_version("Gtk", "3.0")
gi.require_version("Gdk", "3.0")
from gi.repository import Gdk, GLib, Gtk  # noqa: E402

from . import analysis, apps, disk, files, history  # noqa: E402
from .core import FAILED, WARNING, format_size  # noqa: E402
from .tasks import TASKS, execute_all  # noqa: E402

CSS = b"""
.card { background-color: alpha(@theme_fg_color, 0.05); border-radius: 10px; padding: 12px; }
.sev3 { border-left: 5px solid #ef4444; }
.sev2 { border-left: 5px solid #f59e0b; }
.sev1 { border-left: 5px solid #3b82f6; }
.headline { font-size: 150%; font-weight: bold; }
.title { font-size: 115%; font-weight: bold; }
.dim { opacity: 0.7; }
.big { font-size: 120%; font-weight: bold; padding: 12px 28px; }
"""
SEVERITY = {3: "IMPORTANT", 2: "CONSEILLÉ", 1: "FACULTATIF"}
COLORS = [(0.15, 0.39, 0.92), (0.49, 0.23, 0.93), (0.06, 0.46, 0.43), (0.71, 0.33, 0.04), (0.75, 0.09, 0.36), (0.30, 0.49, 0.06)]


def styled(widget, *classes):
    for name in classes:
        widget.get_style_context().add_class(name)
    return widget


def text(content, *classes, wrap=True, selectable=False):
    label = Gtk.Label(label=content, xalign=0, selectable=selectable)
    if wrap:
        label.set_line_wrap(True)
        label.set_max_width_chars(60)
    else:
        label.set_ellipsize(3)  # at the end
    return styled(label, *classes)


def button(label, name, callback, suggested=False):
    widget = Gtk.Button(label=label)
    widget.set_name(name)
    widget.set_valign(Gtk.Align.CENTER)
    widget.connect("clicked", lambda _w: callback())
    if suggested:
        styled(widget, "suggested-action")
    return widget


def box(*children, vertical=False, spacing=8):
    widget = Gtk.Box(orientation=Gtk.Orientation.VERTICAL if vertical else Gtk.Orientation.HORIZONTAL, spacing=spacing)
    for child in children:
        widget.pack_start(child, False, False, 0)
    return widget


def scrolled(child):
    widget = Gtk.ScrolledWindow()
    widget.set_policy(Gtk.PolicyType.NEVER, Gtk.PolicyType.AUTOMATIC)
    widget.add(child)
    return widget


def clear(container):
    for child in container.get_children():
        child.destroy()


class Window(Gtk.Window):
    def __init__(self):
        super().__init__(title="LinuxCare")
        area = self.screen_area()
        self.set_default_size(min(1060, area[0]), min(700, area[1]))
        self.set_border_width(12)
        self.worker = None
        self.cancel = threading.Event()
        provider = Gtk.CssProvider()
        provider.load_from_data(CSS)
        Gtk.StyleContext.add_provider_for_screen(Gdk.Screen.get_default(), provider, Gtk.STYLE_PROVIDER_PRIORITY_APPLICATION)
        settings = Gtk.Settings.get_default()
        settings.set_property("gtk-application-prefer-dark-theme", True)

        self.stack = Gtk.Stack(transition_type=Gtk.StackTransitionType.NONE)
        for name, title, page in (("home", "Accueil", self.build_home()), ("apps", "Applications", self.build_apps()),
                                  ("disk", "Disque", self.build_disk()), ("history", "Historique", self.build_history()),
                                  ("tools", "Outils avancés", self.build_tools())):
            self.stack.add_titled(page, name, title)
        self.stack.connect("notify::visible-child-name", self.on_page)
        switcher = Gtk.StackSwitcher(stack=self.stack, halign=Gtk.Align.CENTER)

        self.status = text("Prêt.", wrap=False)
        self.progress = Gtk.ProgressBar()
        self.save_button = Gtk.Button(label="Enregistrer le rapport", sensitive=False)
        self.cancel_button = Gtk.Button(label="Annuler", sensitive=False)
        self.save_button.connect("clicked", self.on_save)
        self.cancel_button.connect("clicked", self.on_cancel)
        footer = Gtk.Box(spacing=8)
        footer.pack_start(box(self.status, self.progress, vertical=True, spacing=4), True, True, 0)
        footer.get_children()[0].set_child_packing(self.status, False, True, 0, Gtk.PackType.START)
        footer.pack_end(self.save_button, False, False, 0)
        footer.pack_end(self.cancel_button, False, False, 0)

        layout = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=10)
        layout.pack_start(switcher, False, False, 0)
        layout.pack_start(self.stack, True, True, 0)
        layout.pack_start(footer, False, False, 0)
        self.add(layout)
        self.connect("delete-event", self.on_close)
        try:
            history.purge_expired()
        except (OSError, ValueError) as error:
            self.status.set_text("Purge impossible : %s" % error)

    @staticmethod
    def screen_area():
        display = Gdk.Display.get_default()
        monitor = display.get_primary_monitor() or display.get_monitor(0)
        area = monitor.get_workarea()
        return area.width, area.height

    # ---- shared behaviour
    def confirm(self, title, details):
        dialog = Gtk.MessageDialog(transient_for=self, modal=True, message_type=Gtk.MessageType.WARNING,
                                   buttons=Gtk.ButtonsType.OK_CANCEL, text=title)
        dialog.format_secondary_text(details)
        answer = dialog.run()
        dialog.destroy()
        return answer == Gtk.ResponseType.OK

    def start(self, function, done):
        """function(cancel, progress) runs in a thread, then done(value) runs in the main loop."""
        if self.worker:
            return
        self.cancel = threading.Event()
        cancel = self.cancel

        def progress(fraction, message):
            GLib.idle_add(self.show_progress, message, fraction)

        def work():
            try:
                value, error = function(cancel, progress), None
            except Exception as failure:  # shown to the user instead of killing the thread silently
                value, error = None, failure
            GLib.idle_add(self.finish, done, value, error)

        self.set_busy(True)
        self.worker = threading.Thread(target=work, daemon=True)
        self.worker.start()

    def finish(self, done, value, error):
        self.worker = None
        self.set_busy(False)
        self.progress.set_fraction(1.0)
        if error is not None:
            self.status.set_text("Échec : %s" % error)
        else:
            done(value)
        return False

    def show_progress(self, message, fraction):
        self.status.set_text(message)
        if fraction is None:
            self.progress.pulse()
        else:
            self.progress.set_fraction(fraction)
        return False

    def set_busy(self, busy):
        self.stack.set_sensitive(not busy)
        self.cancel_button.set_sensitive(busy)
        self.save_button.set_sensitive(not busy and bool(self.log_text()))

    def on_cancel(self, _button):
        self.cancel.set()
        self.cancel_button.set_sensitive(False)
        self.status.set_text("Annulation… une opération administrateur en cours se termine d'abord.")

    def on_close(self, *_args):
        if self.worker:
            self.status.set_text("Une tâche est en cours : annulez-la ou attendez la fin.")
            return True
        Gtk.main_quit()
        return False

    def on_page(self, *_args):
        page = self.stack.get_visible_child_name()
        if page == "history":
            self.show_history()
        elif page == "apps" and not self.app_list.get_children():
            self.load_apps(self.apps_mode)

    # ---- home
    def build_home(self):
        self.analyze_button = button("Analyser mon ordinateur", "analyze", self.analyze, True)
        styled(self.analyze_button, "big")
        self.home_status = text("L'analyse ne modifie rien. Elle propose au plus cinq actions, avec leur gain et leur risque.")
        self.cards = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=10)
        page = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=12)
        page.pack_start(box(self.analyze_button, self.home_status, spacing=16), False, False, 0)
        page.pack_start(scrolled(self.cards), True, True, 0)
        self.selection, self.clean_button = [], None
        return page

    def analyze(self):
        clear(self.cards)

        def work(cancel, progress):
            return analysis.analyze(cancel, lambda i, n, title: progress(i / n, "Analyse : %s" % title))

        self.start(work, self.show_analysis)

    def show_analysis(self, found):
        clear(self.cards)
        self.selection, self.clean_button = [], None
        urgent = sum(r.severity == 3 for r in found.recommendations)
        possible = sum(r.gain for r in found.recommendations if r.cleanup)
        head = box(text("%d point(s) important(s)  ·  %s récupérables" % (urgent, format_size(possible)), "headline"),
                   vertical=True)
        if any(r.cleanup for r in found.recommendations):
            self.clean_button = button("", "clean-selection", self.clean_selection, True)
            self.clean_button.set_halign(Gtk.Align.START)
            head.pack_start(text("Seul le nettoyage restaurable est coché d'office ; le reste est à votre choix.", "dim"), False, False, 0)
            head.pack_start(self.clean_button, False, False, 0)
        self.cards.pack_start(styled(head, "card"), False, False, 0)
        for item in found.recommendations:
            card = box(text(SEVERITY[item.severity], "dim"), text(item.title, "title"), text(item.why),
                       vertical=True, spacing=4)
            if item.gain:
                card.pack_start(text("Gain : %s" % format_size(item.gain)), False, False, 0)
            card.pack_start(text("Risque : %s" % item.risk, "dim"), False, False, 0)
            row = box()
            if item.cleanup:
                check = Gtk.CheckButton(label="Inclure", active=item.selected)
                check.set_name("include-" + item.key)
                check.connect("toggled", lambda _w: self.update_selection())
                self.selection.append((check, item))
                row.pack_start(check, False, False, 0)
            if item.action == "task":
                row.pack_start(button("Voir le détail", "preview-" + item.key,
                                      lambda i=item: self.run_tasks([i.task], False)), False, False, 0)
                row.pack_start(button("Appliquer", "apply-" + item.key,
                                      lambda i=item: self.run_tasks([i.task], True, "Risque : " + i.risk), True), False, False, 0)
            elif item.action == "disk":
                row.pack_start(button("Explorer le disque", "go-disk", self.go_disk, True), False, False, 0)
            elif item.action == "startup":
                row.pack_start(button("Gérer le démarrage", "go-startup", self.go_startup, True), False, False, 0)
            card.pack_start(row, False, False, 0)
            self.cards.pack_start(styled(card, "card", "sev%d" % item.severity), False, False, 0)
        if not found.recommendations:
            self.cards.pack_start(styled(box(text("Rien d'urgent parmi les points contrôlés.", "title")), "card"), False, False, 0)
        if found.others:
            self.cards.pack_start(text("%d autre(s) suggestion(s) moins prioritaire(s)." % found.others, "dim"), False, False, 0)
        if found.unavailable:
            lines = [text("Non vérifié (à ne pas considérer comme sain) :", "title")]
            lines += [text(line, "dim") for line in found.unavailable]
            self.cards.pack_start(styled(box(*lines, vertical=True, spacing=3), "card"), False, False, 0)
        self.update_selection()
        self.cards.show_all()
        message = "Analyse annulée : résultats incomplets." if found.cancelled else \
            "%d contrôle(s) sur %d effectué(s)." % (found.checked, found.total)
        self.home_status.set_text(message)
        self.status.set_text(message)

    def update_selection(self):
        if self.clean_button:
            chosen = [item for check, item in self.selection if check.get_active()]
            self.clean_button.set_label("Nettoyer la sélection (%s)" % format_size(sum(i.gain for i in chosen)))
            self.clean_button.set_sensitive(bool(chosen))

    def clean_selection(self):
        chosen = [item for check, item in self.selection if check.get_active()]
        notice = "\n\n".join("%s : %s" % (i.title, i.risk) for i in chosen)
        self.run_tasks([i.task for i in chosen], True, notice)

    def go_disk(self):
        self.stack.set_visible_child_name("disk")
        self.scan_disk(os.path.expanduser("~"))

    def go_startup(self):
        self.apps_mode = "startup"
        clear(self.app_list)
        self.stack.set_visible_child_name("apps")

    # ---- advanced tools
    def build_tools(self):
        self.checks = {}
        tasks = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=10)
        for task in TASKS:
            check = Gtk.CheckButton()
            check.set_name("task-" + task.key)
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
        left = scrolled(tasks)
        left.set_size_request(390, -1)
        self.log = Gtk.TextView(editable=False, monospace=True, wrap_mode=Gtk.WrapMode.WORD_CHAR)
        self.log.set_left_margin(10)
        right = Gtk.ScrolledWindow()
        right.add(self.log)
        panes = Gtk.Box(spacing=12)
        panes.pack_start(left, False, False, 0)
        panes.pack_start(right, True, True, 0)
        self.simulate = Gtk.CheckButton(label="Simulation (aucune modification)", active=True)
        self.run_button = button("Lancer", "run", self.on_run, True)
        bottom = Gtk.Box(spacing=8)
        bottom.pack_start(self.simulate, False, False, 0)
        bottom.pack_end(self.run_button, False, False, 0)
        page = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=8)
        page.pack_start(panes, True, True, 0)
        page.pack_start(bottom, False, False, 0)
        return page

    def log_text(self):
        if not hasattr(self, "log"):
            return ""
        buffer = self.log.get_buffer()
        return buffer.get_text(buffer.get_start_iter(), buffer.get_end_iter(), False)

    def append(self, content):
        buffer = self.log.get_buffer()
        buffer.insert(buffer.get_end_iter(), content)
        return False

    def on_run(self):
        keys = [t.key for t in TASKS if self.checks[t.key].get_active()]
        if keys:
            self.run_tasks(keys, not self.simulate.get_active())
        else:
            self.status.set_text("Sélectionnez au moins une tâche.")

    def run_tasks(self, keys, apply, notice=""):
        tasks = [t for t in TASKS if t.key in keys]
        changing = [t for t in tasks if t.modifies]
        if apply and changing:
            details = "\n".join("• %s : %s" % (t.title, t.description) for t in changing)
            if not self.confirm("Ces tâches vont modifier votre système", details + ("\n\n" + notice if notice else "")):
                return
        self.stack.set_visible_child_name("tools")
        self.log.get_buffer().set_text("" if apply else "SIMULATION : aucune modification.\n")

        def work(cancel, progress):
            def report(task, result):
                content = "\n■ %s : %s\n%s\n" % (task.title, result.status, result.summary)
                GLib.idle_add(self.append, content + "".join("    %s\n" % line for line in result.details))
            return execute_all(tasks, apply, cancel,
                               lambda i, n, title: progress(i / n, "%d/%d : %s" % (i + 1, n, title)), report)

        def done(results):
            problems = sum(r.status in (FAILED, WARNING) for _, r in results)
            self.status.set_text("Terminé. %d tâche(s) à vérifier." % problems)
            self.save_button.set_sensitive(True)
            if apply and self.cards.get_children():
                self.home_status.set_text("Des actions ont été appliquées : relancez l'analyse pour actualiser.")

        self.start(work, done)

    def on_save(self, _button):
        dialog = Gtk.FileChooserDialog(title="Enregistrer le rapport", transient_for=self, action=Gtk.FileChooserAction.SAVE)
        dialog.add_buttons("Annuler", Gtk.ResponseType.CANCEL, "Enregistrer", Gtk.ResponseType.OK)
        dialog.set_do_overwrite_confirmation(True)
        dialog.set_current_name("rapport-linuxcare.txt")
        if dialog.run() == Gtk.ResponseType.OK:
            try:
                with open(dialog.get_filename(), "w", encoding="utf-8") as handle:
                    handle.write(self.log_text())
                self.status.set_text("Rapport enregistré.")
            except OSError as error:
                self.status.set_text("Échec de l'enregistrement : %s" % error)
        dialog.destroy()

    # ---- applications
    def build_apps(self):
        self.apps_mode, self.app_items = "apps", []
        self.search = Gtk.SearchEntry(placeholder_text="Rechercher")
        self.search.connect("changed", lambda _w: self.show_apps())
        top = box(button("Applications", "mode-apps", lambda: self.load_apps("apps")),
                  button("Démarrage", "mode-startup", lambda: self.load_apps("startup")))
        top.pack_start(self.search, True, True, 0)
        self.apps_info = text("", "dim")
        self.app_list = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=6)
        page = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=8)
        page.pack_start(top, False, False, 0)
        page.pack_start(self.apps_info, False, False, 0)
        page.pack_start(scrolled(self.app_list), True, True, 0)
        return page

    def load_apps(self, mode):
        self.apps_mode, self.app_items = mode, []
        clear(self.app_list)

        def work(cancel, progress):
            progress(None, "Lecture de la liste…")
            return apps.installed(cancel) if mode == "apps" else apps.startup_entries()

        def done(found):
            self.app_items = found
            self.status.set_text("Prêt.")
            self.show_apps()

        self.start(work, done)

    def show_apps(self):
        clear(self.app_list)
        wanted = self.search.get_text().strip().lower()
        shown = [i for i in self.app_items if wanted in i.name.lower()]
        for item in shown[:300]:
            row = Gtk.Box(spacing=8)
            if self.apps_mode == "apps":
                size = format_size(item.size) if item.size else "taille inconnue"
                info = box(text(item.name, "title", wrap=False),
                           text("%s  ·  %s  ·  %s %s" % (size, item.source, item.key, item.version), "dim", wrap=False),
                           vertical=True, spacing=2)
                action = button("Désinstaller", "uninstall-" + item.key, lambda i=item: self.plan_uninstall(i))
            else:
                info = box(text("%s  ·  %s" % (item.name, "activé" if item.enabled else "désactivé"), "title", wrap=False),
                           text(item.command, "dim", wrap=False), vertical=True, spacing=2)
                action = button("Désactiver" if item.enabled else "Activer", "toggle-" + item.filename,
                                lambda i=item: self.toggle_startup(i), not item.enabled)
            row.pack_start(info, True, True, 0)
            info.foreach(lambda child: info.set_child_packing(child, False, True, 0, Gtk.PackType.START))
            row.pack_end(action, False, False, 0)
            self.app_list.pack_start(styled(row, "card"), False, False, 0)
        if self.apps_mode == "apps":
            self.apps_info.set_text("%d application(s). La désinstallation est d'abord simulée ; les éléments système sont protégés." % len(shown))
        else:
            self.apps_info.set_text("%d lancement(s) de session. Désactiver est réversible et sans mot de passe. Les services système ne sont pas listés." % len(shown))
        self.app_list.show_all()

    def plan_uninstall(self, app):
        def work(cancel, progress):
            progress(None, "Simulation de la désinstallation…")
            return apps.uninstall_plan(app, cancel)

        def done(plan):
            if plan.refused:
                self.status.set_text(plan.refused)
                return
            details = "Seront retirés (%d) :\n%s" % (len(plan.removed), "\n".join(plan.removed[:40]))
            if not self.confirm("Désinstaller %s ?" % app.name, details):
                self.status.set_text("Désinstallation abandonnée.")
                return

            def apply(cancel, progress):
                progress(None, "Désinstallation de %s…" % app.name)
                return apps.uninstall(plan, cancel)

            def after(result):
                self.status.set_text(result.summary)
                self.load_apps("apps")

            self.start(apply, after)

        self.start(work, done)

    def toggle_startup(self, item):
        try:
            apps.set_startup(item.filename, not item.enabled)
        except (OSError, ValueError) as error:
            self.status.set_text(str(error))
            return
        self.app_items = apps.startup_entries()
        self.show_apps()
        self.status.set_text("%s : %s." % (item.name, "désactivé" if item.enabled else "activé"))

    # ---- disk
    def build_disk(self):
        self.node, self.map_items, self.rects = None, [], []
        self.up_button = button("Dossier parent", "up", self.go_up)
        self.open_button = button("Ouvrir", "open", self.open_folder)
        self.up_button.set_sensitive(False)
        self.open_button.set_sensitive(False)
        top = box(button("Analyser mon dossier", "scan-home", lambda: self.scan_disk(os.path.expanduser("~")), True),
                  button("Tout le système", "scan-root", lambda: self.scan_disk("/")),
                  button("Chercher les doublons", "duplicates", self.find_duplicates), self.up_button)
        top.pack_end(self.open_button, False, False, 0)
        self.path_label = text("", "title", wrap=False)
        self.disk_info = text("Lecture seule tant que vous ne demandez rien. Cliquez sur un dossier pour y entrer.", "dim")
        self.item_list = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=4)
        left = scrolled(self.item_list)
        left.set_size_request(430, -1)
        self.map = Gtk.DrawingArea(has_tooltip=True)
        self.map.add_events(Gdk.EventMask.BUTTON_RELEASE_MASK)
        self.map.connect("draw", self.draw_map)
        self.map.connect("button-release-event", self.click_map)
        self.map.connect("query-tooltip", self.map_tooltip)
        explorer = Gtk.Box(spacing=12)
        explorer.pack_start(left, False, False, 0)
        explorer.pack_start(self.map, True, True, 0)
        self.duplicate_list = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=8)
        self.disk_stack = Gtk.Stack()
        self.disk_stack.add_named(explorer, "explorer")
        self.disk_stack.add_named(scrolled(self.duplicate_list), "duplicates")
        page = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=8)
        for widget in (top, self.path_label, self.disk_info):
            page.pack_start(widget, False, False, 0)
        page.pack_start(self.disk_stack, True, True, 0)
        return page

    def scan_disk(self, path):
        clear(self.item_list)
        self.node, self.map_items = None, []
        self.map.queue_draw()
        self.disk_stack.set_visible_child_name("explorer")

        def work(cancel, progress):
            return disk.scan(path, cancel, lambda n: progress(None, "Analyse du disque : %d fichiers…" % n))

        def done(found):
            if found.cancelled:
                self.status.set_text("Analyse annulée.")
                return
            message = "%d fichiers analysés, %d dossier(s) inaccessible(s), %d autre(s) système(s) de fichiers ignoré(s)." % (
                found.files, found.inaccessible, found.skipped_mounts)
            self.disk_info.set_text("Espace réellement occupé. " + message)
            self.status.set_text(message)
            self.show_folder(found.root)

        self.start(work, done)

    def show_folder(self, node):
        self.node = node
        self.map_items = disk.items(node)
        self.path_label.set_text("%s  ·  %s" % (node.path, format_size(node.size)))
        self.up_button.set_sensitive(node.parent is not None)
        self.open_button.set_sensitive(True)
        clear(self.item_list)
        for item in self.map_items[:100]:
            kind = "" if item.rest else ("  (dossier)" if item.is_folder else "  (fichier)")
            name = Gtk.Box(spacing=8)
            name.pack_start(text(item.name + kind, wrap=False), True, True, 0)
            name.pack_end(text(format_size(item.size), "title", wrap=False), False, False, 0)
            bar = Gtk.ProgressBar(fraction=min(1.0, item.size / node.size) if node.size else 0)
            content = box(vertical=True, spacing=3)
            content.pack_start(name, False, True, 0)
            content.pack_start(bar, False, True, 0)
            entry = Gtk.Button()
            entry.add(content)
            entry.set_name("item-" + item.name)
            entry.connect("clicked", lambda _w, i=item: self.show_folder(i.node) if i.is_folder else None)
            row = Gtk.Box(spacing=4)
            row.pack_start(entry, True, True, 0)
            if not item.rest and files.trashable(item.path):
                trash = Gtk.Button.new_from_icon_name("user-trash-symbolic", Gtk.IconSize.BUTTON)
                trash.set_name("trash-" + item.name)
                trash.set_tooltip_text("Mettre à la corbeille")
                trash.connect("clicked", lambda _w, i=item: self.trash_item(i))
                row.pack_end(trash, False, False, 0)
            self.item_list.pack_start(row, False, False, 0)
        self.item_list.show_all()
        self.map.queue_draw()

    def draw_map(self, widget, context):
        self.rects = []
        shown = [i for i in self.map_items if i.size > 0][:30]
        width, height = widget.get_allocated_width(), widget.get_allocated_height()
        for index, x, y, w, h in disk.treemap([i.size for i in shown], width, height):
            item = shown[index]
            context.set_source_rgb(*(COLORS[index % len(COLORS)] if item.is_folder else (0.30, 0.33, 0.38)))
            context.rectangle(x, y, max(0, w - 2), max(0, h - 2))
            context.fill()
            if w > 70 and h > 36:
                context.save()
                context.rectangle(x, y, w - 8, h - 4)
                context.clip()
                context.set_source_rgb(1, 1, 1)
                context.set_font_size(12)
                context.move_to(x + 6, y + 16)
                context.show_text(item.name)
                context.move_to(x + 6, y + 31)
                context.show_text(format_size(item.size))
                context.restore()
            self.rects.append((x, y, w, h, item))
        return False

    def item_at(self, x, y):
        for left, top, width, height, item in self.rects:
            if left <= x < left + width and top <= y < top + height:
                return item
        return None

    def click_map(self, _widget, event):
        item = self.item_at(event.x, event.y)
        if item is not None and item.is_folder and not self.worker:
            self.show_folder(item.node)
        return True

    def map_tooltip(self, _widget, x, y, _keyboard, tooltip):
        item = self.item_at(x, y)
        if item is None:
            return False
        tooltip.set_text("%s\n%s" % (item.name, format_size(item.size)))
        return True

    def go_up(self):
        if self.node is not None and self.node.parent is not None:
            self.show_folder(self.node.parent)

    def open_folder(self):
        if self.node is not None:
            try:
                subprocess.Popen(["xdg-open", self.node.path])
            except OSError as error:
                self.status.set_text(str(error))

    def trash_item(self, item):
        if not self.confirm("Mettre à la corbeille ?", "%s\n%s" % (item.path, format_size(item.size))):
            return
        try:
            files.move_to_trash(item.path)
        except (OSError, ValueError) as error:
            self.status.set_text(str(error))
            return
        disk.forget(self.node, item)
        self.show_folder(self.node)
        self.status.set_text("Mis à la corbeille : %s" % item.path)

    def find_duplicates(self):
        clear(self.duplicate_list)
        self.disk_stack.set_visible_child_name("duplicates")
        self.path_label.set_text("Doublons")
        self.up_button.set_sensitive(False)
        self.open_button.set_sensitive(False)

        def work(cancel, progress):
            progress(None, "Recherche des doublons…")
            return files.duplicates(cancel=cancel, progress=lambda i, n: progress(i / n, "Comparaison des fichiers")) + (cancel.is_set(),)

        def done(value):
            groups, unreadable, cancelled = value
            message = "Recherche annulée : résultats incomplets." if cancelled else \
                "%d groupe(s) de doublons, %s en double, %d fichier(s) illisible(s)." % (
                    len(groups), format_size(sum(g.wasted for g in groups)), unreadable)
            self.status.set_text(message)
            self.disk_info.set_text(message + " Dossiers personnels, fichiers d'au moins 1 Mo, hors fichiers cachés.")
            for group in groups[:100]:
                card = box(text("%d copies identiques de %s" % (len(group.paths), format_size(group.size)), "title"),
                           vertical=True, spacing=4)
                for path in group.paths:
                    row = Gtk.Box(spacing=8)
                    row.pack_start(text(path, wrap=False, selectable=True), True, True, 0)
                    if files.trashable(path):
                        remove = Gtk.Button(label="Mettre à la corbeille")
                        remove.set_name("dup-" + os.path.basename(path))
                        remove.connect("clicked", lambda w, p=path, g=group: self.remove_copy(w, p, g))
                        row.pack_end(remove, False, False, 0)
                    card.pack_start(row, False, False, 0)
                self.duplicate_list.pack_start(styled(card, "card"), False, False, 0)
            self.duplicate_list.show_all()

        self.start(work, done)

    def remove_copy(self, widget, path, group):
        if not self.confirm("Mettre cette copie à la corbeille ?", path):
            return
        try:
            files.remove_duplicate(path, group.paths)
        except (OSError, ValueError) as error:
            self.status.set_text(str(error))
            return
        widget.set_sensitive(False)
        self.status.set_text("Mis à la corbeille : %s" % path)

    # ---- history
    def build_history(self):
        self.history_list = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=8)
        page = Gtk.Box(orientation=Gtk.Orientation.VERTICAL, spacing=8)
        page.pack_start(text("Seul le cache personnel nettoyé par LinuxCare est restaurable ici (7 jours). "
                             "La corbeille se restaure depuis votre gestionnaire de fichiers.", "dim"), False, False, 0)
        page.pack_start(scrolled(self.history_list), True, True, 0)
        return page

    def show_history(self):
        """Counting kept files can take a while after a large cleanup: done away from the interface."""
        clear(self.history_list)
        self.start(lambda cancel, progress: history.entries(), self.fill_history)

    def fill_history(self, found):
        clear(self.history_list)
        if not found:
            self.history_list.pack_start(text("Aucune opération pour le moment.", "dim"), False, False, 0)
        for item in found:
            stamp = item["id"]
            title = "%s/%s/%s %s:%s  ·  %s" % (stamp[6:8], stamp[4:6], stamp[:4], stamp[9:11], stamp[11:13],
                                               "Appliqué" if item["applied"] else "Simulation")
            card = box(text(title, "title"), vertical=True, spacing=3)
            for result in item["results"]:
                card.pack_start(text("%s : %s" % (result["title"], result["summary"])), False, False, 0)
            if item["held_count"]:
                card.pack_start(text("%d fichier(s) restaurables (%s). Supprimés après 7 jours." % (
                    item["held_count"], format_size(item["held_size"])), "dim"), False, False, 0)
                row = box(button("Restaurer les fichiers", "restore-" + stamp, lambda s=stamp: self.restore(s), True),
                          button("Libérer l'espace maintenant", "purge-" + stamp, lambda s=stamp: self.purge(s)))
                card.pack_start(row, False, False, 0)
            self.history_list.pack_start(styled(card, "card"), False, False, 0)
        self.history_list.show_all()

    def restore(self, run_id):
        def work(cancel, progress):
            progress(None, "Restauration…")
            restored, kept = history.restore(run_id)
            return "%d fichier(s) restauré(s), %d laissé(s) de côté." % (restored, kept)

        self.start(work, self.after_history)

    def purge(self, run_id):
        if not self.confirm("Supprimer définitivement ces fichiers ?", "Ils ne pourront plus être restaurés."):
            return

        def work(cancel, progress):
            progress(None, "Suppression…")
            history.purge(run_id)
            return "Espace libéré."

        self.start(work, self.after_history)

    def after_history(self, message):
        self.status.set_text(message)
        self.show_history()


def main():
    ok, _ = Gtk.init_check(None)
    if not ok:
        print("Aucun affichage graphique. Utilisez : linuxcare --cli")
        return 2
    window = Window()
    window.show_all()
    Gtk.main()
    return 0
