"""
BASE CONTROLLER - pinagsasaluhan ng SF10 at Form 9 (parehong daloy, iba lang ang engine at template).
Hawak nito ang mga napiling file, ang thread na nagpoproseso, at nag-uupdate ng page.

Dalawang hakbang:
  1. Start Processing -> ginagawa ang mga file sa memory (wala pang naka-save)
  2. Save As          -> pagkatapos ng processing, kusang lalabas ang file explorer; pipili ang user
                         ng destination at pangalan ng folder (pwede ring pindutin ulit ang Save As)
"""
import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox

import config
from services.excel_utils import find_template, list_template_files, list_templates


class BaseController:
    # --- ito ang binabago ng bawat subclass ---
    engine_cls = None                 # class ng engine (SF10Engine / Form9Engine)
    page_title = "Form Automation"    # malaking title sa taas ng page
    template_name = ""                # default na pangalan ng template file
    template_keywords = ()            # panghanap kung bahagyang iba ang pangalan
    output_folder_name = "OUTPUT"     # default na pangalan ng folder sa Save As
    template_label = "Template"       # pangalan ng template sa mga mensahe
    item_label = "file"               # tawag sa nagagawa (SF10 / Form 9) sa mga mensahe

    def __init__(self, root):
        self.root = root
        self.view = None
        self.g11_path = tk.StringVar(master=root)
        self.g12_path = tk.StringVar(master=root)
        self.template_files = list_templates(
            config.TEMPLATE_DIR, self.template_name, self.template_keywords
        )
        self.template_dir = config.TEMPLATE_DIR
        self.template_options = [os.path.basename(path) for path in self.template_files]
        self.template_path = tk.StringVar(master=root, value=self._default_template())
        self.template_choice = tk.StringVar(
            master=root, value=os.path.basename(self.template_path.get())
        )
        self.engine = None        # may laman pagkatapos ng processing (hindi pa naka-save)
        self.last_out = ""        # huling folder na na-save
        self.q = queue.Queue()
        self.running = False
        self.root.after(100, self._poll)

    def attach(self, view):
        self.view = view
        self.view.refresh_template_options()

    # ---------- template ----------
    def _default_template(self):
        return find_template((config.TEMPLATE_DIR,), self.template_name, self.template_keywords)

    # ---------- pickers ----------
    def _pick_folder(self, var, title):
        p = filedialog.askdirectory(
            parent=self.root,
            title=title,
            initialdir=var.get() or config.BASE_DIR,
            mustexist=True,
        )
        if p:
            var.set(p)

    def pick_g11(self):
        self._pick_folder(self.g11_path, "Select Grade 11 Automated Conso and E-card folder")

    def pick_g12(self):
        self._pick_folder(self.g12_path, "Select Grade 12 Automated Conso and E-card folder")

    def pick_template_folder(self):
        opts = {"title": "Choose template folder", "mustexist": True}
        if os.path.isdir(self.template_dir):
            opts["initialdir"] = self.template_dir
        folder = filedialog.askdirectory(**opts)
        if not folder:
            return
        try:
            files = list_template_files(folder)
        except ValueError as exc:
            messagebox.showerror("Templates", f"Could not read the selected folder:\n\n{exc}")
            return

        self.template_dir = folder
        self.template_files = files
        self.template_options = [os.path.basename(path) for path in files]
        selected = find_template((folder,), self.template_name, self.template_keywords)
        if not selected and files:
            selected = files[0]
        self.template_path.set(selected)
        self.template_choice.set(os.path.basename(selected) if selected else "")
        if self.view is not None:
            self.view.refresh_template_options()
        if not files:
            messagebox.showwarning(
                "Templates",
                f"No Excel template files were found in:\n{folder}",
            )

    def select_template(self, filename):
        for path in self.template_files:
            if os.path.basename(path) == filename:
                self.template_path.set(path)
                return

    # ---------- run (hakbang 1) ----------
    def start(self):
        if self.running:
            return
        g11, g12, tpl = self.g11_path.get(), self.g12_path.get(), self.template_path.get()
        if not g11 or not os.path.isdir(g11) or not g12 or not os.path.isdir(g12):
            messagebox.showwarning("Kulang", "Pumili ng valid na Grade 11 at Grade 12 folder.")
            return
        if not tpl or not os.path.exists(tpl):
            messagebox.showwarning("Template", f"Hanapin ang {self.template_name} sa Settings.")
            self.view.show_tab("settings")
            return
        self.engine = None
        self.view.reset()
        self.running = True
        self.view.set_running(True)
        engine = self.engine_cls(g11, g12, tpl, lambda p, t, s: self.q.put(("progress", p, t, s)))

        def work():
            try:
                engine.run()
                self.q.put(("done", engine))
            except Exception as e:  # noqa
                self.q.put(("error", str(e)))

        threading.Thread(target=work, daemon=True).start()

    # ---------- save as (hakbang 2) ----------
    def _unique_path(self, path):
        """Kung may kapareho nang pangalan sa napiling location, dagdagan ng (2), (3)... Hindi nag-o-overwrite."""
        base, n = path, 2
        while os.path.exists(path):
            path = f"{base} ({n})"
            n += 1
        return path

    def save(self):
        if self.running:
            return
        if self.engine is None or not self.engine.results:
            messagebox.showinfo("Save As", "Wala pang mase-save. I-click muna ang Start Processing.")
            return
        # "Save As" na parang nagda-download sa browser: pipili ng destination at pwedeng palitan ang pangalan ng folder
        opts = {
            "parent": self.root,
            "title": "Save As",
            "initialfile": self.output_folder_name,   # default na pangalan (pwedeng baguhin)
            "defaultextension": "",
            "filetypes": [("Folder", "*")],
            "confirmoverwrite": False,
        }
        if self.g11_path.get():
            opts["initialdir"] = self.g11_path.get()
        chosen = filedialog.asksaveasfilename(**opts)
        if not chosen:          # kinansela ng user
            self.view.show_cancelled()
            return
        folder = self._unique_path(os.path.normpath(chosen))
        try:
            count = self.engine.save_to(folder)
        except OSError as e:
            messagebox.showerror("Save As", f"Hindi na-save ang mga file:\n\n{e}")
            return
        self.last_out = folder
        self.view.show_saved(folder, count)

    def open_out(self):
        p = self.last_out
        if not p or not os.path.isdir(p):
            messagebox.showinfo("Open", "Wala pang na-save na folder.")
            return
        if sys.platform.startswith("win"):
            os.startfile(p)  # noqa
        elif sys.platform == "darwin":
            subprocess.Popen(["open", p])
        else:
            subprocess.Popen(["xdg-open", p])

    # ---------- polling ng thread ----------
    def _poll(self):
        try:
            while True:
                msg = self.q.get_nowait()
                if msg[0] == "progress":
                    _, p, t, s = msg
                    self.view.update_progress(p, t, s)
                elif msg[0] == "done":
                    self.running = False
                    self.engine = msg[1]
                    self.view.set_running(False)
                    count = len(self.engine.results)
                    self.view.show_processed(count)
                    if count > 0:
                        self.root.after(300, self.save)   # kusang lalabas ang Save As pagkatapos ng processing
                elif msg[0] == "error":
                    self.running = False
                    self.view.set_running(False)
                    self.view.show_error(msg[1])
        except queue.Empty:
            pass
        self.root.after(100, self._poll)