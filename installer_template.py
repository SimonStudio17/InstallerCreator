'''
Instalator wygenerowany przez InstallerCreator.

To jest SZABLON. Tokeny w postaci __NAZWA__ sa automatycznie
podmieniane przez InstallerCreator podczas budowania konkretnego
instalatora (nie edytuj tego pliku recznie, jesli chcesz zeby
InstallerCreator.py nadal dzialal poprawnie - patrz README.md).
'''

import os
import sys
import shutil
import subprocess
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

APP_NAME = "__APP_NAME__"
DEFAULT_INSTALL_PATH = r"__INSTALL_PATH__"
CREATE_DESKTOP_SHORTCUT = __DESKTOP_SHORTCUT__
CREATE_STARTMENU_SHORTCUT = __STARTMENU_SHORTCUT__
PAYLOAD_DIR_NAME = "PAYLOAD"

COLOR_BG = "#1e1f29"
COLOR_CARD = "#2f3142"
COLOR_ACCENT = "#7c5cff"
COLOR_ACCENT_HOVER = "#9273ff"
COLOR_TEXT = "#f2f2f7"
COLOR_SUBTEXT = "#a3a5b8"
COLOR_BORDER = "#3d3f54"
FONT_FAMILY = "Segoe UI"


def resource_dir():
    if hasattr(sys, "_MEIPASS"):
        base = sys._MEIPASS
    else:
        base = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, PAYLOAD_DIR_NAME)


def count_files(path):
    total = 0
    for _root, _dirs, files in os.walk(path):
        total += len(files)
    return total


def find_main_executable(path):
    candidates = []
    try:
        for f in os.listdir(path):
            if f.lower().endswith(".exe"):
                candidates.append(os.path.join(path, f))
    except OSError:
        return None
    if not candidates:
        return None
    for c in candidates:
        if os.path.splitext(os.path.basename(c))[0].lower() == APP_NAME.lower():
            return c
    return candidates[0]


def create_shortcut(target_path, shortcut_path, description=""):
    ps = (
        "$WshShell = New-Object -ComObject WScript.Shell; "
        f'$Shortcut = $WshShell.CreateShortcut("{shortcut_path}"); '
        f'$Shortcut.TargetPath = "{target_path}"; '
        f'$Shortcut.WorkingDirectory = "{os.path.dirname(target_path)}"; '
        f'$Shortcut.Description = "{description}"; '
        "$Shortcut.Save()"
    )
    try:
        flags = subprocess.CREATE_NO_WINDOW if hasattr(subprocess, "CREATE_NO_WINDOW") else 0
        subprocess.run(
            ["powershell", "-NoProfile", "-NonInteractive", "-Command", ps],
            check=True,
            creationflags=flags,
        )
        return True
    except Exception:
        return False


class InstallerApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"Instalator - {APP_NAME}")
        self.geometry("560x440")
        self.resizable(False, False)
        self.configure(bg=COLOR_BG)
        self._center()
        self._build_ui()

    def _center(self):
        self.update_idletasks()
        w, h = 560, 440
        x = (self.winfo_screenwidth() // 2) - (w // 2)
        y = (self.winfo_screenheight() // 2) - (h // 2)
        self.geometry(f"{w}x{h}+{x}+{y}")

    def _build_ui(self):
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("TFrame", background=COLOR_BG)
        style.configure("TLabel", background=COLOR_BG, foreground=COLOR_TEXT, font=(FONT_FAMILY, 10))
        style.configure("Card.TLabel", background=COLOR_CARD, foreground=COLOR_TEXT, font=(FONT_FAMILY, 10))
        style.configure("Sub.TLabel", background=COLOR_BG, foreground=COLOR_SUBTEXT, font=(FONT_FAMILY, 9))
        style.configure("Title.TLabel", background=COLOR_BG, foreground=COLOR_TEXT, font=(FONT_FAMILY, 18, "bold"))
        style.configure("Accent.TButton", background=COLOR_ACCENT, foreground="white",
                         font=(FONT_FAMILY, 10, "bold"), padding=10, borderwidth=0)
        style.map("Accent.TButton", background=[("active", COLOR_ACCENT_HOVER)])
        style.configure("TButton", padding=8, font=(FONT_FAMILY, 9))
        style.configure("TEntry", fieldbackground=COLOR_CARD, foreground=COLOR_TEXT,
                         insertcolor=COLOR_TEXT, bordercolor=COLOR_BORDER, padding=6)
        style.configure("Horizontal.TProgressbar", background=COLOR_ACCENT,
                         troughcolor=COLOR_CARD, bordercolor=COLOR_BG,
                         lightcolor=COLOR_ACCENT, darkcolor=COLOR_ACCENT)

        header = ttk.Frame(self, style="TFrame")
        header.pack(fill="x", padx=30, pady=(25, 10))
        ttk.Label(header, text=f"Instalacja: {APP_NAME}", style="Title.TLabel").pack(anchor="w")
        ttk.Label(header, text="Kreator przeprowadzi Cie przez proces instalacji.",
                  style="Sub.TLabel").pack(anchor="w", pady=(4, 0))

        card = tk.Frame(self, bg=COLOR_CARD, highlightbackground=COLOR_BORDER, highlightthickness=1)
        card.pack(fill="both", expand=True, padx=30, pady=10)
        inner = tk.Frame(card, bg=COLOR_CARD)
        inner.pack(fill="both", expand=True, padx=20, pady=20)

        ttk.Label(inner, text="Folder docelowy instalacji:", style="Card.TLabel").pack(anchor="w")
        path_row = tk.Frame(inner, bg=COLOR_CARD)
        path_row.pack(fill="x", pady=(6, 16))
        self.path_var = tk.StringVar(value=DEFAULT_INSTALL_PATH)
        entry = ttk.Entry(path_row, textvariable=self.path_var, width=46)
        entry.pack(side="left", fill="x", expand=True, ipady=3)
        ttk.Button(path_row, text="Przegladaj...", command=self._browse).pack(side="left", padx=(8, 0))

        self.desktop_var = tk.BooleanVar(value=CREATE_DESKTOP_SHORTCUT)
        self.startmenu_var = tk.BooleanVar(value=CREATE_STARTMENU_SHORTCUT)
        tk.Checkbutton(inner, text="Utworz skrot na pulpicie", variable=self.desktop_var,
                        bg=COLOR_CARD, fg=COLOR_TEXT, selectcolor=COLOR_BG,
                        activebackground=COLOR_CARD, activeforeground=COLOR_TEXT,
                        font=(FONT_FAMILY, 9), anchor="w", bd=0,
                        highlightthickness=0).pack(fill="x", pady=2)
        tk.Checkbutton(inner, text="Utworz skrot w Menu Start", variable=self.startmenu_var,
                        bg=COLOR_CARD, fg=COLOR_TEXT, selectcolor=COLOR_BG,
                        activebackground=COLOR_CARD, activeforeground=COLOR_TEXT,
                        font=(FONT_FAMILY, 9), anchor="w", bd=0,
                        highlightthickness=0).pack(fill="x", pady=2)

        self.status_var = tk.StringVar(value="Gotowy do instalacji.")
        ttk.Label(inner, textvariable=self.status_var, style="Card.TLabel").pack(anchor="w", pady=(18, 6))
        self.progress = ttk.Progressbar(inner, style="Horizontal.TProgressbar", maximum=100)
        self.progress.pack(fill="x")

        footer = ttk.Frame(self, style="TFrame")
        footer.pack(fill="x", padx=30, pady=(10, 25))
        self.install_btn = ttk.Button(footer, text="Zainstaluj", style="Accent.TButton", command=self._start_install)
        self.install_btn.pack(side="right")
        ttk.Button(footer, text="Anuluj", command=self.destroy).pack(side="right", padx=(0, 10))

    def _browse(self):
        d = filedialog.askdirectory(initialdir=self.path_var.get() or "C:\\")
        if d:
            self.path_var.set(d)

    def _start_install(self):
        install_path = self.path_var.get().strip()
        if not install_path:
            messagebox.showerror("Blad", "Podaj folder docelowy instalacji.")
            return
        self.install_btn.config(state="disabled")
        threading.Thread(target=self._do_install, args=(install_path,), daemon=True).start()

    def _do_install(self, install_path):
        try:
            src = resource_dir()
            if not os.path.isdir(src):
                raise FileNotFoundError("Nie znaleziono danych instalatora (PAYLOAD).")
            os.makedirs(install_path, exist_ok=True)
            total = max(count_files(src), 1)
            copied = 0
            for root, _dirs, files in os.walk(src):
                rel = os.path.relpath(root, src)
                target_root = install_path if rel == "." else os.path.join(install_path, rel)
                os.makedirs(target_root, exist_ok=True)
                for f in files:
                    shutil.copy2(os.path.join(root, f), os.path.join(target_root, f))
                    copied += 1
                    pct = int(copied / total * 100)
                    self._update_progress(pct, f"Kopiowanie plikow... ({copied}/{total})")

            main_exe = find_main_executable(install_path)
            if main_exe:
                if self.desktop_var.get():
                    desktop = os.path.join(os.environ.get("USERPROFILE", ""), "Desktop")
                    create_shortcut(main_exe, os.path.join(desktop, f"{APP_NAME}.lnk"), APP_NAME)
                if self.startmenu_var.get():
                    start_menu = os.path.join(
                        os.environ.get("APPDATA", ""),
                        "Microsoft", "Windows", "Start Menu", "Programs",
                    )
                    os.makedirs(start_menu, exist_ok=True)
                    create_shortcut(main_exe, os.path.join(start_menu, f"{APP_NAME}.lnk"), APP_NAME)

            self._update_progress(100, "Instalacja zakonczona pomyslnie!")
            self.after(0, lambda: messagebox.showinfo("Sukces", f"Program {APP_NAME} zostal zainstalowany."))
            self.after(200, self.destroy)
        except Exception as exc:
            msg = str(exc)
            self.after(0, lambda: messagebox.showerror("Blad instalacji", msg))
            self.after(0, lambda: self.install_btn.config(state="normal"))

    def _update_progress(self, pct, text):
        self.after(0, lambda: (self.progress.configure(value=pct), self.status_var.set(text)))


if __name__ == "__main__":
    InstallerApp().mainloop()
