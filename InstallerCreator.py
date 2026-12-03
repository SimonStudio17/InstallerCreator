"""
InstallerCreator
=================
Aplikacja do tworzenia prostych instalatorow .exe (na bazie PyInstaller).

Uzytkownik podaje:
  1. Sciezke, gdzie ma powstac plik setup.exe (wynikowy instalator),
  2. Sciezke folderu z programem, ktory ma zostac spakowany,
  3. Docelowa sciezke instalacji na komputerze uzytkownika koncowego.

InstallerCreator generuje na tej podstawie maly skrypt instalacyjny
(patrz INSTALLER_TEMPLATE nizej / installer_template.py), dolacza do
niego cala zawartosc wskazanego folderu jako dane PyInstallera i buduje
z tego pojedynczy plik .exe.

Wymagania: Python 3.10+ (testowane rowniez pod 3.14), PyInstaller.
Uruchomienie:  python InstallerCreator.py
Zbudowanie wlasnego InstallerCreator.exe: patrz README.md / build_exe.bat
"""

import os
import sys
import shutil
import tempfile
import subprocess
import threading
import queue
from pathlib import Path

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# ---------------------------------------------------------------------------
# Motyw kolorystyczny
# ---------------------------------------------------------------------------
COLOR_BG = "#1e1f29"
COLOR_CARD = "#262837"
COLOR_CARD_2 = "#2f3142"
COLOR_ACCENT = "#7c5cff"
COLOR_ACCENT_HOVER = "#9273ff"
COLOR_TEXT = "#f2f2f7"
COLOR_SUBTEXT = "#9698ad"
COLOR_SUCCESS = "#4cd97b"
COLOR_ERROR = "#ff5c72"
COLOR_WARN = "#ffb454"
COLOR_BORDER = "#3d3f54"
FONT_FAMILY = "Segoe UI"

APP_TITLE = "InstallerCreator"
APP_VERSION = "1.0"

# ---------------------------------------------------------------------------
# Szablon generowanego instalatora. Tokeny __APP_NAME__, __INSTALL_PATH__,
# __DESKTOP_SHORTCUT__, __STARTMENU_SHORTCUT__ sa podmieniane przed
# zbudowaniem kazdego konkretnego instalatora.
# Trzymany jest w osobnym pliku installer_template.py (do podgladu /
# edycji), a tutaj wbudowany jako string, zeby InstallerCreator.py
# dzialal jako samodzielny, jednoplikowy program (latwy do spakowania
# przez PyInstaller bez dodatkowych --add-data).
# ---------------------------------------------------------------------------
INSTALLER_TEMPLATE = r'''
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
'''


def is_frozen():
    """Czy InstallerCreator dziala jako spakowany .exe (a nie jako skrypt .py)."""
    return bool(getattr(sys, "frozen", False))


def find_system_python():
    """
    Zwraca sciezke do interpretera Pythona, ktorego nalezy uzywac do
    wywolywania PyInstallera.

    Gdy InstallerCreator dziala jako zwykly skrypt .py, jest to po prostu
    sys.executable. Ale gdy InstallerCreator zostal sam spakowany do
    InstallerCreator.exe, sys.executable wskazuje na TEN plik .exe (a nie
    na python.exe) - wtedy trzeba znalezc prawdziwy interpreter Pythona
    zainstalowany w systemie (np. w PATH).
    """
    if not is_frozen():
        return sys.executable
    for name in ("python", "python3", "py"):
        path = shutil.which(name)
        if path:
            return path
    return None


def pyinstaller_available(python_exe=None):
    """Sprawdza, czy PyInstaller jest dostepny dla danego interpretera Pythona."""
    if python_exe is None:
        python_exe = find_system_python()
    if not python_exe:
        return False
    try:
        creationflags = subprocess.CREATE_NO_WINDOW if hasattr(subprocess, "CREATE_NO_WINDOW") else 0
        result = subprocess.run(
            [python_exe, "-c", "import PyInstaller"],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            creationflags=creationflags,
        )
        return result.returncode == 0
    except Exception:
        return False


# ---------------------------------------------------------------------------
# Widget: przewijalny log konsoli budowania
# ---------------------------------------------------------------------------
class LogConsole(tk.Frame):
    def __init__(self, master, **kw):
        super().__init__(master, bg=COLOR_CARD_2, **kw)
        self.text = tk.Text(
            self, bg="#15161f", fg="#c9cbe0", insertbackground="#c9cbe0",
            font=("Consolas", 9), relief="flat", wrap="word", height=10,
            padx=10, pady=8,
        )
        scroll = ttk.Scrollbar(self, command=self.text.yview)
        self.text.configure(yscrollcommand=scroll.set, state="disabled")
        self.text.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

    def write(self, line):
        self.text.configure(state="normal")
        self.text.insert("end", line if line.endswith("\n") else line + "\n")
        self.text.see("end")
        self.text.configure(state="disabled")

    def clear(self):
        self.text.configure(state="normal")
        self.text.delete("1.0", "end")
        self.text.configure(state="disabled")


# ---------------------------------------------------------------------------
# Wspolne style ttk
# ---------------------------------------------------------------------------
def apply_theme(root):
    style = ttk.Style(root)
    try:
        style.theme_use("clam")
    except tk.TclError:
        pass
    style.configure("TFrame", background=COLOR_BG)
    style.configure("Card.TFrame", background=COLOR_CARD)
    style.configure("TLabel", background=COLOR_BG, foreground=COLOR_TEXT, font=(FONT_FAMILY, 10))
    style.configure("Card.TLabel", background=COLOR_CARD, foreground=COLOR_TEXT, font=(FONT_FAMILY, 10))
    style.configure("Sub.TLabel", background=COLOR_BG, foreground=COLOR_SUBTEXT, font=(FONT_FAMILY, 9))
    style.configure("CardSub.TLabel", background=COLOR_CARD, foreground=COLOR_SUBTEXT, font=(FONT_FAMILY, 9))
    style.configure("Title.TLabel", background=COLOR_BG, foreground=COLOR_TEXT, font=(FONT_FAMILY, 22, "bold"))
    style.configure("Section.TLabel", background=COLOR_BG, foreground=COLOR_TEXT, font=(FONT_FAMILY, 13, "bold"))
    style.configure("Status.TLabel", background=COLOR_BG, foreground=COLOR_WARN, font=(FONT_FAMILY, 9))

    style.configure("Accent.TButton", background=COLOR_ACCENT, foreground="white",
                     font=(FONT_FAMILY, 11, "bold"), padding=12, borderwidth=0)
    style.map("Accent.TButton", background=[("active", COLOR_ACCENT_HOVER), ("disabled", "#4b4d63")])

    style.configure("Secondary.TButton", background=COLOR_CARD_2, foreground=COLOR_TEXT,
                     font=(FONT_FAMILY, 9), padding=8, borderwidth=0)
    style.map("Secondary.TButton", background=[("active", "#3a3d52")])

    style.configure("TEntry", fieldbackground=COLOR_CARD_2, foreground=COLOR_TEXT,
                     insertcolor=COLOR_TEXT, bordercolor=COLOR_BORDER, padding=7)

    style.configure("Horizontal.TProgressbar", background=COLOR_ACCENT,
                     troughcolor=COLOR_CARD_2, bordercolor=COLOR_BG,
                     lightcolor=COLOR_ACCENT, darkcolor=COLOR_ACCENT)
    return style


# ---------------------------------------------------------------------------
# Pole formularza: etykieta + pole tekstowe + przycisk "Przegladaj"
# ---------------------------------------------------------------------------
class PathField(tk.Frame):
    def __init__(self, master, label, browse_kind="dir", initial="", hint="", **kw):
        """
        browse_kind: "dir" (askdirectory), "save_exe" (asksaveasfilename .exe),
                     "text" (bez przegladania - np. sciezka docelowa na innym komputerze)
        """
        super().__init__(master, bg=COLOR_CARD, **kw)
        self.browse_kind = browse_kind
        ttk.Label(self, text=label, style="Card.TLabel").pack(anchor="w")
        if hint:
            ttk.Label(self, text=hint, style="CardSub.TLabel").pack(anchor="w", pady=(0, 4))
        row = tk.Frame(self, bg=COLOR_CARD)
        row.pack(fill="x", pady=(4, 0))
        self.var = tk.StringVar(value=initial)
        self.entry = ttk.Entry(row, textvariable=self.var)
        self.entry.pack(side="left", fill="x", expand=True, ipady=4)
        if browse_kind in ("dir", "save_exe"):
            ttk.Button(row, text="Przegladaj...", style="Secondary.TButton",
                       command=self._browse).pack(side="left", padx=(8, 0))

    def _browse(self):
        if self.browse_kind == "dir":
            d = filedialog.askdirectory(title="Wybierz folder")
            if d:
                self.var.set(d)
        elif self.browse_kind == "save_exe":
            f = filedialog.asksaveasfilename(
                title="Zapisz instalator jako...",
                defaultextension=".exe",
                initialfile="setup.exe",
                filetypes=[("Plik wykonywalny", "*.exe")],
            )
            if f:
                self.var.set(f)

    def get(self):
        return self.var.get().strip()

    def set(self, value):
        self.var.set(value)


# ---------------------------------------------------------------------------
# Okno: tworzenie nowego instalatora
# ---------------------------------------------------------------------------
class CreateInstallerWindow(tk.Toplevel):
    def __init__(self, master):
        super().__init__(master)
        self.title("Nowy instalator - InstallerCreator")
        self.geometry("680x760")
        self.minsize(640, 700)
        self.configure(bg=COLOR_BG)
        self.transient(master)
        self._build_queue = queue.Queue()
        self._building = False
        self._build_ui()
        self.after(100, self._poll_queue)

    # -- UI ------------------------------------------------------------
    def _build_ui(self):
        header = ttk.Frame(self, style="TFrame")
        header.pack(fill="x", padx=28, pady=(22, 6))
        ttk.Label(header, text="Nowy instalator", style="Section.TLabel").pack(anchor="w")
        ttk.Label(header, text="Uzupelnij ponizsze pola, aby zbudowac instalator .exe.",
                  style="Sub.TLabel").pack(anchor="w", pady=(2, 0))

        card = tk.Frame(self, bg=COLOR_CARD, highlightbackground=COLOR_BORDER, highlightthickness=1)
        card.pack(fill="x", padx=28, pady=10)
        inner = tk.Frame(card, bg=COLOR_CARD)
        inner.pack(fill="both", expand=True, padx=22, pady=20)

        self.name_field = self._labeled_entry(
            inner, "Nazwa programu:",
            hint="Uzywana w oknie instalatora i przy tworzeniu skrotow.",
        )
        self.name_field.pack(fill="x", pady=(0, 16))
        self.name_field.var.trace_add("write", self._suggest_install_path)

        self.source_field = PathField(
            inner, "Sciezka programu, ktory ma zostac zainstalowany (folder):",
            browse_kind="dir",
            hint="Cala zawartosc tego folderu zostanie spakowana do instalatora.",
        )
        self.source_field.pack(fill="x", pady=(0, 16))

        self.install_field = PathField(
            inner, "Docelowa sciezka instalacji (na komputerze uzytkownika):",
            browse_kind="dir",
            hint="Domyslna lokalizacja proponowana w kreatorze instalacji (mozna ja tam zmienic).",
            initial=r"C:\Program Files\MojProgram",
        )
        self.install_field.pack(fill="x", pady=(0, 16))

        self.output_field = PathField(
            inner, "Gdzie zapisac wygenerowany plik setup.exe:",
            browse_kind="save_exe",
            hint="To jest plik instalatora, ktory rozdasz uzytkownikom koncowym.",
        )
        self.output_field.pack(fill="x", pady=(0, 4))

        opts_row = tk.Frame(inner, bg=COLOR_CARD)
        opts_row.pack(fill="x", pady=(14, 0))
        self.desktop_var = tk.BooleanVar(value=True)
        self.startmenu_var = tk.BooleanVar(value=True)
        tk.Checkbutton(opts_row, text="Instalator moze tworzyc skrot na pulpicie",
                        variable=self.desktop_var, bg=COLOR_CARD, fg=COLOR_TEXT,
                        selectcolor=COLOR_BG, activebackground=COLOR_CARD,
                        activeforeground=COLOR_TEXT, font=(FONT_FAMILY, 9),
                        bd=0, highlightthickness=0, anchor="w").pack(anchor="w")
        tk.Checkbutton(opts_row, text="Instalator moze tworzyc skrot w Menu Start",
                        variable=self.startmenu_var, bg=COLOR_CARD, fg=COLOR_TEXT,
                        selectcolor=COLOR_BG, activebackground=COLOR_CARD,
                        activeforeground=COLOR_TEXT, font=(FONT_FAMILY, 9),
                        bd=0, highlightthickness=0, anchor="w").pack(anchor="w", pady=(2, 0))

        # -- log / postep --
        log_header = ttk.Frame(self, style="TFrame")
        log_header.pack(fill="x", padx=28, pady=(14, 4))
        ttk.Label(log_header, text="Przebieg budowania", style="Card.TLabel",
                  background=COLOR_BG).pack(anchor="w")

        self.log = LogConsole(self)
        self.log.pack(fill="both", expand=True, padx=28, pady=(0, 8))

        self.progress = ttk.Progressbar(self, mode="indeterminate")
        self.progress.pack(fill="x", padx=28, pady=(0, 6))

        self.status_var = tk.StringVar(value="Gotowy do zbudowania instalatora.")
        ttk.Label(self, textvariable=self.status_var, style="Sub.TLabel").pack(
            anchor="w", padx=28, pady=(0, 10))

        footer = ttk.Frame(self, style="TFrame")
        footer.pack(fill="x", padx=28, pady=(0, 22))
        self.build_btn = ttk.Button(footer, text="Utworz instalator", style="Accent.TButton",
                                     command=self._on_build_clicked)
        self.build_btn.pack(side="right")
        ttk.Button(footer, text="Zamknij", style="Secondary.TButton",
                   command=self._on_close).pack(side="right", padx=(0, 10))

    def _labeled_entry(self, master, label, hint=""):
        frame = tk.Frame(master, bg=COLOR_CARD)
        ttk.Label(frame, text=label, style="Card.TLabel").pack(anchor="w")
        if hint:
            ttk.Label(frame, text=hint, style="CardSub.TLabel").pack(anchor="w", pady=(0, 4))
        var = tk.StringVar()
        entry = ttk.Entry(frame, textvariable=var)
        entry.pack(fill="x", ipady=4, pady=(4, 0))
        frame.var = var
        frame.get = var.get
        return frame

    def _suggest_install_path(self, *_args):
        name = self.name_field.var.get().strip()
        current = self.install_field.get()
        if name and (not current or current == r"C:\Program Files\MojProgram" or
                     current.startswith(r"C:\Program Files\\")):
            self.install_field.set(rf"C:\Program Files\{name}")

    # -- budowanie -------------------------------------------------------
    def _on_close(self):
        if self._building:
            if not messagebox.askyesno(
                "Budowanie w toku",
                "Budowanie instalatora jest w toku. Czy na pewno chcesz zamknac to okno?",
            ):
                return
        self.destroy()

    def _on_build_clicked(self):
        if self._building:
            return
        app_name = self.name_field.get().strip()
        source_path = self.source_field.get()
        install_path = self.install_field.get()
        output_path = self.output_field.get()

        if not app_name:
            messagebox.showerror("Brak danych", "Podaj nazwe programu.")
            return
        if not source_path or not os.path.isdir(source_path):
            messagebox.showerror("Brak danych", "Wskaz prawidlowy folder programu do zainstalowania.")
            return
        if not install_path:
            messagebox.showerror("Brak danych", "Podaj docelowa sciezke instalacji.")
            return
        if not output_path:
            messagebox.showerror("Brak danych", "Wskaz, gdzie zapisac plik setup.exe.")
            return
        if not output_path.lower().endswith(".exe"):
            output_path += ".exe"

        python_exe = find_system_python()
        if python_exe is None:
            messagebox.showerror(
                "Brak Pythona",
                "Nie znaleziono interpretera Pythona w systemowym PATH.\n\n"
                "Zainstaluj Python (zaznaczając opcję „Add python.exe to PATH”) "
                "i uruchom InstallerCreator ponownie.",
            )
            return

        if not pyinstaller_available(python_exe):
            messagebox.showerror(
                "Brak PyInstallera",
                f"PyInstaller nie jest zainstalowany dla interpretera:\n{python_exe}\n\n"
                "Zainstaluj go poleceniem:\n\n"
                f'"{python_exe}" -m pip install pyinstaller\n\n'
                "i uruchom InstallerCreator ponownie (albo w głównym menu kliknij "
                "komunikat o braku PyInstallera, aby zainstalować go automatycznie).",
            )
            return

        self._building = True
        self.build_btn.config(state="disabled", text="Budowanie...")
        self.log.clear()
        self.progress.start(12)
        self.status_var.set("Przygotowywanie plikow...")
        self.log.write(f"Uzywany interpreter Pythona: {python_exe}")

        threading.Thread(
            target=self._build_worker,
            args=(python_exe, app_name, source_path, install_path, output_path,
                  self.desktop_var.get(), self.startmenu_var.get()),
            daemon=True,
        ).start()

    def _build_worker(self, python_exe, app_name, source_path, install_path, output_path,
                       desktop, startmenu):
        temp_dir = None
        try:
            temp_dir = tempfile.mkdtemp(prefix="installercreator_")
            script_path = os.path.join(temp_dir, "setup_script.py")

            filled = (
                INSTALLER_TEMPLATE
                .replace("__APP_NAME__", app_name.replace('"', "'"))
                .replace("__INSTALL_PATH__", install_path.rstrip("\\/"))
                .replace("__DESKTOP_SHORTCUT__", str(bool(desktop)))
                .replace("__STARTMENU_SHORTCUT__", str(bool(startmenu)))
            )
            with open(script_path, "w", encoding="utf-8") as fh:
                fh.write(filled)

            self._queue_log(f"Utworzono skrypt tymczasowy: {script_path}")

            dist_dir = os.path.join(temp_dir, "dist")
            work_dir = os.path.join(temp_dir, "build")
            exe_stem = Path(output_path).stem

            cmd = [
                python_exe, "-m", "PyInstaller",
                "--noconfirm", "--clean",
                "--onefile", "--windowed",
                "--name", exe_stem,
                "--add-data", f"{source_path}{os.pathsep}PAYLOAD",
                "--distpath", dist_dir,
                "--workpath", work_dir,
                "--specpath", temp_dir,
                script_path,
            ]
            self._queue_log("Uruchamianie PyInstallera:")
            self._queue_log("  " + " ".join(f'"{c}"' if " " in c else c for c in cmd))
            self._queue_status("Budowanie instalatora (PyInstaller)...")

            creationflags = subprocess.CREATE_NO_WINDOW if hasattr(subprocess, "CREATE_NO_WINDOW") else 0
            proc = subprocess.Popen(
                cmd, cwd=temp_dir, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                text=True, bufsize=1, creationflags=creationflags,
            )
            for line in proc.stdout:
                self._queue_log(line.rstrip())
            proc.wait()

            if proc.returncode != 0:
                raise RuntimeError(
                    f"PyInstaller zakonczyl prace z bledem (kod {proc.returncode}). "
                    "Sprawdz log powyzej."
                )

            built_exe = os.path.join(dist_dir, exe_stem + ".exe")
            if not os.path.isfile(built_exe):
                raise FileNotFoundError("Nie znaleziono zbudowanego pliku .exe w katalogu dist.")

            os.makedirs(os.path.dirname(os.path.abspath(output_path)) or ".", exist_ok=True)
            shutil.move(built_exe, output_path)
            self._queue_log(f"Zapisano instalator w: {output_path}")
            self._queue_done(True, output_path)

        except Exception as exc:
            self._queue_log(f"BLAD: {exc}")
            self._queue_done(False, str(exc))
        finally:
            if temp_dir and os.path.isdir(temp_dir):
                shutil.rmtree(temp_dir, ignore_errors=True)

    # -- komunikacja watku roboczego z GUI --------------------------------
    def _queue_log(self, text):
        self._build_queue.put(("log", text))

    def _queue_status(self, text):
        self._build_queue.put(("status", text))

    def _queue_done(self, success, info):
        self._build_queue.put(("done", (success, info)))

    def _poll_queue(self):
        try:
            while True:
                kind, payload = self._build_queue.get_nowait()
                if kind == "log":
                    self.log.write(payload)
                elif kind == "status":
                    self.status_var.set(payload)
                elif kind == "done":
                    success, info = payload
                    self._building = False
                    self.progress.stop()
                    self.build_btn.config(state="normal", text="Utworz instalator")
                    if success:
                        self.status_var.set("Gotowe! Instalator zostal utworzony.")
                        messagebox.showinfo(
                            "Sukces",
                            f"Instalator zostal pomyslnie utworzony:\n\n{info}",
                        )
                    else:
                        self.status_var.set("Wystapil blad podczas budowania.")
                        messagebox.showerror(
                            "Blad budowania",
                            f"Nie udalo sie zbudowac instalatora:\n\n{info}",
                        )
        except queue.Empty:
            pass
        self.after(100, self._poll_queue)


# ---------------------------------------------------------------------------
# Glowne okno / menu aplikacji
# ---------------------------------------------------------------------------
class MainMenu(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("560x520")
        self.minsize(480, 460)
        self.configure(bg=COLOR_BG)
        apply_theme(self)
        self._build_menu_bar()
        self._build_ui()
        self._center()

    def _center(self):
        self.update_idletasks()
        w, h = 560, 520
        x = (self.winfo_screenwidth() // 2) - (w // 2)
        y = (self.winfo_screenheight() // 2) - (h // 2)
        self.geometry(f"{w}x{h}+{x}+{y}")

    def _build_menu_bar(self):
        menubar = tk.Menu(self)
        file_menu = tk.Menu(menubar, tearoff=0)
        file_menu.add_command(label="Nowy instalator", command=self._open_create_window)
        file_menu.add_separator()
        file_menu.add_command(label="Zamknij", command=self.destroy)
        menubar.add_cascade(label="Plik", menu=file_menu)

        help_menu = tk.Menu(menubar, tearoff=0)
        help_menu.add_command(label="O programie", command=self._show_about)
        menubar.add_cascade(label="Pomoc", menu=help_menu)
        self.config(menu=menubar)

    def _build_ui(self):
        wrapper = ttk.Frame(self, style="TFrame")
        wrapper.pack(fill="both", expand=True)

        center = tk.Frame(wrapper, bg=COLOR_BG)
        center.place(relx=0.5, rely=0.42, anchor="center")

        logo = tk.Label(center, text="📦", font=(FONT_FAMILY, 46), bg=COLOR_BG, fg=COLOR_ACCENT)
        logo.pack()

        ttk.Label(center, text=APP_TITLE, style="Title.TLabel").pack(pady=(6, 2))
        ttk.Label(center, text="Twórz własne instalatory .exe w kilka chwil.",
                  style="Sub.TLabel").pack(pady=(0, 26))

        ttk.Button(
            center, text="➕  Stwórz nowy instalator", style="Accent.TButton",
            command=self._open_create_window,
        ).pack(ipadx=10, ipady=2)

        self.status_label = ttk.Label(center, text="", style="Status.TLabel")
        self.status_label.pack(pady=(18, 0))
        self._refresh_pyinstaller_status()

        footer = tk.Frame(wrapper, bg=COLOR_BG)
        footer.pack(side="bottom", fill="x", pady=14)
        ttk.Label(footer, text=f"InstallerCreator v{APP_VERSION}  •  Python {sys.version.split()[0]}",
                  style="Sub.TLabel").pack()

    def _refresh_pyinstaller_status(self):
        python_exe = find_system_python()

        if python_exe is None:
            self.status_label.config(
                text="⚠ Nie znaleziono interpretera Pythona w PATH systemu.",
                foreground=COLOR_ERROR, cursor="",
            )
            self.status_label.unbind("<Button-1>")
            return

        if pyinstaller_available(python_exe):
            label = "" if not is_frozen() else f"  (używa: {python_exe})"
            self.status_label.config(
                text=f"✓ PyInstaller jest zainstalowany i gotowy do użycia.{label}",
                foreground=COLOR_SUCCESS, cursor="",
            )
            self.status_label.unbind("<Button-1>")
        else:
            self.status_label.config(
                text=f"⚠ Brak PyInstallera dla {python_exe} - kliknij, aby zainstalować.",
                foreground=COLOR_WARN, cursor="hand2",
            )
            self.status_label.bind("<Button-1>", lambda _e: self._install_pyinstaller())

    def _install_pyinstaller(self):
        python_exe = find_system_python()
        if python_exe is None:
            messagebox.showerror(
                "Brak Pythona",
                "Nie znaleziono interpretera Pythona w systemowym PATH.\n\n"
                "Zainstaluj Python (zaznaczając opcję „Add python.exe to PATH”) "
                "i uruchom InstallerCreator ponownie.",
            )
            return

        self.status_label.unbind("<Button-1>")
        self.status_label.config(text="Instalowanie PyInstallera...", foreground=COLOR_SUBTEXT, cursor="")

        def worker():
            try:
                subprocess.run(
                    [python_exe, "-m", "pip", "install", "--upgrade", "pyinstaller"],
                    check=True,
                )
                self.after(0, self._refresh_pyinstaller_status)
            except Exception as exc:
                self.after(0, lambda: messagebox.showerror(
                    "Błąd instalacji", f"Nie udało się zainstalować PyInstallera:\n\n{exc}"))
                self.after(0, self._refresh_pyinstaller_status)

        threading.Thread(target=worker, daemon=True).start()

    def _open_create_window(self):
        CreateInstallerWindow(self)

    def _show_about(self):
        messagebox.showinfo(
            "O programie",
            f"{APP_TITLE} v{APP_VERSION}\n\n"
            "Prosty kreator instalatorów .exe oparty o PyInstaller.\n"
            "Podaj folder programu, docelową ścieżkę instalacji oraz "
            "miejsce zapisu pliku setup.exe - reszta dzieje się automatycznie.",
        )


def main():
    if os.name != "nt":
        print(
            "UWAGA: InstallerCreator generuje instalatory .exe dla Windows.\n"
            "Budowanie .exe najlepiej dziala na systemie Windows (PyInstaller "
            "nie tworzy krzyzowo plikow .exe z Linuksa/macOS)."
        )
    app = MainMenu()
    app.mainloop()


if __name__ == "__main__":
    main()
