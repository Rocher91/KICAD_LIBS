"""Interfaz de escritorio para el generador de símbolos y el conversor MPS."""
from __future__ import annotations

import csv
import json
import locale
import os
from pathlib import Path
import queue
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk
from tkinter.scrolledtext import ScrolledText
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

from kicad_excel_to_metadata_symbols import NS, atomic_write
from tabla_componentes import ComponentTable

APP_DIR = Path(__file__).resolve().parent
SYMBOL_ENGINE = APP_DIR / "kicad_excel_to_metadata_symbols.py"
BOM_ENGINE = APP_DIR / "Convert_KiCad_CSV_to_MPS_Exact.ps1"
XLSX = ("Excel .xlsx", "*.xlsx")
SYMBOL = ("Biblioteca KiCad", "*.kicad_sym")
CSV = ("CSV", "*.csv")
EXCEL = ("Plantilla Excel", "*.xls *.xlsx")
SETTINGS = Path(os.environ.get("LOCALAPPDATA") or Path.home() / ".config") / (
    "KiCad_Utilidades/preferencias.json"
)


DEFAULT_TEMPLATE = "ebom_MPS_BCN"


def safe_name(name):
    name = name.strip()
    if (not name or name.endswith(".") or re.search(r'[<>:"/\\|?*\x00-\x1f]', name)
            or re.fullmatch(r"CON|PRN|AUX|NUL|COM[1-9¹²³]|LPT[1-9¹²³]",
                            name.split(".")[0], re.IGNORECASE)):
        raise ValueError("Introduce un nombre de archivo válido, sin ruta.")
    return name


def stored_templates():
    templates = {}
    for folder in (APP_DIR / "Plantillas", SETTINGS.parent / "Plantillas"):
        for path in sorted(folder.glob("*")):
            if path.is_file() and path.suffix.casefold() in (".xls", ".xlsx"):
                if not any(path.stem.casefold() == name.casefold() for name in templates):
                    templates[path.stem] = path
    return templates


def store_template(source, name):
    name = safe_name(name)
    if any(name.casefold() == key.casefold() for key in stored_templates()):
        raise ValueError("Ya existe una plantilla con ese nombre.")
    suffix = source.suffix.casefold()
    if suffix == ".xlsx":
        if not workbook_sheets(source):
            raise ValueError("La plantilla XLSX no contiene hojas.")
    elif suffix == ".xls":
        with source.open("rb") as stream:
            if stream.read(8) != bytes.fromhex("D0CF11E0A1B11AE1"):
                raise ValueError("El archivo no parece una plantilla XLS válida.")
    else:
        raise ValueError("Selecciona una plantilla .xls o .xlsx.")
    destination = SETTINGS.parent / "Plantillas" / (name + suffix)
    destination.parent.mkdir(parents=True, exist_ok=True)
    with source.open("rb") as stream, tempfile.NamedTemporaryFile(
        dir=destination.parent, prefix=".plantilla_", suffix=".tmp", delete=False
    ) as copy:
        temporary = Path(copy.name)
        try:
            shutil.copyfileobj(stream, copy)
            copy.close()
            # Publish the completed copy without replacing an existing file.
            if os.name == "nt":
                temporary.rename(destination)
            else:
                os.link(temporary, destination)
        finally:
            temporary.unlink(missing_ok=True)
    return name


def load_preferences():
    try:
        data = json.loads(SETTINGS.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def workbook_sheets(path):
    with ZipFile(path) as book:
        root = ET.fromstring(book.read("xl/workbook.xml"))
    return [sheet.attrib["name"] for sheet in root.findall("m:sheets/m:sheet", NS)]


def next_bom_output(source):
    base = source.with_name(source.stem + "_MPS.xlsx")
    candidate = base
    number = 2
    while candidate.exists():
        candidate = base.with_name(f"{base.stem}_{number}.xlsx")
        number += 1
    return candidate


def csv_summary(path):
    with path.open(encoding="utf-8-sig", newline="") as stream:
        reader = csv.reader(stream, strict=True)
        headers = next(reader, [])
        keys = {"".join(c for c in header.casefold() if c.isascii() and c.isalnum())
                for header in headers}
        missing = [label for label in ("Reference", "Quantity", "Value")
                   if label.casefold() not in keys]
        if missing:
            raise ValueError(f"CSV separado por comas. Faltan columnas: {', '.join(missing)}.")
        count = sum(1 for row in reader if any(cell.strip() for cell in row))
    if not count:
        raise ValueError("El CSV no contiene componentes.")
    return count, bool(keys & {"dnp", "nomounted"})



def get_path(value, suffixes, label, existing=False):
    if not value.strip():
        raise ValueError(f"Selecciona {label}.")
    path = Path(value.strip()).expanduser().resolve()
    if path.suffix.lower() not in suffixes:
        raise ValueError(f"{label.capitalize()} debe tener extensión {' o '.join(suffixes)}.")
    if existing and not path.is_file():
        raise ValueError(f"No se encuentra {label}: {path}")
    return path


def symbol_command(excel, output, sheet, source="", report="", preview=False, manual=False):
    xlsx = "-" if manual else get_path(excel, (".xlsx",), "el Excel de componentes", existing=True)
    library = get_path(output, (".kicad_sym",), "la biblioteca de salida")
    if not manual and not sheet.strip():
        raise ValueError("Introduce el nombre de la hoja del Excel.")
    command = [sys.executable, "-u", "-X", "utf8", str(SYMBOL_ENGINE), str(xlsx),
               str(library), "--sheet", sheet.strip()]
    if manual:
        command.append("--manual")
    if source.strip() and not library.exists():
        base = get_path(source, (".kicad_sym",), "la biblioteca de origen", existing=True)
        command.extend(["--source", str(base)])
    if report.strip() and not preview:
        audit = get_path(report, (".csv",), "el informe CSV")
        if audit.exists():
            raise ValueError("El informe CSV ya existe. Selecciona otro nombre.")
        command.extend(["--report", str(audit)])
    if preview:
        command.append("--dry-run")
    return command, library


def bom_command(csv, template, output, sheet=""):
    if os.name != "nt":
        raise ValueError("La conversión MPS requiere Windows y Microsoft Excel de escritorio.")
    source = get_path(csv, (".csv",), "la BOM de KiCad", existing=True)
    model = get_path(template, (".xls", ".xlsx"), "la plantilla MPS", existing=True)
    workbook = get_path(output, (".xlsx",), "el Excel de salida")
    if workbook.exists():
        raise ValueError("El Excel de salida ya existe. Selecciona otro nombre.")
    powershell = Path(os.environ.get("SystemRoot", r"C:\Windows")) / (
        "System32/WindowsPowerShell/v1.0/powershell.exe"
    )
    command = [str(powershell), "-NoProfile", "-NonInteractive", "-STA",
               "-ExecutionPolicy", "Bypass", "-File", str(BOM_ENGINE), "-Csv", str(source), "-Template",
               str(model), "-Output", str(workbook)]
    if sheet.strip():
        command.extend(["-SheetName", sheet.strip()])
    return command, workbook


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Utilidades KiCad")
        self.geometry("940x640")
        self.minsize(800, 620)
        self.configure(background="#eef2f6")
        self.protocol("WM_DELETE_WINDOW", self.close_window)
        self.preferences = load_preferences()
        self.jobs = queue.Queue()
        self.worker = None
        self.last_output = None
        self.primary_buttons = []
        self.pending_validation = None
        self.cached_bom = None

        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure(".", font=("Segoe UI", 10))
        style.configure("Page.TFrame", background="#eef2f6")
        style.configure("Card.TFrame", background="#ffffff")
        style.configure("Card.TLabel", background="#ffffff", foreground="#243950")
        style.configure("Title.TLabel", background="#ffffff", foreground="#172c41",
                        font=("Segoe UI", 16, "bold"))
        style.configure("Hint.TLabel", background="#ffffff", foreground="#4b6178")
        style.configure("Invalid.TLabel", background="#ffffff", foreground="#a02a33")
        style.configure("Primary.TButton", background="#185c9e", foreground="#ffffff", padding=(12, 8))
        style.map("Primary.TButton", background=[("disabled", "#dce6f0"), ("active", "#144d85")],
                  foreground=[("disabled", "#506477")])
        style.configure("TButton", padding=(9, 6))
        style.configure("TNotebook.Tab", padding=(16, 8))
        style.configure("TNotebook", background="#eef2f6", tabmargins=(0, 0, 0, 0))
        style.map("TNotebook.Tab", background=[("selected", "#ffffff")])
        style.configure("Status.TLabel", background="#eef2f6", foreground="#243950")

        banner = tk.Frame(self, background="#152b42", padx=24, pady=14)
        banner.pack(fill="x")
        tk.Label(banner, text="Utilidades KiCad", font=("Segoe UI", 22, "bold"),
                 background="#152b42", foreground="white").pack(anchor="w")

        body = ttk.Frame(self, style="Page.TFrame", padding=(20, 12, 20, 12))
        body.pack(fill="both", expand=True)
        notebook = self.notebook = ttk.Notebook(body)
        notebook.pack(fill="x")
        notebook.enable_traversal()
        self.symbol_tab = ttk.Frame(notebook, style="Card.TFrame", padding=(16, 12))
        self.bom_tab = ttk.Frame(notebook, style="Card.TFrame", padding=(16, 12))
        notebook.add(self.symbol_tab, text="Símbolos desde Excel")
        notebook.add(self.bom_tab, text="BOM en formato MPS")
        self.build_symbols()
        self.build_bom()

        footer = ttk.Frame(body, style="Page.TFrame")
        footer.pack(fill="x", pady=(10, 0))
        self.status = tk.StringVar(value="Listo")
        ttk.Label(footer, textvariable=self.status, style="Status.TLabel").pack(side="left")
        self.open_file = ttk.Button(footer, text="Abrir Excel", command=lambda: self.open_result(False))
        self.open_file.pack(side="right", padx=(6, 0))
        self.open_folder = ttk.Button(footer, text="Abrir carpeta", command=lambda: self.open_result(True))
        self.open_folder.pack(side="right")
        self.progress = ttk.Progressbar(body, mode="indeterminate")
        self.progress.pack(fill="x", pady=(6, 0))
        self.progress.pack_forget()

        self.details_button = ttk.Button(body, text="Mostrar registro", command=self.toggle_details)
        self.details_button.pack(anchor="w", pady=(6, 3))
        self.log = ScrolledText(body, wrap="word", height=5, state="disabled", font=("Consolas", 10))
        self.log_visible = False
        self.set_output(None)

        for data in (self.symbols, self.bom):
            for value in data["watch"]:
                value.trace_add("write", self.schedule_validation)
        self.bom_input.trace_add("write", self.suggest_bom)
        self.symbol_input.trace_add("write", self.suggest_symbols)
        self.last_bom_suggestion = self.last_symbol_suggestion = ""
        self.last_excel = ""
        self.legacy_template = None
        if legacy := self.pref_string("plantilla_mps"):
            path = Path(legacy)
            if path.is_file() and path.suffix.lower() in (".xls", ".xlsx"):
                self.legacy_template = path
        self.refresh_templates(self.pref_string("plantilla_bom") or DEFAULT_TEMPLATE)
        previous_tab = self.preferences.get("pestana")
        notebook.select(1 if previous_tab == 1 else 0)
        self.bind("<Control-o>", lambda _: self.active_flow()["browse"]())
        self.bind("<Control-Return>", lambda _: self.run_active())
        self.after_idle(self.validate)

    def pref_string(self, key):
        value = self.preferences.get(key, "")
        return value if isinstance(value, str) else ""

    def active_flow(self):
        return self.symbols if self.notebook.index("current") == 0 else self.bom

    def path_row(self, frame, row, label, filetype, *, save=False, key=""):
        value = tk.StringVar()
        ttk.Label(frame, text=label, style="Card.TLabel").grid(
            row=row, column=0, sticky="w", padx=(0, 12), pady=4
        )
        ttk.Entry(frame, textvariable=value).grid(row=row, column=1, sticky="ew", pady=4)

        def browse():
            options = {"parent": self, "filetypes": [filetype, ("Todos los archivos", "*")]}
            current = value.get().strip()
            if current:
                path = Path(current)
                if path.parent.is_dir():
                    options.update(initialdir=str(path.parent), initialfile=path.name)
            elif key:
                folder = self.pref_string(key)
                if folder and Path(folder).is_dir():
                    options["initialdir"] = folder
            if save:
                selection = filedialog.asksaveasfilename(**options, defaultextension=filetype[1][1:])
            else:
                selection = filedialog.askopenfilename(**options)
            if selection:
                value.set(selection)
                if key:
                    self.preferences[key] = str(Path(selection).parent)

        ttk.Button(frame, text="Examinar…", command=browse).grid(
            row=row, column=2, padx=(8, 0), sticky="ew"
        )
        frame.columnconfigure(1, weight=1)
        return value, browse

    def flow_controls(self, tab, hint, primary, run, preview=None):
        bar = ttk.Frame(tab, style="Card.TFrame")
        bar.pack(fill="x", pady=(10, 0))
        panel = ttk.Frame(tab, style="Card.TFrame")

        def toggle():
            if panel.winfo_manager():
                panel.pack_forget()
                more.configure(text="Opciones avanzadas")
            else:
                panel.pack(fill="x", before=bar, pady=(4, 0))
                more.configure(text="Ocultar opciones")

        more = ttk.Button(bar, text="Opciones avanzadas", command=toggle)
        more.pack(side="left")
        button = ttk.Button(bar, text=primary, style="Primary.TButton", command=run)
        button.pack(side="right")
        self.primary_buttons.append(button)
        preview_button = None
        if preview:
            preview_button = ttk.Button(bar, text="Vista previa", command=preview)
            preview_button.pack(side="right", padx=(0, 8))
            self.primary_buttons.append(preview_button)
        feedback = ttk.Label(tab, text=hint, style="Hint.TLabel", wraplength=640)
        feedback.pack(fill="x", pady=(6, 0))
        return {"feedback": feedback, "run": button, "preview": preview_button, "panel": panel}

    def flow_form(self, tab, title):
        ttk.Label(tab, text=title, style="Title.TLabel").pack(anchor="w", pady=(0, 6))
        form = ttk.Frame(tab, style="Card.TFrame")
        form.pack(fill="x")
        return form

    def build_symbols(self):
        form = self.flow_form(self.symbol_tab, "Generar una biblioteca de símbolos")
        self.symbol_mode = tk.StringVar(value="excel")
        for column, (label, value) in enumerate((("Desde Excel", "excel"), ("Rellenar tabla", "manual"))):
            ttk.Radiobutton(form, text=label, value=value, variable=self.symbol_mode,
                            command=self.switch_symbol_mode).grid(row=0, column=column, sticky="w", padx=(0, 10))
        self.excel_panel = ttk.Frame(self.symbol_tab, style="Card.TFrame")
        self.excel_panel.pack(fill="x")
        self.symbol_input, self.browse_excel = self.path_row(
            self.excel_panel, 0, "Excel de componentes", XLSX, key="carpeta_excel"
        )
        ttk.Label(self.excel_panel, text="Hoja de Excel", style="Card.TLabel").grid(row=1, column=0, sticky="w")
        self.symbol_sheet = tk.StringVar(value="Components")
        self.sheets = ttk.Combobox(self.excel_panel, textvariable=self.symbol_sheet, state="readonly")
        self.sheets.grid(row=1, column=1, sticky="ew", pady=4)
        self.symbol_output, _ = self.path_row(self.excel_panel, 2, "Biblioteca de salida", SYMBOL, save=True)

        self.manual_panel = ttk.Frame(self.symbol_tab, style="Card.TFrame")
        self.table = ComponentTable(self.manual_panel, self.schedule_validation)
        self.table.pack(fill="x")
        path_form = ttk.Frame(self.manual_panel, style="Card.TFrame")
        path_form.pack(fill="x", pady=(5, 0))
        path_form.columnconfigure(1, weight=1)
        self.manual_name = tk.StringVar()
        documents = Path.home() / "Documents"
        self.manual_dir = tk.StringVar(value=str(documents if documents.is_dir() else Path.home()))
        ttk.Label(path_form, text="Nombre de la biblioteca", style="Card.TLabel").grid(
            row=0, column=0, sticky="w", padx=(0, 12), pady=4
        )
        ttk.Entry(path_form, textvariable=self.manual_name).grid(row=0, column=1, sticky="ew")
        ttk.Label(path_form, text=".kicad_sym", style="Hint.TLabel").grid(row=0, column=2)
        ttk.Label(path_form, text="Carpeta de salida", style="Card.TLabel").grid(row=1, column=0, sticky="w")
        ttk.Entry(path_form, textvariable=self.manual_dir).grid(row=1, column=1, sticky="ew")

        def select_folder():
            folder = filedialog.askdirectory(parent=self, initialdir=self.manual_dir.get(), mustexist=True)
            if folder:
                self.manual_dir.set(folder)

        ttk.Button(path_form, text="Examinar…", command=select_folder).grid(row=1, column=2, padx=(8, 0))
        self.symbols = self.flow_controls(
            self.symbol_tab, "Selecciona un Excel de componentes.", "Generar biblioteca",
            self.start_symbols, lambda: self.start_symbols(True),
        )
        panel = self.symbols["panel"]
        self.symbol_source, _ = self.path_row(panel, 0, "Origen para una copia", SYMBOL)
        self.symbol_report, _ = self.path_row(panel, 1, "Informe de cambios", CSV, save=True)
        self.symbols.update(browse=self.browse_excel, watch=(
            self.symbol_input, self.symbol_sheet, self.symbol_output, self.symbol_source,
            self.symbol_report, self.manual_name, self.manual_dir
        ))

    def switch_symbol_mode(self):
        manual = self.symbol_mode.get() == "manual"
        before, after = ((self.excel_panel, self.manual_panel) if manual
                         else (self.manual_panel, self.excel_panel))
        after.pack(fill="x", before=before)
        before.pack_forget()
        self.symbols["browse"] = self.table.add_row if manual else self.browse_excel
        self.schedule_validation()

    def manual_output(self):
        name = self.manual_name.get().strip()
        if name.casefold().endswith(".kicad_sym"):
            name = name[:-10]
        name = safe_name(name)
        raw_folder = self.manual_dir.get().strip()
        if not raw_folder or not (folder := Path(raw_folder).expanduser().resolve()).is_dir():
            raise ValueError("Selecciona una carpeta de salida existente.")
        return str(folder / (name + ".kicad_sym"))

    def manual_rows(self):
        rows = [row for row in self.table.rows() if row]
        if not rows:
            raise ValueError("Añade al menos un componente a la tabla.")
        seen = set()
        for index, row in enumerate(rows, start=1):
            name = row.get("SymbolName", "")
            if not name or any(ch in name for ch in ':\n"'):
                raise ValueError(f"Fila {index}: introduce un SymbolName válido.")
            if name in seen:
                raise ValueError(f"Fila {index}: SymbolName repetido ({name}).")
            seen.add(name)
        return rows

    def build_bom(self):
        form = self.flow_form(self.bom_tab, "Convertir una BOM de KiCad a Excel MPS")
        self.bom_input, browse = self.path_row(form, 0, "BOM de KiCad", CSV, key="carpeta_bom")
        ttk.Label(form, text="Plantilla BOM guardada", style="Card.TLabel").grid(
            row=1, column=0, sticky="w", padx=(0, 12), pady=4
        )
        self.bom_template = tk.StringVar()
        self.template_select = ttk.Combobox(form, state="readonly", textvariable=self.bom_template)
        self.template_select.grid(row=1, column=1, sticky="ew", pady=4)
        ttk.Button(form, text="Importar plantilla…", command=self.import_template).grid(
            row=1, column=2, padx=(8, 0), sticky="ew"
        )
        self.bom_output, _ = self.path_row(form, 2, "Excel de salida", XLSX, save=True)
        self.bom = self.flow_controls(
            self.bom_tab, "Selecciona el CSV exportado desde KiCad.", "Convertir a MPS", self.start_bom
        )
        panel = self.bom["panel"]
        ttk.Label(panel, text="Hoja de la plantilla", style="Card.TLabel").grid(
            row=0, column=0, sticky="w", padx=(0, 12)
        )
        self.bom_sheet = tk.StringVar()
        ttk.Entry(panel, textvariable=self.bom_sheet).grid(row=0, column=1, sticky="ew")
        panel.columnconfigure(1, weight=1)
        ttk.Label(panel, text="Vacío para detectar la hoja automáticamente.", style="Hint.TLabel").grid(
            row=1, column=1, sticky="w", pady=(4, 0)
        )
        self.bom.update(browse=browse, watch=(self.bom_input, self.bom_template, self.bom_output, self.bom_sheet))

    def refresh_templates(self, selected):
        self.templates = stored_templates()
        if self.legacy_template and self.legacy_template not in self.templates.values():
            self.templates["Plantilla anterior"] = self.legacy_template
        self.template_select.configure(values=tuple(self.templates))
        self.bom_template.set(selected if selected in self.templates else DEFAULT_TEMPLATE)

    def import_template(self):
        filename = filedialog.askopenfilename(parent=self, filetypes=[EXCEL])
        if not filename:
            return
        path = Path(filename)
        name = simpledialog.askstring("Guardar plantilla BOM", "Nombre para el selector",
                                      initialvalue=path.stem, parent=self)
        if name is None:
            return
        try:
            key = store_template(path, name)
        except (ValueError, OSError, KeyError, ET.ParseError, BadZipFile) as error:
            messagebox.showerror("No se pudo guardar la plantilla", str(error), parent=self)
            return
        self.refresh_templates(key)

    def suggest_symbols(self, *_):
        try:
            path = get_path(self.symbol_input.get(), (".xlsx",), "el Excel", True)
        except (ValueError, OSError):
            return
        if self.symbol_output.get() in ("", self.last_symbol_suggestion):
            self.last_symbol_suggestion = str(path.with_name(path.stem + "_Symbols.kicad_sym"))
            self.symbol_output.set(self.last_symbol_suggestion)

    def suggest_bom(self, *_):
        try:
            path = get_path(self.bom_input.get(), (".csv",), "el CSV", True)
        except (ValueError, OSError):
            return
        if self.bom_output.get() in ("", self.last_bom_suggestion):
            self.last_bom_suggestion = str(next_bom_output(path))
            self.bom_output.set(self.last_bom_suggestion)

    def schedule_validation(self, *_):
        if self.pending_validation is not None:
            self.after_cancel(self.pending_validation)
        self.pending_validation = self.after(180, self.validate)

    def validate(self):
        self.pending_validation = None
        self.check_flow(self.symbols, self.check_symbols)
        self.check_flow(self.bom, self.check_bom)

    def check_flow(self, flow, check):
        try:
            hint, preview_only = check()
            style = "Hint.TLabel"
        except (KeyError, ET.ParseError, BadZipFile):
            hint, style, preview_only = "El archivo Excel no se puede leer como .xlsx.", "Invalid.TLabel", False
        except (ValueError, OSError, csv.Error) as error:
            hint, style, preview_only = str(error), "Invalid.TLabel", False
        flow["feedback"].configure(text=hint, style=style)
        available = self.worker is None and style == "Hint.TLabel"
        flow["run"].configure(state="normal" if available and not preview_only else "disabled")
        if flow["preview"]:
            flow["preview"].configure(state="normal" if available else "disabled")

    def check_symbols(self):
        manual = self.symbol_mode.get() == "manual"
        if manual:
            count = len(self.manual_rows())
        else:
            path = get_path(self.symbol_input.get(), (".xlsx",), "el Excel de componentes", True)
            self.load_sheets(path)
        _, target = self.symbol_args(preview=True)
        hint = ("Se completarán campos vacíos. KiCad conserva el dibujo y los pines existentes."
                if target.is_file() else "Los símbolos nuevos se crean con metadatos. El dibujo y los pines se añaden en KiCad.")
        if manual:
            hint = f"Filas para generar: {count}. {hint}"
        try:
            self.symbol_args(preview=False)
        except (ValueError, OSError) as error:
            return f"{error} Puedes ejecutar la vista previa.", True
        return hint, False

    def load_sheets(self, path):
        key = str(path), path.stat().st_mtime_ns
        if key != self.last_excel:
            names = workbook_sheets(path)
            if not names:
                raise ValueError("El Excel no contiene hojas.")
            self.sheets.configure(values=names)
            if self.symbol_sheet.get() not in names:
                self.symbol_sheet.set("Components" if "Components" in names else names[0])
            self.last_excel = key

    def check_bom(self):
        source = get_path(self.bom_input.get(), (".csv",), "la BOM CSV de KiCad", True)
        stamp = source.stat()
        key = source, stamp.st_mtime_ns, stamp.st_size
        if self.cached_bom is None or self.cached_bom[0] != key:
            self.cached_bom = key, csv_summary(source)
        count, has_dnp = self.cached_bom[1]
        self.bom_args()
        suffix = "" if has_dnp else " El CSV carece de DNP o NoMounted. El conversor usará «No»."
        return f"{count} filas en el CSV. Se generará un archivo nuevo con la plantilla MPS.{suffix}", False

    def symbol_args(self, preview):
        manual = self.symbol_mode.get() == "manual"
        target = self.manual_output() if manual else self.symbol_output.get()
        return symbol_command(
            self.symbol_input.get(), target, self.symbol_sheet.get(),
            self.symbol_source.get(), self.symbol_report.get(), preview, manual=manual
        )

    def bom_args(self):
        template = self.templates.get(self.bom_template.get())
        return bom_command(
            self.bom_input.get(), str(template) if template else "", self.bom_output.get(), self.bom_sheet.get()
        )

    def run_active(self):
        self.active_flow()["run"].invoke()

    def start_symbols(self, preview=False):
        if self.worker:
            return
        try:
            manual = self.symbol_mode.get() == "manual"
            self.table.commit_cell()
            stdin = json.dumps(self.manual_rows()).encode("utf-8") if manual else None
            command, path = self.symbol_args(preview)
            if not preview and path.exists() and not messagebox.askyesno(
                "Actualizar biblioteca",
                f"¿Actualizar {path.name}? Si hay cambios se guardará antes una copia .bak.",
                parent=self,
            ):
                return
            if preview and not self.log_visible:
                self.toggle_details()
            self.start(command, None if preview else path, "Vista previa" if preview else "Biblioteca", stdin=stdin)
        except (ValueError, OSError) as error:
            self.status.set(str(error))

    def start_bom(self):
        if self.worker:
            return
        try:
            self.check_bom()
            command, path = self.bom_args()
            self.preferences["plantilla_bom"] = self.bom_template.get()
            self.start(command, path, "BOM MPS", locale.getpreferredencoding(False))
        except (ValueError, OSError, csv.Error) as error:
            self.status.set(str(error))

    def toggle_details(self):
        if self.log_visible:
            self.log.pack_forget()
        else:
            self.log.pack(fill="both", expand=True, pady=(1, 0))
        self.log_visible = not self.log_visible
        self.details_button.configure(text="Ocultar registro" if self.log_visible else "Mostrar registro")

    def write_log(self, content, clear=False):
        self.log.configure(state="normal")
        if clear:
            self.log.delete("1.0", "end")
        self.log.insert("end", content)
        self.log.see("end")
        self.log.configure(state="disabled")

    def start(self, command, output, title, encoding="utf-8", stdin=None):
        self.status.set(f"{title} en curso…")
        self.summary = ""
        self.write_log(f"{title}\n", clear=True)
        self.set_output(None)
        self.progress.pack(fill="x", pady=(6, 0), before=self.details_button)
        self.progress.start(15)
        for button in self.primary_buttons:
            button.configure(state="disabled")
        self.worker = threading.Thread(target=self.run_job, args=(command, output, encoding, stdin), daemon=True)
        self.worker.start()
        self.after(60, self.poll_jobs)

    def run_job(self, command, output, encoding, stdin=None):
        try:
            with tempfile.TemporaryFile() as input_file:
                if stdin is not None:
                    input_file.write(stdin)
                    input_file.seek(0)
                self.execute_job(command, output, encoding, input_file)
        except (OSError, ValueError) as error:
            self.jobs.put(("error", str(error)))

    def execute_job(self, command, output, encoding, input_file):
        with subprocess.Popen(
            command, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True,
            encoding=encoding, errors="replace", stdin=input_file,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        ) as process:
            for line in process.stdout:
                self.jobs.put(("log", line))
            code = process.wait()
        if code:
            self.jobs.put(("error", f"La operación devolvió el código {code}."))
        elif output and not output.is_file():
            self.jobs.put(("error", "La operación terminó sin crear el archivo de salida."))
        else:
            self.jobs.put(("done", output))

    def poll_jobs(self):
        for _ in range(250):
            try:
                kind, payload = self.jobs.get_nowait()
            except queue.Empty:
                break
            if kind == "log":
                self.write_log(payload)
                if payload.startswith("RESUMEN: "):
                    self.summary = (payload.strip()[9:].replace("CREATED=", "Nuevos: ")
                                    .replace("COMPLETED=", "Completados: ").replace("UNCHANGED=", "Sin cambios: "))
                continue
            self.worker = None
            self.progress.stop()
            self.progress.pack_forget()
            if kind == "error":
                self.status.set("Error. Consulta el registro.")
                self.write_log(payload + "\n")
                if not self.log_visible:
                    self.toggle_details()
            else:
                self.status.set(self.summary or (f"Guardado: {payload.name}" if payload else "Completado"))
                self.set_output(payload)
                if payload and payload.suffix.lower() == ".xlsx":
                    if str(payload) == self.last_bom_suggestion:
                        self.suggest_bom()
            self.schedule_validation()
            return
        self.after(60, self.poll_jobs)

    def set_output(self, path):
        self.last_output = path
        self.open_folder.configure(state="normal" if path else "disabled")
        self.open_file.configure(state="normal" if path and path.suffix == ".xlsx" else "disabled")

    def open_result(self, folder):
        if not self.last_output:
            return
        path = self.last_output.parent if folder else self.last_output
        try:
            if os.name == "nt":
                os.startfile(str(path))
            else:
                subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", str(path)])
        except OSError as error:
            messagebox.showerror("No se puede abrir el resultado", str(error), parent=self)

    def close_window(self):
        if self.worker:
            messagebox.showinfo("Operación en curso", "Espera a que termine antes de cerrar.", parent=self)
            return
        self.preferences["pestana"] = self.notebook.index("current")
        self.preferences["plantilla_bom"] = self.bom_template.get()
        try:
            atomic_write(SETTINGS, json.dumps(self.preferences, ensure_ascii=False))
        except OSError:
            pass
        self.destroy()


if __name__ == "__main__":
    App().mainloop()
