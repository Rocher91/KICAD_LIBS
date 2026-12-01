"""Tabla de entrada manual para el generador de símbolos."""
import csv
from io import StringIO
import tkinter as tk
from tkinter import messagebox, ttk

from kicad_excel_to_metadata_symbols import DEFAULT_CUSTOM

COLUMNS = ("SymbolName", "Value", "Description", "Footprint", "Manufacturer",
           "Manufacturer Part Number", "Package", "Reference", "Datasheet",
           *(k for k in DEFAULT_CUSTOM if k not in {"Manufacturer", "Manufacturer Part Number", "Package"}))
DEFAULT_COLUMNS = COLUMNS[:7]


class ComponentTable(ttk.Frame):
    def __init__(self, parent, changed):
        super().__init__(parent, style="Card.TFrame")
        self.changed = changed
        self.visible = DEFAULT_COLUMNS
        self.editor = None
        bar = ttk.Frame(self, style="Card.TFrame")
        bar.pack(fill="x", pady=(1, 4))
        for label, action in (
            ("Añadir fila", self.add_row), ("Editar fila…", self.edit_selection),
            ("Quitar filas", self.remove_rows), ("Pegar desde Excel", self.paste),
            ("Columnas…", self.configure_columns)
        ):
            ttk.Button(bar, text=label, command=action).pack(side="left", padx=(0, 5))
        grid = ttk.Frame(self)
        grid.pack(fill="x")
        grid.columnconfigure(0, weight=1)
        self.tree = ttk.Treeview(grid, columns=COLUMNS, show="headings", height=5)
        self.tree.grid(row=0, column=0, sticky="nsew")
        for orient, command, pos in (
            ("horizontal", self.tree.xview, (1, 0)), ("vertical", self.tree.yview, (0, 1))
        ):
            scrollbar = ttk.Scrollbar(grid, orient=orient, command=command)
            scrollbar.grid(row=pos[0], column=pos[1], sticky="ew" if orient == "horizontal" else "ns")
            self.tree.configure(**{f"{'x' if orient == 'horizontal' else 'y'}scrollcommand": scrollbar.set})
        for column in COLUMNS:
            self.tree.heading(column, text=column)
            self.tree.column(column, width=160 if len(column) > 16 else 125, minwidth=75, stretch=False)
        self.tree.configure(displaycolumns=self.visible)
        self.tree.bind("<Double-1>", self.edit_cell)
        self.tree.bind("<Return>", lambda _: self.edit_selection())
        self.tree.bind("<Control-v>", lambda _: self.paste())
        self.tree.bind("<Delete>", lambda _: self.remove_rows())

    def add_row(self):
        self.row_dialog(None)

    def edit_selection(self):
        selected = self.tree.selection()
        if selected:
            self.row_dialog(selected[0])

    def row_dialog(self, row):
        self.commit_cell()
        dialog = tk.Toplevel(self)
        dialog.title("Editar componente" if row else "Añadir componente")
        dialog.transient(self.winfo_toplevel())
        dialog.columnconfigure(1, weight=1)
        entries = {}
        for index, key in enumerate(self.visible):
            ttk.Label(dialog, text=key).grid(row=index, column=0, sticky="w", padx=10, pady=3)
            entry = ttk.Entry(dialog, width=50)
            entry.grid(row=index, column=1, sticky="ew", padx=(0, 10), pady=3)
            if row:
                entry.insert(0, self.tree.set(row, key))
            entries[key] = entry

        def save():
            name = entries["SymbolName"].get().strip()
            if not name:
                entries["SymbolName"].focus_set()
                return
            item = row or self.tree.insert("", "end", values=[""] * len(COLUMNS))
            for key, entry in entries.items():
                self.tree.set(item, key, entry.get().strip())
            self.tree.selection_set(item)
            self.tree.see(item)
            dialog.destroy()
            self.changed()

        ttk.Button(dialog, text="Guardar fila", command=save, style="Primary.TButton").grid(
            row=len(entries), column=1, sticky="e", padx=10, pady=8
        )
        dialog.bind("<Return>", lambda _: save())
        dialog.bind("<Escape>", lambda _: dialog.destroy())
        dialog.grab_set()
        entries["SymbolName"].focus_set()

    def edit_cell(self, event):
        row = self.tree.identify_row(event.y)
        if not row or self.tree.identify_region(event.x, event.y) != "cell":
            return
        self.commit_cell()
        column = self.tree.identify_column(event.x)
        x, y, width, height = self.tree.bbox(row, column)
        key = self.visible[int(column[1:]) - 1]
        entry = ttk.Entry(self.tree)
        self.editor = entry, row, key
        entry.insert(0, self.tree.set(row, key))
        entry.select_range(0, "end")
        entry.place(x=x, y=y, width=width, height=height)
        entry.focus_set()
        entry.bind("<Return>", lambda _: self.commit_cell())
        entry.bind("<Escape>", lambda _: self.commit_cell(cancel=True))
        entry.bind("<FocusOut>", lambda _: self.commit_cell())
        return "break"

    def commit_cell(self, cancel=False):
        if self.editor is None:
            return
        entry, row, key = self.editor
        self.editor = None
        if not cancel:
            self.tree.set(row, key, entry.get().strip())
        entry.destroy()
        self.changed()

    def remove_rows(self):
        self.commit_cell()
        selected = self.tree.selection()
        if selected:
            self.tree.delete(*selected)
        self.changed()

    def paste(self):
        self.commit_cell()
        try:
            rows = [row for row in csv.reader(StringIO(self.clipboard_get()), delimiter="\t")
                    if any(cell.strip() for cell in row)]
            if not rows:
                return
            headers = tuple(cell.strip().lstrip("\ufeff") for cell in rows[0])
            if "SymbolName" in headers:
                if len([key for key in headers if key]) != len(set(headers) - {""}):
                    raise ValueError("Hay encabezados repetidos en lo copiado.")
                columns = headers
                rows = rows[1:]
            else:
                columns = self.visible
            if any(len(row) > len(columns) for row in rows):
                raise ValueError("Copia también los encabezados o muestra todas las columnas necesarias.")
        except (tk.TclError, csv.Error, ValueError) as error:
            messagebox.showwarning("No se pudo pegar la tabla", str(error), parent=self)
            return
        if "SymbolName" in headers:
            self.set_columns(set(self.visible) | (set(headers) & set(COLUMNS)))
        for row in rows:
            fields = dict(zip(columns, row))
            self.tree.insert("", "end", values=[fields.get(key, "").strip() for key in COLUMNS])
        self.changed()
        return "break"

    def set_columns(self, enabled):
        self.visible = tuple(key for key in COLUMNS if key == "SymbolName" or key in enabled)
        self.tree.configure(displaycolumns=self.visible)
        self.changed()

    def configure_columns(self):
        self.commit_cell()
        dialog = tk.Toplevel(self)
        dialog.title("Columnas de la tabla")
        dialog.transient(self.winfo_toplevel())
        ttk.Label(dialog, text="Las columnas ocultas se conservan y se incluyen al generar.").grid(
            row=0, column=0, columnspan=2, sticky="w", padx=12, pady=8
        )
        flags = {}
        for index, key in enumerate(COLUMNS[1:]):
            flag = tk.BooleanVar(value=key in self.visible)
            flags[key] = flag
            ttk.Checkbutton(dialog, text=key, variable=flag).grid(
                row=1 + index // 2, column=index % 2, sticky="w", padx=12, pady=2
            )

        def apply():
            self.set_columns({key for key, flag in flags.items() if flag.get()})
            dialog.destroy()

        ttk.Button(dialog, text="Aplicar", command=apply).grid(
            row=2 + len(COLUMNS) // 2, column=1, sticky="e", padx=12, pady=8
        )
        dialog.bind("<Escape>", lambda _: dialog.destroy())
        dialog.grab_set()

    def rows(self):
        return [
            {key: value for key in COLUMNS if (value := self.tree.set(row, key).strip())}
            for row in self.tree.get_children()
        ]
