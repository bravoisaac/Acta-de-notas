"""Presentación de la ventana de actas, separada del cruce de datos."""
from pathlib import Path
import tkinter as tk
from tkinter import ttk

from .ui import ACCENT, BG, BORDER, INK, MUTED, WHITE, Icon, MetricCard, Surface, Tooltip

ALL = "Todos los alumnos"
READY = "Notas listas"
MISSING = "Sin coincidencia"
REVIEW = "Necesitan revisión"
COMPLETE = "Ya completadas"
FILTERS = [ALL, READY, MISSING, REVIEW, COMPLETE]

STATUS_LABELS = {
    "Lista para completar": "Lista para guardar",
    "No encontrada": "Sin coincidencia",
    "Conflicto": "Notas diferentes",
    "Nota inválida": "Revisar nota de origen",
    "Sin matrícula": "Falta la matrícula",
    "Nota conservada": "Se conserva la nota actual",
    "Ya completada": "Ya está completada",
}


class WindowUI:
    def _styles(self):
        style = ttk.Style(self)
        style.theme_use("clam")
        self.option_add("*Font", ("Segoe UI", 10))
        style.configure("TFrame", background=BG)
        style.configure("TLabel", background=WHITE, foreground=INK)
        style.configure("TButton", padding=(15, 10), background="#edf2f7", foreground=INK,
                        font=("Segoe UI Semibold", 10), borderwidth=0, focusthickness=2, focuscolor=ACCENT)
        style.map("TButton", background=[("disabled", "#f0f3f6"), ("pressed", "#dae5ee"), ("active", "#e2eaf2")],
                  foreground=[("disabled", "#7b8999")])
        style.configure("Primary.TButton", background=ACCENT, foreground=WHITE)
        style.map("Primary.TButton", background=[("disabled", "#dfe9e6"), ("pressed", "#0d5149"), ("active", "#115e55")],
                  foreground=[("disabled", "#657f78")])
        style.configure("Link.TButton", background=WHITE, foreground=ACCENT, padding=(8, 7))
        style.map("Link.TButton", background=[("active", "#edf7f3"), ("disabled", WHITE)], foreground=[("disabled", "#85978f")])
        style.configure("TEntry", padding=(9, 9), fieldbackground="#f8fafc", bordercolor=BORDER,
                        lightcolor=BORDER, darkcolor=BORDER, foreground=INK, insertcolor=INK)
        style.map("TEntry", bordercolor=[("focus", ACCENT)], lightcolor=[("focus", ACCENT)], darkcolor=[("focus", ACCENT)])
        style.configure("TCheckbutton", background=WHITE, foreground=INK, padding=(0, 5), focusthickness=1, focuscolor=ACCENT)
        style.map("TCheckbutton", background=[("active", WHITE)])
        style.configure("TCombobox", padding=7, fieldbackground=WHITE, background="#eef3f7", foreground=INK,
                        bordercolor=BORDER, arrowcolor=MUTED)
        style.map("TCombobox", fieldbackground=[("readonly", WHITE)], foreground=[("readonly", INK)], selectbackground=[("readonly", WHITE)], selectforeground=[("readonly", INK)])
        style.configure("Treeview", font=("Segoe UI", 10), rowheight=36, background=WHITE,
                        fieldbackground=WHITE, foreground=INK, borderwidth=0, focusthickness=0)
        style.configure("Treeview.Heading", font=("Segoe UI Semibold", 9), background="#f2f6f9", foreground=MUTED,
                        padding=(9, 11), relief="flat", borderwidth=0)
        style.map("Treeview", background=[("selected", "#dceee8")], foreground=[("selected", "#104c45")])
        style.map("Treeview.Heading", background=[("active", "#e8f0f5")])
        style.configure("Horizontal.TProgressbar", troughcolor="#e2ede8", background=ACCENT, borderwidth=0, thickness=4)

    def _label(self, parent, text="", *, fg=INK, bg=WHITE, size=10, bold=False, **kwargs):
        return tk.Label(parent, text=text, bg=bg, fg=fg,
                        font=("Segoe UI Semibold" if bold else "Segoe UI", size), **kwargs)

    def _build(self):
        self.compact_widgets = []
        self._compact = False
        self.table_expanded = False
        self.filter.set(ALL)
        self.columnconfigure(0, weight=1)
        self.rowconfigure(0, weight=1)
        main = tk.Frame(self, bg=BG)
        main.grid(row=0, column=0, sticky="nsew", padx=24, pady=18)
        main.columnconfigure(0, weight=1)
        main.rowconfigure(5, weight=1, minsize=180)

        header = tk.Frame(main, bg=BG)
        header.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        Icon(header, "sheet", size=42, background="#e2f0eb").pack(side="left", padx=(0, 13))
        heading = tk.Frame(header, bg=BG)
        heading.pack(side="left")
        self._label(heading, "Actas de notas", bg=BG, size=22, bold=True).pack(anchor="w")
        subtitle = self._label(heading, "De tus Excel al acta, con cada nota en su lugar.", bg=BG, fg=MUTED, size=10)
        subtitle.pack(anchor="w", pady=(1, 0))
        self._remember_compact(subtitle)
        assurance = tk.Frame(header, bg=BG)
        assurance.pack(side="right", padx=3)
        self._label(assurance, "Tus archivos originales están protegidos", fg=ACCENT, bg=BG, size=9, bold=True).pack(anchor="e")
        copy_hint = self._label(assurance, "El resultado se guarda en una copia", fg=MUTED, bg=BG, size=9)
        copy_hint.pack(anchor="e", pady=(3, 0))
        self._remember_compact(copy_hint)

        stepbar = tk.Frame(main, bg=BG)
        stepbar.grid(row=1, column=0, sticky="ew", pady=(0, 10))
        self.steps = []
        for i, (title, subtitle) in enumerate((("Elige los archivos", "Carpeta de notas y acta"), ("Revisa las coincidencias", "Notas listas y pendientes"), ("Guarda tu acta", "Solo tu documento Excel"))):
            stepbar.columnconfigure(i, weight=1, uniform="steps")
            frame = tk.Frame(stepbar, bg=BG)
            frame.grid(row=0, column=i, sticky="ew")
            badge = tk.Label(frame, text=f"0{i+1}", bg="#e6edf3", fg=MUTED, font=("Segoe UI Semibold", 11), padx=10, pady=7)
            badge.pack(side="left", padx=(0, 9))
            words = tk.Frame(frame, bg=BG)
            words.pack(side="left")
            label = self._label(words, title, bg=BG, bold=True, size=10)
            label.pack(anchor="w")
            step_hint = self._label(words, subtitle, bg=BG, fg=MUTED, size=9)
            step_hint.pack(anchor="w", pady=(2, 0))
            self._remember_compact(step_hint)
            self.steps.append((badge, label))
        self._set_step(0)

        files = tk.Frame(main, bg=BG)
        files.grid(row=2, column=0, sticky="ew")
        files.columnconfigure(0, weight=1, uniform="files")
        files.columnconfigure(1, weight=1, uniform="files")
        self.inputs = []
        self.path_labels = []
        for col, title, hint, variable, command, kind in (
            (0, "Carpeta con las notas", "Los Excel donde buscaremos las notas finales", self.folder, self._choose_folder, "folder"),
            (1, "Acta que quieres completar", "El Excel de alumnos con situaciones pendientes", self.target, self._choose_target, "sheet"),
        ):
            card = Surface(files, padding=12)
            card.grid(row=0, column=col, sticky="nsew", padx=(0, 6) if col == 0 else (6, 0))
            body = card.content
            body.columnconfigure(1, weight=1)
            Icon(body, kind, size=34, background="#edf5f2" if col == 0 else "#edf1fa", color=ACCENT if col == 0 else "#5478b0").grid(row=0, column=0, rowspan=2, padx=(0, 10), sticky="n")
            self._label(body, title, bold=True, size=11).grid(row=0, column=1, sticky="w")
            hint_label = self._label(body, hint, fg=MUTED, size=9)
            hint_label.grid(row=1, column=1, columnspan=2, sticky="w", pady=(2, 7))
            self._remember_compact(hint_label)
            button = ttk.Button(body, text="Elegir carpeta" if col == 0 else "Elegir archivo", command=command, style="Link.TButton")
            button.grid(row=0, column=2, padx=(10, 0), sticky="ne")
            self.inputs.append(button)
            entry = ttk.Entry(body, textvariable=variable, font=("Segoe UI", 9))
            entry.grid(row=2, column=0, columnspan=3, sticky="ew")
            self.inputs.append(entry)
            Tooltip(entry, variable.get)
            label = self._label(body, fg=ACCENT, size=9)
            label.grid(row=3, column=0, columnspan=3, sticky="w", pady=(5, 0))
            self._remember_compact(label)
            self.path_labels.append(label)
        self._update_paths()

        actions = tk.Frame(main, bg=BG)
        actions.grid(row=3, column=0, sticky="ew", pady=9)
        self.analyze_button = ttk.Button(actions, text="Buscar notas", command=self._start_analysis, style="Primary.TButton")
        self.analyze_button.pack(side="left")
        self.options_button = ttk.Button(actions, text="Opciones de búsqueda…", command=self._toggle_options)
        self.options_button.pack(side="left", padx=9)
        self.inputs.append(self.options_button)
        self._label(actions, "Busca por número de matrícula", fg=MUTED, bg=BG, size=9).pack(side="left", padx=8)
        self.warning_button = ttk.Button(actions, text="Avisos (0)", command=self._warnings, state="disabled")
        self.warning_button.pack(side="right")
        self.option_popup = None

        stats = tk.Frame(main, bg=BG)
        stats.grid(row=4, column=0, sticky="ew", pady=(0, 12))
        self.stat_values, self.metrics = [], []
        for col, (title, helper, color, tint, filter_value) in enumerate((
            ("Alumnos en el acta", "Ver todos los alumnos", INK, "#eaf0f7", ALL),
            ("Notas listas", "Ver notas para guardar", "#176c52", "#e7f3ec", READY),
            ("Sin coincidencia", "Ver matrículas pendientes", "#936119", "#fbf2df", MISSING),
            ("Necesitan revisión", "Ver casos para revisar", "#9a4e4e", "#faebeb", REVIEW),
        )):
            stats.columnconfigure(col, weight=1, uniform="metrics")
            card = MetricCard(stats, title, helper, color=color, tint=tint, command=lambda value=filter_value: self._filter_shortcut(value))
            card.grid(row=0, column=col, sticky="ew", padx=(0, 9 if col < 3 else 0))
            self.stat_values.append(card.value)
            self.metrics.append((card, filter_value))

        table = Surface(main, padding=14)
        table.grid(row=5, column=0, sticky="nsew")
        self.table_panel = table
        self.table_overview = (header, stepbar, files, actions, stats)
        content = table.content
        content.columnconfigure(0, weight=1)
        content.rowconfigure(2, weight=1)
        title_row = tk.Frame(content, bg=WHITE)
        title_row.grid(row=0, column=0, sticky="ew", pady=(0, 9))
        self._label(title_row, "Revisión de notas", bold=True, size=13).pack(side="left")
        self.expand_button = ttk.Button(title_row, text="Ampliar tabla", command=self._toggle_table_view)
        self.expand_button.pack(side="right")
        Tooltip(self.expand_button, "Amplía la lista con F11. Vuelve a la vista normal con el mismo botón o con Esc.")
        self.table_summary = self._label(title_row, "Primero, busca las notas de tus alumnos", fg=MUTED, size=9)
        self.table_summary.pack(side="right", padx=(12, 14))

        filters = tk.Frame(content, bg=WHITE)
        filters.grid(row=1, column=0, sticky="ew", pady=(0, 10))
        filters.columnconfigure(1, weight=1)
        self._label(filters, "Buscar alumno", fg=MUTED, size=9).grid(row=0, column=0, padx=(0, 8))
        self.search_entry = ttk.Entry(filters, textvariable=self.search)
        self.search_entry.grid(row=0, column=1, sticky="ew", padx=(0, 14))
        Tooltip(self.search_entry, "Escribe el nombre o el número de matrícula. Atajo: Ctrl + F.")
        self._label(filters, "Mostrar", fg=MUTED, size=9).grid(row=0, column=2, padx=(0, 8))
        self.filter_combo = ttk.Combobox(filters, textvariable=self.filter, values=FILTERS, state="readonly", width=24)
        self.filter_combo.grid(row=0, column=3)
        self.reset_button = ttk.Button(filters, text="Limpiar", command=self._reset_filters, style="Link.TButton")
        self.reset_button.grid(row=0, column=4, padx=(7, 0))

        tree_frame = tk.Frame(content, bg=WHITE)
        tree_frame.grid(row=2, column=0, sticky="nsew")
        tree_frame.columnconfigure(0, weight=1)
        tree_frame.rowconfigure(0, weight=1)
        self.tree = ttk.Treeview(tree_frame, columns=("status", "key", "name", "grade", "source"), show="headings", selectmode="browse", height=3)
        for name, title, width, anchor in (("status", "Estado", 205, "w"), ("key", "Matrícula", 138, "w"),
                                          ("name", "Alumno / alumna", 300, "w"), ("grade", "Nota encontrada", 112, "center"),
                                          ("source", "Archivo de origen", 240, "w")):
            self.tree.heading(name, text=title)
            self.tree.column(name, width=width, minwidth=80, anchor=anchor, stretch=name in ("name", "source"))
        self.tree.tag_configure("ready", foreground="#1b6b50")
        self.tree.tag_configure("missing", foreground="#946220")
        self.tree.tag_configure("issue", foreground="#a34a4a")
        self.tree.tag_configure("odd", background="#f8fafc")
        self.tree.grid(row=0, column=0, sticky="nsew")
        vertical = ttk.Scrollbar(tree_frame, orient="vertical", command=self.tree.yview)
        vertical.grid(row=0, column=1, sticky="ns")
        horizontal = ttk.Scrollbar(tree_frame, orient="horizontal", command=self.tree.xview)
        horizontal.grid(row=1, column=0, sticky="ew")
        self.table_scrollbars = (vertical, horizontal)
        self.tree.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        self.tree.bind("<<TreeviewSelect>>", self._select_row)

        self.empty = tk.Frame(tree_frame, bg=WHITE)
        self.empty_body = tk.Frame(self.empty, bg=WHITE)
        self.empty_body.place(relx=0.5, rely=0.5, anchor="center")
        Icon(self.empty_body, "search", size=36, background=WHITE, color="#8da99e").pack(pady=(0, 4))
        self.empty_title = self._label(self.empty_body, "Tus notas aparecerán aquí", bold=True, size=12)
        self.empty_title.pack()
        self.empty_text = self._label(self.empty_body, "Elige tus archivos y pulsa Buscar notas para comenzar.", fg=MUTED, size=10, wraplength=540, justify="center")
        self.empty_text.pack(pady=(5, 0))
        self._show_empty("initial")

        self.row_count = self._label(content, "Selecciona una fila para conocer el origen de su nota.", fg=MUTED, size=9, anchor="w")
        self.row_count.grid(row=3, column=0, sticky="ew", pady=(7, 5))
        detail_frame = tk.Frame(content, bg="#f1f6f4")
        detail_frame.grid(row=4, column=0, sticky="ew")
        self.detail = tk.Text(detail_frame, height=2, wrap="word", bg="#f1f6f4", fg=MUTED, relief="flat",
                              font=("Segoe UI", 9), padx=11, pady=8, state="disabled")
        scroll = ttk.Scrollbar(detail_frame, command=self.detail.yview)
        scroll.pack(side="right", fill="y")
        self.detail.configure(yscrollcommand=scroll.set)
        self.detail.pack(fill="x")
        self._set_detail("Podrás comprobar qué nota se guardará y de qué archivo proviene antes de generar el acta.")

        footer = tk.Frame(main, bg=BG)
        footer.grid(row=6, column=0, sticky="ew", pady=(12, 0))
        footer.columnconfigure(0, weight=1)
        feedback = tk.Frame(footer, bg=BG)
        feedback.grid(row=0, column=0, sticky="ew", padx=(0, 16))
        self.guide = self._label(feedback, "Todo listo para comenzar", fg=ACCENT, bg=BG, bold=True, size=10, anchor="w")
        self.guide.pack(fill="x")
        self.status_label = self._label(feedback, textvariable=self.status, fg=MUTED, bg=BG, size=9, anchor="w", justify="left", wraplength=640)
        self.status_label.pack(fill="x", pady=(3, 0))
        self.progress = ttk.Progressbar(feedback, mode="indeterminate", length=150, maximum=100)
        self.progress.pack(fill="x", pady=(6, 0))
        self.progress.pack_forget()
        self.open_button = ttk.Button(footer, text="Abrir resultado", command=self._open_output, state="disabled")
        self.open_button.grid(row=0, column=1, padx=(0, 9))
        self.save_button = ttk.Button(footer, text="Guardar acta como…", command=self._save, style="Primary.TButton", state="disabled")
        self.save_button.grid(row=0, column=2)
        feedback.bind("<Configure>", lambda e: self.status_label.configure(wraplength=max(180, e.width)))
        self.bind("<Control-f>", self._focus_search)
        self.bind("<F11>", self._toggle_table_view)
        self.bind("<Escape>", self._restore_table_view)
        self.bind("<Configure>", self._apply_density, add=True)

    def _toggle_table_view(self, _event=None):
        self.table_expanded = not self.table_expanded
        for section in self.table_overview:
            section.grid_remove() if self.table_expanded else section.grid()
        self.expand_button.configure(text="Volver a vista normal" if self.table_expanded else "Ampliar tabla")
        self.expand_button.focus_set()
        return "break"

    def _restore_table_view(self, _event=None):
        if self.table_expanded:
            return self._toggle_table_view()

    def _remember_compact(self, widget):
        manager = widget.winfo_manager()
        info = widget.pack_info() if manager == "pack" else widget.grid_info()
        self.compact_widgets.append((widget, manager, info))

    def _apply_density(self, event=None):
        if event is not None and event.widget is not self:
            return
        compact = self.winfo_height() < 840
        if compact == self._compact:
            return
        self._compact = compact
        for widget, manager, info in self.compact_widgets:
            if compact:
                widget.pack_forget() if manager == "pack" else widget.grid_remove()
            elif manager == "pack":
                widget.pack(**info)
            else:
                widget.grid(**info)

    def _set_step(self, current):
        for index, (badge, label) in enumerate(self.steps):
            active, done = index == current, index < current
            badge.configure(bg=ACCENT if active else "#e0eee7" if done else "#e6edf3",
                            fg=WHITE if active else ACCENT if done else MUTED,
                            text="✓" if done else f"0{index+1}")
            label.configure(fg=ACCENT if active else INK if done else MUTED)

    def _update_paths(self):
        for label, variable, kind in zip(self.path_labels, (self.folder, self.target), ("folder", "target")):
            path = Path(variable.get().strip())
            present = path.is_dir() if kind == "folder" else path.is_file() and path.suffix.lower() == ".xlsx"
            label.configure(text=("Carpeta seleccionada · Excel .xls y .xlsx" if kind == "folder" else "Archivo seleccionado · Se creará una copia")
                            if variable.get().strip() and present else ("Elige una carpeta para comenzar" if kind == "folder" else "Selecciona un archivo Excel .xlsx"),
                            fg=ACCENT if variable.get().strip() and present else MUTED)

    def _show_empty(self, mode):
        labels = {
            "initial": ("Tus notas aparecerán aquí", "Elige tus archivos y pulsa Buscar notas para comenzar."),
            "loading": ("Estamos buscando las notas", "Puedes esperar aquí. El resultado aparecerá al terminar."),
            "no_results": ("No hay alumnos con ese filtro", "Prueba otro nombre o matrícula, o pulsa Limpiar para ver todos los alumnos."),
            "error": ("Revisemos los archivos", "Comprueba la carpeta y el acta seleccionadas y vuelve a buscar las notas."),
        }
        if mode is None:
            self.empty.place_forget()
            self.tree.grid()
            for scroll in self.table_scrollbars:
                scroll.grid()
            return
        title, text = labels[mode]
        self.empty_title.configure(text=title)
        self.empty_text.configure(text=text)
        self.tree.grid_remove()
        for scroll in self.table_scrollbars:
            scroll.grid_remove()
        self.empty.place(x=0, y=0, relwidth=1, relheight=1)
        self.empty.lift()

    def _filter_shortcut(self, value):
        if self.analysis and not self.busy:
            self.search.set("")
            self.filter.set(value)

    def _reset_filters(self):
        self.search.set("")
        self.filter.set(ALL)

    def _focus_search(self, _event=None):
        self.search_entry.focus_set()
        self.search_entry.selection_range(0, "end")
        return "break"

    def _toggle_options(self):
        if self.option_popup:
            self.option_popup.deiconify()
            self.option_popup.lift()
            return
        popup = tk.Toplevel(self)
        self.option_popup = popup
        popup.title("Opciones de búsqueda")
        popup.configure(bg=WHITE)
        popup.geometry(f"620x440+{self.winfo_rootx()+100}+{self.winfo_rooty()+100}")
        popup.resizable(False, False)
        popup.transient(self)
        popup.protocol("WM_DELETE_WINDOW", popup.withdraw)
        popup.bind("<Escape>", lambda _: popup.withdraw())
        body = tk.Frame(popup, bg=WHITE, padx=24, pady=20)
        body.pack(fill="both", expand=True)
        self._label(body, "¿Cómo quieres buscar y completar?", bold=True, size=15).pack(anchor="w", pady=(0, 14))
        for title, text, variable in (
            ("Buscar también dentro de subcarpetas", "Incluye los Excel de las carpetas que hay dentro de la seleccionada.", self.recursive),
            ("Convertir las fórmulas en notas fijas", "Las notas encontradas se escriben como números. Si no hay una nota válida,\nla fórmula se elimina y la celda queda en blanco.", self.replace),
            ("Reemplazar las notas escritas a mano", "Desactivado: las notas que ya escribiste se conservarán.", self.overwrite),
        ):
            box = ttk.Checkbutton(body, text=title, variable=variable)
            box.pack(anchor="w")
            self.inputs.append(box)
            self._label(body, text, fg=MUTED, size=9, justify="left", wraplength=510).pack(anchor="w", padx=22, pady=(0, 10))
        self._label(body, "Escala de notas: 1 a 7. Los archivos originales no se modifican.", fg=ACCENT, size=9).pack(anchor="w", pady=(0, 9))
        ttk.Button(body, text="Listo", command=popup.withdraw, style="Primary.TButton").pack(anchor="e")
