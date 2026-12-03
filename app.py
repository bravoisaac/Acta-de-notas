"""Aplicación portátil de escritorio para completar notas de egreso."""
from __future__ import annotations

from decimal import Decimal
import json
import os
from pathlib import Path
from queue import Empty, Queue
import sys
from threading import Thread
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from actas.excel import column_name
from actas.export import export_analysis
from actas.matching import Analysis, Options, analyze
from actas.ui import BG, ACCENT
from actas.window import WindowUI, ALL, READY, MISSING, REVIEW, COMPLETE, STATUS_LABELS

BASE = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).parent
CONFIG = BASE / "config.json"

if not getattr(sys, "frozen", False) and (BASE / "runtime/tcl/tcl8.6/init.tcl").is_file():
    os.environ["TCL_LIBRARY"] = str(BASE / "runtime/tcl/tcl8.6")
    os.environ["TK_LIBRARY"] = str(BASE / "runtime/tcl/tk8.6")


def display_grade(value: Decimal | None) -> str:
    return str(value).replace(".", ",") if value is not None else "—"


class ActasApp(WindowUI, tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Actas de notas · Asistente")
        width = min(1280, self.winfo_screenwidth() - 80)
        height = min(900, self.winfo_screenheight() - 100)
        self.geometry(f"{max(1000, width)}x{max(740, height)}")
        self.minsize(1000, 740)
        self.configure(bg=BG)
        self.analysis: Analysis | None = None
        self.output: Path | None = None
        self.busy = False
        self.events: Queue = Queue()
        self.folder = tk.StringVar()
        self.target = tk.StringVar()
        self.recursive = tk.BooleanVar(value=False)
        self.replace = tk.BooleanVar(value=True)
        self.overwrite = tk.BooleanVar(value=False)
        self.search = tk.StringVar()
        self.filter = tk.StringVar(value="Todos")
        self.status = tk.StringVar(value="Elige tus archivos y pulsa Buscar notas para comenzar.")
        self._load_config()
        self._styles()
        self._build()
        for variable in (self.folder, self.target, self.recursive, self.replace, self.overwrite):
            variable.trace_add("write", self._invalidate)
        self.search.trace_add("write", lambda *_: self._filter_rows())
        self.filter.trace_add("write", lambda *_: self._filter_rows())
        self.after(100, self._poll)
    def _load_config(self):
        try:
            config = json.loads(CONFIG.read_text(encoding="utf-8"))
            if not isinstance(config, dict):
                return
            self.folder.set(config.get("folder", ""))
            self.target.set(config.get("target", ""))
        except (OSError, ValueError, TypeError):
            pass

    def _save_config(self):
        try:
            CONFIG.write_text(json.dumps({"folder": self.folder.get(), "target": self.target.get()}, ensure_ascii=False, indent=2), encoding="utf-8")
        except OSError:
            pass  # La app también funciona desde una carpeta de solo lectura.

    def _choose_folder(self):
        selected = filedialog.askdirectory(title="Carpeta que contiene los Excel con notas", initialdir=self.folder.get() or str(Path.home() / "Downloads"))
        if selected:
            self.folder.set(selected)

    def _choose_target(self):
        selected = filedialog.askopenfilename(title="Archivo de alumnos pendientes", filetypes=[("Libro Excel", "*.xlsx")], initialdir=self.folder.get() or str(Path.home() / "Downloads"))
        if selected:
            self.target.set(selected)

    def _invalidate(self, *_):
        self.analysis = None
        self.output = None
        self.save_button.configure(state="disabled")
        self.open_button.configure(state="disabled")
        self.warning_button.configure(state="disabled", text="Avisos (0)")
        self.tree.delete(*self.tree.get_children())
        self._update_paths()
        self._set_step(0)
        self._show_empty("initial")
        self.table_summary.configure(text="Vuelve a buscar después de cambiar los archivos o las opciones")
        self.guide.configure(text="Listo para buscar las notas", fg=ACCENT)
        for card, _filter in self.metrics:
            card.set_active(False)
        for value in self.stat_values:
            value.configure(text="—")
        self.row_count.configure(text="Selecciona una fila para conocer el origen de su nota.")
        self.status.set("Pulsa Buscar notas para revisar las coincidencias de estos archivos.")
        self._set_detail("Podrás revisar cada nota antes de guardar una copia del acta.")

    def _set_busy(self, busy: bool):
        self.busy = busy
        for widget in self.inputs + [self.analyze_button]:
            widget.configure(state="disabled" if busy else "normal")
        self.save_button.configure(state="normal" if self.analysis and not busy else "disabled")
        self.open_button.configure(state="normal" if self.output and not busy else "disabled")
        if busy:
            self.analyze_button.configure(text="Buscando…" if not self.analysis else "Buscar notas")
            self.save_button.configure(text="Guardando…" if self.analysis else "Guardar acta como…")
            self.configure(cursor="watch")
            self.progress.pack(fill="x", pady=(6, 0))
            self.progress.start(12)
        else:
            self.analyze_button.configure(text="Volver a buscar" if self.analysis else "Buscar notas")
            self.save_button.configure(text="Guardar acta como…")
            self.configure(cursor="")
            self.progress.stop()
            self.progress.pack_forget()

    def _run(self, operation, kind):
        def worker():
            try:
                self.events.put((kind, operation()))
            except Exception as exc:
                self.events.put(("error", str(exc)))
        self._set_busy(True)
        Thread(target=worker, daemon=True).start()

    def _start_analysis(self):
        if self.busy:
            return
        self._invalidate()
        folder, target = Path(self.folder.get().strip()), Path(self.target.get().strip())
        options = Options(self.recursive.get(), self.replace.get(), self.overwrite.get())
        self.status.set("Leyendo los archivos y buscando las notas por matrícula…")
        self.guide.configure(text="Estamos buscando las notas de tus alumnos", fg=ACCENT)
        self._show_empty("loading")
        self._reset_filters()
        self._save_config()
        self._run(lambda: analyze(folder, target, options, lambda msg: self.events.put(("progress", msg))), "analyzed")

    def _poll(self):
        try:
            while True:
                kind, payload = self.events.get_nowait()
                if kind == "progress":
                    self.status.set(payload)
                elif kind == "error":
                    self._set_busy(False)
                    self.status.set("Revisa el mensaje para saber qué archivo necesita atención.")
                    self.guide.configure(text="Necesitamos revisar un archivo", fg="#9a4e4e")
                    if not self.analysis:
                        self._show_empty("error")
                    messagebox.showerror("Revisar archivos", payload)
                elif kind == "analyzed":
                    self.analysis = payload
                    self._set_busy(False)
                    self._show_analysis()
                elif kind == "saved":
                    self.output, report = payload
                    self._set_busy(False)
                    self.status.set(f"Copia guardada: {self.output.name}. Reporte: {report.name}.")
                    self._set_step(2)
                    self.guide.configure(text="Tu acta y el reporte ya están guardados", fg=ACCENT)
                    messagebox.showinfo("Acta guardada", f"Se guardaron la copia del acta y el reporte del cruce.\n\n{self.output}\n\n{report}")
        except Empty:
            pass
        self.after(100, self._poll)

    def _show_analysis(self):
        a = self.analysis
        if not a:
            return
        ready = sum(r.write for r in a.results)
        missing = a.counts["No encontrada"]
        review = sum(r.status in {"Conflicto", "Nota inválida", "Sin matrícula", "Nota conservada"} for r in a.results)
        for value, count in zip(self.stat_values, (len(a.results), ready, missing, review)):
            value.configure(text=str(count))
        self._reset_filters()
        self.warning_button.configure(text=f"Avisos ({len(a.warnings)})", state="normal" if a.warnings else "disabled")
        self.status.set(f"Se revisaron {a.source_count} archivos de notas. Puedes guardar la copia y consultar los pendientes en el reporte.")
        self.guide.configure(text=f"{ready} notas listas para guardar" if ready else "La revisión está lista", fg=ACCENT)
        self.table_summary.configure(text=f"{len(a.results)} alumnos · Coincidencia por matrícula")
        self._set_step(1)
        self._filter_rows()

    def _filter_rows(self):
        if not self.analysis:
            return
        self.tree.delete(*self.tree.get_children())
        query, state = self.search.get().strip().casefold(), self.filter.get()
        shown = 0
        for index, item in enumerate(self.analysis.results):
            if state == READY and not item.write:
                continue
            if state == MISSING and item.status != "No encontrada":
                continue
            if state == REVIEW and item.status not in {"Conflicto", "Nota inválida", "Sin matrícula", "Nota conservada"}:
                continue
            if state == COMPLETE and item.status != "Ya completada":
                continue
            if query and query not in f"{item.key} {item.name}".casefold():
                continue
            tags = ["odd"] if shown % 2 else []
            if item.write:
                tags.append("ready")
            elif item.status == "No encontrada":
                tags.append("missing")
            elif item.status in {"Conflicto", "Nota inválida", "Sin matrícula", "Nota conservada"}:
                tags.append("issue")
            sources = ", ".join(dict.fromkeys(source.path.name for source in item.sources)) or "—"
            self.tree.insert("", "end", iid=str(index), values=(STATUS_LABELS.get(item.status, item.status), item.key or "—", item.name,
                             display_grade(item.grade), sources), tags=tags)
            shown += 1
        self.row_count.configure(text=f"Mostrando {shown} de {len(self.analysis.results)} alumnos. Selecciona uno para ver su detalle.")
        self._show_empty(None if shown else "no_results")
        self._set_detail("Selecciona un alumno para ver la nota encontrada y el archivo de origen.")
        for card, filter_value in self.metrics:
            card.set_active(state == filter_value)

    def _set_detail(self, text: str):
        self.detail.configure(state="normal")
        self.detail.delete("1.0", "end")
        self.detail.insert("1.0", text)
        self.detail.configure(state="disabled")

    def _select_row(self, *_):
        selected = self.tree.selection()
        if not selected or not self.analysis:
            return
        item = self.analysis.results[int(selected[0])]
        action = "Se escribirá la nota." if item.write else "Se vaciará la fórmula y la nota quedará en blanco." if item.clear else "Se conservará esta celda."
        detail = f"{item.name or item.key} · {item.detail} {action}\n"
        detail += " | ".join(f"{source.label()} = {source.raw}" for source in item.sources) or "Sin registro de origen."
        detail += f"  ·  Destino: {item.sheet}!{column_name(item.column)}{item.row}"
        self._set_detail(detail)

    def _save(self):
        if self.busy or not self.analysis:
            return
        a = self.analysis
        name = a.target.stem + "_completado.xlsx"
        initial = self.output.parent if self.output else a.target.parent
        path = filedialog.asksaveasfilename(title="Guardar una copia del acta", initialdir=str(initial), initialfile=name, defaultextension=".xlsx", filetypes=[("Libro Excel", "*.xlsx")])
        if path:
            self.status.set("Verificando las notas y guardando tu copia del acta y su reporte…")
            self.guide.configure(text="Estamos preparando tu acta", fg=ACCENT)
            self._run(lambda: export_analysis(a, Path(path)), "saved")

    def _warnings(self):
        if not self.analysis:
            return
        window = tk.Toplevel(self)
        window.title("Avisos del análisis")
        window.geometry("820x440")
        text = tk.Text(window, wrap="word", padx=20, pady=20, font=("Segoe UI", 10))
        scroll = ttk.Scrollbar(window, command=text.yview)
        text.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        text.pack(fill="both", expand=True)
        text.insert("1.0", "\n\n".join(self.analysis.warnings))
        text.configure(state="disabled")

    def _open_output(self):
        if self.output and self.output.exists():
            try:
                os.startfile(str(self.output))
            except OSError as exc:
                messagebox.showerror("No se pudo abrir el archivo", f"La copia está guardada en:\n{self.output}\n\n{exc}")


if __name__ == "__main__":
    if "--self-test" in sys.argv:
        import tempfile
        app = ActasApp()
        app.update()
        if "--folder" in sys.argv and "--target" in sys.argv:
            folder = Path(sys.argv[sys.argv.index("--folder") + 1])
            target = Path(sys.argv[sys.argv.index("--target") + 1])
            a = analyze(folder, target)
            with tempfile.TemporaryDirectory() as temp:
                export_analysis(a, Path(temp) / "prueba.xlsx")
            app.analysis = a
            app._show_analysis()
            app.update()
        app.destroy()
        raise SystemExit(0)
    ActasApp().mainloop()
