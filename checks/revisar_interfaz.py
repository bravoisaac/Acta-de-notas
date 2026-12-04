"""Revisión funcional de la pantalla con archivos locales, sin cambiar originales.

Ejecutar desde la carpeta del proyecto con .venv/Scripts/python.exe.
"""
import hashlib
from pathlib import Path
import sys
import tempfile
import time
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from app import ActasApp, BASE, CONFIG
from actas.matching import analyze
from actas.settings import load_settings
from actas.window import ALL, READY, MISSING, REVIEW


def wait_until_idle(app):
    deadline = time.monotonic() + 15
    while app.busy and time.monotonic() < deadline:
        app.update()
        time.sleep(0.01)
    assert not app.busy, "La operación no terminó dentro del plazo."
    app.update()


def visible_bounds(app, widget):
    app.update_idletasks()
    assert widget.winfo_ismapped(), f"Control no visible: {widget}"
    left, top = widget.winfo_rootx() - app.winfo_rootx(), widget.winfo_rooty() - app.winfo_rooty()
    assert left >= 0 and top >= 0, f"Control fuera de pantalla: {widget}"
    assert left + widget.winfo_width() <= app.winfo_width() + 1, f"Control recortado horizontalmente: {widget}"
    assert top + widget.winfo_height() <= app.winfo_height() + 1, f"Control recortado verticalmente: {widget}"


def check_table_expansion(app):
    for size in ("1280x900", "1000x740"):
        app.geometry(size)
        app.update()
        height = app.table_panel.winfo_height()
        rows = app.tree.get_children()
        selection = app.tree.selection()
        query, active_filter = app.search.get(), app.filter.get()
        app.expand_button.invoke()
        app.update()
        assert app.table_expanded
        assert app.table_panel.winfo_height() > height + 150
        assert all(not section.winfo_ismapped() for section in app.table_overview)
        for control in (app.expand_button, app.search_entry, app.filter_combo, app.save_button, app.open_button):
            visible_bounds(app, control)
        assert app.tree.get_children() == rows
        assert app.tree.selection() == selection
        assert (app.search.get(), app.filter.get()) == (query, active_filter)
        app.focus_force()
        app.event_generate("<Escape>")
        app.update()
        assert not app.table_expanded
        assert all(section.winfo_ismapped() for section in app.table_overview)
        assert app.table_panel.winfo_height() == height
        assert app.tree.get_children() == rows
        assert app.tree.selection() == selection
        app.event_generate("<F11>")
        app.update()
        assert app.table_expanded
        app.expand_button.invoke()
        app.update()
        assert not app.table_expanded


def main():
    config = load_settings(CONFIG, BASE / "config.json")
    folder, target = Path(config["folder"]), Path(config["target"])
    original_hash = hashlib.sha256(target.read_bytes()).hexdigest()
    app = ActasApp()
    app.title("Actas · Revisión automática")
    errors = []
    app.report_callback_exception = lambda *error: errors.append(error)
    try:
        for size in ("1280x900", "1000x740"):
            app.geometry(size)
            app.update()
            for control in [app.analyze_button, app.save_button, app.open_button, app.search_entry, app.filter_combo, app.status_label]:
                visible_bounds(app, control)
            assert app.empty.winfo_ismapped()
            assert app.empty.winfo_height() >= 90, "El mensaje inicial no tiene espacio suficiente."
        print("Distribución: controles visibles en 1280x900 y 1000x740.")
        check_table_expansion(app)
        assert app.empty.winfo_ismapped()
        print("Vista ampliada inicial: botón, F11 y Esc correctos en ambos tamaños.")

        with tempfile.TemporaryDirectory() as config_temp:
            private_config = Path(config_temp) / "datos_app" / "config.json"
            with patch("app.CONFIG", private_config):
                app._save_config()
            assert private_config.is_file()
            assert list(Path(config_temp).iterdir()) == [private_config.parent]
        print("Preferencias: rutas guardadas en datos de la app, fuera de la carpeta del acta.")

        with patch.object(app, "_save_config"):
            app._start_analysis()
            assert app.busy
            assert str(app.analyze_button.cget("state")) == "disabled"
            wait_until_idle(app)
        assert app.analysis is not None
        analysis = app.analysis
        total, ready = len(analysis.results), sum(r.write for r in analysis.results)
        missing = analysis.counts["No encontrada"]
        assert len(app.tree.get_children()) == total
        assert app.empty.winfo_ismapped() == 0
        assert str(app.save_button.cget("state")) == "normal"
        print("Búsqueda: análisis en segundo plano y guardado habilitado al terminar.")

        app.metrics[1][0].invoke()
        assert app.filter.get() == READY
        assert len(app.tree.get_children()) == ready
        first = app.tree.get_children()[0]
        app.tree.selection_set(first)
        app._select_row()
        assert "Destino:" in app.detail.get("1.0", "end")
        assert ".xls" in app.detail.get("1.0", "end")
        app.tree.yview_moveto(0.25)
        app.update()
        scroll_position = app.tree.yview()[0]
        check_table_expansion(app)
        assert abs(app.tree.yview()[0] - scroll_position) <= 1 / ready
        assert app.filter.get() == READY
        app.search.set(analysis.results[int(first)].key)
        check_table_expansion(app)
        assert app.tree.get_children() == (first,)
        app.search.set("")
        print("Tabla ampliada con datos: conserva filtro, búsqueda, selección y desplazamiento.")
        app.metrics[2][0].invoke()
        assert app.filter.get() == MISSING
        assert len(app.tree.get_children()) == missing
        app.metrics[3][0].invoke()
        app.update()
        assert app.filter.get() == REVIEW
        expected = sum(r.status in {"Conflicto", "Nota inválida", "Sin matrícula", "Nota conservada"} for r in analysis.results)
        assert len(app.tree.get_children()) == expected
        assert bool(app.empty.winfo_ismapped()) == (expected == 0)
        app._reset_filters()
        app.search.set("MATRICULA_INEXISTENTE_999999")
        app.update()
        assert len(app.tree.get_children()) == 0 and app.empty.winfo_ismapped()
        app._reset_filters()
        assert len(app.tree.get_children()) == total
        app._focus_search()
        app.update()
        assert app.focus_get() == app.search_entry
        print("Filtros: tarjetas, búsqueda sin resultados, limpieza, detalle y acceso por teclado correctos.")

        app._toggle_options()
        app.update()
        popup = app.option_popup
        assert popup.winfo_ismapped()
        options = [w for w in app.inputs if str(w.winfo_toplevel()) == str(popup)]
        assert len(options) == 3
        old = app.recursive.get()
        options[0].invoke()
        assert app.recursive.get() != old
        assert app.analysis is None
        assert str(app.save_button.cget("state")) == "disabled"
        options[0].invoke()
        popup.withdraw()
        app._toggle_options()
        app.update()
        assert app.option_popup == popup and popup.winfo_ismapped()
        done = next(w for w in popup.winfo_children()[0].winfo_children() if w.winfo_class() == "TButton")
        visible_bounds(popup, done)
        popup.withdraw()
        print("Opciones: apertura, reapertura y cambio con invalidación del análisis correctos.")

        app.analysis = analysis
        app._show_analysis()
        app._set_busy(False)
        with tempfile.TemporaryDirectory() as temp, patch("app.filedialog.asksaveasfilename", return_value=str(Path(temp) / "prueba.xlsx")), patch("app.messagebox.showinfo"), patch("app.messagebox.showerror", side_effect=AssertionError):
            app._save()
            wait_until_idle(app)
            assert app.output and app.output.exists()
            assert list(Path(temp).iterdir()) == [app.output]
            assert str(app.open_button.cget("state")) == "normal"
            assert "guardada" in app.guide.cget("text")
        assert hashlib.sha256(target.read_bytes()).hexdigest() == original_hash
        assert not errors, f"Errores de interfaz: {errors}"
        print("Guardado: solo el acta Excel; sin CSV, configuración ni temporales junto al acta; original intacto.")
        print("REVISIÓN CORRECTA")
    finally:
        app.destroy()


if __name__ == "__main__":
    main()
