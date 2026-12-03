"""Actualización puntual del XML: conserva las demás partes del libro byte por byte."""
from __future__ import annotations

from collections import defaultdict
import csv
from decimal import Decimal
import os
from pathlib import Path
import re
import tempfile
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from .excel import column_name, column_number, read_xlsx
from .matching import Analysis

CELL = re.compile(rb'<(?:[\w.-]+:)?c\b[^>]*(?:/>|>.*?</(?:[\w.-]+:)?c\s*>)', re.S)
ROW = re.compile(rb'<(?:[\w.-]+:)?row\b[^>]*(?:/>|>.*?</(?:[\w.-]+:)?row\s*>)', re.S)
REFERENCE = re.compile(rb'\br\s*=\s*["\']([^"\']+)["\']')


def cell_xml(reference: str, value: Decimal | str | None, original: bytes = b"", prefix: bytes = b"") -> bytes:
    if original:
        opening = original[:original.index(b">") + 1]
        opening = re.sub(rb'\s+t\s*=\s*(["\']).*?\1', b"", opening)
        opening = opening.rstrip(b">").rstrip(b"/").rstrip()
    else:
        opening = b"<" + prefix + b'c r="' + reference.encode() + b'"'
    if value is None:
        return opening + b"/>"
    if isinstance(value, Decimal):
        return opening + b"><" + prefix + b"v>" + str(value).encode("ascii") + b"</" + prefix + b"v></" + prefix + b"c>"
    from xml.sax.saxutils import escape
    return (opening + b' t="inlineStr"><' + prefix + b"is><" + prefix + b't xml:space="preserve">'
            + escape(value).encode("utf-8") + b"</" + prefix + b"t></" + prefix + b"is></" + prefix + b"c>")


def patch_sheet(data: bytes, updates: dict[tuple[int, int], Decimal | str | None]) -> bytes:
    by_row: dict[int, dict[int, Decimal | str | None]] = defaultdict(dict)
    for (row, col), value in updates.items():
        by_row[row][col] = value
    seen = set()

    def replace_row(match: re.Match) -> bytes:
        raw = match[0]
        reference = REFERENCE.search(raw[:raw.index(b">") + 1])
        if reference is None or int(reference[1]) not in by_row:
            return raw
        number = int(reference[1])
        pending = by_row[number].copy()
        seen.add(number)
        prefix_match = re.match(rb'<([\w.-]+:)?row\b', raw)
        prefix = prefix_match[1] or b""

        def replace_cell(cell_match: re.Match) -> bytes:
            cell = cell_match[0]
            ref_match = REFERENCE.search(cell[:cell.index(b">") + 1])
            if ref_match is None:
                return cell
            col = column_number(ref_match[1].decode())
            before = b"".join(cell_xml(f"{column_name(c)}{number}", pending.pop(c), prefix=prefix)
                              for c in sorted(list(pending)) if c < col)
            if col in pending:
                cell = cell_xml(ref_match[1].decode(), pending.pop(col), cell, prefix)
            return before + cell

        result = CELL.sub(replace_cell, raw)
        tail = b"".join(cell_xml(f"{column_name(c)}{number}", pending[c], prefix=prefix) for c in sorted(pending))
        if result.rstrip().endswith(b"/>"):
            return result.rstrip()[:-2] + b">" + tail + b"</" + prefix + b"row>"
        closing = result.rfind(b"</")
        return result[:closing] + tail + result[closing:]

    output = ROW.sub(replace_row, data)
    if set(by_row) != seen:
        raise ValueError("El archivo no contiene las filas analizadas. Vuelve a analizar.")
    # Actualizar solamente el límite de celdas si se agregó la columna de notas.
    dimension = re.search(rb'<(?:[\w.-]+:)?dimension\b[^>]*\bref="([^"]+)"[^>]*/>', output)
    if dimension and updates:
        reference = dimension[1].decode()
        last = reference.split(":")[-1]
        max_col = max(column_number(last), max(col for _, col in updates))
        max_row = max(int(re.search(r"\d+", last)[0]), max(row for row, _ in updates))
        start = reference.split(":")[0]
        new_reference = f"{start}:{column_name(max_col)}{max_row}".encode()
        output = output[:dimension.start(1)] + new_reference + output[dimension.end(1):]
    ET.fromstring(output)
    return output


def safe_csv(value: object) -> str:
    text = "" if value is None else str(value)
    return "'" + text if text.lstrip().startswith(("=", "+", "-", "@")) else text


def export_analysis(analysis: Analysis, output: Path) -> tuple[Path, Path]:
    output = output.resolve()
    if output.suffix.lower() != ".xlsx":
        raise ValueError("Guarda la copia con extensión .xlsx.")
    if output == analysis.target or output in analysis.fingerprints:
        raise ValueError("Elige otro nombre. Los Excel originales se conservan intactos.")
    report = output.with_name(output.stem + "_reporte.csv")
    if output.exists() or report.exists():
        raise ValueError("Ya existe un archivo con ese nombre o su reporte. Elige un nombre nuevo.")
    if not output.parent.is_dir():
        raise ValueError("La carpeta de salida no existe.")
    analysis.validate_unchanged()
    updates = defaultdict(dict)
    for part, (row, col) in analysis.headers.items():
        updates[part][row, col] = "NOTA DE EGRESO"
    for item in analysis.results:
        if item.write:
            updates[item.part][item.row, item.column] = item.grade
        elif item.clear:
            updates[item.part][item.row, item.column] = None
    temporary = []
    created = []
    try:
        for _ in range(2):
            handle, name = tempfile.mkstemp(prefix=".actas-", dir=output.parent)
            os.close(handle)
            temporary.append(Path(name))
        with ZipFile(analysis.target) as source, ZipFile(temporary[0], "w") as destination:
            destination.comment = source.comment
            for entry in source.infolist():
                data = source.read(entry.filename)
                if entry.filename in updates:
                    data = patch_sheet(data, updates[entry.filename])
                destination.writestr(entry, data)
        # Verifica las notas realmente guardadas antes de publicar la copia.
        saved = {sheet.part: sheet for sheet in read_xlsx(temporary[0])}
        for part, cells in updates.items():
            for (row, col), value in cells.items():
                cell = saved[part].rows[row][col]
                actual = Decimal(str(cell.value)) if isinstance(value, Decimal) else cell.value
                if actual != value or cell.formula is not None:
                    raise ValueError("No se pudo verificar una nota guardada. No se generó el acta.")
        with temporary[1].open("w", encoding="utf-8-sig", newline="") as stream:
            writer = csv.writer(stream, delimiter=";")
            writer.writerow(["Hoja destino", "Fila", "Matrícula", "Nombre", "Estado", "Nota origen", "Acción", "Contenido anterior", "Detalle", "Archivos y celdas de origen", "Carpeta de origen"])
            for item in analysis.results:
                action = "Nota escrita" if item.write else "Fórmula vaciada" if item.clear else "Sin cambios"
                writer.writerow([safe_csv(v) for v in [item.sheet, item.row, item.key, item.name, item.status,
                                 item.grade, action, item.original, item.detail,
                                 " / ".join(f"{s.path} · {s.sheet}!{column_name(s.column)}{s.row} = {s.raw}" for s in item.sources), analysis.folder]])
            for warning in analysis.warnings:
                writer.writerow(["", "", "", "", "Advertencia", "", "", "", safe_csv(warning), "", safe_csv(analysis.folder)])
        analysis.validate_unchanged()
        # En Windows rename no reemplaza archivos existentes, ni siquiera en una carrera.
        for temp, final in zip(temporary, (output, report)):
            if os.name == "nt":
                os.rename(temp, final)
            else:
                os.link(temp, final)
                temp.unlink()
            created.append(final)
        return output, report
    except Exception:
        for path in created:
            path.unlink(missing_ok=True)
        raise
    finally:
        for path in temporary:
            path.unlink(missing_ok=True)
