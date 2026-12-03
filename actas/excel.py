"""Lectura de Excel sin abrir Excel ni ejecutar fórmulas o macros."""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import posixpath
import re
import unicodedata
from xml.etree import ElementTree as ET
from zipfile import ZipFile

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
Q = lambda name: f"{{{NS}}}{name}"


@dataclass(frozen=True)
class Cell:
    value: object = None
    formula: str | None = None
    error: bool = False


@dataclass
class Sheet:
    name: str
    part: str
    rows: dict[int, dict[int, Cell]]
    max_col: int


def column_name(number: int) -> str:
    result = ""
    while number:
        number, remainder = divmod(number - 1, 26)
        result = chr(65 + remainder) + result
    return result


def column_number(reference: str) -> int:
    match = re.match(r"[A-Za-z]+", reference)
    if not match:
        raise ValueError(f"Referencia de celda inválida: {reference}")
    result = 0
    for char in match[0].upper():
        result = result * 26 + ord(char) - 64
    return result


def normalized_header(value: object) -> str:
    text = unicodedata.normalize("NFKD", str(value or "")).upper()
    return re.sub(r"[^A-Z0-9]", "", text)


def header_role(value: object) -> str | None:
    text = normalized_header(value)
    # También admite el carácter de reemplazo que ya existe en los ejemplos.
    if "MATRICULA" in text or "MATRCULA" in text:
        return "key"
    if text in {"NOTAFINAL", "NOTADEEGRESO", "NOTAEGRESO", "PROMEDIODEEGRESO"}:
        return "grade"
    if text in {"NOMBRE", "NOMBREALUMNO", "NOMBRECOMPLETO", "NOMBRES"}:
        return "name"
    return None


def find_header(sheet: Sheet, source: bool) -> tuple[int, dict[str, int]] | None:
    for row_number, row in sorted(sheet.rows.items())[:50]:
        roles: dict[str, list[int]] = {}
        for col, cell in row.items():
            role = header_role(cell.value)
            if source and role == "grade" and normalized_header(cell.value) != "NOTAFINAL":
                continue
            if role:
                roles.setdefault(role, []).append(col)
        if len(roles.get("key", [])) == 1 and (not source or len(roles.get("grade", [])) == 1):
            if len(roles.get("grade", [])) > 1:
                raise ValueError(f"{sheet.name}: hay varias columnas de notas. Deja una sola columna NOTA DE EGRESO / NOTA FINAL.")
            return row_number, {role: cols[0] for role, cols in roles.items() if len(cols) == 1}
    return None


def read_xlsx(path: Path) -> list[Sheet]:
    with ZipFile(path) as archive:
        if sum(info.file_size for info in archive.infolist()) > 256 * 1024 * 1024:
            raise ValueError("El libro supera el límite de lectura de 256 MB descomprimidos.")
        strings: list[str] = []
        if "xl/sharedStrings.xml" in archive.namelist():
            root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
            strings = ["".join(t.text or "" for t in item.iter(Q("t"))) for item in root]
        relationships = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        targets = {
            item.attrib["Id"]: posixpath.normpath(
                item.attrib["Target"].lstrip("/") if item.attrib["Target"].startswith("/")
                else posixpath.join("xl", item.attrib["Target"])
            )
            for item in relationships if item.attrib.get("TargetMode") != "External"
        }
        workbook = ET.fromstring(archive.read("xl/workbook.xml"))
        result = []
        for entry in workbook.find(Q("sheets")):
            part = targets[entry.attrib[f"{{{REL}}}id"]]
            if not part.startswith("xl/worksheets/"):
                continue
            root = ET.fromstring(archive.read(part))
            rows: dict[int, dict[int, Cell]] = {}
            max_col = 0
            for row in root.iter(Q("row")):
                number = int(row.attrib["r"])
                cells = {}
                for cell in row.findall(Q("c")):
                    col = column_number(cell.attrib["r"])
                    max_col = max(max_col, col)
                    kind = cell.attrib.get("t", "n")
                    raw = cell.findtext(Q("v"))
                    formula = cell.find(Q("f"))
                    if kind == "s" and raw is not None:
                        value = strings[int(raw)]
                    elif kind == "inlineStr":
                        value = "".join(t.text or "" for t in cell.iter(Q("t")))
                    elif kind in {"str", "e", "d"}:
                        value = raw
                    elif kind == "b":
                        value = raw == "1"
                    elif raw is not None:
                        try:
                            value = float(raw) if any(c in raw.lower() for c in ".e") else int(raw)
                        except ValueError:
                            value = raw
                    else:
                        value = None
                    cells[col] = Cell(value, (formula.text or "") if formula is not None else None, kind == "e")
                rows[number] = cells
            result.append(Sheet(entry.attrib["name"], part, rows, max_col))
        return result


def read_excel(path: Path) -> list[Sheet]:
    if path.suffix.lower() == ".xlsx":
        return read_xlsx(path)
    if path.suffix.lower() == ".xls":
        import xlrd
        workbook = xlrd.open_workbook(str(path), on_demand=True)
        try:
            return [Sheet(sheet.name, "", {
                row + 1: {col + 1: Cell(sheet.cell_value(row, col), error=sheet.cell_type(row, col) == xlrd.XL_CELL_ERROR)
                          for col in range(sheet.ncols)}
                for row in range(sheet.nrows)
            }, sheet.ncols) for sheet in workbook.sheets()]
        finally:
            workbook.release_resources()
    raise ValueError("Formato no compatible. Usa archivos .xls o .xlsx.")
