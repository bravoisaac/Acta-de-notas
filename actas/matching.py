from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from pathlib import Path
import hashlib
import re
import unicodedata
from typing import Callable

from .excel import Cell, Sheet, column_name, find_header, header_role, read_excel, read_xlsx


def normalize_key(value: object) -> str:
    if value is None or isinstance(value, bool):
        return ""
    if isinstance(value, (int, float)):
        if isinstance(value, float) and not value.is_integer():
            return ""
        return str(int(value))
    text = unicodedata.normalize("NFKC", str(value)).strip().upper()
    text = re.sub(r"\s+", "", text)
    # No se eliminan ceros iniciales ni signos de un identificador textual.
    return re.sub(r"^([0-9]+)\.0+$", r"\1", text)


def parse_grade(cell: Cell) -> Decimal | None:
    if cell.error or isinstance(cell.value, bool) or cell.value is None:
        return None
    try:
        number = Decimal(str(cell.value).strip().replace(",", "."))
    except InvalidOperation:
        return None
    return number if number.is_finite() and Decimal(1) <= number <= Decimal(7) else None


def fingerprint(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


@dataclass(frozen=True)
class Options:
    recursive: bool = False
    replace_formulas: bool = True
    overwrite: bool = False


@dataclass(frozen=True)
class Source:
    path: Path
    sheet: str
    row: int
    column: int
    grade: Decimal | None
    raw: object

    def label(self) -> str:
        return f"{self.path.name} · {self.sheet}!{column_name(self.column)}{self.row}"


@dataclass
class Result:
    sheet: str
    part: str
    row: int
    column: int
    key: str
    name: str
    original: object
    grade: Decimal | None
    status: str
    detail: str
    sources: list[Source] = field(default_factory=list)
    write: bool = False
    clear: bool = False


@dataclass
class Analysis:
    folder: Path
    target: Path
    options: Options
    results: list[Result]
    headers: dict[str, tuple[int, int]]
    fingerprints: dict[Path, str]
    inventory: tuple[str, ...]
    source_count: int
    record_count: int
    warnings: list[str]

    @property
    def counts(self) -> Counter:
        return Counter(item.status for item in self.results)

    def validate_unchanged(self) -> None:
        if tuple(str(p) for p in source_files(self.folder, self.target, self.options)) != self.inventory:
            raise ValueError("Cambió la lista de Excel de la carpeta. Vuelve a analizar antes de guardar.")
        for path, expected in self.fingerprints.items():
            if not path.is_file() or fingerprint(path) != expected:
                raise ValueError(f"Cambió el archivo {path.name}. Vuelve a analizar antes de guardar.")


def source_files(folder: Path, target: Path, options: Options) -> list[Path]:
    iterator = folder.rglob("*") if options.recursive else folder.iterdir()
    return sorted((p.resolve() for p in iterator if p.is_file()
                   and p.suffix.lower() in {".xls", ".xlsx"}
                   and not p.name.startswith("~$") and p.resolve() != target.resolve()), key=lambda p: str(p).lower())


def analyze(folder: Path, target: Path, options: Options = Options(), progress: Callable[[str], None] | None = None) -> Analysis:
    folder, target = folder.resolve(), target.resolve()
    if not folder.is_dir():
        raise ValueError("Selecciona una carpeta de notas que exista.")
    if not target.is_file() or target.suffix.lower() != ".xlsx":
        raise ValueError("Selecciona el archivo de alumnos pendientes en formato .xlsx.")
    paths = source_files(folder, target, options)
    if not paths:
        raise ValueError("La carpeta no contiene archivos de origen .xls o .xlsx.")
    index: dict[str, list[Source]] = defaultdict(list)
    fingerprints = {target: fingerprint(target)}
    warnings = []
    used = 0
    for path in paths:
        if progress:
            progress(f"Leyendo {path.name}…")
        fingerprints[path] = fingerprint(path)
        try:
            sheets = read_excel(path)
        except Exception as exc:
            raise ValueError(f"No se pudo leer {path.name}. Cierra Excel y revisa el formato. Detalle: {exc}") from exc
        recognized = False
        for sheet in sheets:
            header = find_header(sheet, source=True)
            if not header:
                continue
            recognized = True
            first, columns = header
            for row_number, row in sorted(sheet.rows.items()):
                if row_number <= first:
                    continue
                key_cell = row.get(columns["key"], Cell())
                if header_role(key_cell.value) == "key":
                    continue
                key = normalize_key(key_cell.value)
                if not key or key_cell.error:
                    if any(c.value not in (None, "") for c in row.values()):
                        warnings.append(f"{path.name} · {sheet.name}, fila {row_number}: no tiene matrícula válida.")
                    continue
                cell = row.get(columns["grade"], Cell())
                index[key].append(Source(path, sheet.name, row_number, columns["grade"], parse_grade(cell), cell.value))
        if recognized:
            used += 1
        else:
            warnings.append(f"{path.name}: omitido, no contiene encabezados de matrícula y nota final.")
        if fingerprint(path) != fingerprints[path]:
            raise ValueError(f"{path.name} cambió mientras se leía. Vuelve a analizar.")
    if not index:
        raise ValueError("No se encontraron registros con matrícula. Se requieren encabezados N° MATRÍCULA y NOTA FINAL.")
    results = []
    headers = {}
    for sheet in read_xlsx(target):
        header = find_header(sheet, source=False)
        if not header:
            continue
        first, columns = header
        column = columns.get("grade", sheet.max_col + 1)
        if column > 16384:
            raise ValueError("No hay espacio para agregar NOTA DE EGRESO en esta hoja.")
        if "grade" not in columns:
            headers[sheet.part] = (first, column)
        for row_number, row in sorted(sheet.rows.items()):
            if row_number <= first or not any(c.value not in (None, "") or c.formula is not None for c in row.values()):
                continue
            key_cell = row.get(columns["key"], Cell())
            if header_role(key_cell.value) == "key":
                continue
            key = normalize_key(key_cell.value) if not key_cell.error else ""
            name = str(row.get(columns.get("name", -1), Cell()).value or "")
            if not key and "name" in columns and not name.strip():
                # Los reportes pueden terminar con una fecha de emisión o un pie de página.
                continue
            current = row.get(column, Cell())
            matches = index.get(key, [])
            valid = {s.grade for s in matches if s.grade is not None}
            grade = next(iter(valid)) if len(valid) == 1 else None
            if not key:
                status, detail = "Sin matrícula", "La fila no tiene una matrícula válida."
            elif not matches:
                status, detail = "No encontrada", "La matrícula no está en los archivos de origen."
            elif len(valid) > 1:
                status, detail = "Conflicto", "Hay notas diferentes para la misma matrícula: " + ", ".join(str(g) for g in sorted(valid))
            elif any(s.grade is None for s in matches):
                status, detail = "Nota inválida", "Hay una nota vacía, con error o fuera del rango 1 a 7. Revisa los registros de origen."
                grade = None
            else:
                status, detail = "Lista para completar", "Coincidencia por matrícula."
                if len(matches) > 1:
                    detail = f"{len(matches)} registros coinciden en la misma nota."
            current_present = current.value not in (None, "") or current.formula is not None
            preserve = current_present and ((current.formula is not None and not options.replace_formulas)
                                           or (current.formula is None and not options.overwrite))
            write = status == "Lista para completar" and not preserve
            if preserve:
                if status == "Lista para completar":
                    if current.formula is None and parse_grade(current) == grade:
                        status, detail = "Ya completada", "La nota existente coincide con el origen."
                    else:
                        status, detail = "Nota conservada", "Se conserva el contenido existente. Nota de origen: " + str(grade)
                else:
                    detail += " Se conserva el contenido existente."
            # Las fórmulas sin coincidencia se vacían al convertir la columna en notas fijas.
            clear = current.formula is not None and options.replace_formulas and not write
            results.append(Result(sheet.name, sheet.part, row_number, column, key,
                                  name,
                                  "=" + current.formula if current.formula is not None else current.value,
                                  grade, status, detail, list(matches), write, clear))
    if not results:
        raise ValueError("El destino no tiene filas con encabezado NUM_MATRICULA o N° MATRÍCULA.")
    if fingerprint(target) != fingerprints[target]:
        raise ValueError("El destino cambió mientras se leía. Vuelve a analizar.")
    return Analysis(folder, target, options, results, headers, fingerprints,
                    tuple(str(p) for p in paths), used, sum(len(v) for v in index.values()), warnings)
