from decimal import Decimal
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape
from zipfile import ZipFile

from actas.excel import Cell, NS, read_xlsx
from actas.export import export_analysis, patch_sheet
from actas.matching import Options, analyze, normalize_key, parse_grade


def make_xlsx(path, rows):
    """Libro mínimo independiente del lector/exportador bajo prueba."""
    xml_rows = []
    for n, row in enumerate(rows, 1):
        cells = []
        for i, value in enumerate(row):
            if value is None:
                continue
            ref = f"{chr(65+i)}{n}"
            if isinstance(value, (float, int)):
                cells.append(f'<c r="{ref}" s="0"><v>{value}</v></c>')
            elif value.startswith("="):
                cells.append(f'<c r="{ref}" s="0"><f>{escape(value[1:])}</f><v>0</v></c>')
            else:
                cells.append(f'<c r="{ref}" s="0" t="inlineStr"><is><t>{escape(value)}</t></is></c>')
        xml_rows.append(f'<row r="{n}">{"".join(cells)}</row>')
    with ZipFile(path, "w") as z:
        z.writestr("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>')
        z.writestr("xl/workbook.xml", f'<workbook xmlns="{NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Datos" sheetId="1" r:id="rId1"/></sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="worksheets/sheet1.xml" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"/></Relationships>')
        z.writestr("xl/worksheets/sheet1.xml", f'<worksheet xmlns="{NS}"><dimension ref="A1:C{len(rows)}"/><sheetData>{"".join(xml_rows)}</sheetData></worksheet>')
        z.writestr("docProps/untouched.xml", b"<preserve>original</preserve>")


class MatchingTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        self.folder = self.root / "origen"
        self.folder.mkdir()
        self.target = self.root / "pendientes.xlsx"

    def tearDown(self):
        self.temp.cleanup()

    def prepare(self, source_rows, target_rows=None):
        make_xlsx(self.folder / "notas.xlsx", [["N° MATRÍCULA", "NOMBRE ALUMNO", "NOTA FINAL"]] + source_rows)
        make_xlsx(self.target, [["NUM_MATRICULA", "NOMBRE", "NOTA DE EGRESO"]] + (target_rows or [["001", "Alumno", "=1+1"]]))

    def test_normalize_identifiers_without_losing_zeros(self):
        self.assertEqual(normalize_key(" 2006 11901c010\u00a0"), "200611901C010")
        self.assertEqual(normalize_key("001"), "001")
        self.assertEqual(normalize_key(123.0), "123")
        self.assertEqual(normalize_key("001.0"), "001")
        self.assertEqual(normalize_key(True), "")
        self.assertEqual(normalize_key(12.5), "")

    def test_grade_validation(self):
        self.assertEqual(parse_grade(Cell("6,04")), Decimal("6.04"))
        for value in [None, "", 0, 8, "NaN", "inf", True, "#N/A"]:
            self.assertIsNone(parse_grade(Cell(value)))
        self.assertEqual(parse_grade(Cell(1)), Decimal(1))
        self.assertEqual(parse_grade(Cell(7)), Decimal(7))

    def test_conflicting_duplicates_never_choose_first(self):
        self.prepare([["001", "Alumno", 5.1], ["001", "Alumno", 6.2]])
        result = analyze(self.folder, self.target).results[0]
        self.assertEqual(result.status, "Conflicto")
        self.assertFalse(result.write)
        self.assertTrue(result.clear)

    def test_identical_duplicates_are_traceable(self):
        self.prepare([["001", "Alumno", 5.1], ["001", "Alumno", 5.1]])
        result = analyze(self.folder, self.target).results[0]
        self.assertTrue(result.write)
        self.assertEqual(len(result.sources), 2)

    def test_invalid_duplicate_blocks_fill(self):
        self.prepare([["001", "Alumno", 5.1], ["001", "Alumno", ""]])
        result = analyze(self.folder, self.target).results[0]
        self.assertEqual(result.status, "Nota inválida")
        self.assertFalse(result.write)

    def test_existing_grade_preserved_unless_requested(self):
        self.prepare([["001", "Alumno", 6.1]], [["001", "Alumno", 5.2]])
        self.assertEqual(analyze(self.folder, self.target).results[0].status, "Nota conservada")
        self.assertTrue(analyze(self.folder, self.target, Options(overwrite=True)).results[0].write)

    def test_formula_preserved_when_option_unchecked(self):
        self.prepare([["001", "Alumno", 5.1]])
        result = analyze(self.folder, self.target, Options(replace_formulas=False)).results[0]
        self.assertFalse(result.write)
        self.assertFalse(result.clear)

    def test_missing_key_missing_grade_footer_and_only_excel_output(self):
        self.prepare([["001", "Alumno", 5.1]], [["001", "Uno", "=1+1"], ["002", "Dos", "=1+1"], [None, "Tres", None], [None, None, "Fecha de emisión"]])
        a = analyze(self.folder, self.target)
        self.assertEqual(len(a.results), 3)
        self.assertEqual(a.results[1].status, "No encontrada")
        self.assertEqual(a.results[2].status, "Sin matrícula")
        before = set(self.root.iterdir())
        output = export_analysis(a, self.root / "salida.xlsx")
        rows = read_xlsx(output)[0].rows
        self.assertEqual(rows[2][3].value, 5.1)
        self.assertIsNone(rows[3][3].value)
        self.assertIsNone(rows[3][3].formula)
        self.assertEqual(rows[5][3].value, "Fecha de emisión")
        self.assertEqual(set(self.root.iterdir()) - before, {output})
        self.assertFalse(output.with_name("salida_reporte.csv").exists())
        self.assertFalse((self.root / "config.json").exists())

    def test_originals_and_unrelated_zip_parts_untouched(self):
        self.prepare([["001", "Alumno", 6.04]])
        original = self.target.read_bytes()
        a = analyze(self.folder, self.target)
        output = export_analysis(a, self.root / "salida.xlsx")
        self.assertEqual(self.target.read_bytes(), original)
        with ZipFile(self.target) as before, ZipFile(output) as after:
            self.assertEqual(before.namelist(), after.namelist())
            for name in before.namelist():
                if name != "xl/worksheets/sheet1.xml":
                    self.assertEqual(before.read(name), after.read(name))
        self.assertEqual(read_xlsx(output)[0].rows[2][3].value, 6.04)

    def test_add_missing_grade_column(self):
        self.prepare([["001", "Alumno", 6.04]])
        make_xlsx(self.target, [["NUM_MATRICULA", "NOMBRE"], ["001", "Alumno"]])
        output = export_analysis(analyze(self.folder, self.target), self.root / "salida.xlsx")
        rows = read_xlsx(output)[0].rows
        self.assertEqual(rows[1][3].value, "NOTA DE EGRESO")
        self.assertEqual(rows[2][3].value, 6.04)

    def test_changes_since_analysis_block_export(self):
        self.prepare([["001", "Alumno", 6.04]])
        a = analyze(self.folder, self.target)
        make_xlsx(self.folder / "notas.xlsx", [["N° MATRÍCULA", "NOMBRE", "NOTA FINAL"], ["001", "Alumno", 5.0]])
        with self.assertRaisesRegex(ValueError, "Cambió"):
            export_analysis(a, self.root / "salida.xlsx")
        self.assertFalse((self.root / "salida.xlsx").exists())

    def test_new_source_file_blocks_stale_export(self):
        self.prepare([["001", "Alumno", 6.04]])
        a = analyze(self.folder, self.target)
        make_xlsx(self.folder / "nuevo.xlsx", [["N° MATRÍCULA", "NOTA FINAL"], ["001", 4.0]])
        with self.assertRaisesRegex(ValueError, "lista"):
            export_analysis(a, self.root / "salida.xlsx")

    def test_original_and_existing_output_cannot_be_overwritten(self):
        self.prepare([["001", "Alumno", 6.04]])
        a = analyze(self.folder, self.target)
        with self.assertRaises(ValueError):
            export_analysis(a, self.target)
        output = self.root / "salida.xlsx"
        export_analysis(a, output)
        before = output.read_bytes()
        with self.assertRaises(ValueError):
            export_analysis(a, output)
        self.assertEqual(output.read_bytes(), before)

    def test_export_failure_cleans_temporary_files(self):
        self.prepare([["001", "Alumno", 6.04]])
        a = analyze(self.folder, self.target)
        before = set(self.root.iterdir())
        with patch("actas.export.read_xlsx", side_effect=ValueError("No se pudo verificar")):
            with self.assertRaisesRegex(ValueError, "verificar"):
                export_analysis(a, self.root / "salida.xlsx")
        self.assertEqual(set(self.root.iterdir()), before)

    def test_existing_old_report_is_not_modified_or_required(self):
        self.prepare([["001", "Alumno", 6.04]])
        report = self.root / "salida_reporte.csv"
        report.write_text("reporte anterior", encoding="utf-8")
        output = export_analysis(analyze(self.folder, self.target), self.root / "salida.xlsx")
        self.assertTrue(output.exists())
        self.assertEqual(report.read_text(encoding="utf-8"), "reporte anterior")
        self.assertFalse(list(self.root.glob(".actas-*")))

    def test_patch_handles_namespaces_sparse_cells_and_styles(self):
        raw = f'<x:worksheet xmlns:x="{NS}"><x:sheetData><x:row r="2"><x:c r="A2" s="7" t="inlineStr"><x:is><x:t>clave</x:t></x:is></x:c><x:c r="C2" s="4"><x:v>5</x:v></x:c></x:row></x:sheetData></x:worksheet>'.encode()
        data = patch_sheet(raw, {(2, 1): Decimal("6.04"), (2, 2): Decimal("5.1")})
        root = ET.fromstring(data)
        cells = list(root.iter(f"{{{NS}}}c"))
        self.assertEqual([c.attrib["r"] for c in cells], ["A2", "B2", "C2"])
        self.assertEqual(cells[0].attrib["s"], "7")
        self.assertEqual(cells[0].findtext(f"{{{NS}}}v"), "6.04")

    def test_recursion_is_explicit(self):
        self.prepare([["001", "Alumno", 6.04]])
        nested = self.folder / "otra"
        nested.mkdir()
        make_xlsx(nested / "conflicto.xlsx", [["N° MATRÍCULA", "NOTA FINAL"], ["001", 4.0]])
        self.assertTrue(analyze(self.folder, self.target).results[0].write)
        self.assertEqual(analyze(self.folder, self.target, Options(recursive=True)).results[0].status, "Conflicto")


if __name__ == "__main__":
    unittest.main()
