"""Pruebas independientes del adaptador tipado, con libros temporales."""

import hashlib
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from datetime import datetime
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from xlsx_reader import leer_xlsx


class XlsxReaderTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory(prefix="dataclean-xlsx-qa-")
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        self.path = self.root / "entrada.xlsx"

    def workbook(self, rows, headers=("codigo", "cantidad")):
        book = Workbook()
        sheet = book.active
        sheet.title = "Entrada"
        sheet.append(headers)
        for row in rows:
            sheet.append(row)
        return book, sheet

    def save(self, book):
        book.save(self.path)
        book.close()

    def read(self, **kwargs):
        return leer_xlsx(self.path, "Entrada", ["codigo", "cantidad"], **kwargs)

    def patch_zip(self, replacements):
        with ZipFile(self.path) as archive:
            parts = {part.filename: archive.read(part.filename) for part in archive.infolist()}
        parts.update(replacements)
        with ZipFile(self.path, "w", ZIP_DEFLATED) as archive:
            for name, data in parts.items():
                archive.writestr(name, data)

    def test_identifiers_keep_text_and_numeric_type_despite_display_masks(self):
        book, sheet = self.workbook([("000485", 1.25), (485, 2), ("0008", 3), (8, 4)])
        sheet["A3"].number_format = "000000"
        sheet["A5"].number_format = "0000"
        self.save(book)
        result = self.read()
        cells = [row["celdas"]["codigo"] for row in result["registros"]]
        self.assertEqual([cell["valor"] for cell in cells], ["000485", 485, "0008", 8])
        self.assertEqual([cell["tipo"] for cell in cells], ["texto", "numero", "texto", "numero"])
        self.assertEqual([cell["tipo_excel"] for cell in cells], ["s", "n", "s", "n"])
        self.assertEqual(cells[1]["formato"], "000000")
        self.assertEqual(cells[3]["formato"], "0000")
        self.assertEqual(result["registros"][0]["celdas"]["cantidad"]["valor"], 1.25)

    def test_native_date_text_date_blank_and_boolean_remain_distinct(self):
        book, _ = self.workbook([
            ("A", datetime(2026, 12, 2)), ("B", "2026-12-02"), ("C", None), ("D", True)
        ])
        self.save(book)
        cells = [row["celdas"]["cantidad"] for row in self.read()["registros"]]
        self.assertEqual([cell["tipo"] for cell in cells], ["fecha", "texto", "ausente", "booleano"])
        self.assertEqual(cells[0]["valor"], datetime(2026, 12, 2))
        self.assertEqual(cells[1]["valor"], "2026-12-02")
        self.assertIsNone(cells[2]["valor"])
        self.assertIs(cells[3]["valor"], True)

    def test_provenance_coordinates_and_empty_rows(self):
        book, _ = self.workbook([("A", 2), (None, None), ("B", 3)])
        self.save(book)
        result = self.read()
        self.assertEqual(result["encabezados"], ["codigo", "cantidad"])
        self.assertEqual(result["incidencias"], [])
        self.assertEqual([row["fila"] for row in result["registros"]], [2, 4])
        for row in result["registros"]:
            self.assertEqual(Path(row["archivo"]), self.path)
            self.assertEqual(row["hoja"], "Entrada")
            self.assertEqual(row["celdas"]["codigo"]["coordenada"], f"A{row['fila']}")

    def test_duplicate_headers_rejected(self):
        book, _ = self.workbook([("A", 2)], headers=("codigo", "codigo"))
        self.save(book)
        with self.assertRaises(ValueError):
            self.read()

    def test_required_header_missing_rejected(self):
        book, _ = self.workbook([("A", 2)], headers=("codigo", "otro"))
        self.save(book)
        with self.assertRaises(ValueError):
            self.read()

    def test_empty_header_rejected(self):
        book, _ = self.workbook([("A", 2)], headers=("codigo", None))
        self.save(book)
        with self.assertRaises(ValueError):
            self.read()

    def test_sheet_selection_is_explicit_and_unknown_sheet_rejected(self):
        book, _ = self.workbook([("A", 2)])
        other = book.create_sheet("Esperado")
        other.append(("codigo", "cantidad"))
        other.append(("OTRO", 999))
        self.save(book)
        self.assertEqual(self.read()["registros"][0]["celdas"]["codigo"]["valor"], "A")
        with self.assertRaises(ValueError):
            leer_xlsx(self.path, "Inexistente", ["codigo"])

    def test_inert_formula_is_quarantined_without_losing_original(self):
        book, sheet = self.workbook([("A", "="), ("B", 2)])
        sheet["B2"].data_type = "f"
        self.save(book)
        result = self.read()
        self.assertEqual([row["fila"] for row in result["registros"]], [3])
        self.assertEqual(len(result["incidencias"]), 1)
        issue = result["incidencias"][0]
        self.assertEqual(issue["fila"], 2)
        self.assertEqual(issue["hoja"], "Entrada")
        self.assertEqual(Path(issue["archivo"]), self.path)
        self.assertIn("fórmula", issue["motivo"].lower())
        self.assertEqual(issue["celdas"]["cantidad"]["tipo"], "formula")
        self.assertEqual(issue["celdas"]["cantidad"]["valor"], "=")

    def test_invalid_file_rejected_without_creating_outputs(self):
        self.path.write_bytes(b"archivo de prueba no XLSX")
        before = self.path.read_bytes()
        with self.assertRaises(ValueError):
            self.read()
        self.assertEqual(self.path.read_bytes(), before)
        self.assertEqual(list(self.root.iterdir()), [self.path])

    def test_read_preserves_original_sha256_and_releases_file(self):
        book, _ = self.workbook([("000485", 1.5)])
        self.save(book)
        before = hashlib.sha256(self.path.read_bytes()).hexdigest()
        self.read()
        self.assertEqual(hashlib.sha256(self.path.read_bytes()).hexdigest(), before)
        renamed = self.root / "renombrado.xlsx"
        self.path.rename(renamed)
        renamed.rename(self.path)
        self.assertEqual(list(self.root.iterdir()), [self.path])

    def test_external_relationship_rejected(self):
        book, _ = self.workbook([("A", 2)])
        self.save(book)
        self.patch_zip({"xl/externalLinks/_rels/externalLink1.xml.rels": b'''<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="https://example.invalid/fixture.xlsx" TargetMode="External"/></Relationships>'''})
        with self.assertRaises(ValueError):
            self.read()

    def test_xml_document_type_rejected_without_expansion(self):
        book, _ = self.workbook([("A", 2)])
        self.save(book)
        self.patch_zip({"xl/worksheets/sheet1.xml": b'''<!DOCTYPE worksheet [<!ENTITY marker "inert">]><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>'''})
        with self.assertRaises(ValueError):
            self.read()

    def test_missing_dimension_cannot_hide_data(self):
        book, _ = self.workbook([("A", 2), ("B", 3)])
        self.save(book)
        with ZipFile(self.path) as archive:
            xml = archive.read("xl/worksheets/sheet1.xml")
        self.assertIn(b'ref="A1:B3"', xml)
        self.patch_zip({"xl/worksheets/sheet1.xml": xml.replace(b'ref="A1:B3"', b'ref="A1:A1"')})
        self.assertEqual([row["fila"] for row in self.read()["registros"]], [2, 3])

    def test_processing_limits_reject_actual_rows_columns_and_cells(self):
        book, _ = self.workbook([("A", 2), ("B", 3)])
        self.save(book)
        for limits in ({"max_filas": 2}, {"max_columnas": 1}, {"max_celdas": 4}):
            with self.subTest(limits=limits):
                with self.assertRaises(ValueError):
                    self.read(limites=limits)

    def test_zip_limits_reject_file_member_total_and_compression_sizes(self):
        book, _ = self.workbook([("A", 2)])
        self.save(book)
        for limits in (
            {"max_archivo_bytes": 100}, {"max_miembro_bytes": 100},
            {"max_descomprimido_bytes": 100}, {"max_ratio": 1}, {"max_miembros": 1},
        ):
            with self.subTest(limits=limits):
                with self.assertRaises(ValueError):
                    self.read(limites=limits)

    def test_cli_summary_does_not_publish_business_inventory(self):
        book, _ = self.workbook([("000485", 1.25)])
        self.save(book)
        result = subprocess.run(
            [sys.executable, "-B", str(ROOT / "dataclean.py"), "--xlsx", str(self.path),
             "--hoja", "Entrada", "--columnas", "codigo", "cantidad"],
            cwd=self.root, env={**os.environ, "PYTHONIOENCODING": "utf-8"},
            capture_output=True, text=True, encoding="utf-8", timeout=15,
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertNotIn("000485", result.stdout)
        self.assertFalse((self.root / "output").exists())


if __name__ == "__main__":
    unittest.main()
