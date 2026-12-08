"""Integración independiente de presentación local con libros sintéticos."""

import csv
import hashlib
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import desktop_presenter


def sha256(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


class DesktopIntegrationTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory(prefix="dataclean-desktop-qa-")
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        self.path = self.root / "sintetico.xlsx"

    def inventory_fixture(self):
        book = Workbook()
        catalog = book.active
        catalog.title = "Catalogo"
        catalog.append(("sku", "producto", "unidad_base"))
        catalog.append(("000310", "PRODUCTO_PRIVADO_SINTETICO", "kg"))
        sheet = book.create_sheet("Entrada")
        sheet.append(("id_fuente", "fecha_mov", "bodega", "sku", "lote", "vence",
                      "movimiento", "cantidad", "unidad"))
        sheet.append(("ORIGEN_PRIVADO_1", "2026-11-23", "FR01", "000310", "000120",
                      "2026-12-02", "ENTRADA", "12,50", "kg"))
        sheet.append(("ORIGEN_PRIVADO_2", "2026-11-24", "FR01", "000310", "000120",
                      "2026-12-02", "SALIDA", "20", "kg"))
        book.save(self.path)
        book.close()

    def inspector_fixture(self):
        book = Workbook()
        sheet = book.active
        sheet.title = "Revision"
        sheet.merge_cells("A1:C1")
        sheet["A1"] = "CONTENIDO_PRIVADO_SINTETICO"
        sheet["B3"] = "DATO_OCULTO_PRIVADO"
        sheet.row_dimensions[3].hidden = True
        sheet.column_dimensions["B"].hidden = True
        sheet["D4"] = "=0"
        sheet["F5"] = "#DIV/0!"
        book.save(self.path)
        book.close()

    def public_text(self, result):
        return json.dumps({"resumen": result["resumen"], "hallazgos": result["hallazgos"]},
                          ensure_ascii=False)

    def test_inventory_processing_uses_engine_without_automatic_exports_or_values(self):
        self.inventory_fixture()
        before = sha256(self.path)
        paths = set(self.root.iterdir())
        result = desktop_presenter.procesar("Inventarios", self.path, "Entrada")
        self.assertEqual(result["modo"], "Inventarios")
        self.assertEqual(len(result["datos"]["aceptadas"]), 1)
        self.assertEqual(len(result["datos"]["cuarentena"]), 1)
        self.assertEqual(str(result["datos"]["saldos"][0]["saldo"]), "12.50")
        self.assertEqual(len(result["hallazgos"]), 1)
        finding = result["hallazgos"][0]
        self.assertEqual(finding["hoja"], "Entrada")
        self.assertTrue(finding["ubicacion"])
        text = self.public_text(result)
        for secret in ("ORIGEN_PRIVADO", "PRODUCTO_PRIVADO", "000120", "20 kg"):
            self.assertNotIn(secret, text)
        self.assertEqual(set(self.root.iterdir()), paths)
        self.assertEqual(sha256(self.path), before)

    def test_inspector_prioritizes_locations_and_uses_neutral_observations(self):
        self.inspector_fixture()
        before = sha256(self.path)
        result = desktop_presenter.procesar("Inspector Excel", self.path)
        findings = result["hallazgos"]
        self.assertTrue(findings)
        self.assertEqual(findings[0]["categoria"], "Error almacenado")
        self.assertEqual(findings[0]["ubicacion"], "F5")
        locations = " ".join(row["ubicacion"] for row in findings)
        self.assertIn("B3", locations)
        self.assertIn("F5", locations)
        self.assertIn("D4", locations)
        self.assertIn("A1:C1", locations)
        text = self.public_text(result)
        self.assertNotIn("CONTENIDO_PRIVADO", text)
        self.assertNotIn("DATO_OCULTO", text)
        self.assertNotIn("=0", text)
        self.assertNotIn("#DIV/0!", text)
        self.assertIn("cero candidatos", desktop_presenter.AVISO_BLOQUES.casefold())
        self.assertIn("no significa ausencia", desktop_presenter.AVISO_BLOQUES.casefold())
        self.assertEqual(sha256(self.path), before)
        self.assertEqual(list(self.root.iterdir()), [self.path])

    def test_explicit_sheet_listing_is_read_only_and_missing_selection_rejected(self):
        self.inventory_fixture()
        before = sha256(self.path)
        self.assertEqual(desktop_presenter.listar_hojas(self.path), ["Catalogo", "Entrada"])
        with self.assertRaises(ValueError):
            desktop_presenter.procesar("Inventarios", self.path)
        self.assertEqual(sha256(self.path), before)

    def test_voluntary_inventory_export_uses_chosen_directory_and_preserves_history(self):
        self.inventory_fixture()
        result = desktop_presenter.procesar("Inventarios", self.path, "Entrada")
        before = sha256(self.path)
        destination = self.root / "elegida"
        destination.mkdir()
        first = Path(desktop_presenter.exportar(result, destination))
        self.assertEqual(first.parent.resolve(), destination.resolve())
        self.assertEqual({p.name for p in first.iterdir()},
                         {"movimientos.csv", "incidencias.csv", "saldos.csv"})
        old_hashes = {p.name: sha256(p) for p in first.iterdir()}
        second = Path(desktop_presenter.exportar(result, destination))
        self.assertNotEqual(first, second)
        self.assertEqual({p.name: sha256(p) for p in first.iterdir()}, old_hashes)
        self.assertEqual(sha256(self.path), before)

    def test_inspector_export_contains_only_location_findings_and_preserves_source(self):
        self.inspector_fixture()
        result = desktop_presenter.procesar("Inspector Excel", self.path)
        before = sha256(self.path)
        destination = self.root / "elegida"
        destination.mkdir()
        report = Path(desktop_presenter.exportar(result, destination))
        self.assertEqual(report.parent.resolve(), destination.resolve())
        files = list(report.iterdir())
        self.assertEqual(len(files), 1)
        raw = files[0].read_text(encoding="utf-8-sig")
        for secret in ("CONTENIDO_PRIVADO", "DATO_OCULTO", "=0", "#DIV/0!"):
            self.assertNotIn(secret, raw)
        with files[0].open(encoding="utf-8-sig", newline="") as stream:
            rows = list(csv.DictReader(stream, delimiter=";"))
        self.assertEqual(len(rows), len(result["hallazgos"]))
        self.assertEqual(sha256(self.path), before)

    def test_failed_inventory_export_leaves_no_published_or_preparation_directory(self):
        self.inventory_fixture()
        result = desktop_presenter.procesar("Inventarios", self.path, "Entrada")
        destination = self.root / "elegida"
        destination.mkdir()
        first = Path(desktop_presenter.exportar(result, destination))
        before = {p.name: sha256(p) for p in first.iterdir()}
        import builtins
        original_open = builtins.open

        def reject_report(file, *args, **kwargs):
            if Path(file).name == "incidencias.csv" and kwargs.get("mode") == "x":
                raise OSError("DETALLE_PRIVADO_NO_MOSTRAR")
            return original_open(file, *args, **kwargs)

        with patch("builtins.open", side_effect=reject_report):
            with self.assertRaises((OSError, ValueError)):
                desktop_presenter.exportar(result, destination)
        self.assertEqual(list(destination.iterdir()), [first])
        self.assertEqual({p.name: sha256(p) for p in first.iterdir()}, before)

    def test_imports_do_not_create_ui_or_write_history(self):
        result = subprocess.run(
            [sys.executable, "-B", "-c",
             "import sys; sys.path.insert(0, sys.argv[1]); import desktop_app; import desktop_presenter",
             str(ROOT)], cwd=self.root, capture_output=True, text=True, timeout=15,
            env={**os.environ, "PYTHONIOENCODING": "utf-8"},
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(result.stdout, "")
        self.assertEqual(list(self.root.iterdir()), [])

    def test_error_messages_do_not_expose_original_exception_details(self):
        for error in (ValueError("VALOR_PRIVADO"), OSError("RUTA_PRIVADA"),
                      RuntimeError("FORMULA_PRIVADA")):
            with self.subTest(type=type(error).__name__):
                message = desktop_presenter.mensaje_error(error)
                self.assertIsInstance(message, str)
                self.assertTrue(message.strip())
                self.assertNotIn("PRIVAD", message)


if __name__ == "__main__":
    unittest.main()
