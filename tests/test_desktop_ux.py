"""Regresión independiente de filtros, diagnóstico y privacidad de escritorio."""

import copy
import csv
import hashlib
import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import desktop_presenter as presenter

REFERENCE = Path(os.environ.get(
    "DATACLEAN_INVENTORY_REFERENCE",
    ROOT / "tests" / "fixtures" / "inventory_fixture.xlsx",
))
INVENTORY_HEADERS = ("id_fuente", "fecha_mov", "bodega", "sku", "lote", "vence",
                     "movimiento", "cantidad", "unidad")


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def finding(category, coordinate):
    return {"hoja": "Sintetica", "ubicacion": coordinate,
            "categoria": category, "descripcion": "Referencia sin valores"}


class DesktopUxTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory(prefix="dataclean-ux-qa-")
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)

    def workbook(self, *, catalog=True, wrong_catalog=False, wrong_input=False):
        path = self.root / "administrativo_sintetico.xlsx"
        book = Workbook()
        sheet = book.active
        sheet.title = "Entrada"
        sheet.append(("trabajador_ficticio", "periodo", "importe") if wrong_input
                     else INVENTORY_HEADERS)
        if wrong_input:
            sheet.append(("Persona Ficticia Alfa", "2026-11", "10,50"))
        else:
            sheet.append(("A01", "2026-11-23", "FR01", "000310", "000120",
                          "2026-12-02", "ENTRADA", "12,50", "kg"))
        if catalog:
            master = book.create_sheet("Catalogo")
            master.append(("sku", "producto") if wrong_catalog
                          else ("sku", "producto", "unidad_base"))
            master.append(("000310", "Producto ficticio") if wrong_catalog
                          else ("000310", "Producto ficticio", "kg"))
        book.save(path)
        book.close()
        return path

    def safe_failure(self, path, sheet):
        before = digest(path)
        with self.assertRaises(ValueError) as failure:
            presenter.procesar("Inventarios", path, sheet)
        message = presenter.mensaje_error(failure.exception)
        self.assertNotIn(str(path), message)
        self.assertNotIn("Persona Ficticia", message)
        self.assertNotIn("HOJA_PRIVADA", message)
        self.assertNotIn("Traceback", message)
        self.assertEqual(digest(path), before)
        return message.casefold()

    def test_default_filters_apply_before_limit_and_keep_full_result(self):
        original = [finding("Observación · fórmula", f"A{i}") for i in range(1, 1201)]
        original += [finding("Observación · fila oculta", "B1201"),
                     finding("Error almacenado", "C1202")]
        before = copy.deepcopy(original)
        view = presenter.filtrar_hallazgos(original)
        self.assertEqual(view["total"], 1202)
        self.assertEqual(view["coincidentes"], 2)
        self.assertEqual(view["visibles"], 2)
        self.assertEqual({row["ubicacion"] for row in view["filas"]}, {"B1201", "C1202"})
        self.assertEqual(original, before)

    def test_show_all_filter_counts_and_empty_selection_are_explicit(self):
        rows = [finding("Observación · fórmula", f"A{i}") for i in range(1, 1206)]
        before = copy.deepcopy(rows)
        all_view = presenter.filtrar_hallazgos(rows, presenter.CATEGORIAS_FILTRO)
        self.assertEqual((all_view["visibles"], all_view["coincidentes"], all_view["total"]),
                         (1000, 1205, 1205))
        none_view = presenter.filtrar_hallazgos(rows, ())
        self.assertEqual(none_view["filas"], [])
        self.assertEqual((none_view["visibles"], none_view["coincidentes"], none_view["total"]),
                         (0, 0, 1205))
        self.assertEqual(rows, before)

    def test_classification_distinguishes_errors_warnings_and_observations(self):
        cases = [
            ("Error almacenado", "Errores almacenados", "Error"),
            ("Observación · fila oculta", "Contenido oculto", "Advertencia"),
            ("Observación · columna oculta", "Contenido oculto", "Advertencia"),
            ("Observación · hoja oculta", "Contenido oculto", "Advertencia"),
            ("Observación · combinación", "Celdas combinadas", "Observación estructural"),
            ("Observación · fórmula", "Fórmulas", "Observación estructural"),
            ("Observación · encabezado", "Encabezados y bloques candidatos", "Observación estructural"),
            ("Observación · bloque repetido", "Encabezados y bloques candidatos", "Observación estructural"),
        ]
        for category, group, level in cases:
            with self.subTest(category=category):
                observed = presenter.clasificar_hallazgo(finding(category, "A1"))
                self.assertEqual(observed["categoria_filtro"], group)
                self.assertEqual(observed["nivel"], level)

    def test_filtering_does_not_reduce_complete_export(self):
        rows = [finding("Observación · fórmula", f"A{i}") for i in range(1, 1101)]
        rows.append(finding("Error almacenado", "B1101"))
        result = {"modo": "Inspector Excel", "hallazgos": rows, "datos": {"marca": "original"}}
        original = copy.deepcopy(result)
        view = presenter.filtrar_hallazgos(result["hallazgos"])
        self.assertEqual(view["visibles"], 1)
        export = presenter.exportar(result, self.root)
        with (export / "hallazgos.csv").open(encoding="utf-8-sig", newline="") as stream:
            exported = list(csv.DictReader(stream, delimiter=";"))
        self.assertEqual(len(exported), 1101)
        self.assertEqual(exported[-1]["ubicacion"], "B1101")
        self.assertEqual(result, original)

    def test_incompatible_synthetic_administrative_book_explains_missing_catalog(self):
        message = self.safe_failure(self.workbook(catalog=False, wrong_input=True), "Entrada")
        self.assertIn("catalog", message)
        self.assertIn("inventario", message)

    def test_missing_sheet_is_distinct_from_missing_input_columns(self):
        path = self.workbook()
        missing = self.safe_failure(path, "HOJA_PRIVADA_INEXISTENTE")
        self.assertIn("hoja", missing)
        self.assertTrue("seleccion" in missing or "existe" in missing or "encontr" in missing)
        path = self.workbook(wrong_input=True)
        incompatible = self.safe_failure(path, "Entrada")
        self.assertTrue("columna" in incompatible or "esquema" in incompatible)
        self.assertNotEqual(missing, incompatible)

    def test_incomplete_catalog_headers_are_diagnosed_without_values(self):
        message = self.safe_failure(self.workbook(wrong_catalog=True), "Entrada")
        self.assertIn("catalog", message)
        self.assertTrue("columna" in message or "estructura" in message or "esquema" in message)

    def test_file_size_limit_is_reported_without_running_inspection(self):
        path = self.root / "grande_sintetico.xlsx"
        with path.open("wb") as stream:
            stream.truncate(20 * 1024 * 1024 + 1)
        with patch("desktop_presenter.inspeccionar_libro",
                   side_effect=AssertionError("No debe inspeccionar el archivo grande")):
            with self.assertRaises(ValueError) as failure:
                presenter.procesar("Inspector Excel", path)
        message = presenter.mensaje_error(failure.exception).casefold()
        self.assertTrue("tamaño" in message or "grande" in message or "20" in message)
        self.assertIn("límite", message)
        self.assertNotIn(str(path).casefold(), message)

    def test_inventory_adverse_remains_compatible_and_source_unchanged(self):
        before = digest(REFERENCE)
        result = presenter.procesar("Inventarios", REFERENCE, "Entrada_adversa")
        data = result["datos"]
        self.assertEqual(data["recibidas"], 14)
        self.assertEqual([len(data[key]) for key in ("aceptadas", "omitidas", "cuarentena")],
                         [5, 1, 8])
        self.assertEqual(len(data["incidencias"]), 9)
        self.assertEqual(digest(REFERENCE), before)


if __name__ == "__main__":
    unittest.main()
