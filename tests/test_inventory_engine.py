"""Aceptación independiente de inventario, con oráculos de solo lectura."""

import csv
import hashlib
import json
import os
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from inventory_engine import procesar_inventario, exportar_inventario

REFERENCE = Path(os.environ.get(
    "DATACLEAN_INVENTORY_REFERENCE",
    ROOT / "tests" / "fixtures" / "inventory_fixture.xlsx",
))
HEADERS = ("id_fuente", "fecha_mov", "bodega", "sku", "lote", "vence",
           "movimiento", "cantidad", "unidad")


def sha256(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def oracle_rows(book, sheet):
    iterator = book[sheet].iter_rows(values_only=True)
    headers = next(iterator)
    return [dict(zip(headers, row)) for row in iterator if any(v is not None for v in row)]


def comparable(row):
    result = {key: row[key] for key in HEADERS}
    for key in ("fecha_mov", "vence"):
        value = result[key]
        if isinstance(value, (date, datetime)):
            result[key] = value.strftime("%Y-%m-%d")
    result["cantidad"] = Decimal(str(result["cantidad"]))
    return result


class InventoryAcceptanceTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory(prefix="dataclean-inventory-qa-")
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        self.path = self.root / "inventario.xlsx"

    def movement(self, identifier="A01", **updates):
        row = dict(zip(HEADERS, (identifier, "2026-11-23", "FR01", "000310", "000120",
                                "2026-12-02", "ENTRADA", "1", "kg")))
        row.update(updates)
        return row

    def fixture(self, rows, catalog=None):
        book = Workbook()
        sheet = book.active
        sheet.title = "Catalogo"
        sheet.append(("sku", "producto", "unidad_base"))
        for row in catalog or [("000310", "Producto sintético", "kg")]:
            sheet.append(row)
        sheet = book.create_sheet("Entrada")
        sheet.append(HEADERS)
        for row in rows:
            sheet.append([row[key] for key in HEADERS])
        book.save(self.path)
        book.close()

    def process(self, rows, catalog=None):
        self.fixture(rows, catalog)
        before = sha256(self.path)
        result = procesar_inventario(self.path, "Entrada")
        self.assertEqual(sha256(self.path), before)
        self.reconcile(result)
        return result

    def reconcile(self, result):
        self.assertEqual(result["recibidas"], len(result["aceptadas"]) + len(result["omitidas"])
                         + len(result["cuarentena"]))
        self.assertEqual(len(result["incidencias"]), len(result["omitidas"]) + len(result["cuarentena"]))

    def test_sector_clean_and_adverse_match_independent_oracles(self):
        before = sha256(REFERENCE)
        book = load_workbook(REFERENCE, read_only=True, data_only=False, keep_links=False)
        try:
            expected_saldos = oracle_rows(book, "Saldo_esperado")
            expected_issues = oracle_rows(book, "Incidencias")
            for source, expected, counts in (
                ("Entrada_limpia", "Esperado_limpio", (5, 5, 0, 0)),
                ("Entrada_adversa", "Esperado_adverso", (14, 5, 1, 8)),
            ):
                with self.subTest(source=source):
                    result = procesar_inventario(REFERENCE, source)
                    self.reconcile(result)
                    self.assertEqual((result["recibidas"], len(result["aceptadas"]),
                                      len(result["omitidas"]), len(result["cuarentena"])), counts)
                    self.assertEqual(
                        {row["id_fuente"]: comparable(row) for row in result["aceptadas"]},
                        {row["id_fuente"]: comparable(row) for row in oracle_rows(book, expected)},
                    )
                    actual_saldos = {
                        (row["bodega"], row["sku"], row["lote"]):
                        (str(row["vence"])[:10], row["unidad"], row["saldo"])
                        for row in result["saldos"]
                    }
                    expected_balances = {
                        (row["bodega"], row["sku"], row["lote"]):
                        (row["vence"], row["unidad"], Decimal(str(row["saldo"])))
                        for row in expected_saldos
                    }
                    self.assertEqual(actual_saldos, expected_balances)
                    self.assertTrue(all(isinstance(row["saldo"], Decimal) for row in result["saldos"]))
                    issue_fields = ("id_fuente", "incidencia", "accion", "motivo")
                    self.assertEqual(
                        {row["id_fuente"]: {k: row[k] for k in issue_fields} for row in result["incidencias"]},
                        {row["id_fuente"]: row for row in expected_issues} if source == "Entrada_adversa" else {},
                    )
                    source_ids = {
                        row["id_fuente"]: number
                        for number, row in enumerate(oracle_rows(book, source), start=2)
                    }
                    for row in [*result["aceptadas"], *result["incidencias"]]:
                        self.assertEqual(Path(row["archivo"]), REFERENCE)
                        self.assertEqual(row["hoja"], source)
                        self.assertEqual(row["fila"], source_ids[row["id_fuente"]])
        finally:
            book.close()
        self.assertEqual(sha256(REFERENCE), before)

    def test_unordered_rows_are_processed_by_date_then_source_identifier(self):
        rows = [self.movement("A03", fecha_mov="2026-11-24", movimiento="SALIDA", cantidad="0,2"),
                self.movement("A02", cantidad="0,2"), self.movement("A01", cantidad="0,1")]
        result = self.process(rows)
        self.assertEqual([row["id_fuente"] for row in result["aceptadas"]], ["A01", "A02", "A03"])
        self.assertEqual(result["saldos"][0]["saldo"], Decimal("0.1"))
        self.assertEqual(result["incidencias"], [])

    def test_only_accepted_operational_duplicates_are_omitted(self):
        rows = [self.movement("A03", fecha_mov="2026-11-25", cantidad="4"),
                self.movement("A02", fecha_mov="2026-11-24", movimiento="SALIDA", cantidad="2"),
                self.movement("A01", movimiento="SALIDA", cantidad="2"),
                self.movement("A04", fecha_mov="2026-11-26", cantidad="1"),
                self.movement("A05", fecha_mov="2026-11-26", cantidad="1,000")]
        result = self.process(rows)
        self.assertEqual({row["id_fuente"] for row in result["cuarentena"]}, {"A01", "A02"})
        self.assertEqual([row["id_fuente"] for row in result["omitidas"]], ["A05"])
        self.assertEqual(result["saldos"][0]["saldo"], Decimal("5"))

    def test_rejected_exit_does_not_fix_expiry_or_mutate_balance(self):
        result = self.process([
            self.movement("A01", movimiento="SALIDA", cantidad="10", vence="2026-12-01"),
            self.movement("A02", fecha_mov="2026-11-24", cantidad="4"),
            self.movement("A03", fecha_mov="2026-11-25", cantidad="2", vence="2026-12-03"),
            self.movement("A04", fecha_mov="2026-11-26", movimiento="SALIDA", cantidad="5"),
            self.movement("A05", fecha_mov="2026-11-27", movimiento="SALIDA", cantidad="1"),
        ])
        self.assertEqual([row["id_fuente"] for row in result["aceptadas"]], ["A02", "A05"])
        self.assertEqual(result["saldos"][0]["saldo"], Decimal("3"))
        self.assertEqual(str(result["saldos"][0]["vence"])[:10], "2026-12-02")
        self.assertEqual({r["incidencia"] for r in result["cuarentena"]}, {"SALDO_NEGATIVO", "VENCE_CONFLICTO"})

    def test_decimal_precision_exceeds_default_context_without_rounding(self):
        amount = "123456789012345678901234567890.123456789"
        result = self.process([
            self.movement("A01", cantidad=amount),
            self.movement("A02", fecha_mov="2026-11-24", cantidad="0.000000001"),
        ])
        self.assertEqual(result["saldos"][0]["saldo"], Decimal("123456789012345678901234567890.123456790"))

    def test_native_dates_normalization_and_textual_identifiers(self):
        result = self.process([self.movement(
            bodega=" fr01 ", sku=" 000310 ", lote=" 000120 ", unidad=" KG ",
            movimiento=" entrada ", fecha_mov=datetime(2026, 11, 23), vence=date(2026, 12, 2),
            cantidad="0,125")])
        row = result["aceptadas"][0]
        self.assertEqual((row["bodega"], row["sku"], row["lote"], row["unidad"], row["movimiento"]),
                         ("FR01", "000310", "000120", "kg", "ENTRADA"))
        self.assertEqual(row["cantidad"], Decimal("0.125"))

    def test_numeric_sku_and_lot_are_rejected_without_mask_reconstruction(self):
        result = self.process([self.movement("A01", sku=310), self.movement("A02", lote=120)])
        self.assertEqual(result["aceptadas"], [])
        self.assertEqual(len(result["cuarentena"]), 2)

    def test_nonfinite_boolean_and_nonpositive_quantities_are_quarantined(self):
        values = ("NaN", "Infinity", "-Infinity", True, False, "0", "-0,1", "1,2,3")
        result = self.process([self.movement(f"A{i:02}", cantidad=value) for i, value in enumerate(values)])
        self.assertEqual(result["aceptadas"], [])
        self.assertEqual(len(result["cuarentena"]), len(values))

    def test_duplicate_or_invalid_catalog_aborts_without_guessing(self):
        for catalog in ([("000310", "Uno", "kg"), ("000310", "Dos", "und")],
                        [(310, "Producto", "kg")]):
            with self.subTest(catalog=catalog):
                self.fixture([self.movement()], catalog)
                before = sha256(self.path)
                with self.assertRaises(ValueError):
                    procesar_inventario(self.path, "Entrada")
                self.assertEqual(sha256(self.path), before)

    def test_formula_rows_keep_original_evidence_and_reconcile(self):
        result = self.process([
            self.movement("A01", cantidad="="),
            self.movement("A02", lote="\u200b＝"),
            self.movement("A03", cantidad="2"),
        ])
        self.assertEqual([row["id_fuente"] for row in result["aceptadas"]], ["A03"])
        self.assertEqual(len(result["cuarentena"]), 2)
        for row in result["cuarentena"]:
            originals = row["datos_originales"]
            self.assertIsInstance(originals, dict)
            self.assertEqual(originals["id_fuente"]["valor"], row["id_fuente"])
        self.assertEqual(result["cuarentena"][0]["datos_originales"]["cantidad"]["valor"], "=")

    def test_exports_preserve_inputs_and_previous_complete_reports(self):
        result = self.process([self.movement("A01", cantidad="0,1"),
                               self.movement("A02", fecha_mov="2026-11-24", cantidad="0,2")])
        before = sha256(self.path)
        cwd = Path.cwd()
        try:
            os.chdir(self.root)
            first = Path(exportar_inventario(result))
            snapshots = {p.name: p.read_bytes() for p in first.iterdir()}
            self.assertEqual(set(snapshots), {"movimientos.csv", "incidencias.csv", "saldos.csv"})
            second = Path(exportar_inventario(result))
            self.assertNotEqual(first, second)
            self.assertEqual({p.name: p.read_bytes() for p in first.iterdir()}, snapshots)
            self.assertEqual({p.name: p.read_bytes() for p in second.iterdir()}, snapshots)
            with (second / "saldos.csv").open(encoding="utf-8-sig", newline="") as stream:
                rows = list(csv.DictReader(stream, delimiter=";"))
            self.assertEqual(Decimal(rows[0]["saldo"]), Decimal("0.3"))
        finally:
            os.chdir(cwd)
        self.assertEqual(sha256(self.path), before)

    def test_partial_second_report_failure_publishes_nothing_and_preserves_history(self):
        result = self.process([self.movement()])
        cwd = Path.cwd()
        before = sha256(self.path)
        try:
            os.chdir(self.root)
            first = Path(exportar_inventario(result))
            snapshots = {p.name: p.read_bytes() for p in first.iterdir()}
            real_open = open

            def fail_second(file, *args, **kwargs):
                if Path(file).name == "incidencias.csv" and kwargs.get("mode") == "x":
                    with real_open(file, *args, **kwargs) as stream:
                        stream.write("fragmento sintético")
                    raise OSError("fallo independiente en segundo reporte")
                return real_open(file, *args, **kwargs)

            with patch("builtins.open", side_effect=fail_second):
                with self.assertRaisesRegex(OSError, "fallo independiente"):
                    exportar_inventario(result)
            self.assertEqual(list(Path("output").iterdir()), [first])
            self.assertEqual({p.name: p.read_bytes() for p in first.iterdir()}, snapshots)
        finally:
            os.chdir(cwd)
        self.assertEqual(sha256(self.path), before)

    def test_actual_formula_cell_is_quarantined_with_typed_evidence(self):
        self.fixture([self.movement()])
        book = load_workbook(self.path)
        book["Entrada"]["H2"] = "="
        book["Entrada"]["H2"].data_type = "f"
        book.save(self.path)
        book.close()
        before = sha256(self.path)
        result = procesar_inventario(self.path, "Entrada")
        self.reconcile(result)
        self.assertEqual(result["aceptadas"], [])
        self.assertEqual(len(result["cuarentena"]), 1)
        original = result["cuarentena"][0]["datos_originales"]["cantidad"]
        self.assertEqual(original["valor"], "=")
        self.assertEqual((original["tipo"], original["tipo_excel"]), ("formula", "f"))
        self.assertEqual(sha256(self.path), before)

    def test_invalid_dates_movement_and_sku_format_cannot_change_balances(self):
        result = self.process([
            self.movement("A01", fecha_mov="31/11/2026"),
            self.movement("A02", vence="2026-02-30"),
            self.movement("A03", movimiento="AJUSTE"),
            self.movement("A04", sku="310"),
            self.movement("A05", sku="０００３１０"),
        ])
        self.assertEqual(result["aceptadas"], [])
        self.assertEqual(len(result["cuarentena"]), 5)
        self.assertEqual(result["saldos"], [])

    def test_cli_inventory_and_import_are_isolated(self):
        self.fixture([self.movement()])
        invocation = subprocess.run(
            [sys.executable, "-B", str(ROOT / "dataclean.py"), "--inventario", str(self.path),
             "--hoja", "Entrada"], cwd=self.root, capture_output=True, text=True,
            encoding="utf-8", env={**os.environ, "PYTHONIOENCODING": "utf-8"}, timeout=15,
        )
        self.assertEqual(invocation.returncode, 0, invocation.stderr)
        (run,) = (self.root / "output").iterdir()
        self.assertEqual({p.name for p in run.iterdir()},
                         {"movimientos.csv", "incidencias.csv", "saldos.csv"})
        empty = self.root / "importacion"
        empty.mkdir()
        imported = subprocess.run(
            [sys.executable, "-B", "-c", "import sys; sys.path.insert(0, sys.argv[1]); import inventory_engine",
             str(ROOT)], cwd=empty, capture_output=True, text=True, encoding="utf-8", timeout=15,
        )
        self.assertEqual(imported.returncode, 0, imported.stderr)
        self.assertEqual(imported.stdout, "")
        self.assertEqual(list(empty.iterdir()), [])


if __name__ == "__main__":
    unittest.main()
