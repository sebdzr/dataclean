"""Pruebas del flujo CSV con archivos sintéticos aislados."""

import csv
import json
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path


APP = Path(__file__).resolve().parents[1] / "dataclean.py"
HEADER_A = "codigo,producto,stock\n"
HEADER_B = "id;nombre;cantidad\n"
INVENTORY_COLUMNS = ["codigo", "producto", "stock"]
ISSUE_COLUMNS = ["archivo", "registro", "datos_originales", "motivo"]


class CsvFlowTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory(prefix="dataclean-qa-")
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        self.data = self.root / "data"
        self.data.mkdir()
        self.input_a = self.data / "sucursal_a.csv"
        self.input_b = self.data / "sucursal_b.csv"

    def write_inputs(self, a=HEADER_A, b=HEADER_B, encoding_a="utf-8"):
        self.input_a.write_bytes(a.encode(encoding_a))
        self.input_b.write_bytes(b.encode("utf-8"))

    def execute(self, *args):
        return subprocess.run(
            [sys.executable, "-B", *args],
            cwd=self.root,
            env={**os.environ, "PYTHONIOENCODING": "utf-8"},
            capture_output=True,
            encoding="utf-8",
            timeout=15,
        )

    def run_cli(self):
        return self.execute(str(APP))

    def runs(self):
        return sorted((self.root / "output").glob("ejecucion-*"))

    def successful_run(self):
        result = self.run_cli()
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(len(self.runs()), 1)
        return self.runs()[0], result

    def read_report(self, run, name, columns):
        path = run / name
        self.assertTrue(path.read_bytes().startswith(b"\xef\xbb\xbf"))
        with path.open(encoding="utf-8-sig", newline="") as stream:
            reader = csv.DictReader(stream, delimiter=";")
            self.assertEqual(reader.fieldnames, columns)
            return list(reader)

    def inventory(self, run):
        return self.read_report(run, "inventario.csv", INVENTORY_COLUMNS)

    def issues(self, run):
        return self.read_report(run, "incidencias.csv", ISSUE_COLUMNS)

    def test_maps_branch_headers_and_sums_stock(self):
        self.write_inputs(
            HEADER_A + "001,Arroz, 002 \n002,Sal,0\n",
            HEADER_B + "001;Arroz;3\n003;Pera;7\n",
        )
        run, result = self.successful_run()
        self.assertEqual(
            self.inventory(run),
            [
                {"codigo": "001", "producto": "Arroz", "stock": "5"},
                {"codigo": "002", "producto": "Sal", "stock": "0"},
                {"codigo": "003", "producto": "Pera", "stock": "7"},
            ],
        )
        self.assertEqual(self.issues(run), [])
        self.assertIn("Productos distintos: 3", result.stdout)
        self.assertIn("Stock total: 12", result.stdout)
        self.assertIn("Total incidencias: 0", result.stdout)

    def test_preserves_leading_zeroes_and_distinguishes_codes(self):
        self.write_inputs(HEADER_A + "001,Lima,2\n1,Lima,3\n")
        run, _ = self.successful_run()
        self.assertEqual(
            [(row["codigo"], row["stock"]) for row in self.inventory(run)],
            [("001", "2"), ("1", "3")],
        )

    def test_text_matching_preserves_spaces_and_case(self):
        self.write_inputs(
            HEADER_A + " 01 ,Lima,1\n01,Lima,2\n02,Sal,3\n",
            HEADER_B + "02;sal;4\n",
        )
        run, _ = self.successful_run()
        self.assertEqual([row["codigo"] for row in self.inventory(run)], [" 01 ", "01"])
        self.assertEqual(len(self.issues(run)), 2)

    def test_reports_invalid_fields_and_keeps_original_data(self):
        self.write_inputs(
            HEADER_A
            + "  ,Válido,1\n004, ,2\n005,Papel,\n006,Papel,-1\n"
            + "007,Papel,2.5\n008,Papel,no disponible\n009,Agua,4\n"
        )
        run, _ = self.successful_run()
        rows = self.issues(run)
        self.assertEqual([row["registro"] for row in rows], list("234567"))
        self.assertTrue(all(row["archivo"] == "data/sucursal_a.csv" for row in rows))
        self.assertEqual(
            [row["motivo"] for row in rows],
            [
                "Código vacío",
                "Producto vacío",
                "Stock no entero",
                "Stock negativo",
                "Stock no entero",
                "Stock no entero",
            ],
        )
        self.assertEqual(
            json.loads(rows[0]["datos_originales"]),
            {"codigo": "  ", "producto": "Válido", "stock": "1"},
        )
        self.assertEqual(
            self.inventory(run), [{"codigo": "009", "producto": "Agua", "stock": "4"}]
        )

    def test_rejects_conflicting_group_and_keeps_branch_provenance(self):
        self.write_inputs(
            HEADER_A + "A,Arroz,4\nB,Sal,6\n",
            HEADER_B + "A;Avena;8\n",
        )
        run, _ = self.successful_run()
        self.assertEqual([row["codigo"] for row in self.inventory(run)], ["B"])
        rows = self.issues(run)
        self.assertEqual(
            [(row["archivo"], row["registro"], row["motivo"]) for row in rows],
            [
                ("data/sucursal_a.csv", "2", "Código asociado a distintos productos"),
                ("data/sucursal_b.csv", "2", "Código asociado a distintos productos"),
            ],
        )
        self.assertEqual(
            json.loads(rows[1]["datos_originales"]),
            {"id": "A", "nombre": "Avena", "cantidad": "8"},
        )

    def test_excludes_entire_group_when_one_branch_has_duplicate(self):
        self.write_inputs(
            HEADER_A + "A,Arroz,2\nA,Arroz,2\n",
            HEADER_B + "A;Arroz;9\n",
        )
        run, _ = self.successful_run()
        self.assertEqual(self.inventory(run), [])
        rows = self.issues(run)
        self.assertEqual(
            [(row["archivo"], row["registro"]) for row in rows],
            [
                ("data/sucursal_a.csv", "2"),
                ("data/sucursal_a.csv", "3"),
                ("data/sucursal_b.csv", "2"),
            ],
        )
        self.assertEqual(
            {row["motivo"] for row in rows}, {"Código repetido en el mismo archivo"}
        )

    def test_exports_accents_delimiters_quotes_and_multiline_fields(self):
        self.write_inputs(
            HEADER_A + 'Z,"Piña, café; ""fino""\nsegunda línea",2\n',
            HEADER_B + 'K;"Ñame; ""lote""";1\n',
        )
        run, _ = self.successful_run()
        self.assertEqual(
            [row["producto"] for row in self.inventory(run)],
            ['Piña, café; "fino"\nsegunda línea', 'Ñame; "lote"'],
        )

    def test_reports_logical_record_after_blank_and_multiline_rows(self):
        self.write_inputs(HEADER_A + '\nA,"Primera\nsegunda",2\nB,Otro,-2\n')
        run, _ = self.successful_run()
        rows = self.issues(run)
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["registro"], "3")
        self.assertEqual(json.loads(rows[0]["datos_originales"])["codigo"], "B")

    def test_header_only_inputs_create_header_only_reports(self):
        self.write_inputs()
        run, _ = self.successful_run()
        self.assertEqual(self.inventory(run), [])
        self.assertEqual(self.issues(run), [])

    def test_zero_byte_input_fails_without_publishing_reports(self):
        self.write_inputs(a="")
        result = self.run_cli()
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("Faltan columnas en data/sucursal_a.csv", result.stderr)
        self.assertFalse((self.root / "output").exists())

    def test_missing_required_column_fails_without_publishing_reports(self):
        self.write_inputs(b="id;cantidad\nX;4\n")
        result = self.run_cli()
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("Faltan columnas en data/sucursal_b.csv", result.stderr)
        self.assertFalse((self.root / "output").exists())

    def test_short_row_is_rejected_and_next_record_survives(self):
        self.write_inputs(HEADER_A + "A,Arroz\nB,Sal,2\n")
        run, _ = self.successful_run()
        self.assertEqual([row["codigo"] for row in self.inventory(run)], ["B"])
        rows = self.issues(run)
        self.assertEqual(
            [(row["registro"], row["motivo"]) for row in rows],
            [("2", "Stock no entero")],
        )
        self.assertIsNone(json.loads(rows[0]["datos_originales"])["stock"])

    def test_excess_fields_are_rejected_or_reported_without_data_loss(self):
        self.write_inputs(HEADER_A + "A,Arroz,2,excede\nB,Sal,3\n")
        result = self.run_cli()
        if result.returncode:
            self.assertIn("data/sucursal_a.csv", result.stderr)
            self.assertEqual(self.runs(), [])
        else:
            (run,) = self.runs()
            self.assertEqual([row["codigo"] for row in self.inventory(run)], ["B"])
            rows = self.issues(run)
            self.assertEqual([row["registro"] for row in rows], ["2"])
            self.assertIn("excede", rows[0]["datos_originales"])

    def test_unclosed_quoted_field_that_swallows_stock_is_reported(self):
        self.write_inputs(HEADER_A + 'A,"Arroz,2\nB,Sal,3\n')
        result = self.run_cli()
        if result.returncode:
            self.assertIn("data/sucursal_a.csv", result.stderr)
            self.assertEqual(self.runs(), [])
        else:
            (run,) = self.runs()
            self.assertEqual(self.inventory(run), [])
            rows = self.issues(run)
            self.assertEqual([row["registro"] for row in rows], ["2"])

    def test_reports_quote_syntax_error_even_when_required_stock_is_valid(self):
        self.write_inputs(
            "stock,codigo,producto\n" + '2,A,"Arroz"extra\n3,B,Sal\n'
        )
        result = self.run_cli()
        if result.returncode:
            self.assertIn("data/sucursal_a.csv", result.stderr)
            self.assertEqual(self.runs(), [])
        else:
            (run,) = self.runs()
            self.assertEqual([row["codigo"] for row in self.inventory(run)], ["B"])
            self.assertEqual([row["registro"] for row in self.issues(run)], ["2"])

    def test_never_silently_uses_last_duplicate_header(self):
        self.write_inputs("codigo,producto,stock,stock\nA,Arroz,2,900\n")
        result = self.run_cli()
        if result.returncode:
            self.assertIn("data/sucursal_a.csv", result.stderr)
            self.assertEqual(self.runs(), [])
        else:
            (run,) = self.runs()
            self.assertEqual(self.inventory(run), [])
            self.assertEqual([row["registro"] for row in self.issues(run)], ["2"])

    def test_accepts_utf8_bom_on_input(self):
        self.write_inputs(HEADER_A + "A,Arroz,2\n", encoding_a="utf-8-sig")
        run, _ = self.successful_run()
        self.assertEqual(
            self.inventory(run), [{"codigo": "A", "producto": "Arroz", "stock": "2"}]
        )

    def test_runs_preserve_originals_and_prior_reports(self):
        self.write_inputs(HEADER_A + "A,Arroz,2\n")
        original_inputs = {path: path.read_bytes() for path in (self.input_a, self.input_b)}
        first, _ = self.successful_run()
        original_reports = {path.name: path.read_bytes() for path in first.iterdir()}
        self.assertEqual(self.run_cli().returncode, 0)
        self.assertEqual(len(self.runs()), 2)
        (second,) = (run for run in self.runs() if run != first)
        self.assertEqual(
            {path: path.read_bytes() for path in original_inputs}, original_inputs
        )
        self.assertEqual(
            {path.name: path.read_bytes() for path in first.iterdir()}, original_reports
        )
        self.assertEqual(
            {path.name: path.read_bytes() for path in second.iterdir()}, original_reports
        )

    def test_import_with_inputs_has_no_side_effects(self):
        self.write_inputs(HEADER_A + "A,Arroz,2\n")
        result = self.execute(
            "-c", "import sys; sys.path.insert(0, sys.argv[1]); import dataclean",
            str(APP.parent),
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(result.stdout, "", f"Reportes visibles: {len(self.runs())}")
        self.assertFalse((self.root / "output").exists())

    def test_import_without_inputs_succeeds(self):
        result = self.execute(
            "-c", "import sys; sys.path.insert(0, sys.argv[1]); import dataclean",
            str(APP.parent),
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(result.stdout, "")
        self.assertFalse((self.root / "output").exists())

    def test_formula_prefix_is_not_exported_as_a_formula_cell(self):
        # Un marcador de prefijo inerte permite comprobar la política sin abrir Excel.
        self.write_inputs(HEADER_A + "=,Arroz,2\nX,=,3\n")
        run, _ = self.successful_run()
        for row in self.inventory(run):
            for field in ("codigo", "producto"):
                with self.subTest(codigo=row["codigo"], field=field):
                    self.assertFalse(row[field].startswith("="), repr(row[field]))

    def test_failure_on_second_report_leaves_no_visible_execution(self):
        self.write_inputs(HEADER_A + "A,Arroz,2\n")
        prior_run, _ = self.successful_run()
        prior_reports = {path.name: path.read_bytes() for path in prior_run.iterdir()}
        simulate_failure = """
import builtins
import runpy
import sys
from pathlib import Path
from unittest.mock import patch

application = sys.argv[1]
real_open = builtins.open

def reject_second_report(file, *args, **kwargs):
    if Path(file).name == "incidencias.csv" and kwargs.get("mode") == "x":
        raise OSError("fallo sintético al abrir el segundo informe")
    return real_open(file, *args, **kwargs)

with patch("builtins.open", side_effect=reject_second_report):
    runpy.run_path(application, run_name="__main__")
"""
        result = self.execute("-c", simulate_failure, str(APP))
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("fallo sintético al abrir el segundo informe", result.stderr)
        self.assertEqual(
            {path.name: path.read_bytes() for path in prior_run.iterdir()}, prior_reports
        )
        visible_runs = {
            run.name: sorted(path.name for path in run.iterdir()) for run in self.runs()
        }
        self.assertEqual(visible_runs, {prior_run.name: sorted(prior_reports)})


if __name__ == "__main__":
    unittest.main()
