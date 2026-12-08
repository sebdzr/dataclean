"""Regresión independiente de los controles incorporados en la fase 2."""

import csv
import hashlib
import json
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path


APP = Path(__file__).resolve().parents[1] / "dataclean.py"
HEADER_A = ("codigo", "producto", "stock")
HEADER_B = ("id", "nombre", "cantidad")


class CsvRemediationTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory(prefix="dataclean-regresion-")
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        (self.root / "data").mkdir()
        self.input_a = self.root / "data" / "sucursal_a.csv"
        self.input_b = self.root / "data" / "sucursal_b.csv"
        self.output = self.root / "output"

    def write_branch(self, branch, rows=(), *, header=None, encoding="utf-8"):
        path, default_header, delimiter = {
            "a": (self.input_a, HEADER_A, ","),
            "b": (self.input_b, HEADER_B, ";"),
        }[branch]
        with path.open("w", encoding=encoding, newline="") as stream:
            writer = csv.writer(stream, delimiter=delimiter)
            writer.writerow(default_header if header is None else header)
            writer.writerows(rows)

    def invoke(self, *args):
        return subprocess.run(
            [sys.executable, "-B", *args],
            cwd=self.root,
            env={**os.environ, "PYTHONIOENCODING": "utf-8"},
            capture_output=True,
            encoding="utf-8",
            timeout=15,
        )

    def reports(self):
        result = self.invoke(str(APP))
        self.assertEqual(result.returncode, 0, result.stderr)
        (run,) = self.output.iterdir()
        self.assertTrue(run.name.startswith("ejecucion-"), run)
        return run

    def read_csv(self, run, filename):
        with (run / filename).open(encoding="utf-8-sig", newline="") as stream:
            return list(csv.DictReader(stream, delimiter=";"))

    def sha256(self, paths):
        return {
            str(path.relative_to(self.root)): hashlib.sha256(path.read_bytes()).hexdigest()
            for path in paths
        }

    def test_both_branches_accept_bom_without_normalizing_safe_values(self):
        identifier = " ００１ "
        self.write_branch("a", [(identifier, "Piña", "2"), ("001", "Ñame", "3")],
                          encoding="utf-8-sig")
        self.write_branch("b", [(identifier, "Piña", "4")], encoding="utf-8-sig")
        originals = self.sha256((self.input_a, self.input_b))
        run = self.reports()
        self.assertEqual(
            self.read_csv(run, "inventario.csv"),
            [
                {"codigo": identifier, "producto": "Piña", "stock": "6"},
                {"codigo": "001", "producto": "Ñame", "stock": "3"},
            ],
        )
        self.assertEqual(self.read_csv(run, "incidencias.csv"), [])
        self.assertEqual(self.sha256((self.input_a, self.input_b)), originals)

    def test_formula_marker_variants_are_quarantined_with_exact_json_evidence(self):
        # Marcadores inertes sin operandos, enlaces, llamadas ni fórmulas ejecutables.
        markers = [
            "=", "+", "-", "@", "＝", "＋", "－", "＠",
            "  =", "\t+", "\r-", "\n@", "\v＝", "\u00a0＋",
            "\u200b－", "\ufeff＠", "\u0020\u200f\u00a0＝",
        ]
        branch_a = [(marker, "Producto", "2") for marker in markers]
        branch_b = [(f"B{i}", marker, "3") for i, marker in enumerate(markers)]
        safe_name = 'Ñame; "lote"\nsegunda línea'
        self.write_branch("a", [*branch_a, ("0007", safe_name, "4")])
        self.write_branch("b", [*branch_b, ("0007", safe_name, "6")])

        run = self.reports()
        self.assertEqual(
            self.read_csv(run, "inventario.csv"),
            [{"codigo": "0007", "producto": safe_name, "stock": "10"}],
        )
        issues = self.read_csv(run, "incidencias.csv")
        self.assertEqual(len(issues), 2 * len(markers))
        expected = {
            (f"data/sucursal_{branch}.csv", str(record)): dict(zip(header, values))
            for branch, header, rows in (
                ("a", HEADER_A, branch_a), ("b", HEADER_B, branch_b)
            )
            for record, values in enumerate(rows, start=2)
        }
        observed = {}
        for issue in issues:
            self.assertIn("fórmula", issue["motivo"].casefold())
            self.assertTrue(issue["datos_originales"].startswith("{"))
            observed[(issue["archivo"], issue["registro"])] = json.loads(
                issue["datos_originales"]
            )
        self.assertEqual(observed, expected)

    def test_quarantined_record_does_not_create_product_conflict(self):
        self.write_branch("a", [("0001", "Piña", "4")])
        self.write_branch("b", [("0001", "\u200b＝", "9")])
        run = self.reports()
        self.assertEqual(
            self.read_csv(run, "inventario.csv"),
            [{"codigo": "0001", "producto": "Piña", "stock": "4"}],
        )
        (issue,) = self.read_csv(run, "incidencias.csv")
        self.assertIn("fórmula", issue["motivo"].casefold())
        self.assertEqual(json.loads(issue["datos_originales"])["nombre"], "\u200b＝")

    def test_missing_declared_auxiliary_field_rejects_row_with_complete_stock(self):
        self.write_branch("a", [("A", "Piña", "2"), ("B", "Ñame", "3", "lote")],
                          header=(*HEADER_A, "nota"))
        self.write_branch("b")
        run = self.reports()
        self.assertEqual(
            self.read_csv(run, "inventario.csv"),
            [{"codigo": "B", "producto": "Ñame", "stock": "3"}],
        )
        (issue,) = self.read_csv(run, "incidencias.csv")
        self.assertEqual((issue["archivo"], issue["registro"]), ("data/sucursal_a.csv", "2"))
        self.assertEqual(
            json.loads(issue["datos_originales"]),
            {"codigo": "A", "producto": "Piña", "stock": "2", "nota": None},
        )

    def test_excess_values_kept_in_order_without_shadowing_named_evidence(self):
        self.write_branch("a")
        self.write_branch(
            "b",
            [("A", "Piña", "2", "declarada", "exceso;á", "exceso,b"),
             ("B", "Ñame", "3", "")],
            header=(*HEADER_B, "campos_adicionales"),
        )
        run = self.reports()
        self.assertEqual(
            self.read_csv(run, "inventario.csv"),
            [{"codigo": "B", "producto": "Ñame", "stock": "3"}],
        )
        (issue,) = self.read_csv(run, "incidencias.csv")
        self.assertEqual((issue["archivo"], issue["registro"]), ("data/sucursal_b.csv", "2"))
        self.assertEqual(
            json.loads(issue["datos_originales"]),
            {
                "columnas": {"id": "A", "nombre": "Piña", "cantidad": "2",
                             "campos_adicionales": "declarada"},
                "campos_adicionales": ["exceso;á", "exceso,b"],
            },
        )

    def test_unrecoverable_csv_syntax_aborts_without_changing_existing_files(self):
        self.write_branch("a", [("A", "Piña", "2")])
        self.write_branch("b", [("B", "Ñame", "3")])
        prior = self.reports()
        self.input_b.write_text(
            'cantidad;id;nombre\n3;B;"Ñame\nsin cierre\n', encoding="utf-8", newline=""
        )
        watched = (self.input_a, self.input_b, *prior.iterdir())
        original_hashes = self.sha256(watched)

        failure = self.invoke(str(APP))

        self.assertNotEqual(failure.returncode, 0)
        self.assertIn("data/sucursal_b.csv", failure.stderr)
        self.assertRegex(failure.stderr, r"(?i)línea física\s+3\b")
        self.assertEqual(list(self.output.iterdir()), [prior])
        self.assertEqual(self.sha256(watched), original_hashes)

    def test_failed_second_write_removes_staging_and_preserves_existing_files(self):
        self.write_branch("a", [("A", "Piña", "2")])
        self.write_branch("b", [("B", "Ñame", "-3")])
        prior = self.reports()
        watched = (self.input_a, self.input_b, *prior.iterdir())
        original_hashes = self.sha256(watched)
        fail_during_second_write = """
import builtins
import runpy
import sys
from pathlib import Path
from unittest.mock import patch

application, previous_run = sys.argv[1:]
original_open = builtins.open
destination = Path("output")

def opened_report(file, *args, **kwargs):
    if kwargs.get("mode") == "x" and Path(file).name == "incidencias.csv":
        path = Path(file)
        if not (path.parent / "inventario.csv").is_file():
            raise AssertionError("no terminó el primer escritor")
        if [run.name for run in destination.glob("ejecucion-*")] != [previous_run]:
            raise AssertionError("se publicó un directorio antes del segundo escritor")
        with original_open(path, *args, **kwargs) as stream:
            stream.write("fragmento sintético del segundo reporte")
        raise OSError("fallo sintético después de escribir parte del segundo reporte")
    return original_open(file, *args, **kwargs)

with patch("builtins.open", side_effect=opened_report):
    runpy.run_path(application, run_name="__main__")
"""
        failure = self.invoke("-c", fail_during_second_write, str(APP), prior.name)
        self.assertNotEqual(failure.returncode, 0)
        self.assertIn("fallo sintético después de escribir parte", failure.stderr)
        self.assertEqual(list(self.output.iterdir()), [prior])
        self.assertEqual(self.sha256(watched), original_hashes)


if __name__ == "__main__":
    unittest.main()
