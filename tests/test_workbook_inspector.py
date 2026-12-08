"""QA independiente del inspector con expectativas literales de fixtures propios."""

import hashlib
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl import Workbook


ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(Path(__file__).resolve().parent / "fixtures"))
from workbook_inspector_fixture import crear_libro
import workbook_inspector
from workbook_inspector import inspeccionar_libro


def sha256(ruta):
    return hashlib.sha256(ruta.read_bytes()).hexdigest()


class WorkbookInspectorTests(unittest.TestCase):
    def setUp(self):
        temporal = tempfile.TemporaryDirectory(prefix="dataclean-inspector-qa-")
        self.addCleanup(temporal.cleanup)
        self.root = Path(temporal.name)
        self.path = crear_libro(self.root / "sintetico.xlsx")

    def inspeccionar(self):
        return inspeccionar_libro(self.path)

    def test_sheets_visibility_dimensions_and_counts(self):
        resultado = self.inspeccionar()
        self.assertEqual(resultado["archivo"], str(self.path))
        hojas = resultado["hojas"]
        self.assertEqual(
            [(h["nombre"], h["visibilidad"], h["dimension_contenido"]) for h in hojas],
            [("Revision", "visible", "A1:H12"), ("Oculta", "hidden", "B2:B2"),
             ("MuyOculta", "veryHidden", "A3:A3")],
        )
        self.assertEqual(hojas[0]["dimension_declarada"], "A1:H12")
        self.assertEqual([h["celdas_con_contenido"] for h in hojas], [16, 1, 1])
        self.assertEqual(
            resultado["conteos"],
            {"hojas": 3, "celdas_con_contenido": 18, "filas_ocultas": 1,
             "columnas_ocultas": 1, "combinadas": 1, "formulas": 2, "errores": 1,
             "encabezados_candidatos": 2, "bloques_repetidos": 1},
        )

    def test_hidden_content_coordinates_exclude_empty_hidden_dimensions(self):
        hoja = self.inspeccionar()["hojas"][0]
        self.assertEqual(hoja["filas_ocultas"], [{"fila": 6, "coordenadas": ["B6", "C6"]}])
        self.assertEqual(
            hoja["columnas_ocultas"],
            [{"columna": "C", "coordenadas": ["C4", "C5", "C6", "C8", "C9"]}],
        )
        self.assertEqual(hoja["combinadas"], ["A1:D1"])

    def test_shared_formula_anchor_and_follower_evidence(self):
        formulas = self.inspeccionar()["hojas"][0]["formulas"]
        self.assertEqual(
            formulas,
            [{"coordenada": "F10", "tipo": "shared", "texto": "0",
              "atributos": {"t": "shared", "si": "0", "ref": "F10:F11"}},
             {"coordenada": "F11", "tipo": "shared", "texto": None,
              "atributos": {"t": "shared", "si": "0"}}],
        )

    def test_stored_excel_errors_distinguished_from_optional_blanks(self):
        hoja = self.inspeccionar()["hojas"][0]
        self.assertEqual(hoja["errores"], [{"coordenada": "H12", "valor": "#DIV/0!"}])
        self.assertEqual(hoja["conteos"]["errores"], 1)

    def test_shifted_headers_and_repeated_block_bounds(self):
        hoja = self.inspeccionar()["hojas"][0]
        self.assertEqual(
            hoja["encabezados_candidatos"],
            [{"fila": 4, "rango": "B4:D4", "etiquetas": ["codigo", "cantidad", "opcional"]},
             {"fila": 8, "rango": "B8:D8", "etiquetas": ["codigo", "cantidad", "opcional"]}],
        )
        self.assertEqual(
            hoja["bloques_repetidos"],
            [{"encabezado": ["codigo", "cantidad", "opcional"],
              "rangos": ["B4:D4", "B8:D8"],
              "bloques": [{"encabezado": "B4:D4", "rango_datos": "B5:D6"},
                          {"encabezado": "B8:D8", "rango_datos": "B9:D9"}]}],
        )

    def test_original_hash_and_no_generated_files(self):
        original = sha256(self.path)
        anterior = sorted(self.root.iterdir())
        self.inspeccionar()
        self.assertEqual(sha256(self.path), original)
        self.assertEqual(sorted(self.root.iterdir()), anterior)
        self.path.rename(self.root / "cerrado.xlsx")

    def test_empty_sheet_has_no_automatic_errors_or_headers(self):
        libro = Workbook()
        ruta = self.root / "vacio.xlsx"
        libro.save(ruta)
        libro.close()
        hoja = inspeccionar_libro(ruta)["hojas"][0]
        self.assertIsNone(hoja["dimension_contenido"])
        self.assertEqual(hoja["celdas_con_contenido"], 0)
        self.assertEqual(hoja["errores"], [])
        self.assertEqual(hoja["encabezados_candidatos"], [])

    def test_invalid_archive_and_configured_file_limit(self):
        invalida = self.root / "invalido.xlsx"
        invalida.write_bytes(b"synthetic invalid archive")
        with self.assertRaises(ValueError):
            inspeccionar_libro(invalida)
        with self.assertRaises(ValueError):
            inspeccionar_libro(self.path, limites={"max_archivo_bytes": 1})
        with self.assertRaises(ValueError):
            inspeccionar_libro(self.path, limites={"max_columnas": 4})

    def test_analysis_work_budget_rejects_many_merged_cells_without_writes(self):
        ruta = self.root / "combinadas.xlsx"
        libro = Workbook()
        hoja = libro.active
        for fila in range(1, 21):
            hoja.merge_cells(start_row=fila, start_column=1, end_row=fila, end_column=2)
            hoja.cell(fila, 1, f"Etiqueta sintética {fila}")
        libro.save(ruta)
        libro.close()
        original = sha256(ruta)
        with patch.object(workbook_inspector, "MAX_TRABAJO_ANALISIS", 100):
            with self.assertRaisesRegex(ValueError, "presupuesto de análisis"):
                inspeccionar_libro(ruta)
        self.assertEqual(sha256(ruta), original)

    def test_external_relationship_rejected_without_source_change(self):
        with ZipFile(self.path) as archivo:
            partes = {nombre: archivo.read(nombre) for nombre in archivo.namelist()}
        partes["xl/_rels/synthetic.xml.rels"] = (
            b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            b'<Relationship Id="rId1" Type="synthetic" TargetMode="External" Target="file:///synthetic"/>'
            b'</Relationships>'
        )
        ruta = self.root / "externo.xlsx"
        with ZipFile(ruta, "w", ZIP_DEFLATED) as archivo:
            for nombre, contenido in partes.items():
                archivo.writestr(nombre, contenido)
        original = sha256(ruta)
        with self.assertRaises(ValueError):
            inspeccionar_libro(ruta)
        self.assertEqual(sha256(ruta), original)

    def test_cli_and_import_have_no_writes(self):
        original = sha256(self.path)
        resultado = subprocess.run(
            [sys.executable, "-B", str(ROOT / "workbook_inspector.py"), str(self.path)],
            cwd=self.root, capture_output=True, text=True, timeout=15,
            env={**os.environ, "PYTHONIOENCODING": "utf-8"},
        )
        self.assertEqual(resultado.returncode, 0, resultado.stderr)
        self.assertNotIn("Registro administrativo", resultado.stdout)
        self.assertEqual(sha256(self.path), original)
        self.assertEqual(list(self.root.iterdir()), [self.path])
        importar = subprocess.run(
            [sys.executable, "-B", "-c",
             "import sys; sys.path.insert(0, sys.argv[1]); import workbook_inspector", str(ROOT)],
            cwd=self.root, capture_output=True, text=True, timeout=15,
        )
        self.assertEqual(importar.returncode, 0, importar.stderr)
        self.assertEqual(importar.stdout, "")
        self.assertEqual(list(self.root.iterdir()), [self.path])


if __name__ == "__main__":
    unittest.main()
