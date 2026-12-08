"""Verificación focalizada con referencias explícitas y entradas de solo lectura."""

import argparse
import hashlib
import json
import os
from pathlib import Path
import sys
from zipfile import ZipFile
from xml.etree import ElementTree as ET

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from workbook_inspector import inspeccionar_libro
from desktop_presenter import procesar, filtrar_hallazgos


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--guardar", type=Path, help="Guardar evidencia en un archivo nuevo")
    args = parser.parse_args()
    os.chdir(ROOT)
    source = Path("examples/Horizonte_Reporte_Administrativo.xlsx")
    fixture = Path("tests/fixtures/desktop_acceptance/inspector.xlsx")
    expected = json.loads(Path("examples/administrativo_esperado.json").read_text(encoding="utf-8"))
    hashes = {str(p): digest(p) for p in (source, fixture, ROOT / "workbook_inspector.py")}
    original = inspeccionar_libro(fixture)
    assert original["conteos"] == {
        "hojas": 3, "celdas_con_contenido": 18, "filas_ocultas": 1,
        "columnas_ocultas": 1, "combinadas": 1, "formulas": 2,
        "errores": 1, "encabezados_candidatos": 2, "bloques_repetidos": 1,
    }
    old = original["hojas"][0]
    assert [(h["nombre"], h["visibilidad"]) for h in original["hojas"]] == [
        ("Revision", "visible"), ("Oculta", "hidden"), ("MuyOculta", "veryHidden"),
    ]
    assert old["combinadas"] == ["A1:D1"]
    assert old["filas_ocultas"] == [{"fila": 6, "coordenadas": ["B6", "C6"]}]
    assert old["columnas_ocultas"] == [{
        "columna": "C", "coordenadas": ["C4", "C5", "C6", "C8", "C9"],
    }]
    assert [r["rango"] for r in old["encabezados_candidatos"]] == ["B4:D4", "B8:D8"]
    assert [(f["coordenada"], f["tipo"]) for f in old["formulas"]] == [
        ("F10", "shared"), ("F11", "shared"),
    ]
    assert old["errores"] == [{"coordenada": "H12", "valor": "#DIV/0!"}]
    ns = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with ZipFile(fixture) as archive:
        xml = ET.fromstring(archive.read("xl/worksheets/sheet1.xml"))
        assert xml.find("s:sheetData/s:row[@r='20']", ns).get("hidden") == "1"
        assert xml.find("s:cols/s:col[@min='10']", ns).get("hidden") == "1"

    book = load_workbook(source, read_only=False, data_only=False)
    try:
        sheet = book["Presupuesto"]
        assert sheet.row_dimensions[8].hidden
        assert sheet.column_dimensions["G"].hidden
        assert sheet["C13"].data_type == "e"
        assert sheet["C13"].value == "#DIV/0!"
        formulas = {cell.coordinate: cell.value for row in sheet for cell in row if cell.data_type == "f"}
        assert formulas == {
            "E6": "=C6-D6", "E7": "=C7-D7", "E8": "=C8-D8", "E9": "=C9-D9",
            "C10": "=SUM(C6:C9)", "D10": "=SUM(D6:D9)", "E10": "=C10-D10",
        }
        assert sum(sheet.cell(r, 3).value for r in range(6, 10)) == expected["totales"]["presupuesto"]
        assert sum(sheet.cell(r, 4).value for r in range(6, 10)) == expected["totales"]["gasto"]
    finally:
        book.close()
    cached = load_workbook(source, read_only=True, data_only=True)
    try:
        assert [cached["Presupuesto"][c].value for c in ("C10", "D10", "E10")] == [2700, 2250, 450]
    finally:
        cached.close()
    result = inspeccionar_libro(source)
    assert len(result["hojas"]) == 1
    sheet = result["hojas"][0]
    for field in ("dimension_contenido", "celdas_con_contenido", "combinadas",
                  "filas_ocultas", "columnas_ocultas", "errores"):
        assert sheet[field] == expected[field], (field, sheet[field], expected[field])
    assert sheet["nombre"] == expected["hoja"]
    assert sorted(f["coordenada"] for f in sheet["formulas"]) == sorted(expected["formulas"])
    assert [h["rango"] for h in sheet["encabezados_candidatos"]] == expected["encabezados"]
    assert len(sheet["bloques_repetidos"]) == expected["grupos_repetidos"]
    view = procesar("Inspector Excel", source)
    filtered = filtrar_hallazgos(view["hallazgos"])
    assert (filtered["visibles"], filtered["total"]) == (3, 12)
    after = {p: digest(Path(p)) for p in hashes}
    assert after == hashes
    evidence = {
        "fixture_existente": original, "nuevo_libro": result,
        "sha256_antes": hashes, "sha256_despues": after,
        "referencias_coinciden": True,
        "vista_inicial": {k: v for k, v in filtered.items() if k != "filas"},
        "totales_cache_verificados": expected["totales"],
        "limite": "Las fórmulas se validaron por referencias y caché, sin abrir Excel ni evaluarlas en el inspector.",
    }
    if args.guardar:
        with args.guardar.open("x", encoding="utf-8") as stream:
            json.dump(evidence, stream, ensure_ascii=False, indent=2)
            stream.write("\n")
    print("PASS fixture existente: referencia XML coincide, sin discrepancia funcional.")
    print("PASS libro nuevo: 44 celdas, 7 fórmulas, 1 error almacenado, 1 fila y 1 columna ocultas.")
    print("PASS vista inicial: 3 visibles de 12; totales 2700 / 2250 / 450.")
    print("PASS SHA-256 antes/después conservados en ambos libros y código inspector.")
    print("SHA-256 libro nuevo", hashes[str(source)])


if __name__ == "__main__":
    main()
