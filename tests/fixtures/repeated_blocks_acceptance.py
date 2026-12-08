"""Reproducción sintética de bloques; expectativas fijadas por coordenadas."""

import argparse
import hashlib
from pathlib import Path
import sys

from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
from workbook_inspector import inspeccionar_libro

HEADERS = ["Codigo", "Trabajador", "Dias", "Observacion"]
CASES = {
    "dos_bloques.xlsx": {
        "headers": ["A3:D3", "A9:D9"],
        "data": ["A4:D5", "A10:D11"],
        "merges": [], "count": 1,
    },
    "desplazados_combinadas.xlsx": {
        "headers": ["B5:E5", "B13:E13"],
        "data": ["B6:E7", "B14:E15"],
        "merges": ["B3:E3", "B11:E11"], "count": 1,
    },
    "fila_vacia_tras_encabezado.xlsx": {
        "headers": [], "data": [], "merges": [], "count": 0,
    },
    "segunda_tabla_otra_columna.xlsx": {
        "headers": ["A3:D3", "F9:I9"],
        "data": [], "merges": [], "count": 0,
    },
}


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def create(directory):
    # Directorio nuevo obligatorio para proteger fixtures previamente generados.
    directory.mkdir(parents=True, exist_ok=False)
    for filename in CASES:
        book = Workbook()
        sheet = book.active
        sheet.title = "Administracion"
        shifted = filename == "desplazados_combinadas.xlsx"
        headers = [(5, 2), (13, 2)] if shifted else [(3, 1), (9, 1)]
        if filename == "segunda_tabla_otra_columna.xlsx":
            headers[1] = (9, 6)
        for index, (row, col) in enumerate(headers):
            period = ("2026-11 primera quincena", "2026-11 segunda quincena")[index]
            if shifted:
                sheet.merge_cells(start_row=row - 2, start_column=col,
                                  end_row=row - 2, end_column=col + 3)
                sheet.cell(row - 2, col, "Administracion ficticia")
            sheet.cell(row - 1, col, period)
            for offset, label in enumerate(HEADERS):
                sheet.cell(row, col + offset, label)
            gap = 1 if filename == "fila_vacia_tras_encabezado.xlsx" else 0
            records = [
                ("0001", "Persona Ficticia Alfa", "12,50", None),
                ("0002", "Persona Ficticia Beta", 8, "Registro sintetico"),
            ]
            for offset, record in enumerate(records, start=1):
                for column, value in enumerate(record):
                    sheet.cell(row + gap + offset, col + column, value)
        book.save(directory / filename)
        book.close()


def verify(directory):
    source_hash = digest(ROOT / "workbook_inspector.py")
    for filename, expected in CASES.items():
        path = directory / filename
        before = digest(path)
        # Lectura independiente confirma datos, periodos y combinaciones.
        book = load_workbook(path, read_only=False, data_only=False)
        try:
            sheet = book["Administracion"]
            values = [cell.value for row in sheet for cell in row if cell.value is not None]
            assert values.count("Persona Ficticia Alfa") == 2
            assert values.count("Persona Ficticia Beta") == 2
            assert values.count("2026-11 primera quincena") == 1
            assert values.count("2026-11 segunda quincena") == 1
            assert sorted(str(r) for r in sheet.merged_cells.ranges) == sorted(expected["merges"])
        finally:
            book.close()
        result = inspeccionar_libro(path)
        sheet = result["hojas"][0]
        assert sheet["nombre"] == "Administracion"
        assert [c["rango"] for c in sheet["encabezados_candidatos"]] == expected["headers"]
        groups = sheet["bloques_repetidos"]
        assert len(groups) == expected["count"]
        if expected["count"]:
            assert len(groups[0]["bloques"]) == 2
            assert groups[0]["rangos"] == expected["headers"]
            assert [b["rango_datos"] for b in groups[0]["bloques"]] == expected["data"]
            assert groups[0]["encabezado"] == [h.casefold() for h in HEADERS]
        assert sheet["errores"] == []
        assert sheet["formulas"] == []
        assert digest(path) == before
        print(f"PASS {filename} candidatos={len(expected['headers'])} "
              f"grupos={len(groups)} bloques={sum(len(g['bloques']) for g in groups)}")
        print(f"  encabezados={expected['headers']} datos={expected['data']}")
        print(f"  SHA256 conservado {before}")
    assert digest(ROOT / "workbook_inspector.py") == source_hash
    print("4 casos aprobados. Codigo productivo y cuatro XLSX intactos.")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    mode = parser.add_mutually_exclusive_group(required=True)
    mode.add_argument("--crear", type=Path, help="Crear y verificar en directorio nuevo")
    mode.add_argument("--verificar", type=Path, help="Verificar libros existentes sin guardarlos")
    options = parser.parse_args()
    if options.crear:
        create(options.crear)
    verify(options.crear or options.verificar)
