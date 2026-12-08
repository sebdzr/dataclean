"""Comprueba la demostración contra referencias fijadas antes de ejecutarla."""

import csv
import hashlib
import json
import os
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from inventory_engine import procesar_inventario, exportar_inventario
from openpyxl import load_workbook


def sha256(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def main():
    os.chdir(ROOT)
    path = Path("examples/Ferreteria_Horizonte.xlsx")
    expected = json.loads(Path("examples/horizonte_esperado.json").read_text(encoding="utf-8"))
    before = sha256(path)
    book = load_workbook(path, read_only=True, data_only=False)
    try:
        assert book.sheetnames == ["Catalogo", "Movimientos"]
        catalog = list(book["Catalogo"].values)
        assert catalog[0] == ("sku", "producto", "unidad_base")
        assert catalog[1:] == [
            ("000101", "Pintura blanca", "und"),
            ("000102", "Adhesivo de construcción", "und"),
        ]
        moves = list(book["Movimientos"].values)
        assert len(moves) == 8
        assert all(isinstance(row[3], str) and isinstance(row[4], str) for row in moves[1:])
        assert moves[2][1:] == moves[3][1:]  # A02/A03 idénticos salvo el origen.
        assert not any(c.data_type == "f" for sheet in book for row in sheet for c in row)
    finally:
        book.close()
    result = procesar_inventario(str(path), "Movimientos")
    actual = {"recibidas": result["recibidas"]}
    for status in ("aceptadas", "omitidas", "cuarentena"):
        actual[status] = sorted(row["id_fuente"] for row in result[status])
    actual["incidencias"] = [
        {field: row[field] for field in ("id_fuente", "incidencia", "accion")}
        for row in result["incidencias"]
    ]
    actual["saldos"] = [
        {key: str(value) for key, value in row.items()} for row in result["saldos"]
    ]
    assert actual == expected, f"Discrepancia: esperado {expected!r}, obtenido {actual!r}"
    assert result["recibidas"] == sum(len(result[k]) for k in ("aceptadas", "omitidas", "cuarentena"))
    assert sha256(path) == before
    destination = exportar_inventario(result, carpeta_destino="examples/reportes")
    for filename, count in (("movimientos.csv", 4), ("incidencias.csv", 3), ("saldos.csv", 2)):
        with (destination / filename).open(encoding="utf-8-sig", newline="") as stream:
            assert len(list(csv.DictReader(stream, delimiter=";"))) == count
    after = sha256(path)
    assert after == before
    evidence = {
        "caso": "Ferretería Horizonte, completamente ficticio",
        "archivo": str(path), "hoja": "Movimientos",
        "sha256_antes": before, "sha256_despues": after,
        "coincide_con_referencia": True,
        "resultado": actual,
        "motivos": {row["id_fuente"]: row["motivo"] for row in result["incidencias"]},
        "reportes": str(destination),
    }
    with (destination / "verificacion.json").open("x", encoding="utf-8") as stream:
        json.dump(evidence, stream, ensure_ascii=False, indent=2)
        stream.write("\n")
    print(json.dumps(evidence, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
