"""Genera un inventario completamente sintético para aceptación de escritorio."""

import argparse
from pathlib import Path

from openpyxl import Workbook


def crear_inventario(ruta):
    ruta = Path(ruta)
    if ruta.exists():
        raise FileExistsError("El fixture ya existe; no se sobrescribe")
    ruta.parent.mkdir(parents=True, exist_ok=True)
    libro = Workbook()
    catalogo = libro.active
    catalogo.title = "Catalogo"
    catalogo.append(("sku", "producto", "unidad_base"))
    catalogo.append(("000310", "Producto ficticio", "kg"))
    entrada = libro.create_sheet("Entrada")
    entrada.append(("id_fuente", "fecha_mov", "bodega", "sku", "lote", "vence",
                    "movimiento", "cantidad", "unidad"))
    entrada.append(("A01", "2026-11-23", "FR01", "000310", "000120",
                    "2026-12-02", "ENTRADA", "12,50", "kg"))
    entrada.append(("A02", "2026-11-24", "FR01", "000310", "000120",
                    "2026-12-02", "SALIDA", "20", "kg"))
    libro.save(ruta)
    libro.close()
    return ruta


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("archivo", type=Path)
    opciones = parser.parse_args()
    print(crear_inventario(opciones.archivo))
