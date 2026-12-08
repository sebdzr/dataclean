"""Libros de prueba originales y enteramente sintéticos para el inspector."""

from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile
from xml.etree import ElementTree as ET

from openpyxl import Workbook


NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def crear_libro(ruta):
    ruta = Path(ruta)
    libro = Workbook()
    hoja = libro.active
    hoja.title = "Revision"
    hoja.merge_cells("A1:D1")
    hoja["A1"] = "Registro administrativo sintético"
    for fila in (4, 8):
        for columna, valor in zip(("B", "C", "D"), ("codigo", "cantidad", "opcional")):
            hoja[f"{columna}{fila}"] = valor
    hoja["B5"], hoja["C5"] = "0008", "12,50"
    hoja["B6"], hoja["C6"] = "0010", 3
    hoja["B9"], hoja["C9"] = "0020", "2,75"
    hoja["F10"], hoja["F11"] = "=0", "=0"
    hoja["H12"] = "#DIV/0!"
    hoja.row_dimensions[6].hidden = True
    hoja.row_dimensions[20].hidden = True
    hoja.column_dimensions["C"].hidden = True
    hoja.column_dimensions["J"].hidden = True
    oculta = libro.create_sheet("Oculta")
    oculta["B2"] = "nota sintética"
    oculta.sheet_state = "hidden"
    muy_oculta = libro.create_sheet("MuyOculta")
    muy_oculta["A3"] = "dato sintético"
    muy_oculta.sheet_state = "veryHidden"
    libro.save(ruta)
    libro.close()

    # Construye una fórmula compartida inocua y su seguidora en OOXML.
    with ZipFile(ruta) as original:
        partes = {nombre: original.read(nombre) for nombre in original.namelist()}
    xml = ET.fromstring(partes["xl/worksheets/sheet1.xml"])
    for celda in xml.findall(f".//{{{NS}}}c"):
        if celda.get("r") in ("F10", "F11"):
            formula = celda.find(f"{{{NS}}}f")
            formula.set("t", "shared")
            formula.set("si", "0")
            if celda.get("r") == "F10":
                formula.set("ref", "F10:F11")
                formula.text = "0"
            else:
                formula.text = None
    partes["xl/worksheets/sheet1.xml"] = ET.tostring(xml)
    with ZipFile(ruta, "w", ZIP_DEFLATED) as destino:
        for nombre, contenido in partes.items():
            destino.writestr(nombre, contenido)
    return ruta
