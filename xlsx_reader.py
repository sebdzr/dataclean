"""Lectura tipada XLSX, sin evaluación ni reglas sectoriales."""

from pathlib import Path
import re
from zipfile import BadZipFile, ZipFile

from defusedxml import ElementTree
from defusedxml.common import DefusedXmlException
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import column_index_from_string
from openpyxl.utils.exceptions import InvalidFileException


LIMITES = {
    "max_archivo_bytes": 20 * 1024 * 1024,
    "max_descomprimido_bytes": 100 * 1024 * 1024,
    "max_miembro_bytes": 30 * 1024 * 1024,
    "max_ratio": 100,
    "max_miembros": 1000,
    "max_filas": 100000,
    "max_columnas": 256,
    "max_celdas": 1000000,
}


_NS_HOJA = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


def _coordenada_fisica(referencia, limites):
    """Valida una celda física, sin confundir posición con ancho operativo."""
    match = re.fullmatch(r"([A-Za-z]+)([1-9][0-9]*)", referencia)
    if match is None:
        raise ValueError("Referencia de celda XLSX inválida")
    columna = column_index_from_string(match[1])
    fila = int(match[2])
    if columna > 16384 or fila > min(1048576, limites["max_filas"]):
        raise ValueError("Hoja excede los límites físicos de celdas")
    return columna, fila


def _es_vacia_formato(celda):
    """Excepción estricta: sin hijos, referencias de texto ni contenido ambiguo."""
    estilo = celda.get("s")
    return (celda.tag == _NS_HOJA + "c"
            and not len(celda)
            and not (celda.text or "").strip()
            and not (celda.tail or "").strip()
            and set(celda.attrib) <= {"r", "s", "t"}
            and celda.get("t", "n") == "n"
            and (estilo is None or re.fullmatch(r"[0-9]+", estilo) is not None))


def _inspeccionar_hoja_formato(contenido, limites):
    """Perfil del inspector; conserva hijos hasta decidir si una celda es vacía."""
    cuenta_celdas = 0
    exencion_formato = False
    for _, nodo in ElementTree.iterparse(
        contenido, events=("end",), forbid_dtd=True,
        forbid_entities=True, forbid_external=True,
    ):
        if nodo.get("TargetMode", "").lower() == "external":
            raise ValueError("XLSX con vínculos externos no admitido")
        etiqueta = nodo.tag.rsplit("}", 1)[-1]
        if etiqueta == "c":
            cuenta_celdas += 1
            if cuenta_celdas > limites["max_celdas"]:
                raise ValueError("Hoja excede los límites de celdas")
            if nodo.tag != _NS_HOJA + "c":
                raise ValueError("Estructura de celda XLSX no admitida")
            columna, _ = _coordenada_fisica(nodo.get("r", ""), limites)
            if columna > limites["max_columnas"]:
                if not _es_vacia_formato(nodo):
                    raise ValueError("Hoja excede los límites de celdas")
                exencion_formato = True
            nodo.clear()
        elif etiqueta == "row":
            numero = int(nodo.get("r", "0"))
            if nodo.tag != _NS_HOJA + "row" or numero < 1 or numero > min(1048576, limites["max_filas"]):
                raise ValueError("Hoja excede el límite de filas")
            nodo.clear()
        # No borrar v/f/is ni extensiones aquí: la presencia original de hijos
        # impide confundir fórmulas sin caché y estructuras desconocidas con vacío.
    return exencion_formato


def _inspeccionar_paquete(archivo, limites, *, permitir_vacios_formato=False):
    with ZipFile(archivo) as paquete:
        miembros = paquete.infolist()
        if len(miembros) > limites["max_miembros"]:
            raise ValueError("XLSX excede el límite de miembros ZIP")
        if len({parte.filename for parte in miembros}) != len(miembros):
            raise ValueError("XLSX contiene miembros ZIP duplicados")
        total = 0
        exencion_formato = False
        nombres_definidos = False
        contexto_libro_desconocido = False
        for parte in miembros:
            nombre = parte.filename.lower()
            total += parte.file_size
            if (parte.file_size > limites["max_miembro_bytes"]
                    or total > limites["max_descomprimido_bytes"]
                    or parte.file_size > max(1, parte.compress_size) * limites["max_ratio"]):
                raise ValueError("XLSX excede los límites de descompresión")
            if parte.flag_bits & 1:
                raise ValueError("XLSX cifrado no admitido")
            if "vbaproject" in nombre or "externallinks/" in nombre:
                raise ValueError("XLSX con macros o vínculos externos no admitido")
            if not nombre.endswith((".xml", ".rels")):
                continue
            with paquete.open(parte) as contenido:
                if (permitir_vacios_formato and nombre.startswith("xl/worksheets/")
                        and nombre.endswith(".xml")):
                    exencion_formato |= _inspeccionar_hoja_formato(contenido, limites)
                    continue
                cuenta_celdas = 0
                for _, nodo in ElementTree.iterparse(
                    contenido, events=("end",), forbid_dtd=True,
                    forbid_entities=True, forbid_external=True,
                ):
                    if permitir_vacios_formato and nombre == "xl/workbook.xml":
                        etiquetas_libro = {"workbook", "fileVersion", "workbookPr", "workbookProtection",
                                           "bookViews", "workbookView", "sheets", "sheet", "definedNames",
                                           "definedName", "calcPr"}
                        if (nodo.tag not in {_NS_HOJA + etiqueta for etiqueta in etiquetas_libro}
                                or (nodo.text or "").strip() or (nodo.tail or "").strip()):
                            contexto_libro_desconocido = True
                    if (permitir_vacios_formato and nombre == "xl/workbook.xml"
                            and nodo.tag.rsplit("}", 1)[-1] == "definedName"):
                        nombres_definidos = True
                    if (permitir_vacios_formato and nombre == "xl/workbook.xml"
                            and nodo.tag == _NS_HOJA + "workbook"):
                        hijos_admitidos = {"fileVersion", "workbookPr", "workbookProtection",
                                           "bookViews", "sheets", "definedNames", "calcPr"}
                        contexto_libro_desconocido |= any(
                            hijo.tag not in {_NS_HOJA + etiqueta for etiqueta in hijos_admitidos}
                            for hijo in nodo
                        )
                    if nodo.get("TargetMode", "").lower() == "external":
                        raise ValueError("XLSX con vínculos externos no admitido")
                    if nombre.startswith("xl/worksheets/"):
                        etiqueta = nodo.tag.rsplit("}", 1)[-1]
                        if etiqueta == "row":
                            if int(nodo.get("r", "0")) > limites["max_filas"]:
                                raise ValueError("Hoja excede el límite de filas")
                        elif etiqueta == "c":
                            cuenta_celdas += 1
                            referencia = re.fullmatch(r"([A-Za-z]+)([1-9][0-9]*)", nodo.get("r", ""))
                            if referencia is None:
                                raise ValueError("Referencia de celda XLSX inválida")
                            if (column_index_from_string(referencia[1]) > limites["max_columnas"]
                                    or int(referencia[2]) > limites["max_filas"]
                                    or cuenta_celdas > limites["max_celdas"]):
                                raise ValueError("Hoja excede los límites de celdas")
                    nodo.clear()
                if (permitir_vacios_formato and nombre == "xl/workbook.xml"
                        and nodo.tag != _NS_HOJA + "workbook"):
                    contexto_libro_desconocido = True
        if exencion_formato:
            # No interpretar nombres, dibujos ni otros contextos que podrían
            # aportar significado a coordenadas aparentemente vacías.
            partes_admitidas = re.compile(
                r"(?:\[Content_Types\]\.xml|_rels/\.rels|docProps/(?:app|core)\.xml|"
                r"xl/(?:styles|workbook|sharedStrings)\.xml|xl/_rels/workbook\.xml\.rels|"
                r"xl/theme/theme[0-9]+\.xml|xl/worksheets/[^/]+\.xml)"
            )
            if (nombres_definidos or contexto_libro_desconocido
                    or any(not partes_admitidas.fullmatch(p.filename) for p in miembros)):
                raise ValueError("Contexto XLSX no admitido junto a vacíos de formato")
        if permitir_vacios_formato:
            return exencion_formato


def _celda_tipificada(celda, fila, columna):
    valor = celda.value
    tipo_excel = celda.data_type
    tipo = {"f": "formula", "e": "error", "b": "booleano"}.get(tipo_excel)
    if tipo is None:
        if valor is None:
            tipo = "ausente"
        elif celda.is_date:
            tipo = "fecha"
        elif isinstance(valor, str):
            tipo = "texto"
        else:
            tipo = "numero"
    return {
        "valor": valor, "tipo": tipo, "tipo_excel": tipo_excel,
        "formato": celda.number_format,
        "coordenada": f"{get_column_letter(columna)}{fila}",
    }


def leer_xlsx(ruta, hoja, columnas_requeridas, *, limites=None):
    """Devuelve filas tipadas y cuarentena. Conserva valores y máscaras separados.

    La primera fila contiene encabezados textuales únicos. Las fórmulas y errores
    se conservan como evidencia en incidencias y excluyen toda su fila.
    """
    configuracion = LIMITES.copy()
    if limites:
        if set(limites) - set(configuracion):
            raise ValueError("Límite XLSX desconocido")
        configuracion.update(limites)
    if any(isinstance(valor, bool) or not isinstance(valor, int) or valor <= 0
           for valor in configuracion.values()):
        raise ValueError("Los límites XLSX deben ser enteros positivos")
    if not isinstance(hoja, str) or not hoja:
        raise ValueError("La selección de hoja es obligatoria")
    requeridas = list(columnas_requeridas)
    if any(not isinstance(columna, str) or not columna.strip() for columna in requeridas):
        raise ValueError("Columnas requeridas inválidas")
    resultado = {"archivo": str(ruta), "hoja": hoja, "encabezados": [],
                 "registros": [], "incidencias": []}
    try:
        with Path(ruta).open("rb") as archivo:
            archivo.seek(0, 2)
            if archivo.tell() > configuracion["max_archivo_bytes"]:
                raise ValueError("XLSX excede el límite de archivo")
            archivo.seek(0)
            _inspeccionar_paquete(archivo, configuracion)
            archivo.seek(0)
            try:
                libro = load_workbook(archivo, read_only=True, data_only=False, keep_links=False)
            except KeyError as error:
                raise ValueError(f"Estructura XLSX incompleta: {ruta}") from error
            try:
                if hoja not in libro.sheetnames:
                    raise ValueError(f"Hoja inexistente: {hoja}")
                seleccion = libro[hoja]
                seleccion.reset_dimensions()
                celdas = 0
                for numero, fila in enumerate(seleccion.iter_rows(), start=1):
                    celdas += len(fila)
                    if (numero > configuracion["max_filas"]
                            or len(fila) > configuracion["max_columnas"]
                            or celdas > configuracion["max_celdas"]):
                        raise ValueError("Hoja excede los límites de filas, columnas o celdas")
                    if numero == 1:
                        encabezados = [celda.value for celda in fila]
                        if any(celda.data_type in ("f", "e") for celda in fila):
                            raise ValueError("Encabezados con fórmula o error")
                        if not encabezados or any(not isinstance(v, str) or not v.strip()
                                                  for v in encabezados):
                            raise ValueError("Encabezados vacíos o no textuales")
                        if len(encabezados) != len(set(encabezados)):
                            raise ValueError("Encabezados duplicados")
                        if not set(requeridas).issubset(encabezados):
                            raise ValueError("Faltan columnas requeridas")
                        resultado["encabezados"] = encabezados
                        continue
                    if all(celda.value is None for celda in fila):
                        continue
                    if len(fila) > len(encabezados):
                        raise ValueError(f"Datos sin encabezado en fila {numero}")
                    datos = {}
                    for columna, nombre in enumerate(encabezados, start=1):
                        if columna <= len(fila):
                            datos[nombre] = _celda_tipificada(fila[columna - 1], numero, columna)
                        else:
                            datos[nombre] = {"valor": None, "tipo": "ausente", "tipo_excel": "n",
                                             "formato": "General",
                                             "coordenada": f"{get_column_letter(columna)}{numero}"}
                    registro = {"archivo": str(ruta), "hoja": hoja, "fila": numero, "celdas": datos}
                    if any(celda["tipo"] in ("formula", "error") for celda in datos.values()):
                        registro["motivo"] = "Fila con fórmula o error de Excel en cuarentena"
                        resultado["incidencias"].append(registro)
                    else:
                        resultado["registros"].append(registro)
                if not resultado["encabezados"]:
                    raise ValueError("Hoja sin encabezados")
            finally:
                libro.close()
    except (BadZipFile, InvalidFileException, DefusedXmlException, ElementTree.ParseError) as error:
        raise ValueError(f"Archivo XLSX inválido: {ruta}") from error
    return resultado
