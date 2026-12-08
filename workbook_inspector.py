"""Inspección estructural XLSX sin evaluar fórmulas ni reglas de nómina."""

import posixpath
import re
from pathlib import Path
from zipfile import BadZipFile, ZipFile

from defusedxml import ElementTree
from defusedxml.common import DefusedXmlException
from openpyxl.utils.cell import column_index_from_string, get_column_letter, range_boundaries

from xlsx_reader import LIMITES, _coordenada_fisica, _es_vacia_formato, _inspeccionar_paquete


NS = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
REL_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
NUMERO = re.compile(r"[+-]?(?:[0-9]+(?:[.,][0-9]+)?|[.,][0-9]+)")
MAX_TRABAJO_ANALISIS = 5000000
LIMITACIONES = [
    "Encabezados y bloques son candidatos según reglas estructurales explícitas.",
    "Las fórmulas se registran sin evaluación ni juicio de corrección.",
    "Las celdas vacías no se clasifican como errores.",
    "No se calculan salarios ni se corrigen documentos.",
    "Las fórmulas compartidas conservan el XML original sin expandir seguidores.",
]


def _xml(paquete, nombre):
    return ElementTree.fromstring(paquete.read(nombre), forbid_dtd=True,
                                  forbid_entities=True, forbid_external=True)


def _destino(target):
    if not target or "\\" in target or ":" in target or "?" in target or "#" in target:
        raise ValueError("Destino de hoja XLSX inválido")
    if any(parte in (".", "..") for parte in target.split("/")):
        raise ValueError("Destino de hoja XLSX fuera del paquete permitido")
    nombre = target.lstrip("/") if target.startswith("/") else posixpath.join("xl", target)
    if not nombre.startswith("xl/worksheets/") or not nombre.endswith(".xml"):
        raise ValueError("Tipo de hoja no admitido por el inspector")
    return nombre


def _rango(referencia, limites):
    try:
        extremos = range_boundaries(referencia)
    except (ValueError, TypeError) as error:
        raise ValueError("Rango estructural XLSX inválido") from error
    a, b, c, d = extremos
    if (None in extremos or a < 1 or b < 1 or c < a or d < b
            or c > limites["max_columnas"] or d > limites["max_filas"]):
        raise ValueError("Rango estructural excede los límites")
    return extremos


def _texto(celda, cadenas):
    tipo = celda.get("t", "n")
    valor = celda.findtext("s:v", namespaces=NS)
    if tipo == "s":
        try:
            indice = int(valor)
            if indice < 0:
                raise ValueError("Índice negativo")
            return cadenas[indice]
        except (ValueError, TypeError, IndexError) as error:
            raise ValueError("Referencia a cadena compartida inválida") from error
    if tipo == "inlineStr":
        return "".join(n.text or "" for n in celda.findall("s:is//s:t", NS))
    return valor


def _estructura_vacios_formato(raiz, limites):
    """No omitir formato lejano si depende de estructura que no inspeccionamos."""
    if raiz.tag != "{" + NS["s"] + "}worksheet":
        raise ValueError("Estructura de hoja no admitida junto a vacíos de formato")
    permitidos = {
        "worksheet": {"sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols",
                      "sheetData", "mergeCells", "pageMargins"},
        "sheetPr": {"tabColor", "outlinePr", "pageSetUpPr"},
        "sheetViews": {"sheetView"}, "sheetView": {"pane", "selection"},
        "cols": {"col"}, "sheetData": {"row"}, "row": {"c"},
        "mergeCells": {"mergeCell"},
        "c": {"f", "v", "is"}, "is": {"t", "r"},
        "r": {"rPr", "t"},
        "rPr": {"rFont", "charset", "family", "b", "i", "strike", "outline",
                "shadow", "condense", "extend", "color", "sz", "u", "vertAlign", "scheme"},
    }
    atributos_celda = {
        "c": {"r", "s", "t"},
        "f": {"t", "ref", "aca", "bx", "ca", "si", "dt2D", "dtr", "del1", "del2", "r1", "r2"},
        "v": set(), "is": set(), "r": set(), "rPr": set(),
        "t": {"{http://www.w3.org/XML/1998/namespace}space"},
        "color": {"auto", "indexed", "rgb", "theme", "tint"},
    }
    for etiqueta in permitidos["rPr"] - {"color"}:
        atributos_celda[etiqueta] = {"val"}
    pendientes = [raiz]
    while pendientes:
        nodo = pendientes.pop()
        if (nodo.tail or "").strip():
            raise ValueError("Estructura inesperada junto a vacíos de formato")
        etiqueta = nodo.tag.rsplit("}", 1)[-1]
        if etiqueta not in ("f", "v", "t") and (nodo.text or "").strip():
            raise ValueError("Estructura inesperada junto a vacíos de formato")
        if etiqueta in atributos_celda and set(nodo.attrib) - atributos_celda[etiqueta]:
            raise ValueError("Atributos no admitidos junto a vacíos de formato")
        if etiqueta == "c" and nodo.get("t", "n") not in ("n", "s", "str", "inlineStr", "b", "e", "d"):
            raise ValueError("Tipo de celda no admitido junto a vacíos de formato")
        if etiqueta == "c":
            tipos_hijos = [hijo.tag for hijo in nodo]
            if len(tipos_hijos) != len(set(tipos_hijos)):
                raise ValueError("Hijos de celda ambiguos junto a vacíos de formato")
            inline = "{" + NS["s"] + "}is"
            if inline in tipos_hijos and nodo.get("t") != "inlineStr":
                raise ValueError("Contenido de celda ambiguo junto a vacíos de formato")
            if nodo.get("t") == "inlineStr" and any(hijo != inline for hijo in tipos_hijos):
                raise ValueError("Contenido de celda ambiguo junto a vacíos de formato")
        if etiqueta == "c" and nodo.get("t") == "e" and nodo.findtext("s:v", namespaces=NS) in (None, ""):
            raise ValueError("Error de celda ambiguo junto a vacíos de formato")
        if etiqueta == "f":
            if nodo.get("t", "normal") not in ("normal", "shared", "array", "dataTable"):
                raise ValueError("Tipo de fórmula no admitido junto a vacíos de formato")
            for atributo in ("ref", "r1", "r2"):
                if atributo in nodo.attrib:
                    _rango(nodo.get(atributo), limites)
        hijos = permitidos.get(etiqueta, set())
        etiquetas_hijos = {"{" + NS["s"] + "}" + nombre for nombre in hijos}
        for hijo in nodo:
            if hijo.tag not in etiquetas_hijos:
                raise ValueError("Estructura no admitida junto a vacíos de formato")
            pendientes.append(hijo)


def _es_numero(celda):
    return celda["formula"] or (celda["tipo"] == "n" and celda["valor"] is not None) or (
        celda["tipo"] in ("s", "inlineStr", "str")
        and NUMERO.fullmatch(celda["valor"].strip()) is not None)


def _candidatos(celdas, combinadas):
    if len(celdas) * max(1, len(combinadas)) > MAX_TRABAJO_ANALISIS:
        raise ValueError("Libro excede el presupuesto de análisis estructural")
    filas = {}
    for (fila, columna), celda in celdas.items():
        en_combinada = any(a <= columna <= c and b <= fila <= d for a, b, c, d in combinadas)
        if (celda["tipo"] in ("s", "inlineStr", "str") and not celda["formula"]
                and celda["valor"].strip() and not _es_numero(celda) and not en_combinada):
            filas.setdefault(fila, []).append(columna)
    candidatos = []
    for fila, columnas in sorted(filas.items()):
        grupos = []
        for columna in sorted(columnas):
            if not grupos or columna != grupos[-1][-1] + 1:
                grupos.append([])
            grupos[-1].append(columna)
        for grupo in grupos:
            etiquetas = [celdas[(fila, columna)]["valor"] for columna in grupo]
            identidad = [etiqueta.strip().casefold() for etiqueta in etiquetas]
            siguiente = [celdas[(fila + 1, columna)] for columna in grupo if (fila + 1, columna) in celdas]
            if len(grupo) >= 2 and len(set(identidad)) == len(grupo) and any(map(_es_numero, siguiente)):
                rango = f"{get_column_letter(grupo[0])}{fila}:{get_column_letter(grupo[-1])}{fila}"
                candidatos.append({"fila": fila, "rango": rango, "etiquetas": etiquetas})
    return candidatos


def _bloques(candidatos, celdas, max_fila):
    grupos = {}
    filas_encabezado = {}
    for candidato in candidatos:
        a, _, c, _ = range_boundaries(candidato["rango"])
        clave = (a, c, tuple(v.strip().casefold() for v in candidato["etiquetas"]))
        grupos.setdefault(clave, []).append(candidato)
        filas_encabezado.setdefault((a, c), set()).add(candidato["fila"])
    resultado = []
    pasos = 0
    for (inicio, fin, etiquetas), repeticiones in grupos.items():
        if len(repeticiones) < 2:
            continue
        bloques = []
        for candidato in repeticiones:
            primera = candidato["fila"] + 1
            ultima = primera - 1
            for fila in range(primera, max_fila + 1):
                pasos += fin - inicio + 1
                if pasos > MAX_TRABAJO_ANALISIS:
                    raise ValueError("Libro excede el presupuesto de análisis estructural")
                if fila in filas_encabezado[(inicio, fin)]:
                    break
                if not any((fila, columna) in celdas for columna in range(inicio, fin + 1)):
                    break
                ultima = fila
            rango = None if ultima < primera else f"{get_column_letter(inicio)}{primera}:{get_column_letter(fin)}{ultima}"
            bloques.append({"encabezado": candidato["rango"], "rango_datos": rango})
        resultado.append({"encabezado": list(etiquetas), "rangos": [c["rango"] for c in repeticiones], "bloques": bloques})
    return resultado


def _hoja(raiz, nombre, visibilidad, cadenas, limites, *, validar_contexto=False):
    combinadas = [n.get("ref") for n in raiz.findall("s:mergeCells/s:mergeCell", NS)]
    rangos_combinados = [_rango(rango, limites) for rango in combinadas]
    celdas = {}
    formulas = []
    errores = []
    ocultas = set()
    filas_vistas = set()
    registradas = 0
    exencion_formato = False
    for fila in raiz.findall("s:sheetData/s:row", NS):
        numero = int(fila.get("r", "0"))
        if numero < 1 or numero > min(1048576, limites["max_filas"]) or numero in filas_vistas:
            raise ValueError("Fila XLSX inválida")
        filas_vistas.add(numero)
        columnas_vistas = set()
        if fila.get("hidden") in ("1", "true"):
            ocultas.add(numero)
        for celda in fila.findall("s:c", NS):
            registradas += 1
            if registradas > limites["max_celdas"]:
                raise ValueError("Hoja excede los límites de celdas")
            coordenada = celda.get("r", "")
            a, b = _coordenada_fisica(coordenada, limites)
            if b != numero or a in columnas_vistas:
                raise ValueError("Coordenadas XLSX inconsistentes o duplicadas")
            columnas_vistas.add(a)
            if a > limites["max_columnas"]:
                if not _es_vacia_formato(celda):
                    raise ValueError("Hoja excede los límites de celdas")
                exencion_formato = True
                continue
            formula = celda.find("s:f", NS)
            valor = _texto(celda, cadenas)
            if formula is None and valor in (None, ""):
                continue
            celdas[(b, a)] = {"valor": valor, "tipo": celda.get("t", "n"), "formula": formula is not None}
            if formula is not None:
                formulas.append({"coordenada": coordenada, "tipo": formula.get("t", "normal"),
                                 "texto": formula.text, "atributos": dict(formula.attrib)})
            if celda.get("t") == "e":
                errores.append({"coordenada": coordenada, "valor": valor})
    if registradas != sum(1 for nodo in raiz.iter() if nodo.tag.rsplit("}", 1)[-1] == "c"):
        raise ValueError("Celdas XLSX fuera de la estructura de filas admitida")
    if exencion_formato or validar_contexto:
        _estructura_vacios_formato(raiz, limites)
    por_fila = {}
    por_columna = {}
    for f, c in sorted(celdas):
        coordenada = f"{get_column_letter(c)}{f}"
        por_fila.setdefault(f, []).append(coordenada)
        por_columna.setdefault(c, []).append(coordenada)
    columnas_ocultas = set()
    metadatos_columnas = raiz.findall("s:cols/s:col", NS)
    if len(metadatos_columnas) * max(1, len(por_columna)) > MAX_TRABAJO_ANALISIS:
        raise ValueError("Libro excede el presupuesto de análisis estructural")
    for columna in metadatos_columnas:
        inicio, fin = int(columna.get("min", "0")), int(columna.get("max", "0"))
        if inicio < 1 or fin < inicio or fin > 16384:
            raise ValueError("Rango de columnas XLSX inválido")
        if columna.get("hidden") in ("1", "true"):
            columnas_ocultas.update(col for col in por_columna if inicio <= col <= fin)
    filas_ocultas = [{"fila": fila, "coordenadas": por_fila[fila]}
                      for fila in sorted(ocultas) if fila in por_fila]
    columnas = [{"columna": get_column_letter(col), "coordenadas": por_columna[col]}
                for col in sorted(columnas_ocultas)]
    dimension = raiz.find("s:dimension", NS)
    rango = None
    max_fila = 0
    if celdas:
        min_fila, max_fila = min(f for f, _ in celdas), max(f for f, _ in celdas)
        min_col, max_col = min(c for _, c in celdas), max(c for _, c in celdas)
        rango = f"{get_column_letter(min_col)}{min_fila}:{get_column_letter(max_col)}{max_fila}"
    candidatos = _candidatos(celdas, rangos_combinados)
    resultado = {"nombre": nombre, "visibilidad": visibilidad,
                 "dimension_declarada": None if dimension is None else dimension.get("ref"),
                 "dimension_contenido": rango, "celdas_con_contenido": len(celdas),
                 "filas_ocultas": filas_ocultas, "columnas_ocultas": columnas,
                 "combinadas": combinadas, "formulas": formulas, "errores": errores,
                 "encabezados_candidatos": candidatos, "bloques_repetidos": _bloques(candidatos, celdas, max_fila)}
    resultado["conteos"] = {clave: len(resultado[clave]) for clave in (
        "filas_ocultas", "columnas_ocultas", "combinadas", "formulas", "errores", "encabezados_candidatos", "bloques_repetidos")}
    resultado["conteos"]["celdas_con_contenido"] = len(celdas)
    return resultado


def inspeccionar_libro(ruta, *, limites=None):
    """Inspecciona todas las hojas; devuelve hallazgos en memoria sin escribir."""
    configuracion = LIMITES.copy()
    if limites is not None:
        if set(limites) - set(configuracion):
            raise ValueError("Límite XLSX desconocido")
        configuracion.update(limites)
    if any(isinstance(v, bool) or not isinstance(v, int) or v <= 0 for v in configuracion.values()):
        raise ValueError("Los límites XLSX deben ser enteros positivos")
    try:
        with Path(ruta).open("rb") as archivo:
            archivo.seek(0, 2)
            if archivo.tell() > configuracion["max_archivo_bytes"]:
                raise ValueError("XLSX excede el límite de archivo")
            archivo.seek(0)
            exencion_formato = _inspeccionar_paquete(archivo, configuracion, permitir_vacios_formato=True)
            archivo.seek(0)
            with ZipFile(archivo) as paquete:
                libro = _xml(paquete, "xl/workbook.xml")
                referencias = list(_xml(paquete, "xl/_rels/workbook.xml.rels"))
                relaciones = {r.get("Id"): r for r in referencias}
                if None in relaciones or len(relaciones) != len(referencias):
                    raise ValueError("Relaciones XLSX ambiguas")
                cadenas = []
                if "xl/sharedStrings.xml" in paquete.namelist():
                    cadenas = ["".join(n.text or "" for n in si.findall(".//s:t", NS))
                               for si in _xml(paquete, "xl/sharedStrings.xml").findall("s:si", NS)]
                hojas = []
                nombres = set()
                destinos = set()
                for hoja in libro.findall("s:sheets/s:sheet", NS):
                    relacion = relaciones[hoja.get(REL_ID)]
                    if not relacion.get("Type", "").endswith("/worksheet"):
                        raise ValueError("Tipo de hoja no admitido por el inspector")
                    visibilidad = hoja.get("state", "visible")
                    if visibilidad not in ("visible", "hidden", "veryHidden"):
                        raise ValueError("Visibilidad de hoja inválida")
                    nombre = hoja.get("name")
                    destino = _destino(relacion.get("Target"))
                    if not nombre or nombre.casefold() in nombres or destino in destinos:
                        raise ValueError("Hojas XLSX ambiguas")
                    nombres.add(nombre.casefold())
                    destinos.add(destino)
                    hojas.append(_hoja(_xml(paquete, destino), nombre, visibilidad, cadenas, configuracion,
                                       validar_contexto=exencion_formato))
                if not hojas:
                    raise ValueError("Libro sin hojas")
    except (BadZipFile, KeyError, DefusedXmlException, ElementTree.ParseError) as error:
        raise ValueError("Archivo XLSX inválido o incompleto") from error
    conteos = {clave: sum(hoja["conteos"][clave] for hoja in hojas)
               for clave in (hojas[0]["conteos"] if hojas else [])}
    conteos["hojas"] = len(hojas)
    advertencias = [{"hoja": h["nombre"], "coordenada": f["coordenada"],
                     "tipo": "FORMULA_PRESENTE", "mensaje": "Fórmula almacenada sin evaluar."}
                    for h in hojas for f in h["formulas"]]
    advertencias.extend({"hoja": h["nombre"], "coordenada": e["coordenada"],
                         "tipo": "ERROR_ALMACENADO", "mensaje": "Error de Excel almacenado."}
                        for h in hojas for e in h["errores"])
    return {"archivo": str(ruta), "hojas": hojas, "conteos": conteos,
            "advertencias": advertencias, "limitaciones": LIMITACIONES.copy()}


def main():
    import argparse

    parser = argparse.ArgumentParser(description="Inspección estructural XLSX de solo lectura")
    parser.add_argument("archivo")
    opciones = parser.parse_args()
    resultado = inspeccionar_libro(opciones.archivo)
    for clave, cantidad in resultado["conteos"].items():
        print(f"{clave}: {cantidad}")


if __name__ == "__main__":
    main()
