"""Presentación local de resultados, sin persistencia automática ni reglas nuevas."""

import json
from os.path import lexists
from pathlib import Path
from tempfile import TemporaryDirectory
from openpyxl import load_workbook

from dataclean import _es_texto_inseguro_csv, exportar_csv
from inventory_engine import CAMPOS, procesar_inventario, exportar_inventario
from workbook_inspector import inspeccionar_libro
from xlsx_reader import LIMITES, _inspeccionar_paquete


MODOS = ("Inventarios", "Inspector Excel")
AVISO_BLOQUES = "Cero candidatos no significa ausencia de bloques repetidos."
CATEGORIAS_FILTRO = ("Errores almacenados", "Contenido oculto", "Celdas combinadas",
                     "Fórmulas", "Encabezados y bloques candidatos")
FILTROS_INICIALES = CATEGORIAS_FILTRO[:2]
MENSAJES_DIAGNOSTICO = {
    "ARCHIVO_GRANDE": "El archivo supera el límite de 20 MiB. Use un libro más pequeño; el procesamiento de grandes volúmenes está pendiente.",
    "LIMITE_LECTURA": "El libro supera un límite de lectura segura o de análisis estructural. Use un libro más pequeño; los límites se mantienen para proteger los recursos.",
    "CATALOGO_AUSENTE": "Inventarios requiere la hoja Catalogo con las columnas sku, producto y unidad_base. Para revisar un libro administrativo sin ese esquema, use Inspector Excel.",
    "HOJA_AUSENTE": "La hoja seleccionada no existe en el libro. Vuelva a seleccionar el archivo y elija una hoja disponible.",
    "COLUMNAS_CATALOGO": "La hoja Catalogo no cumple el esquema requerido: sku, producto y unidad_base. Revise los encabezados antes de usar Inventarios.",
    "COLUMNAS_ENTRADA": "La hoja seleccionada no cumple el esquema de movimientos: id_fuente, fecha_mov, bodega, sku, lote, vence, movimiento, cantidad y unidad. Use Inspector Excel para otros documentos.",
    "CATALOGO_INVALIDO": "El catálogo contiene datos inválidos, duplicados, fórmulas o está vacío. Revise sus registros antes de procesar movimientos.",
    "HOJA_REQUERIDA": "Seleccione explícitamente una hoja de movimientos antes de procesar Inventarios.",
}


class DiagnosticoPresentacion(ValueError):
    def __init__(self, codigo):
        self.codigo = codigo
        super().__init__(MENSAJES_DIAGNOSTICO[codigo])


def clasificar_hallazgo(fila):
    categoria = fila["categoria"]
    if categoria == "Error almacenado":
        return {"categoria_filtro": CATEGORIAS_FILTRO[0], "nivel": "Error"}
    if "oculta" in categoria:
        return {"categoria_filtro": CATEGORIAS_FILTRO[1], "nivel": "Advertencia"}
    if "combinación" in categoria:
        grupo = CATEGORIAS_FILTRO[2]
    elif "fórmula" in categoria:
        grupo = CATEGORIAS_FILTRO[3]
    elif categoria.startswith("Validación"):
        return {"categoria_filtro": None, "nivel": "Advertencia"}
    else:
        grupo = CATEGORIAS_FILTRO[4]
    return {"categoria_filtro": grupo, "nivel": "Observación estructural"}


def filtrar_hallazgos(hallazgos, categorias=None, limite=1000):
    if isinstance(limite, bool) or not isinstance(limite, int) or limite < 1:
        raise ValueError("Límite de vista inválido")
    seleccion = set(FILTROS_INICIALES if categorias is None else categorias)
    if seleccion - set(CATEGORIAS_FILTRO):
        raise ValueError("Categoría de filtro inválida")
    coincidentes = [fila for fila in hallazgos
                   if clasificar_hallazgo(fila)["categoria_filtro"] is None
                   or clasificar_hallazgo(fila)["categoria_filtro"] in seleccion]
    filas = coincidentes[:limite]
    return {"filas": filas, "visibles": len(filas), "coincidentes": len(coincidentes),
            "total": len(hallazgos)}


def _comprobar_tamano(ruta):
    if Path(ruta).stat().st_size > LIMITES["max_archivo_bytes"]:
        raise DiagnosticoPresentacion("ARCHIVO_GRANDE")


def _comprobar_esquema_inventario(ruta, hoja):
    with Path(ruta).open("rb") as archivo:
        _inspeccionar_paquete(archivo, LIMITES)
        archivo.seek(0)
        libro = load_workbook(archivo, read_only=True, data_only=False, keep_links=False)
        try:
            if "Catalogo" not in libro.sheetnames:
                raise DiagnosticoPresentacion("CATALOGO_AUSENTE")
            if hoja not in libro.sheetnames:
                raise DiagnosticoPresentacion("HOJA_AUSENTE")
            for nombre, requeridas, codigo in (
                ("Catalogo", ("sku", "producto", "unidad_base"), "COLUMNAS_CATALOGO"),
                (hoja, CAMPOS, "COLUMNAS_ENTRADA"),
            ):
                seleccion = libro[nombre]
                seleccion.reset_dimensions()
                encabezados = next(seleccion.iter_rows(min_row=1, max_row=1, values_only=True), ())
                if (not encabezados or any(not isinstance(v, str) or not v.strip() for v in encabezados)
                        or len(set(encabezados)) != len(encabezados)
                        or not set(requeridas).issubset(encabezados)):
                    raise DiagnosticoPresentacion(codigo)
        finally:
            libro.close()
DESCRIPCIONES_INVENTARIO = {
    "DUP_EXACTO": "Movimiento operativo duplicado; se conserva el primero aceptado.",
    "LOTE_FALTANTE": "Falta el lote textual obligatorio.",
    "SKU_DESCONOCIDO": "El SKU no figura en el catálogo.",
    "SKU_INVALIDO": "El SKU debe ser texto de seis dígitos.",
    "CODIGO_NUMERICO": "El SKU es numérico y no se reconstruye desde su máscara.",
    "UNIDAD_INCOMPATIBLE": "La unidad no coincide con la del catálogo.",
    "VENCE_ANTES_MOV": "El vencimiento es anterior al movimiento.",
    "VENCE_CONFLICTO": "El vencimiento difiere del fijado para este grupo.",
    "SALDO_NEGATIVO": "La salida produciría un saldo negativo.",
    "CANTIDAD_INVALIDA": "La cantidad debe ser decimal, finita, positiva y estar dentro de los límites.",
    "FECHA_INVALIDA": "La fecha no tiene un formato válido.",
    "MOVIMIENTO_INVALIDO": "El movimiento debe ser ENTRADA o SALIDA.",
    "BODEGA_INVALIDA": "Falta una bodega textual válida.",
    "ID_FALTANTE": "Falta el identificador textual de origen.",
    "ID_DUPLICADO": "El identificador de origen está repetido.",
    "TEXTO_INSEGURO": "El texto tiene un posible prefijo de fórmula o control inicial.",
    "FORMULA_ERROR": "La fila contiene una fórmula o un error de Excel y requiere revisión.",
}


def mensaje_error(error):
    if isinstance(error, DiagnosticoPresentacion):
        return MENSAJES_DIAGNOSTICO[error.codigo]
    if isinstance(error, PermissionError):
        return "No se puede acceder al archivo o a la carpeta. Revise sus permisos."
    if isinstance(error, FileNotFoundError):
        return "El archivo o la carpeta ya no está disponible. Selecciónelo de nuevo."
    if isinstance(error, ValueError):
        if str(error).startswith(("XLSX excede", "Hoja excede", "Libro excede el presupuesto")):
            return MENSAJES_DIAGNOSTICO["LIMITE_LECTURA"]
        if str(error).startswith(("Catálogo inválido", "Catálogo con", "Catálogo vacío", "SKU repetido en Catalogo")):
            return MENSAJES_DIAGNOSTICO["CATALOGO_INVALIDO"]
        return "No se pudo procesar el libro. Revise formato XLSX, hoja, catálogo y límites admitidos."
    if isinstance(error, OSError):
        return "No se pudo completar la lectura o escritura. Revise la ubicación y el espacio disponible."
    return "La operación no pudo completarse. Puede volver a seleccionar el archivo e intentarlo."


def listar_hojas(ruta):
    _comprobar_tamano(ruta)
    return [hoja["nombre"] for hoja in inspeccionar_libro(ruta)["hojas"]]


def _hallazgo(hoja, ubicacion, categoria, descripcion):
    return dict(hoja=hoja, ubicacion=ubicacion, categoria=categoria, descripcion=descripcion)


def _hallazgos_inspector(datos):
    filas = []
    for hoja in datos["hojas"]:
        nombre = hoja["nombre"]
        for error in hoja["errores"]:
            filas.append(_hallazgo(nombre, error["coordenada"], "Error almacenado",
                                    "Excel conserva un error en esta celda; requiere revisión independiente."))
        for fila in hoja["filas_ocultas"]:
            filas.append(_hallazgo(nombre, ", ".join(fila["coordenadas"]),
                                    "Observación · fila oculta", "Fila oculta con contenido."))
        for columna in hoja["columnas_ocultas"]:
            filas.append(_hallazgo(nombre, ", ".join(columna["coordenadas"]),
                                    "Observación · columna oculta", "Columna oculta con contenido."))
        if hoja["visibilidad"] != "visible":
            filas.append(_hallazgo(nombre, hoja["dimension_contenido"] or "Hoja completa",
                                    "Observación · hoja oculta", "Hoja no visible en la vista habitual de Excel."))
        for formula in hoja["formulas"]:
            filas.append(_hallazgo(nombre, formula["coordenada"], "Observación · fórmula",
                                    "Fórmula almacenada sin evaluar; su presencia no demuestra un defecto."))
        for rango in hoja["combinadas"]:
            filas.append(_hallazgo(nombre, rango, "Observación · combinación", "Celdas combinadas."))
        for candidato in hoja["encabezados_candidatos"]:
            filas.append(_hallazgo(nombre, candidato["rango"], "Observación · encabezado",
                                    "Encabezado candidato según las reglas estructurales."))
        for grupo in hoja["bloques_repetidos"]:
            for bloque in grupo["bloques"]:
                filas.append(_hallazgo(nombre, bloque["rango_datos"] or bloque["encabezado"],
                                        "Observación · bloque repetido", "Bloque candidato de un grupo repetido."))
    return sorted(filas, key=lambda fila: 0 if fila["categoria"] == "Error almacenado"
                  else 1 if "oculta" in fila["categoria"] else 2)


def procesar(modo, ruta, hoja=None):
    _comprobar_tamano(ruta)
    if modo == "Inventarios":
        if not hoja:
            raise DiagnosticoPresentacion("HOJA_REQUERIDA")
        _comprobar_esquema_inventario(ruta, hoja)
        datos = procesar_inventario(ruta, hoja)
        resumen = (f"Recibidas {datos['recibidas']} · Aceptadas {len(datos['aceptadas'])} · "
                   f"Omitidas {len(datos['omitidas'])} · Cuarentena {len(datos['cuarentena'])} · "
                   f"Saldos {len(datos['saldos'])}")
        hallazgos = [_hallazgo(fila["hoja"], f"Fila {fila['fila']}",
                               "Validación · " + fila["accion"],
                               DESCRIPCIONES_INVENTARIO.get(fila["incidencia"],
                                   "Movimiento en cuarentena según el contrato de inventario."))
                     for fila in datos["incidencias"]]
    elif modo == "Inspector Excel":
        datos = inspeccionar_libro(ruta)
        conteos = datos["conteos"]
        resumen = (f"Hojas {conteos['hojas']} · Errores almacenados {conteos['errores']} · "
                   f"Candidatos {conteos['encabezados_candidatos']} · "
                   f"Grupos repetidos {conteos['bloques_repetidos']}")
        hallazgos = _hallazgos_inspector(datos)
    else:
        raise ValueError("Modo desconocido")
    return dict(modo=modo, resumen=resumen, hallazgos=hallazgos, datos=datos)


def exportar(resultado, directorio):
    if resultado["modo"] == "Inventarios":
        return exportar_inventario(resultado["datos"], carpeta_destino=directorio)
    if resultado["modo"] != "Inspector Excel":
        raise ValueError("Modo desconocido")
    carpeta = Path(directorio)
    if not carpeta.is_dir():
        raise FileNotFoundError("Carpeta de destino ausente")
    filas = []
    for original in resultado["hallazgos"]:
        fila = original.copy()
        for campo, valor in fila.items():
            if _es_texto_inseguro_csv(valor):
                fila[campo] = json.dumps({campo: valor}, ensure_ascii=False)
        filas.append(fila)
    with TemporaryDirectory(prefix=".preparacion-", dir=carpeta) as temporal:
        preparacion = Path(temporal)
        reportes = preparacion / "reportes"
        reportes.mkdir(mode=0o700)
        exportar_csv(reportes / "hallazgos.csv", filas,
                     ["hoja", "ubicacion", "categoria", "descripcion"])
        destino = carpeta / ("inspeccion-" + preparacion.name.removeprefix(".preparacion-"))
        if lexists(destino):
            raise FileExistsError("Destino ya existente")
        reportes.rename(destino)
    return destino
