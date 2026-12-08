"""Movimientos de inventario por catálogo, ubicación y lote."""

import json
import re
from collections import Counter
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, localcontext
from os.path import lexists
from pathlib import Path
from tempfile import TemporaryDirectory

from dataclean import _es_texto_inseguro_csv, exportar_csv
from xlsx_reader import leer_xlsx


CAMPOS = ["id_fuente", "fecha_mov", "bodega", "sku", "lote", "vence",
          "movimiento", "cantidad", "unidad"]
PROCEDENCIA = ["archivo", "hoja", "fila"]


class RegistroInvalido(ValueError):
    def __init__(self, codigo, motivo):
        super().__init__(motivo)
        self.codigo = codigo


def _texto(valor, codigo, motivo):
    if not isinstance(valor, str) or not valor.strip():
        raise RegistroInvalido(codigo, motivo)
    texto = valor.strip()
    if _es_texto_inseguro_csv(valor):
        raise RegistroInvalido("TEXTO_INSEGURO", "Posible fórmula o control inicial en texto.")
    return texto


def _sku(valor, formato):
    if isinstance(valor, (int, float, Decimal)) and not isinstance(valor, bool):
        raise RegistroInvalido("CODIGO_NUMERICO", f"SKU numérico con máscara {formato}.")
    texto = _texto(valor, "SKU_INVALIDO", "El SKU debe ser texto de seis dígitos.")
    if re.fullmatch(r"[0-9]{6}", texto) is None:
        raise RegistroInvalido("SKU_INVALIDO", "El SKU debe ser texto de seis dígitos.")
    return texto


def _fecha(valor):
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    if isinstance(valor, str):
        for formato in ("%Y-%m-%d", "%d/%m/%Y"):
            try:
                return datetime.strptime(valor.strip(), formato).date()
            except ValueError:
                pass
    raise RegistroInvalido("FECHA_INVALIDA", "Fecha inválida; se requiere ISO o dd/mm/aaaa.")


def _cantidad(valor):
    if isinstance(valor, bool) or not isinstance(valor, (str, int, float, Decimal)):
        raise RegistroInvalido("CANTIDAD_INVALIDA", "La cantidad debe ser mayor que cero.")
    texto = str(valor).strip().replace(",", ".")
    try:
        cantidad = Decimal(texto)
    except InvalidOperation as error:
        raise RegistroInvalido("CANTIDAD_INVALIDA", "Cantidad decimal inválida.") from error
    if not cantidad.is_finite() or cantidad <= 0:
        raise RegistroInvalido("CANTIDAD_INVALIDA", "La cantidad debe ser mayor que cero.")
    if len(cantidad.as_tuple().digits) > 100 or abs(cantidad.as_tuple().exponent) > 100:
        raise RegistroInvalido("CANTIDAD_INVALIDA", "Cantidad excede la precisión admitida.")
    return cantidad


def _evidencia(fila):
    return {**{campo: fila[campo] for campo in PROCEDENCIA},
            "datos_originales": fila["celdas"]}


def _incidencia(fila, codigo, motivo, accion="CUARENTENA"):
    return {**_evidencia(fila),
            "id_fuente": fila["celdas"]["id_fuente"]["valor"],
            "incidencia": codigo, "accion": accion, "motivo": motivo}


def _catalogo(lectura):
    if lectura["incidencias"]:
        raise ValueError("Catálogo con fórmulas o errores.")
    catalogo = {}
    for fila in lectura["registros"]:
        celdas = fila["celdas"]
        try:
            sku = _sku(celdas["sku"]["valor"], celdas["sku"]["formato"])
            _texto(celdas["producto"]["valor"], "PRODUCTO_INVALIDO", "Producto obligatorio.")
            unidad = _texto(celdas["unidad_base"]["valor"], "UNIDAD_INVALIDA", "Unidad obligatoria.").lower()
        except RegistroInvalido as error:
            raise ValueError(f"Catálogo inválido en fila {fila['fila']}: {error}") from error
        if sku in catalogo:
            raise ValueError(f"SKU repetido en Catalogo: {sku}")
        catalogo[sku] = unidad
    if not catalogo:
        raise ValueError("Catálogo vacío.")
    return catalogo


def _normalizar(fila, catalogo):
    celdas = fila["celdas"]
    valores = {campo: celdas[campo]["valor"] for campo in CAMPOS}
    valores["id_fuente"] = _texto(valores["id_fuente"], "ID_FALTANTE", "id_fuente obligatorio.")
    valores["sku"] = _sku(valores["sku"], celdas["sku"]["formato"])
    valores["lote"] = _texto(valores["lote"], "LOTE_FALTANTE", "El lote es obligatorio.")
    if valores["sku"] not in catalogo:
        raise RegistroInvalido("SKU_DESCONOCIDO", "El SKU no figura en Catalogo.")
    valores["bodega"] = _texto(valores["bodega"], "BODEGA_INVALIDA", "Bodega obligatoria.").upper()
    valores["movimiento"] = _texto(valores["movimiento"], "MOVIMIENTO_INVALIDO", "Movimiento obligatorio.").upper()
    if valores["movimiento"] not in ("ENTRADA", "SALIDA"):
        raise RegistroInvalido("MOVIMIENTO_INVALIDO", "Movimiento debe ser ENTRADA o SALIDA.")
    valores["unidad"] = _texto(valores["unidad"], "UNIDAD_INCOMPATIBLE", "Unidad obligatoria.").lower()
    unidad = catalogo[valores["sku"]]
    if valores["unidad"] != unidad:
        raise RegistroInvalido("UNIDAD_INCOMPATIBLE", f"El SKU {valores['sku']} se mide en {unidad}.")
    valores["fecha_mov"] = _fecha(valores["fecha_mov"])
    valores["vence"] = _fecha(valores["vence"])
    if valores["vence"] < valores["fecha_mov"]:
        raise RegistroInvalido("VENCE_ANTES_MOV", "El vencimiento antecede al movimiento.")
    valores["cantidad"] = _cantidad(valores["cantidad"])
    return {**valores, **_evidencia(fila)}


def _decimal_coma(valor):
    texto = format(valor, "f")
    if "." in texto:
        texto = texto.rstrip("0").rstrip(".")
    return texto.replace(".", ",")


def procesar_inventario(ruta, hoja):
    """Lee exclusivamente Catalogo y la entrada elegida; saldo inicial cero."""
    if hoja in {"Catalogo", "Guia", "Esperado_limpio", "Esperado_adverso", "Incidencias", "Saldo_esperado"}:
        raise ValueError("La hoja seleccionada es una referencia y no una entrada operativa.")
    catalogo = _catalogo(leer_xlsx(ruta, "Catalogo", ["sku", "producto", "unidad_base"]))
    entrada = leer_xlsx(ruta, hoja, CAMPOS)
    resultado = {"recibidas": len(entrada["registros"]) + len(entrada["incidencias"]),
                 "aceptadas": [], "omitidas": [], "cuarentena": [], "incidencias": [], "saldos": []}
    for fila in entrada["incidencias"]:
        resultado["cuarentena"].append(_incidencia(fila, "FORMULA_ERROR", "Fila con fórmula o error de Excel en cuarentena."))
    ids = Counter(str(fila["celdas"]["id_fuente"]["valor"]).strip()
                  for fila in entrada["registros"] + entrada["incidencias"])
    movimientos = []
    for fila in entrada["registros"]:
        try:
            movimiento = _normalizar(fila, catalogo)
            if ids[movimiento["id_fuente"]] > 1:
                raise RegistroInvalido("ID_DUPLICADO", "id_fuente repetido; origen ambiguo.")
            movimientos.append(movimiento)
        except RegistroInvalido as error:
            resultado["cuarentena"].append(_incidencia(fila, error.codigo, str(error)))
    movimientos.sort(key=lambda registro: (registro["fecha_mov"], registro["id_fuente"]))
    grupos = {}
    vistos = {}
    # 100 dígitos + hasta 100 decimales y margen para el máximo de filas XLSX.
    with localcontext() as contexto:
        contexto.prec = 310
        for registro in movimientos:
            clave = tuple(registro[campo] for campo in ("bodega", "sku", "lote"))
            operacion = tuple(registro[campo] for campo in CAMPOS if campo != "id_fuente")
            fila = {**registro, "celdas": registro["datos_originales"]}
            if operacion in vistos:
                motivo = f"Conservar {vistos[operacion]} y registrar {registro['id_fuente']}."
                resultado["omitidas"].append(_incidencia(fila, "DUP_EXACTO", motivo, "OMITIR"))
                continue
            grupo = grupos.get(clave)
            saldo = grupo["saldo"] if grupo else Decimal(0)
            if grupo and grupo["vence"] != registro["vence"]:
                resultado["cuarentena"].append(_incidencia(fila, "VENCE_CONFLICTO", f"La clave ya tiene vencimiento {grupo['vence'].isoformat()}."))
                continue
            nuevo_saldo = saldo + registro["cantidad"] if registro["movimiento"] == "ENTRADA" else saldo - registro["cantidad"]
            if nuevo_saldo < 0:
                motivo = f"Salida de {_decimal_coma(registro['cantidad'])} {registro['unidad']} frente a {_decimal_coma(saldo)} {registro['unidad']} aceptados."
                resultado["cuarentena"].append(_incidencia(fila, "SALDO_NEGATIVO", motivo))
                continue
            grupos[clave] = {campo: registro[campo] for campo in ("bodega", "sku", "lote", "vence", "unidad")}
            grupos[clave]["saldo"] = nuevo_saldo
            vistos[operacion] = registro["id_fuente"]
            resultado["aceptadas"].append(registro)
    resultado["saldos"] = [grupos[clave] for clave in sorted(grupos)]
    resultado["incidencias"] = sorted(resultado["omitidas"] + resultado["cuarentena"], key=lambda fila: fila["fila"])
    return resultado


def _json_seguro(valor):
    if isinstance(valor, (date, datetime)):
        return valor.isoformat()
    if isinstance(valor, Decimal):
        return str(valor)
    raise TypeError(f"Tipo de evidencia no serializable: {type(valor).__name__}")


def exportar_inventario(resultado, carpeta_destino="output"):
    """Publica los tres reportes completos en un directorio único."""
    carpeta = Path(carpeta_destino)
    carpeta.mkdir(exist_ok=True)
    movimientos = [{campo: fila[campo] for campo in CAMPOS + PROCEDENCIA}
                   for fila in resultado["aceptadas"]]
    incidencias = []
    for original in resultado["incidencias"]:
        fila = original.copy()
        # Un identificador peligroso queda explícitamente encapsulado, con evidencia exacta.
        if _es_texto_inseguro_csv(str(fila["id_fuente"])):
            fila["id_fuente"] = json.dumps({"id_fuente": fila["id_fuente"]}, ensure_ascii=False)
        fila["datos_originales"] = json.dumps(fila["datos_originales"], default=_json_seguro, ensure_ascii=False)
        incidencias.append(fila)
    with TemporaryDirectory(prefix=".preparacion-", dir=carpeta) as temporal:
        preparacion = Path(temporal)
        reportes = preparacion / "reportes"
        reportes.mkdir(mode=0o700)
        exportar_csv(reportes / "movimientos.csv", movimientos, CAMPOS + PROCEDENCIA)
        exportar_csv(reportes / "incidencias.csv", incidencias,
                     PROCEDENCIA + ["id_fuente", "incidencia", "accion", "motivo", "datos_originales"])
        exportar_csv(reportes / "saldos.csv", resultado["saldos"], ["bodega", "sku", "lote", "vence", "unidad", "saldo"])
        destino = carpeta / ("ejecucion-" + preparacion.name.removeprefix(".preparacion-"))
        if lexists(destino):
            raise FileExistsError(f"Ya existe el destino {destino}")
        reportes.rename(destino)
    return destino
