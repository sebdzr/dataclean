
import csv
import json

from os.path import lexists
from pathlib import Path
from tempfile import TemporaryDirectory
from unicodedata import category, normalize


def _es_texto_inseguro_csv(texto):
    # La normalización es solo para detectar prefijos. Nunca modifica el dato.
    for caracter in normalize("NFKC", texto):
        tipo = category(caracter)
        if tipo == "Cc":
            return True
        if not (caracter.isspace() or tipo == "Cf"):
            return caracter in "=+-@"
    return False


def validar_registro(registro):
    if not registro["codigo"].strip():
        raise ValueError("Código vacío")

    if not registro["producto"].strip():
        raise ValueError("Producto vacío")

    for campo in ("codigo", "producto"):
        if _es_texto_inseguro_csv(registro[campo]):
            raise ValueError(f"Posible fórmula o control inicial en {campo}")

    try:
        stock = int(registro["stock"])
    except ValueError:
        raise ValueError("Stock no entero")

    if stock < 0:
        raise ValueError("Stock negativo")

    registro["stock"] = stock

    return registro


def leer_inventario(ruta, separador, columnas):
    registros = []
    incidencias = []

    with open(ruta, encoding="utf-8-sig", newline="") as archivo:
        lector = csv.reader(archivo, delimiter=separador, strict=True)
        try:
            encabezados = next(lector, [])
            if len(encabezados) != len(set(encabezados)):
                raise ValueError(f"Encabezados duplicados en {ruta}")
            if any(not encabezado.strip() for encabezado in encabezados):
                raise ValueError(f"Encabezado vacío en {ruta}")
            if not set(columnas.values()).issubset(encabezados):
                raise ValueError(f"Faltan columnas en {ruta}")

            filas_no_vacias = (valores for valores in lector if valores)
            ancho = len(encabezados)
            for numero, valores in enumerate(filas_no_vacias, start=2):
                fila = dict.fromkeys(encabezados)
                fila.update(zip(encabezados, valores))
                originales = fila
                try:
                    if len(valores) > ancho:
                        originales = {
                            "columnas": fila,
                            "campos_adicionales": valores[ancho:],
                        }
                        raise ValueError("Campos adicionales sin encabezado")
                    if len(valores) < ancho:
                        if fila[columnas["stock"]] is None:
                            raise ValueError("Stock no entero")
                        raise ValueError("Campos faltantes en la fila")

                    registro = validar_registro({
                        campo: fila[columnas[campo]]
                        for campo in ("codigo", "producto", "stock")
                    })
                    registro["archivo"] = str(ruta)
                    registro["registro"] = numero
                    registro["datos_originales"] = originales
                    registros.append(registro)
                except ValueError as error:
                    incidencias.append({
                        "archivo": str(ruta),
                        "registro": numero,
                        "datos_originales": originales,
                        "motivo": str(error)
                    })
        except csv.Error as error:
            raise ValueError(
                f"CSV inválido en {ruta}, línea física {lector.line_num}: {error}"
            ) from error

    return registros, incidencias


def consolidar_inventario(registros):
    grupos = {}
    consolidados = []
    incidencias = []

    # Agrupar los registros por identificador
    for registro in registros:
        codigo = registro["codigo"]

        if codigo not in grupos:
            grupos[codigo] = []

        grupos[codigo].append(registro)

    # Examinar cada grupo antes de sumar
    for codigo, grupo in grupos.items():

        nombres = {
            registro["producto"]
            for registro in grupo
        }

        archivos = {
            registro["archivo"]
            for registro in grupo
        }

        motivo = None

        if len(nombres) > 1:
            motivo = "Código asociado a distintos productos"

        elif len(archivos) < len(grupo):
            motivo = "Código repetido en el mismo archivo"

        if motivo:
            for registro in grupo:
                incidencias.append({
                    "archivo": registro["archivo"],
                    "registro": registro["registro"],
                    "datos_originales": registro["datos_originales"],
                    "motivo": motivo
                })

            continue

        stock_total = sum(
            registro["stock"]
            for registro in grupo
        )

        consolidados.append({
            "codigo": codigo,
            "producto": grupo[0]["producto"],
            "stock": stock_total
        })

    return consolidados, incidencias


def exportar_csv(ruta, registros, columnas):
    if any(_es_texto_inseguro_csv(columna) for columna in columnas):
        raise ValueError("El reporte contiene un encabezado no seguro para exportar")

    with open(
        ruta,
        mode="x",
        encoding="utf-8-sig",
        newline=""
    ) as archivo:

        escritor = csv.DictWriter(
            archivo,
            fieldnames=columnas,
            delimiter=";",
            quoting=csv.QUOTE_ALL
        )

        escritor.writeheader()
        for registro in registros:
            if any(
                valor is not None and _es_texto_inseguro_csv(str(valor))
                for valor in registro.values()
            ):
                raise ValueError("El reporte contiene texto no seguro para exportar")
            escritor.writerow(registro)


def generar_reportes(consolidados, incidencias):
    carpeta = Path("output")
    carpeta.mkdir(exist_ok=True)

    incidencias_exportables = []

    for incidencia in incidencias:
        fila = incidencia.copy()

        fila["datos_originales"] = json.dumps(
            incidencia["datos_originales"],
            ensure_ascii=False
        )

        incidencias_exportables.append(fila)

    prefijo = ".preparacion-"
    with TemporaryDirectory(prefix=prefijo, dir=carpeta) as temporal:
        preparacion = Path(temporal)
        reportes = preparacion / "reportes"
        reportes.mkdir(mode=0o700)
        exportar_csv(
            reportes / "inventario.csv",
            consolidados,
            ["codigo", "producto", "stock"]
        )
        exportar_csv(
            reportes / "incidencias.csv",
            incidencias_exportables,
            ["archivo", "registro", "datos_originales", "motivo"]
        )

        identificador = preparacion.name.removeprefix(prefijo)
        destino = carpeta / f"ejecucion-{identificador}"
        if lexists(destino):
            raise FileExistsError(f"Ya existe el destino {destino}")
        reportes.rename(destino)

    return destino


def main(argv=None):
    import argparse

    parser = argparse.ArgumentParser(description="DataClean CSV y lectura tipada XLSX")
    parser.add_argument("--xlsx")
    parser.add_argument("--inventario")
    parser.add_argument("--hoja")
    parser.add_argument("--columnas", nargs="+", default=[])
    opciones = parser.parse_args(argv)
    if opciones.inventario:
        if opciones.xlsx or opciones.columnas or not opciones.hoja:
            parser.error("--inventario requiere --hoja y no admite --xlsx ni --columnas")
        from inventory_engine import procesar_inventario, exportar_inventario

        resultado = procesar_inventario(opciones.inventario, opciones.hoja)
        destino = exportar_inventario(resultado)
        print("Recibidas:", resultado["recibidas"])
        print("Aceptadas:", len(resultado["aceptadas"]))
        print("Omitidas:", len(resultado["omitidas"]))
        print("Cuarentena:", len(resultado["cuarentena"]))
        print("Total incidencias:", len(resultado["incidencias"]))
        print("Ubicación:", destino.resolve())
        return
    if opciones.xlsx:
        if not opciones.hoja:
            parser.error("--xlsx requiere --hoja")
        from xlsx_reader import leer_xlsx

        resultado = leer_xlsx(opciones.xlsx, opciones.hoja, opciones.columnas)
        print("Filas tipadas:", len(resultado["registros"]))
        print("Total incidencias:", len(resultado["incidencias"]))
        return
    if opciones.hoja or opciones.columnas:
        parser.error("--hoja y --columnas requieren --xlsx")

    inventario_a, errores_a = leer_inventario(
        "data/sucursal_a.csv",
        ",",
        {"codigo": "codigo", "producto": "producto", "stock": "stock"}
    )
    inventario_b, errores_b = leer_inventario(
        "data/sucursal_b.csv",
        ";",
        {"codigo": "id", "producto": "nombre", "stock": "cantidad"}
    )

    consolidados, errores_consolidacion = consolidar_inventario(inventario_a + inventario_b)
    incidencias = errores_a + errores_b + errores_consolidacion
    destino = generar_reportes(consolidados, incidencias)

    print("Productos distintos:", len(consolidados))
    print("Total incidencias:", len(incidencias))
    print("Stock total:", sum(p["stock"] for p in consolidados))
    print("\nReportes generados correctamente.")
    print("Ubicación:", destino.resolve())


if __name__ == "__main__":
    import sys

    # Los anfitriones runpy históricos pasan la ruta del programa como primer argumento.
    anfitrion = len(sys.argv) > 1 and Path(sys.argv[1]).resolve() == Path(__file__).resolve()
    argumentos = [] if anfitrion else None
    main(argumentos)
