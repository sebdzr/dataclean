# Ferretería Horizonte: inventario

Este ejemplo ficticio muestra cómo DataClean omite duplicados y rechaza movimientos incompatibles sin alterar los saldos aceptados.

## Entrada y resultado

[`Ferreteria_Horizonte.xlsx`](Ferreteria_Horizonte.xlsx) contiene las hojas `Catalogo` y `Movimientos`, con encabezados en la primera fila. El catálogo declara dos SKU textuales: `000101`, Pintura blanca, y `000102`, Adhesivo de construcción; ambos se miden en `und`.

Los movimientos usan bodega `B01`, lotes textuales `000001` y `000002`, vencimiento `2027-12-31` y saldo inicial cero.

| ID | Fecha | SKU | Movimiento | Cantidad | Unidad | Resultado |
| --- | --- | --- | --- | ---: | --- | --- |
| A01 | 2026-11-01 | 000101 | ENTRADA | 50 | und | Aceptado |
| A02 | 2026-11-02 | 000101 | SALIDA | 10 | und | Aceptado |
| A03 | 2026-11-02 | 000101 | SALIDA | 10 | und | Duplicado de A02, omitido |
| A04 | 2026-11-03 | 000101 | SALIDA | 90 | und | Cuarentena por saldo negativo |
| A05 | 2026-11-01 | 000102 | ENTRADA | 20 | und | Aceptado |
| A06 | 2026-11-02 | 000102 | SALIDA | 5 | und | Aceptado |
| A07 | 2026-11-03 | 000102 | SALIDA | 3 | kg | Cuarentena por unidad incompatible |

El motor ordena por fecha e `id_fuente`. La comparación de duplicados excluye `id_fuente`; A02 y A03 coinciden en el resto de los campos operativos. Las cantidades se acumulan con `Decimal`.

El resultado coincide con [`horizonte_esperado.json`](horizonte_esperado.json): siete recibidas, cuatro aceptadas, una omitida, dos en cuarentena y tres incidencias. La pintura queda en **40 und** y el adhesivo en **15 und**.

## Usar la interfaz

Desde la raíz del proyecto, con el entorno instalado según el README:

```powershell
& ./.venv/Scripts/python.exe -B desktop_app.py
```

1. Elegir **Inventarios** y abrir `examples/Ferreteria_Horizonte.xlsx`.
2. Seleccionar la hoja **Movimientos** y pulsar **Procesar**.
3. Comprobar el resumen: Recibidas 7, Aceptadas 4, Omitidas 1, Cuarentena 2 y Saldos 2.
4. Revisar las incidencias de las filas 4, 5 y 8 de `Movimientos`.
5. Para guardar reportes, pulsar **Exportar resultado completo**, elegir una carpeta y confirmar la exportación de evidencia original.

Cada exportación crea una carpeta nueva con `movimientos.csv`, `incidencias.csv` y `saldos.csv`. Al importar los CSV en Excel, usar punto y coma y tratar SKU y lote como texto para conservar los ceros iniciales.

## Verificación automática

```powershell
& ./.venv/Scripts/python.exe -B examples/verificar_horizonte.py
```

El verificador compara registros, tipos de incidencia, claves y saldos con la referencia, comprueba los identificadores textuales y confirma que el XLSX no cambió. También revisa los CSV exportados en una carpeta nueva de `examples/reportes/`. Si encuentra una discrepancia, termina con una aserción.

La demo comprueba este contrato de movimientos con datos sintéticos; no certifica su adecuación a una empresa real. La aceptación pendiente de diálogos nativos se detalla en [calidad](../docs/QUALITY.md).