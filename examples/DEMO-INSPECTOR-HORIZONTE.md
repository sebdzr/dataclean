# Horizonte: inspección de presupuesto y gastos

[`Horizonte_Reporte_Administrativo.xlsx`](Horizonte_Reporte_Administrativo.xlsx) es un documento ficticio con una tabla legible, fórmulas aritméticas, contenido oculto y un error de Excel almacenado. Permite demostrar qué localiza el inspector y cómo distingue errores de observaciones estructurales.

## Qué contiene

La hoja `Presupuesto` tiene título combinado en `B2:F2`, tabla en `B5:G10` y una zona de revisión separada. Los totales incluyen el detalle de la fila oculta: presupuesto 2.700, gasto 2.250 y disponible 450.

| Ubicación | Resultado esperado |
| --- | --- |
| C13 | Error almacenado `#DIV/0!` |
| B8:G8 | Fila oculta con contenido |
| G5:G10 | Columna oculta con contenido |
| B2:F2 | Título combinado |
| E6:E9, C10, D10, E10 | Siete fórmulas |
| B5:G5 | Encabezado candidato |

La referencia [`administrativo_esperado.json`](administrativo_esperado.json) fija 44 celdas con contenido, un error, una fila y una columna ocultas con contenido, una combinación, siete fórmulas, un encabezado candidato y ningún grupo repetido. El verificador confirma estos resultados.

El error de C13 se conserva como un valor de error tipado de Excel. Las fórmulas y los elementos ocultos se registran por su ubicación, sin considerarlos defectos automáticamente. El inspector no evalúa las fórmulas ni determina si los gastos son correctos.

## Usar la interfaz

Desde la raíz del proyecto, con el entorno instalado según el README:

```powershell
& ./.venv/Scripts/python.exe -B desktop_app.py
```

1. Elegir **Inspector Excel** y abrir `examples/Horizonte_Reporte_Administrativo.xlsx`.
2. Mantener **Todas las hojas** y pulsar **Procesar**.
3. Comprobar **Visibles 3** y **Total 12**. C13 aparece como Error; la fila 8 y la columna G, como advertencias de contenido oculto.
4. Pulsar **Mostrar todas** para consultar las fórmulas, la combinación y el encabezado candidato.
5. Si se desea guardar el reporte, pulsar **Exportar resultado completo** y elegir una carpeta. Se incluyen los doce hallazgos aunque el filtro muestre tres.

Los filtros afectan solo a la vista. Cero grupos repetidos es el resultado esperado de este ejemplo de tabla única; en otros libros, cero candidatos no demuestra ausencia de bloques.

## Verificación automática

```powershell
& ./.venv/Scripts/python.exe -B examples/verificar_inspector_demo.py
```

El verificador contrasta el libro con la referencia, examina sus tipos y fórmulas, comprueba los totales almacenados y confirma la conservación de los archivos. También verifica el fixture sintético `tests/fixtures/desktop_acceptance/inspector.xlsx`, que incluye fórmulas compartidas y dos bloques repetidos. No abre Excel ni recalcula fórmulas.

## Ver el documento

Para revisar o capturar la tabla en Excel, localizar el rango `B2:F14`. Permite ver el título, los totales, C13 y el salto de numeración de la fila oculta. Mantener la columna G oculta y no guardar cambios en el original. Las [capturas incluidas](../docs/images/README.md) muestran el documento y la vista inicial del inspector.

La demo utiliza únicamente datos ficticios. Las limitaciones de validación gráfica y diálogos nativos están en [calidad](../docs/QUALITY.md).