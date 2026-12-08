# Arquitectura

DataClean separa la presentación, la lectura de archivos y las reglas de negocio. El procesamiento es local; las dependencias fijadas en `requirements.txt` se usan para leer XLSX y proteger el análisis XML.

| Módulo | Responsabilidad |
| --- | --- |
| `desktop_app.py` | Ventana Tkinter/ttk, selección de archivos, estado y tabla de hallazgos |
| `desktop_presenter.py` | Mensajes, clasificación, filtros y adaptación de los resultados para la interfaz |
| `inventory_engine.py` | Catálogo, validación de movimientos, duplicados, saldos y exportación de inventario |
| `workbook_inspector.py` | Inspección estructural de hojas, contenido oculto, fórmulas, errores y candidatos a tablas |
| `xlsx_reader.py` | Lectura tipada con hoja explícita y controles del paquete XLSX |
| `dataclean.py` | CLI, lectura y consolidación CSV y escritura de reportes |

## Interfaz y motores

La ventana ejecuta el procesamiento en un hilo de trabajo. Una cola comunica los resultados al hilo principal de Tk. Al cambiar modo, archivo u hoja, descarta el resultado anterior.

Inventarios llama a `procesar_inventario`, que lee `Catalogo` y la hoja de movimientos mediante el lector XLSX. Valida los registros y devuelve aceptadas, omitidas, cuarentena, incidencias y saldos. El contrato exige SKU textual y cantidades positivas; un identificador numérico con máscara visual no se convierte en texto. Los saldos usan `Decimal` y los movimientos rechazados no cambian el saldo aceptado.

Inspector Excel llama a `inspeccionar_libro` y conserva la ubicación de cada hallazgo. Registra fórmulas sin ejecutarlas y distingue errores almacenados de observaciones estructurales. Los candidatos a encabezados y bloques se obtienen mediante reglas explícitas; no constituyen una interpretación administrativa del documento.

El resultado completo permanece en memoria. Los filtros se aplican antes del límite de 1.000 filas visibles y no eliminan hallazgos.

## Exportación

La interfaz exporta solo a petición del usuario. Para inventario, delega en `exportar_inventario`; para inspector, escribe el conjunto completo de hallazgos con referencias y descripciones. El reporte del inspector no incluye valores de celdas ni texto de fórmulas. Las incidencias de inventario sí pueden conservar evidencia original y requieren confirmación.

La CLI tiene tres recorridos:

- Sin opciones: lee los CSV de `data/`, consolida y llama a `generar_reportes`.
- Con `--inventario` y `--hoja`: procesa el inventario y después llama a `exportar_inventario`.
- Con `--xlsx` y `--hoja`: lee celdas tipadas e imprime recuentos, sin exportar reportes.

Los exportadores escriben primero en un área de preparación y publican el conjunto completo mediante renombrado tras finalizar las escrituras. Cada ejecución crea una carpeta nueva. La CLI usa `output/` por defecto; la interfaz permite elegir el destino.

## Controles y alcance

La lectura limita tamaño comprimido, miembros ZIP, descompresión y coordenadas. `defusedxml` rechaza DTD y entidades; se rechazan macros y vínculos externos. El inspector añade presupuestos de procesamiento por hoja. Las exportaciones CSV protegen los campos susceptibles de interpretarse como fórmulas.

El inspector tiene un perfil explícito de prevalidación para vacíos de formato fuera de las 256 columnas operativas. Solo los omite si no contienen valores, hijos XML ni tipos o atributos ambiguos y sus coordenadas son válidas. Todos los registros físicos siguen consumiendo cuota. La dimensión declarada no recorta el contenido ni provoca un recorrido rectangular.

La excepción exige un contexto estructural conocido. Contenido lejano o estructuras no admitidas provocan el rechazo del libro completo. El lector tabular y el inventario mantienen la prevalidación estricta por defecto; sus reglas no se amplían.

Los fixtures sintéticos necesarios están incluidos en `tests/fixtures/`. La suite usa por defecto `inventory_fixture.xlsx`; `DATACLEAN_INVENTORY_REFERENCE` permite seleccionar explícitamente otra copia. Los verificadores de Horizonte comparan resultados con JSON de referencia y comprueban que las entradas no cambiaron.

El [alcance de las pruebas y las comprobaciones pendientes](QUALITY.md) se documenta por separado. La interpretación de fórmulas, la liquidación de nómina y la optimización de libros que superen las cuotas quedan fuera del MVP.
