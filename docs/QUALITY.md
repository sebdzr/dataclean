# Calidad y alcance verificado

DataClean cuenta con 109 pruebas automatizadas: las 88 anteriores (22 del flujo CSV original, 7 de regresión CSV, 16 de lectura XLSX, 15 de inventario, 11 del inspector y 17 de integración y presentación) y 21 regresiones de dimensiones infladas. Comprueban normalización, tipos, precisión decimal, duplicados, cuarentena, trazabilidad, filtros, límites y exportaciones incompletas.

La selección v0.1.0 de 55 archivos aprobó las 109 pruebas desde una copia aislada extraída del índice Git, con cero fallos, errores u omisiones. Se conservan las 88 pruebas anteriores y sus criterios. Los resultados de las demostraciones se comparan con referencias definidas por separado. Los nueve XLSX y dos CSV conservaron sus huellas antes y después de las pruebas y los ejemplos; la normalización de finales de línea de Git conserva los valores de los CSV.

## Reproducir las comprobaciones

Después de instalar las dependencias según el README, ejecutar desde la raíz:

```powershell
& ./.venv/Scripts/python.exe -B -m unittest discover -s tests -v
& ./.venv/Scripts/python.exe -B examples/verificar_horizonte.py
& ./.venv/Scripts/python.exe -B examples/verificar_inspector_demo.py
& ./.venv/Scripts/python.exe -B dataclean.py
```

El inventario Horizonte recibe 7 movimientos: acepta 4, omite 1 duplicado y pone 2 en cuarentena. Genera 3 incidencias y saldos de 40 y 15 unidades. El inspector localiza C13, la fila oculta 8 y la columna oculta G; la vista inicial muestra 3 de 12 hallazgos. El ejemplo CSV produce 4 productos, stock total 55 y una incidencia.

Los fixtures y las referencias necesarios están incluidos. Los reportes generados quedan en `examples/reportes/` u `output/`, fuera de la selección pública.

## DC-CORE-002: vacíos de formato lejanos

El inspector rechazaba celdas vacías con estilo en la columna 257, aunque el contenido real estuviera dentro del ancho operativo de 256 columnas. Ahora usa un perfil explícito con un predicado compartido que exceptúa solo vacíos inequívocos, sin hijos XML, texto significativo, tipos ni atributos ambiguos. Valida todas las coordenadas y duplicados; las celdas omitidas siguen contando en las cuotas físicas. No recorta el archivo ni recorre su rectángulo declarado. El lector tabular y el inventario mantienen su comportamiento estricto.

La regresión acepta `inflated`, `control`, `far_blank` y `declared_overstates`. Rechaza `far_value`, `far_formula`, `far_error`, `far_hidden`, `declared_understates`, `excess_styled_scaled` y `beyond_excel_blank`. El caso de exceso usa una cuota reducida a 64 registros: no representa una prueba de carga al millón de celdas. Las 21 pruebas incluyen además subcasos de fórmulas con resultado vacío, referencias compartidas, errores vacíos, contenido ambiguo y estructuras asociadas entre hojas.

El fixture inflado conserva 3.557 celdas con contenido: 3.523 en la primera hoja y 34 en la segunda. Esta última declara `A1:XFA2`, pero su contenido efectivo sigue siendo `A1:U2`. QA independiente comprobó la matriz y la integridad; la revisión de seguridad focalizada no identificó bloqueantes conocidos en la versión final.

La compatibilidad sigue siendo conservadora. Si el libro necesita la excepción, los nombres definidos, comentarios, dibujos, tablas estructuradas, hipervínculos, validaciones de Excel, formato condicional o extensiones no admitidas pueden provocar el rechazo completo. La comprobación de contexto abarca todo el libro. No se realizó una validación XSD completa ni se midió el pico de memoria con un millón de registros. Las cuotas ZIP/XML, registros físicos y análisis no aumentaron.

DC-CORE-002 se validó exclusivamente con archivos sintéticos. La compatibilidad general con libros empresariales no está acreditada; la distribución no incluye documentos de terceros.

## Aceptación manual con datos sintéticos

Crear los once casos en una carpeta nueva y reiniciar la aplicación para cargar la corrección:

```powershell
$casos = Join-Path $env:TEMP ('dc-core-002-' + [guid]::NewGuid().ToString('N'))
& ./.venv/Scripts/python.exe -B tests/fixtures/inflated_dimensions_fixture.py --output $casos
& ./.venv/Scripts/python.exe -B desktop_app.py
```

1. En **Inspector Excel**, abrir `inflated.xlsx` de esa carpeta. Debe procesar dos hojas sin el rechazo por anchura. **Mostrar todas** permite ver el encabezado candidato de la segunda hoja.
2. Procesar `far_blank.xlsx`: debe aceptarse. Procesar después `far_value.xlsx`: debe rechazarse sin mostrar el resultado anterior como si fuera nuevo.
3. Repetir ambos ejemplos Horizonte y comprobar sus resúmenes. No hace falta abrir los archivos adversos en Excel ni guardar cambios en las entradas.

Estos pasos son instrucciones pendientes de aceptación humana; la ejecución automatizada no acredita los diálogos nativos.

## Seguridad y límites de verificación

El procesamiento es local, sin servicios de IA, telemetría ni ejecución de fórmulas o macros. Las pruebas cubren entradas adversas sintéticas, conservación de originales, límites XLSX y fallos controlados de exportación. La revisión de archivos candidatos busca rutas personales, secretos y metadatos privados; no equivale a una certificación de seguridad.

La instalación en un entorno nuevo se verificó sin red con las versiones fijadas. La descarga en línea quedó sin comprobar por restricciones del entorno de validación. El arranque gráfico de la copia aislada y la aceptación de diálogos nativos siguen pendientes: las pruebas automatizadas con diálogos sustituidos no los verifican.

Las pruebas no acreditan compatibilidad con cualquier libro empresarial, funcionamiento ante cortes de energía ni rendimiento con archivos que excedan los límites. El alcance comprobado es Windows con Python 3.13.
