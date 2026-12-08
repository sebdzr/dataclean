# DataClean

Valida inventarios y localiza contenido que requiere revisión en libros Excel, sin enviar los archivos a servicios externos.

DataClean v0.1.0 es un proyecto de portafolio para Windows, desarrollado con asistencia de IA. Incluye una interfaz local en español, una CLI y ejemplos sintéticos para reproducir sus resultados.

## Qué permite hacer

- Consolidar inventarios CSV y detectar cantidades inválidas o productos en conflicto.
- Leer XLSX con selección explícita de hoja, tipos originales y procedencia por fila.
- Calcular existencias por bodega, SKU y lote con cantidades `Decimal`, omitiendo duplicados y rechazando salidas que producirían saldos negativos.
- Localizar errores almacenados, contenido oculto, fórmulas, celdas combinadas y posibles tablas en Excel.
- Filtrar hallazgos sin perder el resultado completo y exportar reportes CSV a una carpeta nueva.

El inspector distingue errores almacenados de observaciones estructurales. Una fórmula, una celda combinada o contenido oculto no se consideran defectos por sí solos.

## Demostraciones

### Ferretería Horizonte

De siete movimientos, cuatro se aceptan, uno se omite por duplicación y dos quedan en cuarentena. Los saldos son **40 unidades de pintura y 15 de adhesivo**. Las tres incidencias corresponden a un duplicado operativo, una salida con saldo negativo y una unidad incompatible.

![Catálogo, movimientos, incidencias y saldos del caso sintético Horizonte](docs/images/horizonte-inventario.png)

[Reproducir el inventario](examples/DEMO-HORIZONTE.md).

### Presupuesto y gastos Horizonte

El inspector localiza un error almacenado en **C13**, la fila oculta **8** y la columna oculta **G**. La vista inicial prioriza tres hallazgos de doce; los filtros permiten consultar el resto.

![Documento administrativo sintético y ubicaciones de los hallazgos](docs/images/horizonte-inspector.png)

[Reproducir la inspección](examples/DEMO-INSPECTOR-HORIZONTE.md). Las composiciones reúnen capturas reales de los ejemplos, sin alterar sus datos.

## Instalación y ejecución

Se necesita Python 3.13 con Tkinter. Desde la raíz del proyecto, en PowerShell:

```powershell
py -3.13 -m venv .venv
& ./.venv/Scripts/python.exe -m pip install -r requirements.txt
& ./.venv/Scripts/python.exe -B desktop_app.py
```

En **Inventarios**, abrir `examples/Ferreteria_Horizonte.xlsx`, elegir la hoja **Movimientos** y pulsar **Procesar**. En **Inspector Excel**, abrir `examples/Horizonte_Reporte_Administrativo.xlsx` y procesar todas las hojas. La interfaz permite elegir una carpeta para exportar el resultado completo.

Las demos también se comprueban sin abrir la interfaz:

```powershell
& ./.venv/Scripts/python.exe -B examples/verificar_horizonte.py
& ./.venv/Scripts/python.exe -B examples/verificar_inspector_demo.py
# Consolidador CSV con las entradas sintéticas de data/
& ./.venv/Scripts/python.exe -B dataclean.py
```

El verificador de inventario genera reportes en `examples/reportes/`; la CLI CSV los genera en `output/`. Estas carpetas no forman parte de la distribución.

## Arquitectura

```mermaid
flowchart TD
    GUI["Interfaz Tkinter"] --> P["Presentador"]
    P --> I["Motor de inventario"]
    P --> W["Inspector Excel"]
    I --> R["Resultados completos"]
    W --> R
    R --> F["Vista filtrada"]
    R --> V["Exportación voluntaria"]
```

La interfaz reutiliza los motores y conserva el resultado completo en memoria. El CLI exporta automáticamente después de procesar CSV o inventario. [Componentes y decisiones técnicas](docs/ARCHITECTURE.md).

## Calidad y límites

La suite contiene **109 pruebas aprobadas**, con las 88 anteriores y 21 regresiones de compatibilidad segura, sin fallos, errores ni omisiones. Cubre lectura tipada, validación, conciliación, precisión decimal, conservación de entradas, fórmulas, límites, exportaciones fallidas y presentación. Los fixtures necesarios están incluidos.

```powershell
& ./.venv/Scripts/python.exe -B -m unittest discover -s tests -v
```

[Resultados, alcance y comprobaciones pendientes](docs/QUALITY.md). La compatibilidad de DC-CORE-002 sigue acotada a los casos sintéticos documentados. La instalación se verificó en un entorno nuevo mediante paquetes en caché; la descarga en línea, el arranque gráfico de la copia pública y los diálogos nativos siguen pendientes de comprobación.

El procesamiento es local, no ejecuta fórmulas ni macros y no modifica los originales. Los libros tienen límites de tamaño y recursos; Online Retail supera el límite inicial de 20 MiB. Cero candidatos no demuestra ausencia de bloques repetidos. El alcance no incluye liquidación de nómina.

La exportación actual es CSV. Excel puede inferir números y retirar ceros iniciales al abrirlo directamente: importar SKU y lote como texto. La [exportación XLSX está pendiente](BACKLOG.md). Las incidencias de inventario pueden conservar valores originales; revisar su contenido antes de compartirlas.

Licencia [MIT](LICENSE). Copyright (c) 2026 Sebastián Díaz. Las dependencias conservan sus [licencias y avisos](docs/THIRD-PARTY.md).
