# Backlog de DataClean

## DC-UX-001 — Exportación opcional a XLSX con identificadores textuales explícitos

**Estado pendiente de implementación.**

Excel puede eliminar ceros iniciales al abrir directamente un CSV, aunque DataClean conserve correctamente el texto serializado de SKU y lote. Esto puede cambiar la interpretación de un identificador en el consumidor del reporte.

Se propone una exportación XLSX opcional que almacene los identificadores como celdas textuales explícitas, conservando la exportación CSV existente.

Criterios propuestos para una futura autorización.

- SKU 000101 y lote 000001 conservan su valor y tipo textual al reabrir el XLSX.
- Cantidades mantienen sus tipos y precisión bajo un contrato de exportación acordado.
- La exportación conserva los controles de seguridad, evidencia e integridad del conjunto.
- La interfaz permite elegir expresamente el formato y documenta la diferencia de apertura en Excel.

La exportación XLSX queda pendiente para una versión futura. Hasta entonces, importar los CSV en Excel indicando las columnas de identificadores como texto.
