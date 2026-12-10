# PROGRESO

Última actualización: 10/12/2026 (plan creado, todavía no se ejecutó ningún paso).

| # | Paso | Estado |
|---|------|--------|
| 1 | Eliminar la hoja "Marcas Actualización Dinámica" | Pendiente |
| 2 | Eliminar "Hoja2" | Pendiente |
| 3 | Plan técnico de la actualización por producto individual | Pendiente |
| 4 | Script de actualización individual (backend) | Pendiente |
| 5 | Recuadro en la pantalla "Actualizar precios" | Pendiente |
| 6 | Prueba integral y documentación | Pendiente |

## Hallazgos iniciales (10/12/2026, revisión de solo lectura)
- Lentitud: la hoja "Marcas Actualización Dinámica" tiene unas 33.000 celdas y 6 fórmulas matriciales; dos usan TODAY() (se recalculan con cada edición) y las demás juntan las 11 tablas con VSTACK en 5.000 filas. Ninguna otra hoja depende de ella. El resto del libro tiene fórmulas simples.
- Hoja2: 73 filas (Giant, Ryzon), todas copias exactas de productos que ya están en las hojas de destino.
- 88 filas de productos no tienen CodigoFactura (la actualización individual no las alcanza).
- Hay códigos de factura repetidos en varias filas y en marcas distintas.
- Bicicletas MTB tiene una columna residual "Columna1" fuera del esquema: no tocarla.
- Al 10/12/2026 el Excel tiene cambios sin subir a GitHub.

## Registro de pasos
(Cada paso terminado agrega acá: fecha, qué se hizo, qué se verificó y qué no, hallazgos y decisiones.)
