# PROGRESO

Última actualización: 10/12/2026 (pasos 1 a 6 hechos; falta solo la aplicación real opcional con aprobación).

| # | Paso | Estado |
|---|------|--------|
| 1 | Eliminar la hoja "Marcas Actualización Dinámica" | Hecho (10/12/2026) |
| 2 | Eliminar "Hoja2" | Hecho (10/12/2026) |
| 3 | Plan técnico de la actualización por producto individual | Hecho (10/12/2026) |
| 4 | Script de actualización individual (backend) | Hecho (10/12/2026) |
| 5 | Recuadro en la pantalla "Actualizar precios" | Hecho (10/12/2026) |
| 6 | Prueba integral y documentación | Hecho (10/12/2026), sin aplicación real |

## Hallazgos iniciales (10/12/2026, revisión de solo lectura)
- Lentitud: la hoja "Marcas Actualización Dinámica" tiene unas 33.000 celdas y 6 fórmulas matriciales; dos usan TODAY() (se recalculan con cada edición) y las demás juntan las 11 tablas con VSTACK en 5.000 filas. Ninguna otra hoja depende de ella. El resto del libro tiene fórmulas simples.
- Hoja2: 73 filas (Giant, Ryzon), todas copias exactas de productos que ya están en las hojas de destino.
- 88 filas de productos no tienen CodigoFactura (la actualización individual no las alcanza).
- Hay códigos de factura repetidos en varias filas y en marcas distintas.
- Bicicletas MTB tiene una columna residual "Columna1" fuera del esquema: no tocarla.
- Al 10/12/2026 el Excel tiene cambios sin subir a GitHub.

## Registro de pasos
(Cada paso terminado agrega acá: fecha, qué se hizo, qué se verificó y qué no, hallazgos y decisiones.)

### Paso 1 — Hecho (10/12/2026)
**Qué se hizo**
- Fase 1 (inspección): ninguna hoja, tabla, lista desplegable, formato condicional ni nombre definido dependía de la hoja; el único nombre era su propio `_FilterDatabase`.
- Fase 2 (simulación): script nuevo `scripts/eliminar_hoja.py` (genérico, edita el XML, `--huella` obligatoria con `--execute`) y adaptación de los scripts que exigían la hoja: `tablas_xml.py`, `ampliar_tablas.py`, `archivar_registro.py`, `ordenar_validacion_nombres.py`, `mover_fila.py`, `eliminar_filas_sin_fecha.py`, `verificar_formulas.py` (sin la hoja no muestra nada) y el mensaje de `ampliar_marcas.py`. La apertura en Excel de `tablas_xml.py` ahora informa también el orden de hojas y las celdas `#REF!`.
- Fase 3 (aprobada por Mati el 10/12/2026): hoja eliminada del Excel real. Backup: `backup/Lista de Precios Giro Vivo 2026_20261210_201941.xlsx` (idéntico al original, huella `8e55b5fd…`). Fila `Estructura` 3051 en `RegistroCambios`. CLAUDE.md y ESTRUCTURA_EXCEL.md actualizados.

**Mediciones con Excel (instancia propia, cálculo automático)**

| Medición | Con la hoja | Sin la hoja |
|---|---|---|
| Apertura | 16–22 s | 0,25 s |
| CalculateFull | 15–20 s | 0,015–0,04 s |
| Editar un PrecioConIVA en Accesorios (prom. 10) | ~15,5 s | ~1,5–3 ms |
| Tamaño | 449 KB | 353 KB |

**Qué se verificó**
- En la simulación y otra vez en el archivo real contra el backup: 41 de 41 partes sin tocar idénticas byte a byte; 15 hojas en el mismo orden; 14 hojas idénticas en valores, fórmulas, tablas, listas, anchos y formatos; 11 tablas; RegistroCambios con sus 3.050 filas intactas + 1; ningún `#REF!`; Excel abre sin reparación.
- Rechazos del script: Hoja1, RegistroCambios, NoActualizados, hoja con tabla, hoja inexistente, hoja referenciada por una fórmula, ejecutar sin huella o con huella distinta. Ejecución completa probada antes sobre una copia.
- Vistas previas de Tipo 1, 2, 3 y 4, exportación y verificar_formulas.py: salida idéntica con y sin la hoja (salvo el bloque de Marcas). Exportación real idéntica byte a byte. Tipo 1 real dentro de una copia del proyecto: guarda bien y Excel abre sin reparación, sin errores.
- `ampliar_tablas.py` y `archivar_registro.py` (simulación) funcionan sin la hoja; `ampliar_marcas.py` aborta sin tocar nada.

**Qué no se verificó**
- La interfaz gráfica no se abrió (usa estos mismos scripts).
- `mover_fila.py` y `eliminar_filas_sin_fecha.py`: cambio mínimo, solo revisado y compilado.
- La otra PC.

**Hallazgos y decisiones**
- Hoja2 tiene fórmulas que apuntan a filas de Accesorios, Indumentaria y Repuestos, y `verificar_formulas.py` hoy querría "corregir" 146 celdas de Hoja2: no correrlo con `--execute` antes del paso 2 (al eliminar Hoja2 desaparece).
- Fin de línea: en esta PC los scripts estaban en CRLF y el repo en LF; los archivos editados se dejaron en LF para que el diff sea solo el cambio real.
- Reevaluación: los pasos 2 a 6 siguen como están. `eliminar_hoja.py` sirve para Hoja2 tal cual (Hoja2 no tiene tabla ni otras hojas apuntan a ella; sus propias fórmulas hacia otras hojas no impiden borrarla).

### Paso 2 — Hecho (10/12/2026)
**Qué se hizo**
- Inspección: las 73 filas de Hoja2 (CodigoDux + NombreProducto) existen en otra hoja de destino con el mismo PrecioConIVA. Ninguna excepción.
- Simulación con `scripts/eliminar_hoja.py --hoja "Hoja2"` y aprobación de Mati. Ejecución real: backup `backup/Lista de Precios Giro Vivo 2026_20261210_211229.xlsx`, fila `Estructura` 3052 en `RegistroCambios`, libro de 353 KB a 345 KB, 14 hojas. CLAUDE.md y ESTRUCTURA_EXCEL.md actualizados.

**Qué se verificó**
- Simulación y archivo real contra el backup: 40 de 40 partes sin tocar idénticas byte a byte; 14 hojas en el mismo orden; 13 hojas idénticas en valores, fórmulas, tablas, listas, anchos y formatos; 11 tablas; `RegistroCambios` con 3.051 filas intactas + 1; ningún `#REF!`; Excel abre sin reparación (esto último en la simulación).
- Vistas previas de Tipo 1 de los 17 proveedores en dos copias del proyecto (con y sin Hoja2): idénticas salvo hora, texto libre de la IA y las 50 filas de Hoja2 en `NoActualizados` (188 pasan a 138).
- Exportación (dry-run): de 1.480 a 1.407 productos (los 73 de Hoja2); códigos repetidos de 86 a 13 (los 13 ya existían y no vienen de Hoja2).

**Qué no se verificó**
- Interfaz gráfica, otra PC, vistas previas de Tipo 2, 3 y 4 por separado (no dependen de Hoja2), y apertura en Excel del archivo real ya reemplazado (sí se hizo sobre la simulación idéntica).

**Hallazgos**
- `verificar_formulas.py` ya no tiene las 146 celdas de Hoja2 por "corregir".
- Los 13 códigos repetidos que quedan en la exportación (por ejemplo `10999BK`) son anteriores y no se tocaron.

### Paso 3 — Hecho (10/12/2026)
**Qué se hizo**
- Exploración de solo lectura de `actualizar_precios.py`, `ia_revision.py`, `interfaz.py` y la detección de Excel abierto. Plan aprobado por Mati y escrito en PLAN.md (pasos 4, 5 y 6 detallados). No se escribió código.

**Decisiones**
- Script nuevo `scripts/actualizar_precio_individual.py`, sin refactorizar `procesar()` ni tocar `actualizar_precios.py`.
- NoActualizados no se toca (Mati no usa esa hoja).
- Marca fuera del proveedor: aviso y confirmación extra (`--confirmar-marca`). Campo de dólar propio en el recuadro.
- Varias coincidencias: el script lista y la pantalla pide elegir; nunca actualiza varias filas.

**Hallazgos**
- `actualizar_precios.py` no detecta Excel abierto ni captura `PermissionError` al guardar (tira un traceback). El script nuevo sí lo hará; la masiva queda como está (queda anotado, no se corrige en este plan).
- `procesar()` es monolítico (unas 550 líneas): por eso se copia la lógica por fila en lugar de refactorizar.

**Qué no se verificó**
- Todo es diseño: nada se ejecutó ni se probó todavía.

### Paso 4 — Hecho (10/12/2026)
**Qué se hizo**
- Script nuevo `scripts/actualizar_precio_individual.py` (vista previa por defecto, `--execute` para escribir). Reutiliza por import `parse_notas_params`, `parse_precio`, `apply_formula`, `normalize_code`, `find_header_col`, `backup_archivo`, `actualizado_segun`, `formulas`, `registro`, `dolar.parse_dolar`, `ia_revision._pct_variacion` y `eliminar_hoja.archivo_abierto`. No se tocó `actualizar_precios.py` ni `interfaz.py`.
- Salida para la pantalla: una línea JSON entre `##INDIVIDUAL_JSON##` y `##FIN_INDIVIDUAL_JSON##` con `estado` = `listo` (hoja, fila, producto, marca, precio_anterior, precio_nuevo, variacion_pct, atipico, marca_fuera, hoja_sin_dolar, hoja_sin_actualizado…), `varias` (lista de coincidencias) o `error` (mensaje). Código de salida 0 en vista previa, ejecución y `varias`; 1 en error.

**Qué se verificó (todo sobre una copia completa del proyecto en carpeta temporal; el Excel real no se tocó)**
- Vista previa: código único, repetido en dos filas de hojas/marcas (lista para elegir y luego `--elegir`), inexistente, precio vacío e inválido, dólar inválido, `--elegir` con fila equivocada, varios códigos con coma, proveedor inexistente. Todos con el mensaje esperado y sin escribir.
- Marca fuera del proveedor: la vista previa avisa y `--execute` sin `--confirmar-marca` aborta sin backup.
- Excel abierto (archivo `~$`): aborta antes de escribir, sin backup y sin emitir el resumen.
- Ejecución real en la copia: cambian exactamente las celdas esperadas (PrecioConIVA, FechaActualizacion, DolarReferencia, ActualizadoSegun = Manual) y nada más en el libro; `RegistroCambios` +1 fila por celda (conteo verificado), `Detalle` empieza con "Individual"; backup creado; `verificar_formulas.py` sin diferencias nuevas (el único aviso, Accesorios fila 202, ya existía).
- Hoja sin `DolarReferencia` ni `ActualizadoSegun`: avisa y actualiza precio y fecha. Fórmula de PrecioContado pisada por un valor fijo: se repone y se registra (3 filas).
- Excel abre el archivo resultante sin reparación, con las 11 tablas y ningún `#REF!`.
- La masiva no cambió porque `actualizar_precios.py` no se modificó (git no lo muestra como modificado).

**Qué no se verificó**
- La interfaz (paso 5). Otra PC. No se probó con el Excel real (paso 6).

**Decisiones**
- Si `NOTAS.md` del proveedor no declara `marcas:`, no se puede comprobar la marca: se avisa y no se exige `--confirmar-marca`.
- La comprobación de Excel abierto se hace antes de mostrar el resumen de ejecución, para que la pantalla no reciba un "listo" seguido de un error.
- Un código repetido dentro de la misma fila (dos veces en el mismo CodigoFactura) cuenta como una sola coincidencia.

### Paso 5 — Hecho (10/12/2026)
**Qué se hizo**
- Solo se tocó `scripts/interfaz.py` (+348 / −4 líneas, en LF). Recuadro "Actualizar un solo producto" entre los botones de la masiva y el cuadro de salida: campos Código de factura, Precio de lista y Dólar (propio), botones "Vista previa" y "Confirmar y aplicar" (deshabilitado hasta tener vista previa válida).
- Variables propias sin los traces de la masiva; la vista previa individual se invalida si cambia código, precio, dólar o proveedor. Cuadro nuevo `DialogoElegirFila` cuando el código está en varias filas (hoja, fila, producto, marca, precio actual). Confirmación con `askyesno` (producto, hoja/fila, anterior → nuevo, variación, aviso de atípico, backup) y una pregunta extra si la marca no figura en el proveedor. Al aplicar siempre se pasa `--elegir` con la fila vista en la vista previa.
- Los botones del recuadro están dentro de `_ap_botones()`: mientras corre algo (masiva o individual) todo queda bloqueado. `_ap_dolar_validado` ahora acepta la variable de dólar (sin argumento sigue igual). Al terminar se sube a GitHub con mensaje "actualizar precio individual".

**Qué se verificó (interfaz real manejada por programa, sobre una copia del proyecto sin .git en carpeta temporal; el Excel real no se tocó)**
- Código inexistente, precio vacío, precio inválido, dólar inválido: mensaje correcto y "Confirmar" queda deshabilitado.
- Código repetido (`BICINEWMARS`, 2 filas): aparece la lista, al elegir se repite la vista previa con la fila elegida y queda válida.
- Código único con marca fuera del proveedor (`SPYSNXT120` con giant): vista previa con aviso.
- La vista previa de la masiva sigue válida después de usar el recuadro.
- Aplicación completa en la copia (con dólar 1650): backup creado, PrecioConIVA 1.180 (1000 × 1,18), fecha de hoy, DolarReferencia 1650, ActualizadoSegun = Manual, RegistroCambios +4 filas (conteo correcto), botones bien después de aplicar.
- `interfaz.py` compila.

**Qué no se verificó**
- Aspecto visual del recuadro (no se miró la ventana) ni el cuadro de elección con el mouse: en la prueba los cuadros de mensaje y el de elección se simularon.
- Excel abierto desde la interfaz, subida a GitHub y la otra PC (la copia no tenía git).

**Hallazgos**
- La vista previa dice "Marca fuera del proveedor (confirmada)" en las filas de `RegistroCambios` que muestra, aunque todavía no se confirmó. Es solo texto de la vista previa: al ejecutar sí exige la confirmación. Cosmético, no se corrigió.


### Paso 6 — Hecho (10/12/2026)
**Qué se hizo**
- Prueba integral sobre una copia completa del proyecto (carpeta temporal) con un producto real (VENZO, código 400001809, Bicicletas MTB fila 36), precio de lista de prueba 100000 y dólar 1650: vista previa y ejecución.
- Documentación: CLAUDE.md (sección nueva "Actualizar un solo producto" y el script en la estructura) y ESTRUCTURA_EXCEL.md (NoActualizados no se toca; "Individual" y "Manual").

**Qué se verificó**
- Cambian exactamente 4 celdas de la fila 36 (PrecioConIVA, FechaActualizacion, DolarReferencia, ActualizadoSegun = Manual); el resto de las hojas, igual. `RegistroCambios` +4 filas (conteo correcto, Detalle "Individual"). Backup creado. `verificar_formulas.py` sin diferencias nuevas (solo el aviso previo de Accesorios fila 202). Vista previa de la masiva de venzo funciona y `actualizar_precios.py` no está modificado.

**Qué no se verificó**
- No se aplicó nada sobre el Excel real (requiere aprobación de Mati). Interfaz con mouse, subida a GitHub y otra PC.

### Pulido de diseño del recuadro individual — Hecho (10/12/2026)
**Qué se hizo:** solo `scripts/interfaz.py` (LF). Estilo oscuro propio para el recuadro (`Tarjeta.TLabelframe`), título en negrita, etiquetas secundarias, campos parejos, ayuda más corta que se reacomoda con el ancho, línea de resumen bajo los botones (anterior → nuevo, variación; en ámbar si es atípico; se vacía al cambiar un dato) y Enter en los campos = Vista previa.
**Qué se verificó:** compila; interfaz real abierta sobre una copia del proyecto con captura de pantalla (fondo oscuro parejo, campos alineados, resumen atípico en ámbar, botón habilitado con vista previa válida).
**Qué no se verificó:** Enter con el mouse/teclado reales, ayuda con la ventana angosta, vista previa real desde la pantalla tras el cambio, otra PC. El botón deshabilitado sigue con el estilo global (no se tocó para no alterar la masiva).
