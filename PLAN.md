# PLAN — Excel más liviano y actualización de precio por producto individual

Creado el 10/12/2026. El estado de cada paso está en PROGRESO.md.

## Cómo se trabaja con este plan (ciclo autogestionado)
1. Al empezar, leé CLAUDE.md, este archivo y PROGRESO.md. Ejecutá solo el primer paso que no figure como "Hecho". Un paso por sesión.
2. Cada paso respeta las reglas de CLAUDE.md (backup con timestamp, 3 fases, RegistroCambios) y frena donde dice ESPERAR APROBACIÓN.
3. Al terminar un paso:
   a) Actualizá PROGRESO.md: fecha, qué se hizo, qué se verificó y qué no, hallazgos y decisiones.
   b) Reevaluá los pasos que faltan con lo que pasó. Si hay que cambiar algo del plan, proponémelo y esperá mi OK antes de editar PLAN.md.
   c) Indicame el próximo paso: modelo, effort, si uso /plan, si hago /clear, y el motivo en una o dos líneas.
   d) Si el paso modificó el Excel o el código, recordame que lo suba con "Sincronizar ahora" antes de seguir (verificalo con git status).
4. No hagas commit ni push: lo subo yo con "Sincronizar ahora".
5. Si aparece algo imprevisto o un resultado distinto del esperado, frená y preguntame.
6. El modelo y el effort los cambio yo con /model y /effort; vos me indicás cuáles.
7. Para continuar voy a pegar solo: "Seguí con el próximo paso de PLAN.md."
8. Cada paso termina con: probar que funciona y decirme qué verificaste y qué no. Explicame en español, en lenguaje sencillo.

## Pasos
| # | Paso | Modelo | Effort | /plan | /clear antes |
|---|------|--------|--------|-------|--------------|
| 1 | Eliminar la hoja "Marcas Actualización Dinámica" | Opus | high | no | sí |
| 2 | Eliminar "Hoja2" | Sonnet | medium | no | sí |
| 3 | Plan técnico de la actualización por producto individual | Opus | high | sí | sí |
| 4 | Script de actualización individual (backend) | Sonnet | medium | no | sí |
| 5 | Recuadro en la pantalla "Actualizar precios" | Sonnet | medium | no | sí |
| 6 | Prueba integral y documentación | Sonnet | medium | no | sí |

Se deshace con el backup con timestamp de backup/ (pasos 1, 2, 4, 5 y 6) y con git (código).

---

## PASO 1 — Eliminar "Marcas Actualización Dinámica"
Autorización expresa de Mati (10/12/2026) para modificar y eliminar esa hoja en este paso (excepción a la regla de CLAUDE.md).

Motivo: Excel muestra "Calculando procesos (0-100 %)" con cada edición. Esa hoja tiene 6 fórmulas matriciales; las de A2:C201 y E3:H3000 usan TODAY() (volátiles) y el resto junta las 11 tablas con VSTACK en rangos de 5.000 filas (unas 33.000 celdas).

Antes de empezar: corré git status. Si hay cambios sin subir (aparte del Excel), avisame y frená.

FASE 1 - Inspección (sin escribir en el proyecto)
1. Confirmá que ninguna otra hoja, tabla, validación ni nombre definido dependa de esa hoja (el único nombre esperado es su propio _FilterDatabase).
2. Listá todos los scripts que la mencionan y separá los que solo la excluyen por nombre (no fallan si falta) de los que la exigen. A revisar en especial: tablas_xml.py (verificar_bytes), ampliar_tablas.py, archivar_registro.py, ordenar_validacion_nombres.py, mover_fila.py, eliminar_filas_sin_fecha.py, verificar_formulas.py (controlar_marcas) y ampliar_marcas.py.

FASE 2 - Simulación sobre copias en una carpeta temporal
1. Medí con Excel (win32com, instancia propia, cálculo automático) en una copia SIN cambios: tiempo de CalculateFull y tiempo promedio de 10 ediciones de una celda de PrecioConIVA en Accesorios.
2. Creá scripts/eliminar_hoja.py, GENÉRICO: recibe --hoja con el nombre exacto de la hoja a eliminar (dry-run por defecto, --execute para escribir, --archivo para probar sobre una copia). Hoy se usa con "Marcas Actualización Dinámica" y en el paso 2 se reutiliza con "Hoja2". Por seguridad tiene que rechazar Hoja1, RegistroCambios, NoActualizados y cualquier hoja que tenga una tabla (Table_N). Elegí el método más seguro para borrar la hoja y justificalo. El archivo tiene que abrir en Excel sin aviso de reparación.
3. Repetí las mismas mediciones en la copia sin la hoja y mostrame la tabla antes/después, con el tamaño del archivo.
4. Si la mejora es chica, decímelo claramente y medí qué otra cosa demora, sin corregirla.
5. Verificá en la copia: las demás hojas siguen en el mismo orden, con los mismos valores, fórmulas, tablas Table_1 a Table_11, listas desplegables, anchos y formatos. Ninguna celda con #REF!.
6. Adaptá los scripts que la exigen para que funcionen exista o no la hoja. Conservá las demás verificaciones byte a byte. Dejá el nombre en las listas de exclusión, para que los backups viejos sigan funcionando. En verificar_formulas.py, si la hoja no existe, no tiene que mostrar ningún aviso.
7. Probá contra la copia sin la hoja, sin escribir en el archivo real: vista previa de los Tipos 1, 2, 3 y 4, exportación y verificar_formulas.py. Si un script no acepta otra ruta, probalo en una copia temporal completa del proyecto.
8. Mostrame el resumen. ESPERAR APROBACIÓN.

FASE 3 - Ejecución (solo con mi aprobación)
1. Si el Excel está abierto, o cambió desde la simulación, abortá sin escribir.
2. Backup con timestamp en backup/.
3. Eliminá la hoja y agregá UNA fila en RegistroCambios con TipoOperacion "Estructura" que lo documente, usando registro.py.
4. Repetí las verificaciones del punto 5 de la fase 2 contra el backup.
5. Actualizá CLAUDE.md y ESTRUCTURA_EXCEL.md: la hoja ya no existe, con fecha y motivo. Quitá las reglas que quedaron sin sentido. Documentá también scripts/eliminar_hoja.py.

Límites: no toques "Hoja2" ni la columna "Columna1" de Bicicletas MTB; no cambies interfaz.py ni ninguna fórmula de precios; no borres backups.

---

## PASO 2 — Eliminar "Hoja2"
Autorización expresa de Mati (10/12/2026) para eliminar "Hoja2".

Contexto: Hoja2 tiene 73 filas, casi todas Giant y Ryzon, que el 10/12/2026 resultaron copias exactas (mismo CodigoDux, NombreProducto y PrecioConIVA) de filas que ya están en las hojas de destino. No es una tabla (sin Table_N), no tiene registros en RegistroCambios, y hoy el programa la trata como hoja de destino (podría actualizar y exportar esos productos dos veces).

1. Inspección: volvé a comprobar fila por fila que cada producto de Hoja2 (CodigoDux + NombreProducto) existe en otra hoja de destino con el mismo PrecioConIVA. Si alguno NO está, o tiene otro precio, frená y mostrámelo: no se elimina nada hasta que yo decida.
2. Simulación sobre una copia con scripts/eliminar_hoja.py --hoja "Hoja2" (dry-run). Mismas verificaciones del paso 1 (resto del libro idéntico, abre en Excel sin aviso, sin #REF!, vista previa de Tipo 1 y exportación sin diferencias salvo la ausencia de los duplicados). ESPERAR APROBACIÓN.
3. Ejecución con backup, una fila "Estructura" en RegistroCambios y actualización de CLAUDE.md y ESTRUCTURA_EXCEL.md.

---

## PASO 3 — Plan técnico de la actualización por producto individual (usar /plan)
No escribas código en este paso. Con /plan explorá interfaz.py y actualizar_precios.py, proponé el plan técnico y esperá mi aprobación. Con el plan aprobado, escribilo en PLAN.md reemplazando los pasos 4, 5 y 6 por versiones detalladas, con cada prueba. Repasá y mostrame esta lista: a) qué se construye y qué no; b) casos raros y errores; c) qué parte del sistema actual puede romper; d) qué pasa con los datos existentes; e) textos con voseo coherentes con el sistema; f) versión más simple que sirva; g) cómo lo pruebo yo; h) dudas abiertas (preguntámelas).

Qué quiere Mati (decidido el 10/12/2026):
- Hoy hay actualización MASIVA por proveedor (pantalla "Actualizar precios"). Eso se queda igual. Hay que sumar actualizar UN solo producto, para casos esporádicos: por ejemplo, los atípicos que quedan sin actualizar y se evalúan a mano.
- Ubicación: un recuadro en el lado izquierdo de la pantalla "Actualizar precios", entre los botones de la masiva y el cuadro de salida.
- Usa el proveedor ya elegido en esa pantalla y SU fórmula (NOTAS.md): reutilizar apply_formula y parse_precio de actualizar_precios.py, sin duplicar la lógica.
- Búsqueda SOLO por CodigoFactura (igualdad exacta normalizada, separado por coma, igual que la masiva). No por CodigoDux ni por nombre. Las filas sin CodigoFactura quedan fuera.
- Si el código está en más de una fila, mostrar la lista (hoja, fila, producto, marca, precio actual) para elegir cuál se actualiza.
- El usuario escribe el precio de lista del proveedor (como lo pegaría en Hoja1). Antes de confirmar se ve: precio anterior, precio nuevo, variación %, con aviso si es atípico (mismo umbral de ia_revision.py, solo informativo).
- Dólar opcional, con la misma validación de dolar.py.
- Al aplicar: backup con timestamp, PrecioConIVA, FechaActualizacion (hoy, dd/mm/aaaa), DolarReferencia si se completó, ActualizadoSegun = "Manual", reponer fórmulas de PrecioContado y PrecioSinIVA (formulas.py), una fila de RegistroCambios por celda (TipoOperacion "Precios", con "Individual" en Detalle) y verificación de conteo.
- Mismo flujo seguro que el resto: vista previa obligatoria, luego confirmar; baja de GitHub antes y sube después con mensaje automático.
- NO incluye: varios productos a la vez, búsqueda por nombre o CodigoDux, tocar Hoja1.

Decisiones por defecto (confirmarlas o cambiarlas en el plan):
- Si la marca de la fila no figura en "marcas:" del proveedor elegido: advertir y pedir una confirmación extra (no bloquear).
- El recuadro tiene su propio campo de dólar, separado del de la masiva.

Puntos que el plan tiene que resolver:
- Un producto actualizado a mano que figura en la hoja NoActualizados (por ejemplo, como "Atípico omitido"): ¿se quita de esa hoja o queda hasta la próxima masiva? Proponer y fundamentar.
- Hay códigos repetidos en varias filas y hasta en marcas distintas (por ejemplo BGCRACE... en LIV y GIANT).
- Hojas sin columna DolarReferencia o ActualizadoSegun.
- Excel abierto, precio vacío o con formato inválido, código inexistente.
- interfaz.py tiene unas 3.000 líneas: tocar solo lo necesario, sin romper los botones y paneles actuales.

---

## PASO 4 — Script de actualización individual (backend)
Se detalla al terminar el paso 3. Resumen: un script con vista previa y --execute, que reutiliza la lógica de la masiva y registra en RegistroCambios, probado sobre copias del Excel.

## PASO 5 — Recuadro en la pantalla "Actualizar precios"
Se detalla al terminar el paso 3. Resumen: el recuadro, la vista previa en pantalla, la confirmación y la sincronización con GitHub, sin cambiar la masiva.

## PASO 6 — Prueba integral y documentación
Se detalla al terminar el paso 3. Resumen: prueba completa con un producto real sobre una copia, verificar_formulas.py, actualización de CLAUDE.md y ESTRUCTURA_EXCEL.md.
