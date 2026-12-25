# Proyecto: Lista de Precios Giro Vivo — Reglas generales

Este archivo aplica a **todos los proveedores** y a **ambos tipos de prompt** (actualización de precios y asignación de dólar). Las reglas específicas de cada proveedor viven en `proveedores/<proveedor>/NOTAS.md`.

## Archivo de trabajo
- Libro único y persistente: `archivo/Lista de Precios Giro Vivo 2026.xlsx`.
- `Hoja1`: hoja de entrada, donde el usuario pega manualmente la lista del proveedor antes de cada corrida.
- Resto de las hojas: hojas de destino por marca/categoría (columnas `CodigoFac`/`CodigoFactura`, `Marca`, `PrecioConIVA`, `DolarRef`/`DolarReferencia`, `FechaActualizacion`, etc.).
- El número de hojas y filas **no es fijo**: recorrer siempre todas las hojas dinámicamente, nunca asumir una lista cerrada.
- **Hoja eliminada el 10/12/2026:** `Marcas Actualización Dinámica` ya no existe en el libro (ver sección propia más abajo). Los scripts conservan su nombre en las listas de exclusión para seguir funcionando con backups anteriores.
- Hoja de trazabilidad: `RegistroCambios` (se crea si no existe, antes de escribir cualquier cambio).

## Reglas obligatorias (aplican siempre)
1. **Nunca modificar el archivo real sin backup previo con timestamp** en `backup/`.
2. Columnas siempre localizadas **por nombre de encabezado exacto**, nunca por posición ni letra de columna.
3. Abrir el libro con `openpyxl.load_workbook()` **sin** `data_only=True`, para no destruir fórmulas preexistentes del libro al guardar.
4. Valores escritos siempre **fijos** (no fórmulas):
   - Precios: número (float, 2 decimales máximo).
   - Fechas: texto en formato `dd/mm/aaaa`.
5. Matching de códigos: split por coma + strip + comparación de **igualdad exacta normalizada** (cuidado con tipos int/float/str que pueden diferir entre columnas — nunca comparar por substring o coincidencia parcial).
   - **Excepción por proveedor (18/12/2026):** si el `NOTAS.md` del proveedor tiene `ignorar_mayusculas: si` en `## Parámetros`, la comparación además no distingue mayúsculas de minúsculas (`GranaSeal` = `granaseal`). Está **apagada por defecto** y hoy está activa en `new_evolution`, `nutremax` y `oxea_tomaselli` (Oxea y Tomaselli comparten carpeta; sumado el 25/12/2026); para sumar otro proveedor alcanza con agregar esa línea. Solo cambia cómo se compara: los códigos guardados en el Excel no se modifican. Aplica a `actualizar_precios.py` y `actualizar_precio_individual.py` (función compartida `clave_codigo`); con la opción activa, la regla del monto más alto trata `GranaSeal` y `granaseal` como el mismo código, y el dry-run lista las filas que coinciden solo por capitalización y avisa si el Excel tiene códigos que difieren solo por mayúsculas.
   - **Excepción por proveedor (18/12/2026): `ignorar_espacios: si`** en `## Parámetros`: además se quitan todos los espacios (bordes, del medio y no separables) del código de Hoja1 y del código del Excel, solo para comparar (`GRANA SEAL` = `GRANASEAL` = ` GranaSeal `). Apagada por defecto; hoy activa en `new_evolution`, `nutremax` y `oxea_tomaselli` (este último sumado el 25/12/2026), igual que `ignorar_mayusculas` (misma función `clave_codigo`, misma cobertura: masiva, `--omitir-atipicos` e individual). No modifica ningún código guardado, ni del Excel ni de Hoja1; los no encontrados se muestran como vienen en Hoja1. Si el Excel tiene, en filas distintas, códigos que difieren solo por espacios o mayúsculas, el dry-run avisa. **`limpiar_espacios_codigo`** (reescribía Hoja1) quedó inactiva: ningún proveedor la usa y, si un `NOTAS.md` tuviera ambas, se ignora; se borrará en un cambio aparte.
6. Ningún script puede exigir que exista la hoja `Marcas Actualización Dinámica` (eliminada el 10/12/2026); su nombre se mantiene en las listas de exclusión para que los backups anteriores sigan funcionando.
7. Recorrer todas las hojas del libro **dinámicamente** en cada corrida — pueden agregarse categorías nuevas con el tiempo.
8. Todo cambio se registra en `RegistroCambios`, con **una fila por cada celda modificada** (si se tocan 2 columnas en la misma fila, son 2 registros). El total de filas de `RegistroCambios` debe coincidir exactamente con la cantidad de celdas modificadas.
   - El formato es **único y compartido** por los tres scripts, y vive en `scripts/registro.py`: `Fecha | TipoOperacion | Hoja | Fila | NombreProducto | Marca | Columna | ValorAnterior | ValorNuevo | Detalle`. Ningún script define encabezados propios.
   - Antes de escribir, cada script valida que los encabezados de la hoja coincidan con esos 10. Si no coinciden, aborta sin guardar en vez de apilar filas desalineadas. Por eso no se escribe nada en la fila 1 de `RegistroCambios` a la derecha de la columna J.
   - Las fórmulas se registran como texto fijo (ValorAnterior/ValorNuevo nunca son fórmulas vivas); lo resuelve `registro.escribir_filas`.
   - **Excepciones:** `scripts/archivar_registro.py` (archivo del historial) no registra celda por celda —sería registrar el borrado del propio registro—. Deja una sola fila `Estructura` con la cantidad de filas archivadas y el nombre del histórico. `scripts/eliminar_hoja.py` tampoco: deja una sola fila `Estructura` por hoja eliminada (`Columna` = `Hoja completa`).
9. Flujo obligatorio en **3 fases**:
   1. Inspección (sin escribir nada).
   2. Dry-run / simulación con resumen (sin escribir nada).
   3. Ejecución real — solo tras aprobación explícita del usuario.
10. **Toda columna que se agregue a una hoja de destino tiene que quedar dentro de la tabla de esa hoja** (ver "Columnas dentro de las tablas").
11. **Nunca borrar archivos de `backup/` con comodines o patrones**; solo por nombre exacto y mostrando antes la lista de archivos a borrar.

## Columna ActualizadoSegun y hoja NoActualizados
- `ActualizadoSegun` (última columna de cada hoja de destino, con lista desplegable) guarda la **última** forma en que se actualizó el precio: `Lista proveedor` (la escribe Tipo 1), `Dólar` (la escribe Tipo 4) o `Manual` (la carga el usuario a mano). Tipo 2 y Tipo 3 no la tocan. Se escribe y registra solo si el valor cambia.
- La columna se creó una sola vez con `scripts/crear_columna_actualizado.py`. Lógica compartida en `scripts/actualizado_segun.py`.
- Cada `NOTAS.md` declara en `## Parámetros` la línea `marcas:` (valores de la columna `Marca` que trae ese proveedor, separados por coma).
- `NoActualizados`: se regenera en cada ejecución real de Tipo 1 con las filas del Excel de esas marcas que no recibieron precio, con su motivo. Nunca incluye códigos de Hoja1. Es hoja de informe (como la columna E de Hoja1): no se registra en `RegistroCambios`, tiene los encabezados en la fila 4 y todos los scripts la excluyen por nombre.

## Pantalla "Actualizar precios": ítems marcados y aplicación
- **Panel de ítems marcados para revisión** (a la derecha, a toda la altura, borde redimensionable): columnas `Hoja`, `Fila`, `Código`, `Producto`, `Anterior`, `Nuevo`, `Variación %`, `Motivo`; se ordena por columna (los números ordenan como número) y muestra "N ítems marcados". Los datos salen de la misma lista de marcados de `ia_revision.py` (no se recalculan con otra lógica). El botón "Exportar a Excel" genera un `.xlsx` nuevo e independiente (números como números) y nunca puede apuntar al Excel de precios. El panel sigue visible y exportable después de la vista previa y después de aplicar.
- **"Confirmar y aplicar" y los botones nuevos recalculan todo desde el archivo**: no reutilizan la vista previa. Siguen vigentes el flujo obligatorio de 3 fases y las reglas fijas (backup con timestamp, columnas por encabezado, `RegistroCambios` con una fila por celda y verificación de conteo, la vista previa nunca escribe).
- **Sin marcados:** botón único "Confirmar y aplicar". **Con marcados** (N atípicos, M normales) lo reemplazan dos botones:
  - "Aplicar todo (incluye N atípicos)": comportamiento anterior.
  - "Aplicar solo sin atípicos (M)": los marcados no reciben cambios de ningún tipo (ni `PrecioConIVA`, ni `FechaActualizacion`, ni `DolarReferencia`) ni generan filas en `RegistroCambios`. El dólar, si se completó, se asigna solo a las filas actualizadas.
- Los botones solo se habilitan tras una vista previa válida. Si cambia el proveedor o el valor dólar después de la vista previa, se invalidan hasta repetirla. Antes de ejecutar se muestra un cuadro de confirmación cancelable (productos a actualizar, omitidos y aviso de backup).
- **`actualizar_precios.py --omitir-atipicos <lista.json>`:** recibe la lista de marcados de la vista previa (hoja + fila + código). **Protección:** si no coincide con los marcados calculados en la corrida (el archivo o Hoja1 cambiaron), el script aborta sin backup y sin escribir y pide repetir la vista previa; una lista vacía o inválida también aborta.
- Los omitidos se agregan a `NoActualizados` con el motivo "Atípico omitido" (mismo filtro de marca que esa hoja; constante `MOTIVO_ATIPICO_OMITIDO` en `scripts/actualizado_segun.py`) y al terminar se informa cuántos quedaron sin actualizar.

## Actualizar un solo producto (`scripts/actualizar_precio_individual.py`)
- Complemento de la masiva, para casos esporádicos (por ejemplo, un atípico que quedó sin actualizar y se evaluó a mano). En la pantalla "Actualizar precios", recuadro **"Actualizar un solo producto"** (código de factura, precio de lista y dólar propio; botones "Vista previa" y "Confirmar y aplicar", este último habilitado solo tras una vista previa válida). Usa el proveedor elegido y su fórmula (`apply_formula`/`parse_precio` de `actualizar_precios.py`, sin duplicar lógica).
- Búsqueda **solo por `CodigoFactura`** (igualdad exacta normalizada). Código inexistente = error. Código en varias filas (aun en marcas distintas) = la pantalla pide elegir una (`--elegir HOJA:FILA`); nunca se actualizan varias filas. Marca fuera de `marcas:` del proveedor: aviso y `--confirmar-marca` obligatorio. La variación atípica (umbral de `ia_revision.py`) es solo informativa.
- Vista previa por defecto (no escribe ni hace backup); `--execute` crea backup con timestamp, escribe `PrecioConIVA`, `FechaActualizacion`, `DolarReferencia` (si se completó y la hoja tiene la columna) y `ActualizadoSegun` = `Manual`, repone las fórmulas y registra una fila por celda en `RegistroCambios` (`TipoOperacion` `Precios`, `Detalle` empieza con `Individual`) con verificación de conteo. Si el Excel está abierto, aborta sin escribir.
- No toca `Hoja1` ni `NoActualizados`. Se probó el 10/12/2026 sobre una copia completa del proyecto.

## Columnas dentro de las tablas
- **Toda columna que se agregue a una hoja de destino tiene que quedar dentro de la tabla (`Table_N`) de esa hoja.** Si queda afuera, al ordenar en Excel sus valores no se mueven con las filas, y no toma el estilo del encabezado (en Bicicletas MTB queda blanco sobre blanco).
- Las columnas se agregan siempre al final (nunca en el medio) y la tabla se amplía editando su XML con `scripts/tablas_xml.py` (no con openpyxl). Cada tabla ampliada se registra como `Estructura` (`Columna` = `Tabla <nombre>`, ref anterior → nueva).
- `scripts/ampliar_tablas.py` amplía las tablas que hayan quedado angostas y quita los filtros guardados (flujo de 3 fases, con verificación byte a byte y apertura en Excel). Desde el 23/11/2026 todas las tablas incluyen `ActualizadoSegun` (y `Categoria` donde existe).

## Columna Categoria
- Columna de texto libre (sin lista desplegable por ahora) que se crea y completa con `scripts/asignar_categoria.py --filtro "<fragmento de hoja>" --valor "<Categoría>"` (dry-run por defecto, que arma y verifica el resultado en una carpeta temporal; `--execute` para escribir; `--sobrescribir` para pisar otra categoría; `--archivo` para probar sobre una copia).
- Se agrega en la primera columna libre al final y el mismo script amplía la tabla de la hoja para incluirla. Si ya está dentro y completa, no cambia nada. Fila de producto = `CodigoDux` no vacío.
- Registro: encabezado nuevo → `Estructura`; cada valor → `Categoria` (una fila por celda); cada tabla ampliada → `Estructura`. Conteo: filas de registro = celdas modificadas + tablas ampliadas.
- Aplicada el 23/11/2026 a las 11 hojas de destino (columna K, dentro de cada tabla): las 5 de bicicletas con `Bicicletas` y cada una de las otras 6 con su propio nombre (`--hoja "<Hoja>" --valor "<Hoja>"`). Para tomar una sola hoja usar `--hoja` (nombre exacto), no `--filtro` (coincidencia parcial).
- **Categorías específicas (01/12/2026):** las 6 hojas que no son de bicicletas (Computadoras, Cuadros, Repuestos, Nutricional, Accesorios e Indumentaria) ya tienen categorías específicas por producto (85 distintas, por ejemplo `Cámaras`, `Asientos`, `Calzas`), aplicadas con `scripts/aplicar_categorias.py` desde `revision_categorias.xlsx`: 1.034 celdas (Repuestos 366, Accesorios 463, Indumentaria 205; las otras 3 hojas ya estaban como en la planilla). Quedaron sin cambiar las 45 filas con `Aplicar=NO` y el producto repetido `10999BK` de Repuestos (filas 227 y 316, iguales en código y nombre).
- Flujo para nuevas categorías: `scripts/proponer_categorias.py <libro.xlsx> <salida.xlsx>` arma la planilla de revisión (solo lectura del libro); el usuario la corrige; `scripts/aplicar_categorias.py` (dry-run por defecto, `--execute` para escribir; `--revision`, `--hoja`, `--archivo`) aplica solo `Aplicar=SI`. Identifica cada producto por Hoja + CodigoDux + NombreProducto (si cambió de fila usa la nueva; si no lo encuentra o hay más de uno, no escribe y lo informa). Si la planilla tiene una pestaña `Resumen` con `CategoriaFinal`, la usa como equivalencia y aborta ante contradicciones. Escribe solo el XML de las hojas con cambios y de `RegistroCambios` (una fila `Categoria` por celda; conteo = celdas modificadas) y verifica con openpyxl, byte a byte y en Excel.

## Fórmulas obligatorias
- `PrecioContado` = `='<Hoja>'!$H6-('<Hoja>'!$H6*15/100)` y `PrecioSinIVA` = `='<Hoja>'!$H6/1.21`, donde la letra sale del encabezado `PrecioConIVA`.
- Tipo 1 y Tipo 4 reponen estas fórmulas en las filas que actualizan (vía `formulas.py`) y lo registran en `RegistroCambios`.
- `verificar_formulas.py` revisa y repara todo el libro (y redondea `PrecioConIVA` a 2 decimales).

## Hoja Marcas Actualización Dinámica (eliminada el 10/12/2026)
- Se eliminó con autorización expresa del usuario (PLAN.md, paso 1) usando `scripts/eliminar_hoja.py`. Backup previo: `backup/Lista de Precios Giro Vivo 2026_20261210_201941.xlsx`. Quedó una fila `Estructura` en `RegistroCambios` (fila 3051).
- Motivo: sus 6 fórmulas matriciales (dos con `TODAY()` y cuatro que juntaban las 11 tablas con `VSTACK` en 5.000 filas) se recalculaban con cada edición. Medido con Excel: editar un precio tardaba ~15,5 s y pasó a ~2 ms; abrir el libro, de 16–22 s a 0,25 s; el archivo, de 449 KB a 353 KB.
- Ninguna otra hoja, tabla, validación ni nombre definido dependía de ella.
- Todos los scripts funcionan exista o no la hoja: las verificaciones byte a byte la controlan solo si existe, y `verificar_formulas.py` omite el control de capacidad sin mostrar avisos. `scripts/ampliar_marcas.py` quedó sin uso: si no encuentra la hoja, aborta sin tocar nada.
- Para recuperarla, el único camino es el backup indicado arriba.

## Hoja2 (eliminada el 10/12/2026)
- Se eliminó con autorización expresa del usuario (PLAN.md, paso 2) usando `scripts/eliminar_hoja.py`. Tenía 73 filas (Giant y Ryzon), todas copias exactas de productos de las hojas de destino (se comprobó fila por fila). Backup previo: `backup/Lista de Precios Giro Vivo 2026_20261210_211229.xlsx`. Quedó una fila `Estructura` en `RegistroCambios` (fila 3052).
- Efecto: la exportación pasó de 1.480 a 1.407 productos y los códigos repetidos de 86 a 13; `NoActualizados` dejó de listar 50 filas de Hoja2.
- Para recuperarla, el único camino es el backup indicado arriba.

## Eliminar hojas (`scripts/eliminar_hoja.py`)
- Genérico: `--hoja "<nombre exacto>"`. Simulación por defecto (sobre una copia en una carpeta temporal); `--execute --huella <SHA-256 que mostró la simulación>` para escribir (si el libro cambió o está abierto en Excel, aborta sin escribir); `--archivo` para probar sobre una copia (el backup va a una carpeta `backup` junto a esa copia); `--motivo` se agrega al Detalle del registro; `--sin-excel` omite la apertura en Excel.
- Edita solo el XML: quita la hoja de `workbook.xml` (con sus nombres definidos propios y corriendo `localSheetId`, `activeTab` y `firstSheet`), de `workbook.xml.rels` y de `[Content_Types].xml`, borra su parte y agrega una fila `Estructura` en `RegistroCambios`. El resto se copia byte a byte.
- Rechaza `Hoja1`, `RegistroCambios`, `NoActualizados`, cualquier hoja con tabla (`Table_N`) o con partes relacionadas (dibujos, comentarios), la última hoja visible, y toda hoja referenciada desde otra parte del libro (fórmulas, nombres, validaciones, formato condicional, hipervínculos, gráficos).
- Verifica en la simulación y, tras ejecutar, contra el backup: byte a byte; con openpyxl (mismo orden de hojas, mismos valores, fórmulas, tablas, listas, anchos y formatos, registro + 1 fila, ningún `#REF!`); y en Excel (abre sin reparación, mismas hojas y tablas, ningún `#REF!`).

## Decisión de arquitectura
No agrupar proveedores por fórmula compartida, aunque hoy coincida el porcentaje entre dos o más. Cada proveedor tiene su propia carpeta y `NOTAS.md` independiente, porque las fórmulas pueden cambiar de forma desacoplada con el tiempo.

## Estructura de carpetas

El proyecto es **un solo repositorio que vive en dos PC**, cada una en una ruta distinta:
- `C:\Trabajo\ListaPreciosGiroVivo`
- `C:\Users\Maty y Katy\Desktop\ListaPreciosGiroVivo`

El código no usa rutas absolutas del proyecto: la raíz se calcula siempre desde `__file__` (`PROJECT_ROOT` / `RAIZ_PROYECTO`), y el `.bat` y el `.ps1` usan `%~dp0` / `$PSScriptRoot`. **Nunca escribir a mano rutas como `C:\Users\...` o `Desktop\...` en `.py` ni `.bat`.**

Configuración propia de cada PC: `scripts/config_local.json` (no se versiona, está en `.gitignore`). Hoy guarda `carpeta_proveedores`, la carpeta de Google Drive `Proveedores GV`, cuya ruta cambia de una PC a otra. `interfaz.py` la resuelve solo al hacer clic en "Abrir carpeta de proveedores": usa la ruta guardada; si no existe, busca `Proveedores GV` en el perfil del usuario y en las unidades `G:` a `Z:` (`Mi unidad` / `My Drive`); y si no la encuentra, la pide una sola vez con un selector de carpeta y la guarda. Si la guardada deja de existir, avisa y la vuelve a pedir. Es distinto de `scripts/config_interfaz.json`, que guarda las preferencias de pantalla y tampoco se versiona.

```
ListaPreciosGiroVivo/
├── CLAUDE.md
├── ESTRUCTURA_EXCEL.md
├── requirements.txt
├── abrir_lista_de_precios.bat
├── crear_acceso_directo.ps1
├── archivo/
│   └── Lista de Precios Giro Vivo 2026.xlsx
├── backup/
├── proveedores/
│   └── <proveedor>/
│       └── NOTAS.md
└── scripts/
    ├── actualizar_precios.py   (Tipo 1 — precios por match de códigos; con --dolar opcional también escribe DolarReferencia en las filas actualizadas; con --omitir-atipicos no toca los ítems marcados indicados)
    ├── actualizar_precio_individual.py (actualiza UN producto por CodigoFactura con la fórmula del proveedor; vista previa por defecto, --execute para escribir; ver sección "Actualizar un solo producto")
    ├── asignar_dolar.py        (Tipo 2 — asigna DolarReferencia + fecha, NO recalcula precios)
    ├── actualizar_precio_dolar.py (Tipo 4 — recalcula PrecioConIVA = precio ÷ DolarReferencia actual × dólar nuevo)
    ├── actualizar_fecha.py     (Tipo 3 — solo FechaActualizacion)
    ├── registro.py             (formato único de RegistroCambios, compartido)
    ├── actualizado_segun.py    (columna ActualizadoSegun y hoja NoActualizados, compartido)
    ├── crear_columna_actualizado.py (uso único: crea la columna ActualizadoSegun)
    ├── asignar_categoria.py    (crea/completa la columna Categoria en las hojas filtradas y amplía su tabla; registra "Estructura" y "Categoria")
    ├── proponer_categorias.py  (propone una categoría por producto en las hojas que no son de bicicletas y genera la planilla de revisión; solo lee el libro. Uso: python proponer_categorias.py <libro.xlsx> <salida.xlsx>)
    ├── aplicar_categorias.py   (aplica en la columna Categoria las filas Aplicar=SI de una planilla de revisión, identificando por Hoja + CodigoDux + NombreProducto; edita solo el XML; registra "Categoria"; dry-run por defecto, --execute para escribir. Aplicado el 01/12/2026 con revision_categorias.xlsx)
    ├── ampliar_tablas.py       (amplía las tablas hasta el último encabezado y quita filtros guardados, editando el XML)
    ├── tablas_xml.py           (ampliación de tablas por XML + verificaciones openpyxl / byte a byte / Excel, compartido)
    ├── formulas.py             (verificación de fórmulas Contado/SinIVA, compartido)
    ├── dolar.py                (regla única de validación del valor de dólar, compartido)
    ├── verificar_formulas.py   (revisión y reparación de fórmulas en todo el libro; el control de capacidad de Marcas solo corre si la hoja existe)
    ├── ampliar_marcas.py       (sin uso desde el 10/12/2026: la hoja Marcas se eliminó; si no la encuentra, aborta sin tocar nada)
    ├── eliminar_hoja.py        (elimina una hoja completa por nombre exacto editando el XML; rechaza hojas protegidas, con tabla o referenciadas; registra una fila "Estructura"; simulación por defecto, --execute --huella para escribir. Usado el 10/12/2026 con Marcas Actualización Dinámica)
    ├── normalizar_nombres.py   (normaliza NombreProducto a "<PREFIJO> <MARCA> <MODELO>": pares --hoja/--prefijo repetibles (con varias hojas, --revision obligatorio); genera la planilla de revisión con una pestaña por hoja + SinCambios + Info y aplica solo Aplicar=SI, con MarcaPropuesta opcional, en una sola corrida con un backup; registra TipoOperacion "Nombre". Aplicado a MTB y, el 24/11/2026, a Ruta, Gravel y Paseo con revision_nombres_bicicletas.xlsx, y el 25/11/2026 a BMX-Infantiles con revision_nombres_bmx_infantiles.xlsx)
    ├── eliminar_filas_sin_fecha.py (elimina filas completas sin FechaActualizacion editando el XML; registra TipoOperacion "Eliminacion")
    ├── mover_fila.py         (mueve una fila de producto de una hoja a otra por NombreProducto + CodigoDux, editando el XML: copia por encabezado, repone fórmulas, amplía/achica tablas; registra "Movimiento", "Estructura" y "Eliminacion"; dry-run por defecto, --execute para escribir)
    ├── migrar_registro.py      (migración de un solo uso de RegistroCambios)
    ├── archivar_registro.py    (archiva el historial de RegistroCambios en archivo/RegistroCambios_historico_<aaaammdd>_a_<aaaammdd>.xlsx y deja en el libro solo los encabezados + 1 fila "Estructura" — excepción a la regla 8; edita solo el XML de la hoja y quita calcChain.xml; las fórmulas vivas del registro pasan al histórico como texto; dry-run por defecto sobre copia temporal, --execute para escribir; nunca pisa un histórico existente. Primera corrida el 25/11/2026: 11.217 filas, 02/10/2026 a 25/11/2026)
    ├── ia_revision.py          (revisión automática de anomalías)
    ├── sincronizar_git.py      (sincronización con GitHub, usada por la interfaz)
    └── interfaz.py             (interfaz gráfica de escritorio)
```

## Sincronización con GitHub
La interfaz sincroniza el proyecto con `origin/main` (vía `scripts/sincronizar_git.py`) para trabajar en dos PC sin comandos manuales.
- **Baja** cambios (`git fetch` + `git pull --ff-only`) al abrir el programa, antes de cada vista previa y antes de cada "Confirmar y aplicar". Si en la confirmación llegaron cambios nuevos, se cancela y se exige una nueva vista previa. Si no hay conexión, se pregunta si continuar.
- **Sube** cambios (`git add -A` + commit + `git push`) solo después de una ejecución real terminada con código 0, y con el botón "Sincronizar ahora". Mensaje: `Auto: <operación> – <detalle> – dd/mm/aaaa HH:MM – PC <nombre de la PC>` (el nombre sale de `socket.gethostname()`; `sincronizar_git.py` lo vuelve a leer con la regex `PATRON_PC_EN_COMMIT`, así que si cambia el formato hay que cambiar también esa regex). También sube commits pendientes de corridas anteriores sin conexión.
- **Estado en pantalla** (`describir_estado()` en `sincronizar_git.py`, dibujado por `interfaz.py` al abrir y tras cada sincronización): dice si esta PC está al día con GitHub, si GitHub tiene cambios más nuevos, si esta PC tiene commits sin subir y/o archivos modificados sin guardar (los nombres van en el cuadro de salida), o si hay conflicto. Los números son commits, no archivos. Reutiliza los conteos ya calculados; lo que falta se completa con lecturas locales de git, nunca con consultas extra a la red.
- **Confirmación del botón "Sincronizar ahora" (02/12/2026):** antes de subir, la interfaz llama a `listar_pendientes_subida()` (solo lectura: `git status --porcelain -z -uall` y, si hay commits sin subir, `git diff --name-status`) y muestra `DialogoSubida` con la lista de archivos (nuevo / modificado / borrado / renombrado; los primeros 10 y "… y N más"; el Excel va primero). Botones **Subir** y **Cancelar** (por defecto, también con Escape o la X). Si el Excel está entre los archivos agrega la línea "El Excel de esta PC reemplazará al que está en GitHub."; si además parece abierto (archivo `~$` en `archivo\` o no se puede abrir para escritura, `excel_parece_abierto()`) avisa que conviene cerrarlo y guardar, y el botón pasa a "Subir igual". Si se cancela no se hace commit ni push y la línea de estado sigue mostrando lo pendiente. Si no se puede leer qué se subiría (git falla, conflicto sin resolver) no se sube nada. **La subida automática posterior a una ejecución real (`_al_terminar_ejecucion`) no pasa por esta confirmación**: el cambio es intencional; solo lista en el cuadro de salida los archivos subidos. No cambia ningún comando git de la subida (`subir_cambios` sigue igual).
- Siempre muestra el último cambio de `origin/main` (fecha, hora y PC). La PC sale del mensaje del commit; los commits hechos fuera del programa (VS Code, Claude Code) no la traen y se muestra solo la fecha. Si coincide con la PC actual dice "desde esta PC".
- **Nunca** `--force`, merge, rebase, stash ni reset automáticos. Si las dos PC tienen cambios distintos, el estado es "conflicto" y se resuelve a mano.
- Cada comando git: timeout de 60 s, `GIT_TERMINAL_PROMPT=0`, `GCM_INTERACTIVE=never`, `CREATE_NO_WINDOW` (sin ventanas de consola ni pedidos de contraseña).
- `.git/index.lock` se borra solo si tiene más de 2 minutos y no hay ningún `git.exe` corriendo; si no, se aborta.
- Si git no está instalado o la carpeta no es un repositorio, la sincronización se desactiva y el programa sigue funcionando.
- La sincronización **no** escribe en `RegistroCambios` (no son cambios de celdas).
- `scripts/config_interfaz.json` no se versiona: son preferencias de cada PC.
- Cada PC necesita la credencial de GitHub guardada (Git Credential Manager) y `user.name` / `user.email` configurados.

## Estilo de comunicación
Formal y profesional, en español rioplatense (voseo), sin vulgarismos.
