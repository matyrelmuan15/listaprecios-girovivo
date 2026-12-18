# Proveedor: New Evolution

## Fórmula de precio (Tipo 1 — actualización de precios)
PrecioConIVA = Precio (Hoja1) + 23% + 21% (compuesto, aplicado en cadena, no equivalente a sumar 44% directo)

Ejemplo: Precio en Hoja1 = 1000 → 1000 * 1.23 = 1230.00 → 1230.00 * 1.21 = 1488.30

## Reglas específicas de este proveedor
- **Comparación sin distinguir mayúsculas** (`ignorar_mayusculas: si`): `GranaSeal`, `GRANASEAL` y `granaseal` se consideran el mismo código (en la masiva y en la actualización individual). Los códigos guardados en el Excel no se modifican. Si un código aparece repetido en Hoja1 con distinta capitalización, rige el monto más alto. El dry-run lista las filas que coinciden solo por capitalización y avisa si el Excel tiene códigos que difieren solo por mayúsculas.
- **Comparación sin distinguir espacios** (`ignorar_espacios: si`): se quitan todos los espacios (bordes, del medio y no separables) del código de Hoja1 y del código del Excel, solo para comparar: `GRANA SEAL`, `GRANASEAL` y ` GranaSeal ` son el mismo código. Los códigos guardados en el Excel y los de Hoja1 no se modifican. Si un código aparece repetido en Hoja1 con y sin espacios, rige el monto más alto. Los códigos sin encontrar se muestran como vienen en Hoja1. El dry-run lista las filas que coinciden solo por espacios o mayúsculas y avisa si el Excel tiene, en filas distintas, códigos que difieren solo por eso. Aplica a la masiva, a `--omitir-atipicos` y a la actualización individual.
- Desde el 18/12/2026 ya no se usa `limpiar_espacios_codigo` (reescribía los códigos de Hoja1 y no miraba los del Excel); lo reemplaza `ignorar_espacios`, que solo compara.

Además, aplica el flujo estándar de Tipo 1:
- Match exacto de cada código individual de `Codigo` (Hoja1) contra los elementos de `CodigoFactura` en todas las hojas (excepto `Marcas Actualización Dinámica`).
- Escribe `PrecioConIVA` (valor fijo, 2 decimales) y `FechaActualizacion` (texto `dd/mm/aaaa`) en la fila donde se halló el código.
- Códigos de Hoja1 sin match → listado en columna E de Hoja1.
- Registra cada celda modificada en `RegistroCambios`.

## Parámetros para el script (uso interno — no modificar el formato de esta sección)
tipo: porcentaje_compuesto
pasos: 0.23, 0.21
ignorar_mayusculas: si
ignorar_espacios: si
marcas: NEW EVOLUTION
