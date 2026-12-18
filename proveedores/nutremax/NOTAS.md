# Proveedor: Nutremax

## Fórmula de precio (Tipo 1 — actualización de precios)
PrecioConIVA = Precio (Hoja1) + 18%

Ejemplo: Precio en Hoja1 = 1000 → PrecioConIVA = 1000 * 1.18 = 1180.00

## Reglas específicas de este proveedor
- **Comparación sin distinguir mayúsculas** (`ignorar_mayusculas: si`): `GranaSeal`, `GRANASEAL` y `granaseal` se consideran el mismo código (en la masiva y en la actualización individual). Los códigos guardados en el Excel no se modifican. Si un código aparece repetido en Hoja1 con distinta capitalización, rige el monto más alto. El dry-run lista las filas que coinciden solo por capitalización y avisa si el Excel tiene códigos que difieren solo por mayúsculas.
- **Comparación sin distinguir espacios** (`ignorar_espacios: si`): se quitan todos los espacios (bordes, del medio y no separables) del código de Hoja1 y del código del Excel, solo para comparar: `GRANA SEAL`, `GRANASEAL` y ` GranaSeal ` son el mismo código. Los códigos guardados en el Excel y los de Hoja1 no se modifican. Si un código aparece repetido en Hoja1 con y sin espacios, rige el monto más alto. Los códigos sin encontrar se muestran como vienen en Hoja1. El dry-run lista las filas que coinciden solo por espacios o mayúsculas y avisa si el Excel tiene, en filas distintas, códigos que difieren solo por eso. Aplica a la masiva, a `--omitir-atipicos` y a la actualización individual.

Además, aplica el flujo estándar de Tipo 1:
- Match exacto de cada código individual de `Codigo` (Hoja1) contra los elementos de `CodigoFactura` en todas las hojas (excepto `Marcas Actualización Dinámica`).
- Escribe `PrecioConIVA` (valor fijo, 2 decimales) y `FechaActualizacion` (texto `dd/mm/aaaa`) en la fila donde se halló el código.
- Códigos de Hoja1 sin match → listado en columna E de Hoja1.
- Registra cada celda modificada en `RegistroCambios`.

## Parámetros para el script (uso interno — no modificar el formato de esta sección)
tipo: porcentaje_simple
porcentaje: 0.18
ignorar_mayusculas: si
ignorar_espacios: si
marcas: NUTREMAX
