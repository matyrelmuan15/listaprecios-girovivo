# Proveedor: Nutremax

## Fórmula de precio (Tipo 1 — actualización de precios)
PrecioConIVA = Precio (Hoja1) + 18%

Ejemplo: Precio en Hoja1 = 1000 → PrecioConIVA = 1000 * 1.18 = 1180.00

## Reglas específicas de este proveedor
- **Comparación sin distinguir mayúsculas** (`ignorar_mayusculas: si`): `GranaSeal`, `GRANASEAL` y `granaseal` se consideran el mismo código (en la masiva y en la actualización individual). Los códigos guardados en el Excel no se modifican. Si un código aparece repetido en Hoja1 con distinta capitalización, rige el monto más alto. El dry-run lista las filas que coinciden solo por capitalización y avisa si el Excel tiene códigos que difieren solo por mayúsculas.

Además, aplica el flujo estándar de Tipo 1:
- Match exacto de cada código individual de `Codigo` (Hoja1) contra los elementos de `CodigoFactura` en todas las hojas (excepto `Marcas Actualización Dinámica`).
- Escribe `PrecioConIVA` (valor fijo, 2 decimales) y `FechaActualizacion` (texto `dd/mm/aaaa`) en la fila donde se halló el código.
- Códigos de Hoja1 sin match → listado en columna E de Hoja1.
- Registra cada celda modificada en `RegistroCambios`.

## Parámetros para el script (uso interno — no modificar el formato de esta sección)
tipo: porcentaje_simple
porcentaje: 0.18
ignorar_mayusculas: si
marcas: NUTREMAX
