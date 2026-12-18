"""
actualizar_precio_individual.py
================================
Actualización de UN solo producto con la fórmula de un proveedor.

Es el complemento de la actualización masiva (actualizar_precios.py): sirve
para casos esporádicos, por ejemplo un atípico que quedó sin actualizar y se
evaluó a mano. No toca Hoja1 ni la hoja NoActualizados.

Uso:
    python actualizar_precio_individual.py <proveedor> --codigo CODIGO --precio PRECIO
                                           [--dolar VALOR] [--elegir HOJA:FILA]
                                           [--confirmar-marca] [--execute]

Por defecto es una VISTA PREVIA (no escribe ni crea backup). Con --execute
escribe, y para eso hay que haber hecho antes la vista previa.

- La búsqueda es SOLO por CodigoFactura/CodigoFac: se separa por coma y se
  compara por igualdad exacta normalizada, igual que la masiva. Las filas sin
  CodigoFactura quedan fuera.
- Si el código no está en ninguna fila, es un error y no se escribe nada.
- Si está en más de una fila (aun en marcas distintas), no se elige solo: la
  vista previa lista las coincidencias y hay que volver a llamar con
  --elegir HOJA:FILA. Nunca se actualizan varias filas.
- --precio es el precio de lista del proveedor, como se pegaría en Hoja1; se
  convierte con parse_precio y se le aplica la fórmula del NOTAS.md.
- --dolar es opcional (regla única de dolar.py): se escribe en DolarReferencia
  si la hoja tiene esa columna (si no, se avisa y se actualiza igual).
- Si la marca de la fila no figura en "marcas:" del proveedor, la vista previa
  avisa y --confirmar-marca es obligatorio para ejecutar.
- Con --execute se escribe PrecioConIVA, FechaActualizacion (dd/mm/aaaa),
  DolarReferencia (si corresponde) y ActualizadoSegun = "Manual" (si la hoja
  tiene la columna y el valor cambia); se reponen las fórmulas de PrecioContado
  y PrecioSinIVA y se registra una fila por celda en RegistroCambios
  (TipoOperacion "Precios", con "Individual" en el Detalle). Antes se crea el
  backup con timestamp. Si el Excel está abierto, aborta sin escribir.

La salida incluye una línea JSON delimitada por MARCADOR_INDIVIDUAL_JSON_INICIO/
FIN (la lee la interfaz). Códigos de salida: 0 = vista previa o ejecución
correcta (también cuando hay varias coincidencias y falta elegir), 1 = error.

Reglas generales aplicadas: ver CLAUDE.md en la raíz del proyecto.
"""

import argparse
import json
import sys
from datetime import datetime

import openpyxl

import actualizado_segun as act
import formulas
import registro
from actualizar_precios import (
    ARCHIVO_PATH,
    HOJA_ENTRADA,
    HOJA_EXCLUIDA,
    HOJA_REGISTRO,
    HOJAS_INFORME,
    PROVEEDORES_DIR,
    apply_formula,
    backup_archivo,
    find_header_col,
    clave_codigo,
    leer_ignorar_espacios,
    leer_ignorar_mayusculas,
    leer_limpiar_espacios,
    normalize_code,
    parse_notas_params,
    parse_precio,
    quitar_espacios_codigo,
)
from asignar_dolar import COL_DOLAR
from dolar import parse_dolar
from eliminar_hoja import archivo_abierto
from ia_revision import UMBRAL_VARIACION_PCT, _pct_variacion

MARCADOR_INDIVIDUAL_JSON_INICIO = "##INDIVIDUAL_JSON##"
MARCADOR_INDIVIDUAL_JSON_FIN = "##FIN_INDIVIDUAL_JSON##"

DETALLE_INDIVIDUAL = "Individual"


class ErrorIndividual(Exception):
    """Error esperado: se informa al usuario y se sale con código 1."""


def emitir_json(datos):
    print(
        MARCADOR_INDIVIDUAL_JSON_INICIO
        + json.dumps(datos, ensure_ascii=False, default=str)
        + MARCADOR_INDIVIDUAL_JSON_FIN
    )


def fallar(mensaje):
    print(f"\nERROR: {mensaje}")
    emitir_json({"estado": "error", "mensaje": mensaje})
    sys.exit(1)


def parsear_elegir(texto):
    """'Hoja:fila' -> (hoja, fila). El nombre de hoja puede tener ':' (se
    separa por el último)."""
    hoja, sep, fila = (texto or "").rpartition(":")
    try:
        if not sep or not hoja.strip():
            raise ValueError
        return hoja.strip(), int(fila)
    except ValueError:
        raise ErrorIndividual(
            f"--elegir tiene que tener el formato HOJA:FILA (por ejemplo Accesorios:57), y recibió {texto!r}."
        )


def buscar_coincidencias(wb, codigo_norm, ignorar_mayusculas=False, ignorar_espacios=False):
    """Recorre todas las hojas de destino y devuelve las filas cuyo
    CodigoFactura contiene el código (igualdad exacta normalizada; sin
    distinguir mayúsculas ni espacios solo si el proveedor tiene esas opciones)."""
    coincidencias = []
    buscado = clave_codigo(codigo_norm, ignorar_mayusculas, ignorar_espacios)
    for sheet_name in wb.sheetnames:
        if sheet_name in (HOJA_ENTRADA, HOJA_EXCLUIDA, HOJA_REGISTRO) + HOJAS_INFORME:
            continue
        ws = wb[sheet_name]
        col_codfac = find_header_col(ws, "CodigoFactura") or find_header_col(ws, "CodigoFac")
        col_marca = find_header_col(ws, "Marca")
        col_precio_iva = find_header_col(ws, "PrecioConIVA")
        col_fecha = find_header_col(ws, "FechaActualizacion")
        col_nombre = find_header_col(ws, "NombreProducto")
        if col_codfac is None or col_precio_iva is None or col_fecha is None:
            continue  # no es una hoja de destino válida
        col_dolar = find_header_col(ws, COL_DOLAR)
        col_actualizado = act.buscar_columna(ws)

        for row in ws.iter_rows(min_row=2):
            celda_codfac = row[col_codfac - 1]
            if celda_codfac.value is None:
                continue
            elementos = [clave_codigo(e, ignorar_mayusculas, ignorar_espacios) for e in str(celda_codfac.value).split(",")]
            if buscado not in [e for e in elementos if e]:
                continue
            coincidencias.append({
                "hoja": sheet_name,
                "fila": celda_codfac.row,
                "producto": row[col_nombre - 1].value if col_nombre else None,
                "marca": row[col_marca - 1].value if col_marca else None,
                "precio_actual": row[col_precio_iva - 1].value,
                "_row": row,
                "_ws": ws,
                "_col_precio": col_precio_iva,
                "_col_fecha": col_fecha,
                "_col_dolar": col_dolar,
                "_col_actualizado": col_actualizado,
            })
    return coincidencias


def publicas(coincidencias):
    """Las coincidencias sin los campos internos (para el JSON)."""
    return [{k: v for k, v in c.items() if not k.startswith("_")} for c in coincidencias]


def procesar(proveedor, codigo, precio, dolar=None, elegir=None,
             confirmar_marca=False, execute=False):
    # ---- 1. Validaciones previas, sin abrir el libro ----
    notas_path = PROVEEDORES_DIR / proveedor / "NOTAS.md"
    try:
        params = parse_notas_params(notas_path)
    except (FileNotFoundError, ValueError) as e:
        raise ErrorIndividual(str(e))
    ignorar_may = leer_ignorar_mayusculas(params)
    ignorar_esp = leer_ignorar_espacios(params)
    limpiar_espacios = leer_limpiar_espacios(params, ignorar_esp)
    marcas_texto = params.pop("marcas", "").strip()
    marcas_prov = act.parse_marcas(marcas_texto)

    codigo_texto = "" if codigo is None else str(codigo).strip()
    if limpiar_espacios:
        codigo_texto = quitar_espacios_codigo(codigo_texto) or codigo_texto
    if "," in codigo_texto:
        raise ErrorIndividual("Ingresá un solo código de factura (sin comas).")
    codigo_norm = normalize_code(codigo_texto)
    if not codigo_norm:
        raise ErrorIndividual("Ingresá el código de factura.")

    if precio is None or str(precio).strip() == "":
        raise ErrorIndividual("Ingresá el precio de lista del proveedor.")
    try:
        precio_lista = parse_precio(precio)
    except (TypeError, ValueError) as e:
        raise ErrorIndividual(f"Precio inválido: {e}.")
    if precio_lista <= 0:
        raise ErrorIndividual("El precio de lista tiene que ser mayor a cero.")
    try:
        precio_nuevo = apply_formula(precio_lista, params)
    except (KeyError, ValueError) as e:
        raise ErrorIndividual(f"No se pudo aplicar la fórmula del proveedor '{proveedor}': {e}")

    if dolar is not None and str(dolar).strip() != "":
        try:
            dolar = parse_dolar(dolar)
        except ValueError as e:
            raise ErrorIndividual(str(e))
    else:
        dolar = None

    elegida = parsear_elegir(elegir) if elegir else None

    if not ARCHIVO_PATH.exists():
        raise ErrorIndividual(f"no se encontró el archivo de trabajo en: {ARCHIVO_PATH}")

    # ---- 2. Abrir el libro (sin data_only) y validar el registro ----
    wb = openpyxl.load_workbook(ARCHIVO_PATH)
    try:
        registro.validar_encabezados(wb)
    except registro.RegistroError as e:
        raise ErrorIndividual(str(e))

    # ---- 3 y 4. Búsqueda por CodigoFactura ----
    coincidencias = buscar_coincidencias(wb, codigo_norm, ignorar_may, ignorar_esp)
    if not coincidencias:
        raise ErrorIndividual(
            f"Código no encontrado en ninguna hoja (se busca solo en CodigoFactura): {codigo_norm}"
        )

    if elegida is not None:
        filtradas = [c for c in coincidencias if (c["hoja"], c["fila"]) == elegida]
        if not filtradas:
            raise ErrorIndividual(
                f"La fila elegida ({elegida[0]}:{elegida[1]}) no contiene el código {codigo_norm}."
            )
        coincidencias = filtradas

    if len(coincidencias) > 1:
        print(f"\nEl código {codigo_norm} está en {len(coincidencias)} filas: elegí cuál actualizar.")
        for c in coincidencias:
            print(f"  - [{c['hoja']}] fila {c['fila']} | {c['producto']} | marca {c['marca']} "
                  f"| precio actual {c['precio_actual']}")
        emitir_json({"estado": "varias", "codigo": codigo_norm,
                     "coincidencias": publicas(coincidencias)})
        if execute:
            raise ErrorIndividual(
                "Hay varias filas con ese código: hacé la vista previa y elegí una "
                "(--elegir HOJA:FILA). No se escribió nada."
            )
        return 0

    c = coincidencias[0]
    ws, row = c["_ws"], c["_row"]
    hoja, fila_num = c["hoja"], c["fila"]
    nombre_valor, marca_valor = c["producto"], c["marca"]
    celda_precio = row[c["_col_precio"] - 1]
    celda_fecha = row[c["_col_fecha"] - 1]
    celda_dolar = row[c["_col_dolar"] - 1] if (dolar is not None and c["_col_dolar"]) else None
    celda_actualizado = row[c["_col_actualizado"] - 1] if c["_col_actualizado"] else None
    sin_dolar = dolar is not None and c["_col_dolar"] is None
    sin_actualizado = c["_col_actualizado"] is None

    # ---- 5 y 6. Variación, atípico y marca ----
    precio_anterior = celda_precio.value
    pct = _pct_variacion(precio_anterior, precio_nuevo)
    atipico = pct is not None and abs(pct) >= UMBRAL_VARIACION_PCT
    if marcas_prov:
        marca_fuera = not act.marca_coincide(marca_valor, marcas_prov)
    else:
        marca_fuera = False  # el proveedor no declara marcas: no hay con qué comparar
    if execute and marca_fuera and not confirmar_marca:
        raise ErrorIndividual(
            "La marca de esta fila no figura en el proveedor elegido: hace falta "
            "confirmarlo (--confirmar-marca). No se escribió nada."
        )

    if execute:
        motivo = archivo_abierto(ARCHIVO_PATH)
        if motivo:
            raise ErrorIndividual(
                f"Cerrá el Excel antes de aplicar ({motivo}). No se escribió nada."
            )

    fecha_hoy = datetime.now().strftime("%d/%m/%Y")
    detalle = (
        f"{DETALLE_INDIVIDUAL} | Proveedor: {proveedor} | Código: {codigo_norm} | "
        f"Precio de lista: {precio_lista} | Fórmula: "
        + ", ".join(f"{k}={v}" for k, v in params.items())
    )
    if dolar is not None:
        detalle += f" | Dólar: {dolar}"
    if ignorar_may:
        detalle += " | Comparación de códigos sin distinguir mayúsculas"
    if ignorar_esp:
        detalle += " | Comparación de códigos sin distinguir espacios"
    if marca_fuera:
        detalle += " | Marca fuera del proveedor (confirmada)"
    corrida = registro.RegistroCorrida(registro.TIPO_PRECIOS, detalle)

    def agregar(columna, anterior, nuevo):
        corrida.agregar(hoja=hoja, fila=fila_num, nombre_producto=nombre_valor,
                        marca=marca_valor, columna=columna,
                        valor_anterior=anterior, valor_nuevo=nuevo)

    celdas_modificadas = 0
    agregar("PrecioConIVA", precio_anterior, precio_nuevo)
    agregar("FechaActualizacion", celda_fecha.value, fecha_hoy)
    celdas_modificadas += 2
    if celda_dolar is not None:
        agregar(COL_DOLAR, celda_dolar.value, dolar)
        celdas_modificadas += 1
    escribir_actualizado = (
        celda_actualizado is not None and celda_actualizado.value != act.VALOR_MANUAL
    )
    if escribir_actualizado:
        agregar(act.COL_ACTUALIZADO, celda_actualizado.value, act.VALOR_MANUAL)
        celdas_modificadas += 1

    anterior_fecha, anterior_dolar, anterior_actualizado = (
        celda_fecha.value,
        celda_dolar.value if celda_dolar is not None else None,
        celda_actualizado.value if celda_actualizado is not None else None,
    )

    if execute:
        celda_precio.value = precio_nuevo
        celda_fecha.value = fecha_hoy
        if celda_dolar is not None:
            celda_dolar.value = dolar
        if escribir_actualizado:
            celda_actualizado.value = act.VALOR_MANUAL

    # Fórmulas de PrecioContado y PrecioSinIVA de esa fila (se reponen si faltan).
    cambios_formulas, _ = formulas.revisar(
        wb, filas={hoja: {fila_num}}, precios_nuevos={(hoja, fila_num): precio_nuevo},
        redondear_coniva=False,
    )
    formulas.registrar(corrida, cambios_formulas)
    celdas_modificadas += len(cambios_formulas)
    if execute:
        formulas.aplicar(wb, cambios_formulas)

    try:
        corrida.verificar_conteo(celdas_modificadas)
    except registro.RegistroError as e:
        raise ErrorIndividual(str(e))

    # ---- Resumen ----
    modo = "EJECUCIÓN" if execute else "VISTA PREVIA (no se escribe nada)"
    print(f"\n=== Actualización individual | Proveedor: {proveedor} | Modo: {modo} ===\n")
    print(f"Producto: {nombre_valor}")
    print(f"Hoja: {hoja} | Fila: {fila_num} | Marca: {marca_valor} | Código: {codigo_norm}")
    print(f"Precio de lista ingresado: {precio_lista}")
    print(f"Precio anterior: {precio_anterior}")
    print(f"Precio nuevo:    {precio_nuevo}")
    if pct is not None:
        print(f"Variación: {pct:+.1f} %")
    else:
        print("Variación: no se puede calcular (no hay precio anterior numérico).")
    if atipico:
        print(f"AVISO: variación atípica (mayor o igual a {UMBRAL_VARIACION_PCT:.0f} %). "
              "Es solo informativo: revisá que el precio ingresado sea el correcto.")
    if marca_fuera:
        print(f"AVISO: la marca de esta fila ({marca_valor}) no figura en el proveedor "
              f"elegido (marcas: {marcas_texto}). Para aplicar hace falta confirmarlo.")
    elif not marcas_prov:
        print(f"AVISO: el NOTAS.md de '{proveedor}' no tiene el parámetro 'marcas:': "
              "no se pudo comprobar la marca.")
    if dolar is not None:
        print(f"Dólar a asignar: {dolar}")
    if sin_dolar:
        print(f"AVISO: la hoja '{hoja}' no tiene la columna '{COL_DOLAR}': "
              "se actualizan precio y fecha igual, sin dólar.")
    if sin_actualizado:
        print(f"AVISO: la hoja '{hoja}' no tiene la columna '{act.COL_ACTUALIZADO}': "
              "se actualizan precio y fecha igual.")
    else:
        print(f"{act.COL_ACTUALIZADO}: {anterior_actualizado!r} -> '{act.VALOR_MANUAL}'")
    formulas.imprimir_resumen(cambios_formulas, [], titulo="Fórmulas de contado y sin IVA en la fila")
    if not execute:
        registro.imprimir_previsualizacion(corrida)

    emitir_json({
        "estado": "listo",
        "modo": "ejecucion" if execute else "vista_previa",
        "proveedor": proveedor,
        "codigo": codigo_norm,
        "hoja": hoja,
        "fila": fila_num,
        "producto": nombre_valor,
        "marca": marca_valor,
        "precio_lista": precio_lista,
        "precio_anterior": precio_anterior,
        "precio_nuevo": precio_nuevo,
        "variacion_pct": pct,
        "atipico": atipico,
        "marca_fuera": marca_fuera,
        "marcas_proveedor": marcas_texto,
        "dolar": dolar,
        "hoja_sin_dolar": sin_dolar,
        "hoja_sin_actualizado": sin_actualizado,
        "fecha": fecha_hoy,
        "filas_registro": len(corrida),
    })

    if not execute:
        print("\nEsto fue una vista previa. No se modificó el archivo ni se creó backup.")
        return 0

    # ---- 8. Escritura: backup y guardado (el Excel ya se comprobó cerrado) ----
    try:
        corrida.escribir(wb)
    except registro.RegistroError as e:
        raise ErrorIndividual(str(e))
    backup_path = backup_archivo()
    print(f"\nBackup creado en: {backup_path}")
    try:
        wb.save(ARCHIVO_PATH)
    except PermissionError:
        raise ErrorIndividual(
            "No se pudo guardar el archivo: ¿está abierto en Excel? Cerralo y repetí. "
            f"El backup ya creado ({backup_path.name}) es idéntico al archivo original."
        )
    print(f"Archivo guardado: {ARCHIVO_PATH}")
    print(f"Filas agregadas a {HOJA_REGISTRO}: {len(corrida)}")
    return 0


def main():
    parser = argparse.ArgumentParser(
        description="Actualiza el precio de UN producto (búsqueda por CodigoFactura) con la fórmula de un proveedor."
    )
    parser.add_argument("proveedor", help="Nombre de la carpeta del proveedor (ej. venzo).")
    parser.add_argument("--codigo", required=True, help="CodigoFactura del producto (un solo código).")
    parser.add_argument("--precio", required=True, help="Precio de lista del proveedor, como se pegaría en Hoja1.")
    parser.add_argument("--dolar", default=None, help="Valor de dólar opcional (se escribe en DolarReferencia).")
    parser.add_argument("--elegir", default=None, help="HOJA:FILA, cuando el código está en varias filas.")
    parser.add_argument("--confirmar-marca", action="store_true",
                        help="Confirma actualizar una fila cuya marca no figura en el proveedor.")
    parser.add_argument("--execute", action="store_true", help="Escribe los cambios (por defecto, vista previa).")
    args = parser.parse_args()

    try:
        sys.exit(procesar(args.proveedor, args.codigo, args.precio, dolar=args.dolar,
                          elegir=args.elegir, confirmar_marca=args.confirmar_marca,
                          execute=args.execute))
    except ErrorIndividual as e:
        fallar(str(e))


if __name__ == "__main__":
    main()
