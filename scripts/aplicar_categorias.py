#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
aplicar_categorias.py
----------------------
Aplica en la columna "Categoria" del libro las categorías de una planilla de
revisión (por defecto revision_categorias.xlsx, en la raíz del proyecto, la
que arma proponer_categorias.py).

USO (desde scripts/)
    python aplicar_categorias.py
        -> inspección + dry-run: arma el resultado completo en una carpeta
           temporal y corre todas las verificaciones. NO toca el libro.
    python aplicar_categorias.py --execute
        -> lo mismo + backup con timestamp + reemplazo del archivo real.
    --revision RUTA  -> otra planilla de revisión
    --hoja NOMBRE    -> solo esa pestaña/hoja (repetible; por defecto, todas
                        las pestañas por hoja de la planilla)
    --archivo RUTA   -> procesa otro libro (por ejemplo, una copia de prueba)
    --ignorar-aplicar -> aplica TODAS las filas de la planilla sin mirar la
                        columna Aplicar (SI o NO). Una CategoriaPropuesta vacía
                        aborta sin escribir.

Planilla de revisión
  - Una pestaña por hoja de destino, con encabezados (buscados por nombre):
    Hoja, Fila, CodigoDux, NombreProducto, CategoriaPropuesta, Aplicar
    (CategoriaActual, Motivo y Dudoso son informativos).
  - Solo se aplican las filas con Aplicar = SI. Las de Aplicar = NO se listan.
    Cualquier otro valor en Aplicar, o CategoriaPropuesta vacía con
    Aplicar = SI, aborta sin escribir.
  - Pestaña opcional "Resumen": si tiene una columna "CategoriaFinal" y otra
    de origen ("CategoriaPropuesta", "Categoria" o "CategoriaAgrupada"), se
    usa como equivalencia sobre CategoriaPropuesta (con columna "Hoja", la
    equivalencia es por hoja). Si una misma categoría tiene dos finales
    distintas, o encadena con otra equivalencia, se informan las
    contradicciones y se aborta: no se resuelven solas.
  - "PosibleHojaEquivocada" e "Info" son informativas: no se aplican. Si la
    CategoriaPropuesta de PosibleHojaEquivocada difiere de la de la pestaña
    de la hoja, se avisa (manda la pestaña de la hoja).

Identificación de cada producto
  - Por Hoja + CodigoDux + NombreProducto (espacios y mayúsculas
    normalizados; códigos 715 / 715.0 / "715" iguales), no por la fila.
  - Si el producto cambió de fila, se usa la fila nueva y se informa.
  - Si no se encuentra, o hay más de uno igual en el libro, o dos filas de la
    planilla apuntan al mismo producto, no se escribe y se informa.
  - Se informan también los productos del libro que no figuran en la planilla
    (conservan su categoría).

Escritura
  - Columna "Categoria" buscada por encabezado; valor fijo en texto. Solo se
    escribe cuando el valor cambia.
  - Se edita SOLO el XML de las hojas con cambios y de RegistroCambios (se
    conserva el estilo de cada celda). El resto de las partes del .xlsx,
    incluida "Marcas Actualización Dinámica", se copian sin tocar.
  - RegistroCambios: una fila por celda, TipoOperacion "Categoria",
    Columna "Categoria". Conteo: filas de registro = celdas modificadas.

Verificaciones (siempre, también en el dry-run, sobre la copia temporal)
  1. openpyxl: todas las hojas iguales al original salvo las celdas
     previstas (que quedan con el valor nuevo); tablas sin cambios; filas
     nuevas de RegistroCambios = celdas modificadas y con el contenido
     esperado; registro anterior intacto.
  2. Byte a byte: Marcas idéntica y ninguna parte no prevista alterada.
  3. Apertura en Excel sin pedido de reparación, con todas las tablas.
"""

import argparse
import html
import re
import shutil
import sys
import tempfile
import zipfile
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter

import actualizado_segun as act
import registro
import tablas_xml as tx

SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = SCRIPT_DIR.parent
ARCHIVO_PATH = PROJECT_ROOT / "archivo" / "Lista de Precios Giro Vivo 2026.xlsx"
REVISION_PATH = PROJECT_ROOT / "revision_categorias.xlsx"
BACKUP_DIR = PROJECT_ROOT / "backup"

HOJA_MARCAS = tx.HOJA_MARCAS
HOJAS_EXCLUIDAS = {
    "Hoja1", HOJA_MARCAS, registro.HOJA_REGISTRO,
    act.HOJA_NO_ACTUALIZADOS, *act.HOJAS_REEMPLAZADAS,
}

COL_CATEGORIA = "Categoria"
COL_DUX = "CodigoDux"
COL_NOMBRE = "NombreProducto"
COL_MARCA = "Marca"

REV_REQUERIDAS = ["Hoja", "Fila", "CodigoDux", "NombreProducto",
                  "CategoriaPropuesta", "Aplicar"]
PESTANA_RESUMEN = "Resumen"
PESTANA_HOJA_EQUIVOCADA = "PosibleHojaEquivocada"
RESUMEN_FINAL = "CategoriaFinal"
RESUMEN_ORIGEN = ("CategoriaPropuesta", "Categoria", "CategoriaAgrupada")


# --------------------------------------------------------------------------
# Utilidades
# --------------------------------------------------------------------------
def es_vacio(v):
    return v is None or str(v).strip() == ""


def texto(v):
    """Texto limpio (sin espacios sobrantes), o None si está vacío."""
    if es_vacio(v):
        return None
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r"\s+", " ", str(v)).strip()


def clave(v):
    """Normalización para comparar códigos y nombres (igualdad exacta)."""
    t = texto(v)
    return "" if t is None else t.casefold()


def encabezados(ws, fila=1):
    """{encabezado_normalizado: columna} de la fila indicada."""
    mapa = {}
    for c in ws[fila]:
        if not es_vacio(c.value):
            mapa.setdefault(clave(c.value), c.column)
    return mapa


def backup_archivo(archivo):
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    destino = BACKUP_DIR / f"{archivo.stem}_{ts}{archivo.suffix}"
    shutil.copy2(archivo, destino)
    return destino


# --------------------------------------------------------------------------
# 1. Lectura de la planilla de revisión
# --------------------------------------------------------------------------
def leer_resumen(wb_rev):
    """Equivalencias {(hoja_norm | "", categoria_norm): final} de la pestaña
    Resumen, y la lista de contradicciones. ({}, [], motivo) si no aplica."""
    nombre = next((n for n in wb_rev.sheetnames if clave(n) == clave(PESTANA_RESUMEN)), None)
    if nombre is None:
        return {}, [], "la planilla no tiene pestaña Resumen"
    ws = wb_rev[nombre]
    fila_enc = None
    for r in range(1, min(ws.max_row, 10) + 1):
        if clave(RESUMEN_FINAL) in encabezados(ws, r):
            fila_enc = r
            break
    if fila_enc is None:
        return {}, [], f"la pestaña Resumen no tiene columna {RESUMEN_FINAL} (no se usa)"
    enc = encabezados(ws, fila_enc)
    c_orig = next((enc[clave(o)] for o in RESUMEN_ORIGEN if clave(o) in enc), None)
    if c_orig is None:
        return {}, [f"Resumen: hay {RESUMEN_FINAL} pero ninguna columna de origen "
                    f"({', '.join(RESUMEN_ORIGEN)})"], None
    c_fin, c_hoja = enc[clave(RESUMEN_FINAL)], enc.get(clave("Hoja"))

    vistos = defaultdict(set)   # (hoja, origen) -> {finales}
    filas = defaultdict(list)
    for r in range(fila_enc + 1, ws.max_row + 1):
        origen, final = texto(ws.cell(r, c_orig).value), texto(ws.cell(r, c_fin).value)
        if origen is None or final is None:
            continue
        hoja = clave(ws.cell(r, c_hoja).value) if c_hoja else ""
        vistos[(hoja, clave(origen))].add(final)
        filas[(hoja, clave(origen))].append(r)

    contradicciones, equivalencias = [], {}
    for k, finales in vistos.items():
        if len(finales) > 1:
            contradicciones.append(f"Resumen filas {filas[k]}: '{k[1]}'"
                                   f"{' (hoja ' + k[0] + ')' if k[0] else ''} tiene varias "
                                   f"finales: {sorted(finales)}")
        else:
            equivalencias[k] = next(iter(finales))
    for (hoja, origen), final in equivalencias.items():
        sig = equivalencias.get((hoja, clave(final))) or equivalencias.get(("", clave(final)))
        if sig is not None and clave(sig) != clave(final):
            contradicciones.append(f"Resumen: cadena de equivalencias '{origen}' -> '{final}' "
                                   f"-> '{sig}'")
    return equivalencias, contradicciones, None


def leer_revision(ruta, hojas_libro, solo_hojas, ignorar_aplicar=False):
    """Devuelve (filas por hoja, equivalencias, contradicciones, avisos, errores)."""
    wb_rev = openpyxl.load_workbook(ruta, read_only=False)
    equivalencias, contradicciones, motivo_resumen = leer_resumen(wb_rev)
    por_hoja, errores, avisos, ignoradas = {}, [], [], []
    if motivo_resumen:
        avisos.append(f"Resumen: {motivo_resumen}.")

    destinos = {clave(h): h for h in hojas_libro}
    for ws in wb_rev.worksheets:
        enc = encabezados(ws)
        if not all(clave(c) in enc for c in REV_REQUERIDAS):
            ignoradas.append(ws.title)
            continue
        hoja = destinos.get(clave(ws.title))
        if hoja is None:
            errores.append(f"pestaña '{ws.title}': no hay una hoja de destino con ese nombre en el libro")
            continue
        if solo_hojas and clave(hoja) not in solo_hojas:
            continue
        col = {c: enc[clave(c)] for c in REV_REQUERIDAS}
        filas = []
        for r in range(2, ws.max_row + 1):
            v = {c: ws.cell(r, col[c]).value for c in REV_REQUERIDAS}
            if all(es_vacio(x) for x in v.values()):
                continue
            if clave(v["Hoja"]) != clave(hoja):
                errores.append(f"{ws.title} fila {r} de la planilla: Hoja = '{v['Hoja']}' "
                               f"(se esperaba '{hoja}')")
                continue
            aplicar = "si" if ignorar_aplicar else clave(v["Aplicar"])
            if aplicar not in ("si", "no"):
                errores.append(f"{ws.title} fila {r} de la planilla: Aplicar = "
                               f"'{v['Aplicar']}' (solo SI o NO)")
                continue
            propuesta = texto(v["CategoriaPropuesta"])
            if aplicar == "si" and propuesta is None:
                errores.append(f"{ws.title} fila {r} de la planilla: "
                               f"{'(--ignorar-aplicar)' if ignorar_aplicar else 'Aplicar = SI'} con "
                               f"CategoriaPropuesta vacía")
                continue
            final = propuesta
            if propuesta is not None:
                final = (equivalencias.get((clave(hoja), clave(propuesta)))
                         or equivalencias.get(("", clave(propuesta))) or propuesta)
            filas.append({
                "fila_rev": r, "fila_plan": v["Fila"], "dux": texto(v["CodigoDux"]),
                "nombre": texto(v["NombreProducto"]), "propuesta": propuesta,
                "final": final, "aplicar": aplicar == "si",
            })
        por_hoja[hoja] = filas

    # PosibleHojaEquivocada: solo informativa; se avisa si difiere de la pestaña.
    nombre_he = next((n for n in wb_rev.sheetnames
                      if clave(n) == clave(PESTANA_HOJA_EQUIVOCADA)), None)
    if nombre_he:
        ws = wb_rev[nombre_he]
        enc = encabezados(ws)
        necesarias = ["Hoja", "CodigoDux", "NombreProducto", "CategoriaPropuesta"]
        if all(clave(c) in enc for c in necesarias):
            idx = {(clave(h), clave(f["dux"]), clave(f["nombre"])): f
                   for h, fs in por_hoja.items() for f in fs}
            for r in range(2, ws.max_row + 1):
                h, d, n, c = (ws.cell(r, enc[clave(x)]).value for x in necesarias)
                f = idx.get((clave(h), clave(d), clave(n)))
                if f and clave(c) != clave(f["propuesta"]):
                    avisos.append(f"{nombre_he} fila {r}: {h} / {texto(d)} / {texto(n)} dice "
                                  f"'{texto(c)}' y la pestaña {h} dice '{f['propuesta']}' "
                                  f"(manda la pestaña)")
    return por_hoja, contradicciones, avisos, errores, ignoradas


# --------------------------------------------------------------------------
# 2. Planificación contra el libro (no escribe nada)
# --------------------------------------------------------------------------
def indice_libro(ws, enc):
    c_dux, c_nom = enc[clave(COL_DUX)], enc[clave(COL_NOMBRE)]
    idx = defaultdict(list)
    for r in range(2, ws.max_row + 1):
        dux = ws.cell(r, c_dux).value
        if es_vacio(dux):
            continue
        idx[(clave(dux), clave(ws.cell(r, c_nom).value))].append(r)
    return idx


def planificar(wb, por_hoja):
    planes = []
    for hoja, filas in por_hoja.items():
        ws = wb[hoja]
        enc = encabezados(ws)
        faltan = [c for c in (COL_DUX, COL_NOMBRE, COL_CATEGORIA) if clave(c) not in enc]
        if faltan:
            raise tx.Abortar(f"la hoja '{hoja}' no tiene las columnas {faltan}")
        c_cat, c_marca, c_nom = enc[clave(COL_CATEGORIA)], enc.get(clave(COL_MARCA)), enc[clave(COL_NOMBRE)]
        idx = indice_libro(ws, enc)

        p = {"hoja": hoja, "col": c_cat, "letra": get_column_letter(c_cat),
             "cambios": [], "iguales": 0, "no": [], "no_encontrados": [],
             "duplicados_libro": [], "duplicados_planilla": [], "movidos": [],
             "sin_revision": []}
        claves_plan = Counter((clave(f["dux"]), clave(f["nombre"])) for f in filas)
        usados = set()
        for f in filas:
            k = (clave(f["dux"]), clave(f["nombre"]))
            usados.add(k)
            if not f["aplicar"]:
                p["no"].append(f)
                continue
            if claves_plan[k] > 1:
                p["duplicados_planilla"].append(f)
                continue
            encontrados = idx.get(k, [])
            if not encontrados:
                p["no_encontrados"].append(f)
                continue
            if len(encontrados) > 1:
                p["duplicados_libro"].append((f, encontrados))
                continue
            r = encontrados[0]
            if str(f["fila_plan"]).strip() != str(r):
                p["movidos"].append((f, r))
            actual = ws.cell(r, c_cat).value
            if texto(actual) == f["final"]:
                p["iguales"] += 1
                continue
            p["cambios"].append({
                "fila": r, "anterior": actual, "nuevo": f["final"],
                "nombre": ws.cell(r, c_nom).value,
                "marca": ws.cell(r, c_marca).value if c_marca else None,
            })
        for k, rs in idx.items():
            if k not in usados:
                for r in rs:
                    p["sin_revision"].append((r, ws.cell(r, enc[clave(COL_DUX)]).value,
                                              ws.cell(r, c_nom).value, ws.cell(r, c_cat).value))
        planes.append(p)
    return planes


def categorias_finales(wb, planes):
    """Cantidad de productos por categoría en las hojas procesadas, tal como
    quedarían después de aplicar."""
    nuevos = {(p["hoja"], c["fila"]): c["nuevo"] for p in planes for c in p["cambios"]}
    cont = Counter()
    for p in planes:
        ws = wb[p["hoja"]]
        enc = encabezados(ws)
        for r in range(2, ws.max_row + 1):
            if es_vacio(ws.cell(r, enc[clave(COL_DUX)]).value):
                continue
            cont[texto(nuevos.get((p["hoja"], r), ws.cell(r, p["col"]).value)) or "(vacía)"] += 1
    return cont


# --------------------------------------------------------------------------
# 3. Escritura por XML (en una copia temporal)
# --------------------------------------------------------------------------
def celda_texto(ref, valor, estilo):
    s = f' s="{estilo}"' if estilo else ""
    t = html.escape(valor, quote=False)
    esp = ' xml:space="preserve"' if t != t.strip() else ""
    return f'<c r="{ref}"{s} t="inlineStr"><is><t{esp}>{t}</t></is></c>'


def escribir_celdas(xml, letra, cambios):
    """Reemplaza (o inserta, en orden de columna) la celda <letra><fila> de
    cada cambio, conservando su estilo."""
    cab, resto = xml.split("<sheetData>", 1)
    datos, pie = resto.split("</sheetData>", 1)
    col_obj = column_index_from_string(letra)
    por_fila = {c["fila"]: c["nuevo"] for c in cambios}
    hechas = []

    def row_sub(m):
        abre, cuerpo = m.group(1), m.group(2) or ""
        r = int(tx.attr(abre, "r"))
        if r not in por_fila:
            return m.group(0)
        ref = f"{letra}{r}"
        patron = re.compile(rf'<c r="{ref}"(?=[\s/>])[^>]*?(?:/>|>.*?</c>)', re.S)
        existentes = patron.findall(cuerpo)
        if len(existentes) > 1:
            raise tx.Abortar(f"la celda {ref} aparece {len(existentes)} veces en el XML")
        if existentes:
            estilo = tx.attr(re.match(r"<c\b[^>]*>", existentes[0]).group(0), "s")
            cuerpo = patron.sub(lambda _: celda_texto(ref, por_fila[r], estilo), cuerpo, count=1)
        else:
            nueva = celda_texto(ref, por_fila[r], None)
            sig = next((mm for mm in re.finditer(r'<c r="([A-Z]+)\d+"', cuerpo)
                        if column_index_from_string(mm.group(1)) > col_obj), None)
            cuerpo = cuerpo[:sig.start()] + nueva + cuerpo[sig.start():] if sig else cuerpo + nueva
        hechas.append(r)
        abre = abre[:-2] + ">" if abre.endswith("/>") else abre
        return f"{abre}{cuerpo}</row>"

    datos = re.sub(r"(<row\b[^>]*?/>)|(?:(<row\b[^>]*>)(.*?)</row>)",
                   lambda m: row_sub(_Fila(m)), datos, flags=re.S)
    if sorted(hechas) != sorted(por_fila):
        faltan = sorted(set(por_fila) - set(hechas))
        raise tx.Abortar(f"no se encontraron en el XML las filas {faltan[:10]}")
    return cab + "<sheetData>" + datos + "</sheetData>" + pie


class _Fila:
    """Adapta los dos casos del regex de filas (<row/> vacía o con cuerpo)."""

    def __init__(self, m):
        self._m = m

    def group(self, i):
        m = self._m
        if i == 0:
            return m.group(0)
        if m.group(1):  # <row .../>
            return m.group(1) if i == 1 else None
        return m.group(2) if i == 1 else m.group(3)


def construir(archivo, salida, planes, filas_reg):
    z = zipfile.ZipFile(archivo)
    partes = tx.mapa_partes(z)
    modificadas = {}
    for p in planes:
        if not p["cambios"]:
            continue
        parte = partes[p["hoja"]]["parte"]
        xml = z.read(parte).decode("utf-8")
        modificadas[parte] = escribir_celdas(xml, p["letra"], p["cambios"]).encode("utf-8")
    p_reg = partes[registro.HOJA_REGISTRO]["parte"]
    xml_reg, desde, hasta = tx.agregar_registro(z.read(p_reg).decode("utf-8"), filas_reg)
    modificadas[p_reg] = xml_reg.encode("utf-8")
    with zipfile.ZipFile(salida, "w") as zout:
        for item in z.infolist():
            nuevo = zipfile.ZipInfo(item.filename, date_time=item.date_time)
            nuevo.compress_type, nuevo.external_attr = item.compress_type, item.external_attr
            zout.writestr(nuevo, modificadas.get(item.filename, z.read(item.filename)))
    return z, partes, modificadas, desde, hasta


# --------------------------------------------------------------------------
# 4. Verificación openpyxl
# --------------------------------------------------------------------------
def verificar_openpyxl(wb_orig, salida, planes, filas_reg, desde):
    ns = openpyxl.load_workbook(salida)
    errores = []
    if wb_orig.sheetnames != ns.sheetnames:
        errores.append("cambió la lista de hojas")
    esperados = {(p["hoja"], c["fila"], p["col"]): c["nuevo"]
                 for p in planes for c in p["cambios"]}
    vistos = set()
    for nombre in wb_orig.sheetnames:
        if nombre not in ns.sheetnames:
            continue
        a, b = wb_orig[nombre], ns[nombre]
        limite_r = desde - 1 if nombre == registro.HOJA_REGISTRO else max(a.max_row, b.max_row)
        for r in range(1, limite_r + 1):
            for c in range(1, max(a.max_column, b.max_column) + 1):
                va, vb = a.cell(r, c).value, b.cell(r, c).value
                if (nombre, r, c) in esperados:
                    vistos.add((nombre, r, c))
                    if vb != esperados[(nombre, r, c)]:
                        errores.append(f"{nombre}!{get_column_letter(c)}{r} quedó '{vb}' "
                                       f"(se esperaba '{esperados[(nombre, r, c)]}')")
                elif tx.valor_comparable(va) != tx.valor_comparable(vb):
                    errores.append(f"{nombre}!{get_column_letter(c)}{r} cambió inesperadamente")
        if {t.name: t.ref for t in a.tables.values()} != {t.name: t.ref for t in b.tables.values()}:
            errores.append(f"cambió una tabla de '{nombre}'")
    if vistos != set(esperados):
        errores.append(f"{len(set(esperados) - vistos)} celdas previstas no se revisaron")

    reg = ns[registro.HOJA_REGISTRO]
    nuevas = reg.max_row - (desde - 1)
    if nuevas != len(filas_reg):
        errores.append(f"RegistroCambios sumó {nuevas} filas (se esperaban {len(filas_reg)})")
    for i, fila in enumerate(filas_reg):
        for j, h in enumerate(registro.REGISTRO_HEADERS, start=1):
            esperado = registro._valor_para_celda(fila[h])
            leido = reg.cell(desde + i, j).value
            if (esperado is None and leido is not None) or (
                    esperado is not None and str(leido) != str(esperado)):
                errores.append(f"RegistroCambios!{get_column_letter(j)}{desde + i}: "
                               f"'{leido}' (se esperaba '{esperado}')")
    return not errores, errores


# --------------------------------------------------------------------------
# Proceso principal
# --------------------------------------------------------------------------
def mostrar(v):
    return "(vacío)" if es_vacio(v) else str(v)


def procesar(archivo, ruta_rev, execute, solo_hojas=(), ignorar_aplicar=False):
    archivo, ruta_rev = Path(archivo), Path(ruta_rev)
    for ruta, que in ((archivo, "el libro"), (ruta_rev, "la planilla de revisión")):
        if not ruta.exists():
            raise tx.Abortar(f"no se encontró {que} en: {ruta}")

    sha_origen = tx.sha(archivo.read_bytes())
    wb = openpyxl.load_workbook(archivo)  # sin data_only (regla 3); nunca se guarda
    registro.validar_encabezados(wb)
    hojas_libro = [ws.title for ws in wb.worksheets if ws.title not in HOJAS_EXCLUIDAS]
    solo = {clave(h) for h in solo_hojas}

    modo = "EJECUCIÓN" if execute else "DRY-RUN (no se modifica el archivo real)"
    print(f"\n=== Aplicar categorías | Modo: {modo} ===")
    print(f"Libro:    {archivo}")
    print(f"Revisión: {ruta_rev}")
    if ignorar_aplicar:
        print("Opción --ignorar-aplicar: se aplican todas las filas, sin mirar la columna Aplicar.")
    print()

    # ---------------- Fase 1: inspección ----------------
    por_hoja, contradicciones, avisos, errores, ignoradas = leer_revision(
        ruta_rev, hojas_libro, solo, ignorar_aplicar)
    print("--- Fase 1: Inspección ---")
    print(f"  Pestañas por hoja: {', '.join(por_hoja) or '(ninguna)'}")
    print(f"  Pestañas informativas (no se aplican): {', '.join(ignoradas) or '(ninguna)'}")
    for a in avisos:
        print(f"  AVISO: {a}")
    if contradicciones:
        print("\n  CONTRADICCIONES EN EL RESUMEN (no se resuelven; corregí la planilla):")
        for c in contradicciones:
            print(f"    - {c}")
    if errores:
        print("\n  ERRORES EN LA PLANILLA:")
        for e in errores:
            print(f"    - {e}")
    if contradicciones or errores:
        raise tx.Abortar("la planilla tiene errores o contradicciones; no se escribe nada.")
    if solo and len(por_hoja) != len(solo):
        raise tx.Abortar(f"no se encontraron todas las pestañas pedidas con --hoja: {sorted(solo)}")

    planes = planificar(wb, por_hoja)

    print(f"\n  {'Hoja':<14} {'col':>3} {'cambian':>8} {'iguales':>8} {'Aplicar=NO':>11} "
          f"{'no encontr.':>11} {'duplic.':>8} {'movidos':>8} {'sin revisión':>13}")
    for p in planes:
        dup = len(p["duplicados_libro"]) + len(p["duplicados_planilla"])
        print(f"  {p['hoja']:<14} {p['letra']:>3} {len(p['cambios']):>8} {p['iguales']:>8} "
              f"{len(p['no']):>11} {len(p['no_encontrados']):>11} {dup:>8} "
              f"{len(p['movidos']):>8} {len(p['sin_revision']):>13}")
    tot = lambda k: sum(len(p[k]) for p in planes)
    print(f"  {'TOTAL':<14} {'':>3} {tot('cambios'):>8} {sum(p['iguales'] for p in planes):>8} "
          f"{tot('no'):>11} {tot('no_encontrados'):>11} "
          f"{tot('duplicados_libro') + tot('duplicados_planilla'):>8} {tot('movidos'):>8} "
          f"{tot('sin_revision'):>13}")

    print("\n  Filas con Aplicar = NO (no se escriben):")
    for p in planes:
        for f in p["no"]:
            print(f"    {p['hoja']} fila {f['fila_plan']}: {f['dux']} | {f['nombre']} | "
                  f"propuesta '{mostrar(f['propuesta'])}'")
    if not tot("no"):
        print("    (ninguna)")

    print("\n  Productos no encontrados en el libro (no se escriben):")
    for p in planes:
        for f in p["no_encontrados"]:
            print(f"    {p['hoja']} fila {f['fila_plan']} (planilla): {f['dux']} | {f['nombre']}")
    if not tot("no_encontrados"):
        print("    (ninguno)")

    print("\n  Productos repetidos (no se escriben):")
    hubo = False
    for p in planes:
        for f, rs in p["duplicados_libro"]:
            hubo = True
            print(f"    {p['hoja']}: {f['dux']} | {f['nombre']} aparece en las filas {rs} del libro")
        for f in p["duplicados_planilla"]:
            hubo = True
            print(f"    {p['hoja']}: {f['dux']} | {f['nombre']} aparece más de una vez en la "
                  f"planilla (fila {f['fila_rev']})")
    if not hubo:
        print("    (ninguno)")

    print("\n  Productos que cambiaron de fila (se usa la fila nueva):")
    for p in planes:
        for f, r in p["movidos"]:
            print(f"    {p['hoja']}: {f['dux']} | {f['nombre']}  fila {f['fila_plan']} -> {r}")
    if not tot("movidos"):
        print("    (ninguno)")

    print("\n  Productos del libro que no están en la planilla (conservan su categoría):")
    for p in planes:
        for r, d, n, c in p["sin_revision"]:
            print(f"    {p['hoja']} fila {r}: {texto(d)} | {texto(n)} | Categoria '{mostrar(c)}'")
    if not tot("sin_revision"):
        print("    (ninguno)")

    cont = categorias_finales(wb, planes)
    print(f"\n  Categorías como quedarían en estas hojas ({len(cont)} distintas, "
          f"{sum(cont.values())} productos):")
    for cat, n in sorted(cont.items(), key=lambda x: (-x[1], x[0])):
        print(f"    {n:>4}  {cat}")

    # ---------------- Fase 2: registro y simulación ----------------
    corrida = registro.RegistroCorrida(registro.TIPO_CATEGORIA,
                                       f"Asignación de categorías desde {ruta_rev.name}")
    for p in planes:
        for c in p["cambios"]:
            corrida.agregar(hoja=p["hoja"], fila=c["fila"], nombre_producto=c["nombre"],
                            marca=c["marca"], columna=COL_CATEGORIA,
                            valor_anterior=c["anterior"], valor_nuevo=c["nuevo"])
    n_celdas = tot("cambios")
    corrida.verificar_conteo(n_celdas)
    print("\n--- Fase 2: Resumen ---")
    print(f"  Celdas a modificar: {n_celdas}")
    print(f"  Filas de {registro.HOJA_REGISTRO} esperadas (TipoOperacion "
          f"'{registro.TIPO_CATEGORIA}'): {len(corrida)}")
    if n_celdas == 0:
        print("\nNo hay nada para cambiar.")
        return 0
    registro.imprimir_previsualizacion(corrida, limite=3)

    carpeta = Path(tempfile.mkdtemp(prefix="aplicar_categorias_"))
    salida = carpeta / archivo.name
    z, partes, modificadas, desde, hasta = construir(archivo, salida, planes, corrida.filas)
    print(f"\nResultado simulado: {salida}")

    print("\n--- Verificación 1: openpyxl ---")
    ok1, err1 = verificar_openpyxl(wb, salida, planes, corrida.filas, desde)
    print(f"  Solo cambiaron las {n_celdas} celdas previstas; tablas sin cambios; "
          f"registro {desde}..{hasta} ({hasta - desde + 1} filas): {'OK' if ok1 else 'ERROR'}")
    for e in err1[:30]:
        print(f"  ERROR: {e}")

    print("\n--- Verificación 2: byte a byte ---")
    ok2, det2 = tx.verificar_bytes(z, salida, modificadas, partes)
    nombres_mod = [h for h, d in partes.items() if d["parte"] in modificadas]
    print(f"  {'OK' if ok2 else 'ERROR'} | {det2}")
    print(f"  Hojas modificadas: {', '.join(nombres_mod)}")

    print("\n--- Verificación 3: Excel ---")
    requeridas = {t for p in planes for t in partes[p["hoja"]]["tablas"]}
    ok3, res, lin, intentos = tx.verificar_en_excel(salida, carpeta, [],
                                                    exigir_sin_filtros=False,
                                                    requeridas=requeridas)
    print(("  Excel lo abrió sin pedido de reparación." if res.get("ok")
           else "  Excel NO pudo abrirlo.") + (f" (intentos: {intentos})" if intentos > 1 else ""))
    for linea in lin:
        if linea.startswith("  ERROR") or linea.startswith("Excel:"):
            print(linea)
    print(f"  Tablas de las hojas procesadas informadas por Excel: "
          f"{', '.join(sorted(requeridas))} | {'OK' if ok3 else 'ERROR'}")
    z.close()

    if not (ok1 and ok2 and ok3):
        raise tx.Abortar("alguna verificación falló; no se toca el archivo real.")

    if not execute:
        print("\nEsto fue una simulación (dry-run). No se modificó el archivo real ni se "
              "creó backup. Para aplicar, agregá --execute.")
        return n_celdas

    # ---------------- Fase 3: ejecución ----------------
    if tx.sha(archivo.read_bytes()) != sha_origen:
        raise tx.Abortar("el archivo real cambió durante la corrida; volvé a correr el script.")
    backup = backup_archivo(archivo)
    print(f"\nBackup creado en: {backup}")
    try:
        shutil.copyfile(salida, archivo)
    except PermissionError:
        raise tx.Abortar("no se pudo reemplazar el archivo porque está abierto en Excel. "
                         "Cerralo y volvé a correr el script. El archivo real no se modificó.")
    if tx.sha(archivo.read_bytes()) != tx.sha(salida.read_bytes()):
        raise tx.Abortar(f"el archivo guardado no coincide con el verificado. Restaurá el backup: {backup}")
    print(f"Archivo reemplazado: {archivo}")
    print(f"Celdas modificadas: {n_celdas} | Filas agregadas a {registro.HOJA_REGISTRO}: "
          f"{len(corrida)}")
    return n_celdas


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--revision", type=Path, default=REVISION_PATH,
                    help="planilla de revisión (por defecto revision_categorias.xlsx)")
    ap.add_argument("--hoja", action="append", default=[],
                    help="solo esta hoja (nombre exacto; repetible)")
    ap.add_argument("--archivo", type=Path, default=ARCHIVO_PATH,
                    help="libro a procesar (por defecto, el archivo real)")
    ap.add_argument("--execute", action="store_true", help="aplica los cambios reales")
    ap.add_argument("--ignorar-aplicar", action="store_true",
                    help="aplica todas las filas de la planilla sin mirar la columna Aplicar")
    args = ap.parse_args()
    try:
        procesar(args.archivo, args.revision, args.execute, args.hoja, args.ignorar_aplicar)
    except (tx.Abortar, registro.RegistroError) as e:
        sys.exit(f"\nABORTADO: {e}")


if __name__ == "__main__":
    main()
