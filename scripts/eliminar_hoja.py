#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
eliminar_hoja.py
-----------------
Elimina UNA hoja completa del libro, indicada por su nombre exacto, editando
solo el XML del .xlsx. Genérico: se usó con "Marcas Actualización Dinámica" y
sirve igual para "Hoja2" u otra hoja auxiliar.

USO
    python eliminar_hoja.py --hoja "<nombre exacto>"              (simulación)
    python eliminar_hoja.py --hoja "<nombre exacto>" --execute --huella <valor>
    Opciones: --archivo <ruta> (probar sobre una copia), --motivo "<texto>"
              (se agrega al Detalle de RegistroCambios), --sin-excel.

    --huella es obligatoria con --execute: es el SHA-256 del libro que mostró
    la simulación. Si el libro cambió desde entonces, se aborta sin escribir.

POR QUÉ XML Y NO OPENPYXL
    openpyxl reescribe TODAS las partes del libro al guardar (estilos,
    tablas, validaciones), así que no se puede demostrar que el resto quedó
    igual. Editando el .xlsx parte por parte, solo cambian:
      - xl/workbook.xml: se quita el <sheet> de la hoja, sus nombres definidos
        propios (localSheetId) y se corren los localSheetId, activeTab y
        firstSheet posteriores;
      - xl/_rels/workbook.xml.rels y [Content_Types].xml: se quita la
        referencia a la parte de la hoja;
      - la hoja RegistroCambios: se agrega UNA fila "Estructura";
      - se quita la parte de la hoja (y xl/calcChain.xml si existiera, que
        Excel reconstruye solo).
    Todas las demás partes (las otras hojas, tablas, estilos, tema) se copian
    byte a byte y se verifica que sean idénticas.

SE RECHAZA (sin escribir nada)
    - Hoja1, RegistroCambios y NoActualizados.
    - Cualquier hoja con una tabla de Excel (Table_N) o con partes
      relacionadas (dibujos, comentarios, etc.).
    - La única hoja visible que quede.
    - Una hoja a la que haga referencia otra parte del libro (fórmulas,
      nombres definidos, validaciones, formato condicional, hipervínculos o
      gráficos): borrarla dejaría #REF!.

FLUJO (CLAUDE.md)
    Fase 1 (inspección) y fase 2 (simulación sobre una copia en una carpeta
    temporal, con verificaciones) siempre. Fase 3 solo con --execute: backup
    con timestamp en backup/, reemplazo del libro y repetición de las
    verificaciones contra el backup.

VERIFICACIONES
    1. Byte a byte: el conjunto de partes es el original menos las quitadas y
       toda parte no modificada es idéntica.
    2. openpyxl: mismas hojas en el mismo orden (menos la eliminada); en cada
       hoja, mismos valores y fórmulas, tablas, listas desplegables, anchos de
       columna, celdas combinadas, paneles y formato de cada celda;
       RegistroCambios = filas anteriores + 1 fila Estructura; ningún #REF!.
    3. Excel: abre sin pedido de reparación, con las hojas en el orden
       esperado, las mismas tablas y ninguna celda #REF!.
"""

import argparse
import hashlib
import html
import re
import shutil
import sys
import tempfile
import unicodedata
import warnings
import zipfile
from datetime import datetime
from pathlib import Path

import openpyxl

import actualizado_segun as act
import registro
from tablas_xml import Abortar, abrir_en_excel, agregar_registro, attr, mapa_partes, valor_comparable

warnings.filterwarnings("ignore")

SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = SCRIPT_DIR.parent
ARCHIVO_PATH = PROJECT_ROOT / "archivo" / "Lista de Precios Giro Vivo 2026.xlsx"
BACKUP_DIR = PROJECT_ROOT / "backup"

HOJAS_PROTEGIDAS = {"Hoja1", registro.HOJA_REGISTRO, act.HOJA_NO_ACTUALIZADOS}
WORKBOOK = "xl/workbook.xml"
WB_RELS = "xl/_rels/workbook.xml.rels"
CONTENT_TYPES = "[Content_Types].xml"
CALC_CHAIN = "xl/calcChain.xml"
APP_XML = "docProps/app.xml"
COLUMNA_REGISTRO = "Hoja completa"
ERROR_REF = "#REF!"


# --------------------------------------------------------------------------
# Utilidades
# --------------------------------------------------------------------------
def sha_archivo(ruta):
    return hashlib.sha256(Path(ruta).read_bytes()).hexdigest()


def kb(n):
    return f"{n / 1024:,.0f} KB".replace(",", ".")


def nfc(texto):
    return unicodedata.normalize("NFC", texto or "")


def archivo_abierto(archivo):
    """Motivo por el que el libro parece abierto en Excel, o "" (solo lectura)."""
    nombre = archivo.name.lower()
    posibles = {"~$" + nombre, "~$" + nombre[2:]}
    for temporal in archivo.parent.glob("~$*"):
        if temporal.name.lower() in posibles:
            return f"hay un archivo temporal de Excel ({temporal.name})"
    try:
        with open(archivo, "r+b"):
            pass
    except PermissionError:
        return "no se puede abrir para escritura"
    return ""


def hojas_del_libro(wbx):
    """Lista ordenada de {tag, nombre, rid, visible} de workbook.xml."""
    hojas = []
    for tag in re.findall(r"<sheet\b[^>]*>", wbx):
        hojas.append({"tag": tag, "nombre": attr(tag, "name"),
                      "rid": re.search(r'r:id="([^"]+)"', tag).group(1),
                      "visible": (attr(tag, "state") or "visible") == "visible"})
    return hojas


# --------------------------------------------------------------------------
# Fase 1: inspección (solo lectura)
# --------------------------------------------------------------------------
RE_FORMULA = re.compile(r"<(?:\w+:)?(f|formula|formula1|formula2)\b[^>]*>(.*?)</(?:\w+:)?\1>", re.S)
RE_LOCATION = re.compile(r'\blocation="([^"]*)"')
RE_DEFINED = re.compile(r"<definedName\b([^>]*)>(.*?)</definedName>", re.S)


def patrones(nombre):
    """Formas en que una fórmula puede nombrar la hoja (en minúsculas)."""
    n = nombre.casefold()
    q = n.replace("'", "''")
    return [f"'{q}'!", f"{n}!", f"'{q}:", f":{q}'!"]


def buscar_referencias(z, nombre, parte_hoja, idx):
    """Referencias a la hoja desde cualquier otra parte del libro. Devuelve
    (hallazgos, nombres_propios): los nombres definidos locales de la hoja
    (localSheetId == idx) se van con ella y no cuentan como referencia."""
    pats = patrones(nombre)
    hallazgos, propios = [], []

    def revisar(parte, texto, contexto):
        t = html.unescape(texto).casefold()
        if any(p in t for p in pats):
            hallazgos.append(f"{parte} ({contexto}): {html.unescape(texto)[:150]}")

    relp_hoja = parte_hoja.replace("worksheets/", "worksheets/_rels/") + ".rels"
    for parte in z.namelist():
        if parte in (parte_hoja, relp_hoja) or not parte.endswith(".xml"):
            continue
        texto = z.read(parte).decode("utf-8", errors="replace")
        if parte == WORKBOOK:
            for m in RE_DEFINED.finditer(texto):
                local = attr("<x " + m.group(1) + ">", "localSheetId")
                if local is not None and int(local) == idx:
                    propios.append(m.group(0))
                else:
                    revisar(parte, m.group(2), f"nombre {attr('<x ' + m.group(1) + '>', 'name')}")
        elif parte.startswith("xl/worksheets/"):
            for m in RE_FORMULA.finditer(texto):
                revisar(parte, m.group(2), m.group(1))
            for m in RE_LOCATION.finditer(texto):
                revisar(parte, m.group(1), "hipervínculo")
        elif parte.startswith(("xl/charts/", "xl/pivot", "xl/externalLinks/", "xl/tables/",
                               "xl/connections", "xl/queryTables/", "xl/drawings/")):
            revisar(parte, texto, "contenido")
    return hallazgos, propios


def inspeccionar(z, hoja):
    wbx = z.read(WORKBOOK).decode("utf-8")
    hojas = hojas_del_libro(wbx)
    nombres = [h["nombre"] for h in hojas]
    coincide = [i for i, h in enumerate(hojas) if nfc(h["nombre"]) == nfc(hoja)]
    if not coincide:
        raise Abortar(f"no existe la hoja '{hoja}'. Hojas del libro: {nombres}")
    idx = coincide[0]
    nombre = hojas[idx]["nombre"]
    if nombre in HOJAS_PROTEGIDAS:
        raise Abortar(f"la hoja '{nombre}' está protegida y no se puede eliminar con este script.")

    partes = mapa_partes(z)
    parte_hoja = partes[nombre]["parte"]
    if partes[nombre]["tablas"]:
        raise Abortar(f"la hoja '{nombre}' tiene tablas de Excel ({', '.join(partes[nombre]['tablas'])}); "
                      "las hojas con tablas no se eliminan con este script.")
    xml_hoja = z.read(parte_hoja).decode("utf-8")
    if "<tableParts" in xml_hoja:
        raise Abortar(f"la hoja '{nombre}' declara tablas (tableParts); no se elimina.")
    relp = parte_hoja.replace("worksheets/", "worksheets/_rels/") + ".rels"
    quitar_rels = False
    if relp in z.namelist():
        rels_hoja = re.findall(r"<Relationship\b[^>]*>", z.read(relp).decode("utf-8"))
        if rels_hoja:
            raise Abortar(f"la hoja '{nombre}' tiene partes relacionadas ({len(rels_hoja)}: dibujos, "
                          "comentarios u otras); el script no las contempla.")
        quitar_rels = True
    if not any(h["visible"] for i, h in enumerate(hojas) if i != idx):
        raise Abortar("no quedaría ninguna hoja visible en el libro.")
    if APP_XML in z.namelist():
        app = html.unescape(z.read(APP_XML).decode("utf-8", errors="replace"))
        if nombre in app:
            raise Abortar(f"{APP_XML} menciona la hoja (TitlesOfParts); el script no lo contempla.")

    hallazgos, propios = buscar_referencias(z, nombre, parte_hoja, idx)
    info_parte = z.getinfo(parte_hoja)
    return {
        "idx": idx, "nombre": nombre, "hojas": hojas, "parte": parte_hoja,
        "rels_hoja": relp if quitar_rels else None, "rid": hojas[idx]["rid"],
        "propios": propios, "hallazgos": hallazgos,
        "filas": len(re.findall(r"<row\b", xml_hoja)),
        "formulas": len(re.findall(r"<f\b[^>]*>[^<]", xml_hoja)),
        "matriciales": len(re.findall(r'<f\b[^>]*t="array"', xml_hoja)),
        "dimension": (re.search(r'<dimension\b[^>]*ref="([^"]+)"', xml_hoja) or [None, "?"])[1],
        "tam_comp": info_parte.compress_size, "tam": info_parte.file_size,
        "calc_chain": CALC_CHAIN in z.namelist(),
    }


# --------------------------------------------------------------------------
# Fase 2: transformación del XML
# --------------------------------------------------------------------------
def quitar_una_vez(texto, patron, que):
    encontrados = re.findall(patron, texto)
    if len(encontrados) != 1:
        raise Abortar(f"se esperaba 1 {que} y hay {len(encontrados)}; no se modifica nada.")
    return texto.replace(encontrados[0], "", 1)


def transformar_workbook(wbx, info):
    idx, total = info["idx"], len(info["hojas"])
    if wbx.count(info["hojas"][idx]["tag"]) != 1:
        raise Abortar("la etiqueta <sheet> de la hoja no aparece una sola vez en workbook.xml.")
    nuevo = wbx.replace(info["hojas"][idx]["tag"], "", 1)

    def nombre_sub(m):
        local = attr("<x " + m.group(1) + ">", "localSheetId")
        if local is None:
            return m.group(0)
        n = int(local)
        if n == idx:
            return ""
        if n > idx:
            return m.group(0).replace(f'localSheetId="{n}"', f'localSheetId="{n - 1}"', 1)
        return m.group(0)

    nuevo = RE_DEFINED.sub(nombre_sub, nuevo)
    nuevo = re.sub(r"<definedNames\b[^>]*>\s*</definedNames>|<definedNames\s*/>", "", nuevo)

    def vista_sub(m):
        tag = m.group(0)
        for a in ("activeTab", "firstSheet"):
            v = attr(tag, a)
            if v is None:
                continue
            n = int(v)
            n2 = n - 1 if n > idx else (min(n, total - 2) if n == idx else n)
            tag = tag.replace(f'{a}="{n}"', f'{a}="{n2}"', 1)
        return tag

    nuevo = re.sub(r"<workbookView\b[^>]*>", vista_sub, nuevo)
    restantes = [h["nombre"] for h in hojas_del_libro(nuevo)]
    esperadas = [h["nombre"] for i, h in enumerate(info["hojas"]) if i != idx]
    if restantes != esperadas:
        raise Abortar(f"workbook.xml quedó con otras hojas: {restantes}")
    if any(p in nuevo for p in info["propios"]):
        raise Abortar("no se pudieron quitar los nombres definidos propios de la hoja.")
    return nuevo


def construir(origen, salida, info, fila_reg):
    with zipfile.ZipFile(origen) as z:
        partes = mapa_partes(z)
        modificadas = {WORKBOOK: transformar_workbook(z.read(WORKBOOK).decode("utf-8"), info)}
        rels = z.read(WB_RELS).decode("utf-8")
        rels = quitar_una_vez(rels, r'<Relationship\b[^>]*\bId="' + re.escape(info["rid"]) + r'"[^>]*/>',
                              f"relación {info['rid']} en workbook.xml.rels")
        ct = z.read(CONTENT_TYPES).decode("utf-8")
        ct = quitar_una_vez(ct, r'<Override\b[^>]*PartName="/' + re.escape(info["parte"]) + r'"[^>]*/>',
                            f"Override de /{info['parte']} en [Content_Types].xml")
        quitar = {info["parte"]}
        if info["rels_hoja"]:
            quitar.add(info["rels_hoja"])
        if info["calc_chain"]:
            quitar.add(CALC_CHAIN)
            rels = quitar_una_vez(rels, r'<Relationship\b[^>]*Target="[^"]*calcChain\.xml"[^>]*/>',
                                  "relación a calcChain.xml")
            ct = quitar_una_vez(ct, r'<Override\b[^>]*PartName="/xl/calcChain\.xml"[^>]*/>',
                                "Override de calcChain.xml")
        modificadas[WB_RELS] = rels
        modificadas[CONTENT_TYPES] = ct
        p_reg = partes[registro.HOJA_REGISTRO]["parte"]
        xml_reg, desde, hasta = agregar_registro(z.read(p_reg).decode("utf-8"), [fila_reg])
        if desde != hasta:
            raise Abortar(f"se esperaba agregar 1 fila al registro y se agregaron {hasta - desde + 1}.")
        modificadas[p_reg] = xml_reg
        modificadas = {k: v.encode("utf-8") for k, v in modificadas.items()}

        with zipfile.ZipFile(salida, "w") as zout:
            for item in z.infolist():
                if item.filename in quitar:
                    continue
                nuevo = zipfile.ZipInfo(item.filename, date_time=item.date_time)
                nuevo.compress_type, nuevo.external_attr = item.compress_type, item.external_attr
                zout.writestr(nuevo, modificadas.get(item.filename, z.read(item.filename)))
    return modificadas, quitar, desde


# --------------------------------------------------------------------------
# Verificaciones (se usan en la simulación y, tras ejecutar, contra el backup)
# --------------------------------------------------------------------------
def verificar_bytes(original, resultado, modificadas, quitar):
    with zipfile.ZipFile(original) as za, zipfile.ZipFile(resultado) as zb:
        esperadas = sorted(n for n in za.namelist() if n not in quitar)
        conjunto_ok = sorted(zb.namelist()) == esperadas
        alteradas = [n for n in esperadas if n not in modificadas and zb.read(n) != za.read(n)]
        sin_cambio = len(esperadas) - len(modificadas)
    ok = conjunto_ok and not alteradas
    return ok, (f"conjunto de partes esperado: {'sí' if conjunto_ok else 'NO'} | "
                f"partes copiadas idénticas: {sin_cambio - len(alteradas)} de {sin_cambio} | "
                f"alteradas sin querer: {alteradas or 'ninguna'} | "
                f"modificadas: {', '.join(sorted(modificadas))} | quitadas: {', '.join(sorted(quitar))}")


def foto_hoja(ws):
    """Todo lo que tiene que quedar igual en una hoja."""
    valores, estilos = [], []
    for fila in ws.iter_rows():
        valores.append(tuple(valor_comparable(c.value) for c in fila))
        # Las celdas combinadas (MergedCell) pueden no tener estilo propio.
        estilos.append(tuple(None if getattr(c, "_style", None) is None else tuple(c._style)
                             for c in fila))
    return {
        "valores": valores,
        "estilos": estilos,
        "tablas": sorted((t.name, t.ref) for t in ws.tables.values()),
        "validaciones": sorted((str(dv.sqref), dv.type, dv.formula1, dv.formula2, dv.allow_blank,
                                dv.error, dv.errorTitle) for dv in ws.data_validations.dataValidation),
        "anchos": sorted((k, d.width, d.hidden, d.outlineLevel, d.customWidth)
                         for k, d in ws.column_dimensions.items()),
        "altos": sorted((k, d.height, d.hidden) for k, d in ws.row_dimensions.items()
                        if d.height is not None or d.hidden),
        "combinadas": sorted(str(r) for r in ws.merged_cells.ranges),
        "paneles": ws.freeze_panes,
        "formato_condicional": sorted(str(r.sqref) for r in ws.conditional_formatting),
        "autofiltro": ws.auto_filter.ref,
    }


def contar_ref(ws):
    return sum(1 for fila in ws.iter_rows(values_only=True) for v in fila
               if ERROR_REF in str(valor_comparable(v) if v is not None else ""))


def verificar_openpyxl(original, resultado, nombre, fila_reg):
    errores, detalle = [], []
    wa = openpyxl.load_workbook(original)  # sin data_only=True; nunca se guarda
    wb = openpyxl.load_workbook(resultado)
    esperadas = [s for s in wa.sheetnames if s != nombre]
    if wb.sheetnames != esperadas:
        errores.append(f"orden/lista de hojas distinta: {wb.sheetnames}")
    else:
        detalle.append(f"hojas en el mismo orden: {len(esperadas)}")
    comparadas, iguales = 0, 0
    for hoja in esperadas:
        if hoja not in wb.sheetnames or hoja == registro.HOJA_REGISTRO:
            continue
        fa, fb = foto_hoja(wa[hoja]), foto_hoja(wb[hoja])
        distintos = [k for k in fa if fa[k] != fb[k]]
        if distintos:
            errores.append(f"'{hoja}': cambió {', '.join(distintos)}")
        else:
            iguales += 1
        comparadas += 1
    detalle.append(f"hojas idénticas en valores, fórmulas, tablas, listas, anchos y formatos: "
                   f"{iguales} de {comparadas} (RegistroCambios se controla aparte)")
    tablas = sorted(t.name for ws in wb.worksheets for t in ws.tables.values())
    detalle.append(f"tablas: {len(tablas)} ({', '.join(tablas)})")

    ra, rb = wa[registro.HOJA_REGISTRO], wb[registro.HOJA_REGISTRO]
    filas_a = [tuple(f) for f in ra.iter_rows(values_only=True)]
    filas_b = [tuple(f) for f in rb.iter_rows(values_only=True)]
    esperada = tuple(registro._valor_para_celda(fila_reg[h]) for h in registro.REGISTRO_HEADERS)
    if filas_b[:-1] != filas_a or filas_b[-1][:10] != esperada:
        errores.append(f"RegistroCambios no quedó como las {len(filas_a)} filas anteriores + 1 fila Estructura")
    else:
        detalle.append(f"RegistroCambios: {len(filas_a)} filas anteriores intactas + 1 fila Estructura")
    try:
        registro.validar_encabezados(wb)
    except registro.RegistroError as e:
        errores.append(f"validar_encabezados falla: {e}")

    refs = {ws.title: contar_ref(ws) for ws in wb.worksheets}
    refs_antes = {ws.title: contar_ref(ws) for ws in wa.worksheets if ws.title in refs}
    nuevos_ref = {h: n for h, n in refs.items() if n > refs_antes.get(h, 0)}
    if nuevos_ref:
        errores.append(f"aparecieron celdas con {ERROR_REF}: {nuevos_ref}")
    else:
        detalle.append(f"celdas con {ERROR_REF}: {sum(refs.values())} "
                       f"(antes {sum(refs_antes.values())} en esas mismas hojas)")
    nombres_a = sorted(n for n in wa.defined_names)
    nombres_b = sorted(n for n in wb.defined_names)
    if nombres_a != nombres_b:
        errores.append(f"nombres definidos globales distintos: {nombres_a} -> {nombres_b}")
    wa.close()
    wb.close()
    return not errores, errores, detalle


def verificar_excel(resultado, carpeta, nombres_esperados, tablas_esperadas):
    res = abrir_en_excel(resultado, carpeta)
    if not res.get("ok"):
        return False, [f"Excel no abrió el libro: {res.get('error')}"], []
    errores, detalle = [], ["abre sin pedido de reparación"]
    hojas = res.get("hojas") or []
    hojas = hojas if isinstance(hojas, list) else [hojas]
    if hojas != nombres_esperados:
        errores.append(f"Excel ve las hojas {hojas}")
    else:
        detalle.append(f"hojas en el orden esperado: {len(hojas)}")
    tablas = res.get("tablas") or []
    tablas = tablas if isinstance(tablas, list) else [tablas]
    vistas = sorted((t["tabla"], t["ref"]) for t in tablas)
    if vistas != tablas_esperadas:
        errores.append(f"Excel ve las tablas {vistas} (esperadas {tablas_esperadas})")
    else:
        detalle.append(f"tablas iguales al original: {len(vistas)}")
    refs = {h: n for h, n in (res.get("refs") or {}).items() if n}
    if refs:
        errores.append(f"celdas #REF! en Excel: {refs}")
    else:
        detalle.append("celdas #REF!: 0")
    otros = {h: n for h, n in (res.get("errores") or {}).items() if n}
    detalle.append(f"otras celdas con error de fórmula: {otros or 'ninguna'}")
    return not errores, errores, detalle


def imprimir(titulo, ok, errores, detalle):
    print(f"\n--- {titulo} ---")
    for d in detalle:
        print(f"  {d}")
    for e in errores:
        print(f"  ERROR: {e}")
    print(f"  {'OK' if ok else 'FALLÓ'}")


# --------------------------------------------------------------------------
# Proceso principal
# --------------------------------------------------------------------------
def procesar(hoja, execute, archivo, huella=None, motivo="", con_excel=True):
    archivo = Path(archivo).resolve()
    if not archivo.exists():
        raise Abortar(f"no se encontró el archivo: {archivo}")
    if execute and not huella:
        raise Abortar("para ejecutar, pasá --huella con el valor que mostró la simulación.")
    sha_origen = sha_archivo(archivo)
    tam_origen = archivo.stat().st_size
    modo = "EJECUCIÓN" if execute else "SIMULACIÓN (sobre una copia; no se modifica el archivo)"
    print(f"\n=== Eliminar la hoja '{hoja}' | Modo: {modo} ===")
    print(f"Libro: {archivo}")
    print(f"Huella (SHA-256): {sha_origen}")
    abierto = archivo_abierto(archivo)
    if abierto:
        if execute:
            raise Abortar(f"el libro parece abierto en Excel ({abierto}). Cerralo y repetí. No se escribió nada.")
        print(f"AVISO: el libro parece abierto en Excel ({abierto}); para ejecutar hay que cerrarlo.")
    if execute and huella != sha_origen:
        raise Abortar("el libro cambió desde la simulación (la huella no coincide). "
                      "Repetí la simulación antes de ejecutar. No se escribió nada.")

    carpeta = Path(tempfile.mkdtemp(prefix="eliminar_hoja_"))
    copia = carpeta / ("ORIGEN_" + archivo.name)
    shutil.copy2(archivo, copia)
    if sha_archivo(copia) != sha_origen:
        raise Abortar("la copia de trabajo no coincide con el archivo.")

    # ---------------- Fase 1: inspección ----------------
    wb_chk = openpyxl.load_workbook(copia, read_only=True)
    try:
        registro.validar_encabezados(wb_chk)
    finally:
        wb_chk.close()
    with zipfile.ZipFile(copia) as z:
        info = inspeccionar(z, hoja)
    nombre = info["nombre"]
    print("\n--- Fase 1: Inspección ---")
    print(f"  Hoja a eliminar: '{nombre}' (posición {info['idx'] + 1} de {len(info['hojas'])}, "
          f"parte {info['parte']})")
    print(f"  Contenido: rango {info['dimension']}, {info['filas']} filas, {info['formulas']} celdas con "
          f"fórmula ({info['matriciales']} matriciales); {kb(info['tam'])} sin comprimir, "
          f"{kb(info['tam_comp'])} comprimida")
    print(f"  Tablas: ninguna | partes relacionadas: ninguna"
          f"{' (se quita su .rels vacío)' if info['rels_hoja'] else ''}")
    print(f"  Nombres definidos propios (se van con la hoja): "
          f"{[html.unescape(p) for p in info['propios']] or 'ninguno'}")
    print(f"  calcChain.xml: {'sí (se quita; Excel lo reconstruye)' if info['calc_chain'] else 'no existe'}")
    if info["hallazgos"]:
        print(f"  Referencias a la hoja desde otras partes: {len(info['hallazgos'])}")
        for h in info["hallazgos"][:20]:
            print(f"    - {h}")
        raise Abortar("otras partes del libro hacen referencia a la hoja; borrarla dejaría #REF!. "
                      "No se modificó nada.")
    print("  Referencias a la hoja desde otras hojas, nombres, validaciones o gráficos: ninguna")
    restantes = [h["nombre"] for i, h in enumerate(info["hojas"]) if i != info["idx"]]
    print(f"  Hojas que quedan ({len(restantes)}, en este orden): {', '.join(restantes)}")

    # ---------------- Fase 2: simulación ----------------
    print("\n--- Fase 2: Simulación (en una carpeta temporal) ---")
    detalle_reg = (f"Eliminación de la hoja '{nombre}' con scripts/eliminar_hoja.py (edición del XML; "
                   f"el resto del libro queda sin cambios).")
    if motivo:
        detalle_reg += f" Motivo: {motivo}"
    fila_reg = registro.nueva_fila(
        registro.timestamp_corrida(), registro.TIPO_ESTRUCTURA, nombre, None, None, None,
        COLUMNA_REGISTRO,
        f"Hoja existente: rango {info['dimension']}, {info['filas']} filas, {info['formulas']} celdas con fórmula",
        "Eliminada", detalle_reg)
    salida = carpeta / archivo.name
    modificadas, quitar, desde = construir(copia, salida, info, fila_reg)
    tam_nuevo = salida.stat().st_size
    print(f"  Libro simulado: {salida}")
    print(f"  Tamaño: {kb(tam_origen)} -> {kb(tam_nuevo)} ({100 * (tam_origen - tam_nuevo) / tam_origen:.0f} % menos)")
    print(f"  Fila que se agrega a '{registro.HOJA_REGISTRO}' (fila {desde}):")
    print("    - " + " | ".join("(vacío)" if fila_reg[h] is None else str(fila_reg[h])
                                for h in registro.REGISTRO_HEADERS))

    ok1, det1 = verificar_bytes(copia, salida, modificadas, quitar)
    imprimir("Verificación 1: byte a byte", ok1, [] if ok1 else [det1], [det1] if ok1 else [])
    ok2, err2, det2 = verificar_openpyxl(copia, salida, nombre, fila_reg)
    imprimir("Verificación 2: openpyxl", ok2, err2, det2)
    wa = openpyxl.load_workbook(copia, read_only=False)
    tablas_esperadas = sorted((t.name, t.ref) for ws in wa.worksheets for t in ws.tables.values())
    wa.close()
    ok3 = True
    if con_excel:
        ok3, err3, det3 = verificar_excel(salida, carpeta, restantes, tablas_esperadas)
        imprimir("Verificación 3: Excel", ok3, err3, det3)
    else:
        print("\n--- Verificación 3: Excel --- (omitida con --sin-excel)")

    if not (ok1 and ok2 and ok3):
        raise Abortar(f"alguna verificación falló; no se toca el archivo. Carpeta: {carpeta}")

    if not execute:
        print("\nSimulación terminada: no se modificó el archivo ni se creó backup.")
        print(f"Carpeta temporal: {carpeta}")
        print(f"Para ejecutar: --execute --huella {sha_origen}")
        return salida

    # ---------------- Fase 3: ejecución ----------------
    abierto = archivo_abierto(archivo)
    if abierto:
        raise Abortar(f"el libro parece abierto en Excel ({abierto}). Cerralo y repetí. No se escribió nada.")
    if sha_archivo(archivo) != sha_origen:
        raise Abortar("el libro cambió durante la corrida; repetí la simulación. No se escribió nada.")
    carpeta_backup = BACKUP_DIR if archivo == ARCHIVO_PATH.resolve() else archivo.parent / "backup"
    carpeta_backup.mkdir(parents=True, exist_ok=True)
    backup = carpeta_backup / f"{archivo.stem}_{datetime.now().strftime('%Y%m%d_%H%M%S')}{archivo.suffix}"
    shutil.copy2(archivo, backup)
    if sha_archivo(backup) != sha_origen:
        raise Abortar(f"el backup no coincide con el original: {backup}. No se tocó el libro.")
    print(f"\nBackup creado en: {backup}")
    try:
        shutil.copyfile(salida, archivo)
    except PermissionError:
        raise Abortar("no se pudo reemplazar el libro porque está abierto en Excel. Cerralo y repetí. "
                      "El libro no se modificó.")
    if sha_archivo(archivo) != sha_archivo(salida):
        raise Abortar(f"el libro guardado no coincide con el verificado. Restaurá el backup: {backup}")
    print(f"Libro reemplazado: {archivo} ({kb(archivo.stat().st_size)})")

    print("\n=== Verificaciones contra el backup ===")
    ok1, det1 = verificar_bytes(backup, archivo, modificadas, quitar)
    imprimir("Verificación 1: byte a byte", ok1, [] if ok1 else [det1], [det1] if ok1 else [])
    ok2, err2, det2 = verificar_openpyxl(backup, archivo, nombre, fila_reg)
    imprimir("Verificación 2: openpyxl", ok2, err2, det2)
    if not (ok1 and ok2):
        raise Abortar(f"la verificación contra el backup falló. Restaurá el backup: {backup}")
    print(f"\nHoja '{nombre}' eliminada. Fila Estructura agregada a {registro.HOJA_REGISTRO} (fila {desde}).")
    return archivo


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description="Elimina una hoja completa del libro (edición del XML).")
    ap.add_argument("--hoja", required=True, help="Nombre exacto de la hoja a eliminar.")
    ap.add_argument("--execute", action="store_true", help="Aplica el cambio (requiere --huella).")
    ap.add_argument("--huella", help="SHA-256 del libro que mostró la simulación.")
    ap.add_argument("--archivo", type=Path, default=ARCHIVO_PATH,
                    help="Libro a procesar (por defecto, el archivo real).")
    ap.add_argument("--motivo", default="", help="Texto que se agrega al Detalle de RegistroCambios.")
    ap.add_argument("--sin-excel", action="store_true", help="Omite la verificación en Excel.")
    args = ap.parse_args()
    try:
        procesar(args.hoja, args.execute, args.archivo, args.huella, args.motivo,
                 con_excel=not args.sin_excel)
    except (Abortar, registro.RegistroError) as e:
        sys.exit(f"\nABORTADO: {e}")


if __name__ == "__main__":
    main()
