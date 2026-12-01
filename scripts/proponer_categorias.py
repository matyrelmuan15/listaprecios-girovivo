"""Propone una categoría por producto en las hojas de destino que no son de bicicletas.

Solo lee el libro (read_only) y genera revision_categorias.xlsx. No escribe en el libro.
Uso: python proponer_categorias.py <libro.xlsx> <salida.xlsx>
"""
import re
import sys
import unicodedata
from collections import Counter, defaultdict, OrderedDict
from datetime import datetime

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

EXCLUIDAS = {"Marcas Actualización Dinámica", "Hoja1", "RegistroCambios", "NoActualizados"}
PREFIJO_BICIS = "Bicicletas"
PREFIJOS_MARCA = ("PAVE ", "LOPARDO ", "NUTREMAX ", "SYNCROS ", "LTX ", "SIGMA ")


def normalizar(txt):
    t = unicodedata.normalize("NFD", str(txt or "").upper())
    t = "".join(c for c in t if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", t).strip()


# ---------------------------------------------------------------------------
# Reglas: (regex sobre el nombre normalizado sin prefijo de marca, categoría,
#          dudoso, motivo especial o None). Gana la primera que coincide.
# ---------------------------------------------------------------------------
D = True
R = [
    # --- Casos dudosos puntuales (nombre poco claro o dos categorías posibles)
    (r"^ULTRA SPORT III", "Cubierta", D, "El nombre no dice qué es; Ultra Sport III es un modelo de cubierta Continental (700x28C)"),
    (r"^ANTI PROSTATICO\. VINYLO", "Asiento", D, "El nombre no dice qué es; puede ser un asiento o una funda de asiento"),
    (r"^SUPER BRIGHT WHITE LED|^CREE LED", "Luz", D, "El nombre no dice «luz»; por LED y lúmenes parece una luz delantera"),
    (r"^PORTA HERRAMIENTAS", "Bolso", D, "Portaherramientas tipo caramañola; podría ir en Bolso, Portacaramañola o Herramienta"),
    (r"^JOY RIDE", "Silla para niño", D, "El nombre no dice qué es; marca Kangaroo (sillas para niño)"),
    (r"^DOYPACK", "Proteína", D, "El nombre solo indica el envase (1260 g / 15 servicios); podría ser proteína, ganador de peso o recuperador"),
    (r"^LIPOZERO", "Quemador de grasa", D, "El nombre no dice qué es; Lipozero es un quemador de grasa"),
    (r"^CARNITINA", "Quemador de grasa", D, "Carnitina: podría ir en Quemador de grasa o en Aminoácido"),
    (r"^NOX", "Pre-entreno", D, "NOX (óxido nítrico): podría ir en Pre-entreno o en Aminoácido"),
    (r"^ESCULTOR", "Proteína", D, "El nombre no dice qué es; Escultor es un batido proteico"),
    (r"^SPORT FUEL (POR UNIDAD|X10U)", "Gel energético", D, "El nombre no dice qué es; Sport Fuel podría ser gel o bebida"),
    (r"^FLEXO DRINK", "Colágeno", D, "Flexo Drink: bebida para articulaciones; podría ir en Colágeno o en otra categoría de suplemento"),
    (r"^PALANCAS COOSPO", "Plato y palanca", D, "Palancas Coospo: podrían ser un medidor de potencia (Sensor)"),
    (r"^ARANA MEDIDOR POTENCIA", "Sensor", D, "Araña con medidor de potencia: podría ir en Sensor o en Plato y palanca"),
    (r"^BANDA CARDIACA", "Sensor", D, "Banda cardíaca: podría ir en Sensor o en Computadora"),
    (r"^ALFOMBRA", "Rodillo", D, "Alfombra de entrenamiento para rodillo; podría ser una categoría propia"),
    (r"^FUNDA INFANTIL", "Funda de asiento", D, "El nombre no dice de qué es la funda"),
    (r"^GORILLA CINTA", "Kit tubeless", D, "Cinta Gorilla 9 m × 25 mm: parece cinta de llanta para tubelizar, el nombre no lo aclara"),
    (r"^INTEGRADO RUTA", "Manubrio", D, "Manubrio integrado (manubrio + stem): podría ir en Manubrio o en Stem"),
    (r"^ALARGUE DE POTENCIA", "Stem", D, "Alargue de potencia: podría ir en Stem o en Manubrio"),
    (r"^UPGRADE KIT", "Grupo", D, "Kit de actualización Deore XT (cambio, shifter, batería): podría ir en Grupo o en Pata de cambio"),
    (r"^JUEGO DE 4 UNIDADES DE PASTILLAS", "Pastilla de freno", D, "No dice de qué son las pastillas de repuesto"),
    (r"^ACEITE HIDRAULICO", "Freno", D, "Aceite mineral para frenos hidráulicos; podría ir en Lubricante"),
    (r"^SILICONA SHINE", "Limpieza", D, "Silicona en aerosol: podría ir en Limpieza o en Lubricante"),
    (r"^BANDANA", "Cuello", D, "Bandana multiuso: podría ir en Cuello o en Gorra"),
    (r"^MUSCULOSA", "Jersey", D, "Musculosa: podría ir en Jersey o en Remera"),
    (r"^INT TERMICO", "Sudadera", D, "«Int térmico» (interior térmico): podría ir en Sudadera o en Remera"),
    (r"^PIERNITAS PESCADORAS", "Pernera", D, "Pescadoras 3/4: podrían ser Pernera o Calza"),
    (r"^(SUPLEMENTO|ESTRELLA) (DE ALUMINIO )?PARA AHEAD", "Juego de dirección", D, "Pieza de dirección para el stem: podría ir en Juego de dirección o en Stem"),
    (r"^REPUESTO INFLADOR", "Inflador", D, "Es un repuesto de inflador, no un inflador"),
    (r"^BLOQUEO REMOTO", "Horquilla", D, "Bloqueo remoto de horquilla: podría ir en Horquilla o en Shifter"),
    (r"^GRIP PARA RUTA", "Cinta de manubrio", D, "«Grip para ruta»: podría ser cinta de manubrio o puño"),
    (r"^ACEITE DE FRENO", "Freno", False, None),
    (r"^KANGAROO", "Silla para niño", False, "Kangaroo Seats: silla para llevar niños en la bicicleta"),
    # --- Accesorios generales que deben ganarle a otras palabras del nombre
    (r"^SOPORTE", "Soporte", False, None),
    (r"COMPUTADORA", "Computadora", False, None),
    (r"LIQ(UIDO)? ANTIP", "Líquido antipinchazo", False, None),
    (r"TUBELIZ|TUBILIZ|TARUGOS", "Kit tubeless", False, None),
    (r"OBUS|^(PAR )?VALV", "Válvula", False, None),
    (r"^CAM(ARAS?|\.) ", "Cámara", False, None),
    (r"SACA ?CUBIERTAS?", "Herramienta", False, None),
    (r"^CUB(IERTA|\.)", "Cubierta", False, None),
    (r"^KIT HERRAMIENTAS|^HERRAMIENTA|^JUEGO DE ALLEN|^TORQUIMETRO|^ESTIRA RAYO|^CORTA CADENA", "Herramienta", False, None),
    (r"^KIT (DE )?REPA(RA)?CION|^KIT PARCHES|^PARCHE", "Kit de reparación", False, None),
    (r"^LUBRICANTE|^GRASA", "Lubricante", False, None),
    (r"^CEPILLO", "Limpieza", False, None),
    (r"CADENA DE ESLABONES|^TRABA DE SEGURIDAD|^CERROJO", "Candado", False, None),
    # --- Transmisión
    (r"^TENSOR DE CADENA", "Tensor de cadena", False, None),
    (r"^CADENA", "Cadena", False, None),
    (r"^(SET )?PINON", "Piñón", False, None),
    (r"^PATA DE CAMBIO|^CAMBIO (RUTA|LARGO)", "Pata de cambio", False, None),
    (r"RUEDITAS|RUEDA CON COLA PARA CAMBIO", "Ruedita de cambio", False, None),
    (r"^DESCARRILADOR", "Descarrilador", False, None),
    (r"^SHIFTERS?\b", "Shifter", False, None),
    (r"^MANIJA INTEGRADA", "Manija integrada", False, None),
    (r"^TORNILLOS?\b", "Tornillo", False, None),
    (r"^(PLATO|MONOPLATO|PALANCA|CORONA)\b", "Plato y palanca", False, None),
    (r"^CAJA PEDALERA|^CAJA BLINDADA|^CART(R)?IDGE", "Caja pedalera", False, None),
    (r"^GRUPO", "Grupo", False, None),
    (r"^TRABAS? (DE |PARA |P/)(PEDAL|ZAPATILLA)", "Traba de pedal", False, None),
    (r"^(PAR (DE )?)?PEDAL", "Pedal", False, None),
    # --- Ruedas y cuadro
    (r"ESTABILIZADOR", "Rueda estabilizadora", False, None),
    (r"^RUEDAS?\b|^SET DE RUEDAS", "Rueda", False, None),
    (r"^LLANTA", "Llanta", False, None),
    (r"^RAYOS?\b", "Rayo", False, None),
    (r"^EJE", "Eje", False, None),
    (r"MAZAS?\b", "Maza", False, None),
    (r"^(TAPA )?JUEGO (DE )?DIRECCION", "Juego de dirección", False, None),
    (r"^HORQUILLA", "Horquilla", False, None),
    (r"^STEM|^AHEAD", "Stem", False, None),
    (r"^MANUBRIO|^FORMA ", "Manubrio", False, None),
    (r"^CINTA (DE |P/)?MANUBRIO", "Cinta de manubrio", False, None),
    (r"^BOLSO|^ALFORJA", "Bolso", False, None),
    (r"MOCHILA", "Mochila", False, None),
    (r"^(PAR (DE )?)?PUNOS?\b", "Puño", False, None),
    (r"^FUNDA (DE )?GEL|^FUNDA DE ASIENTO|^FUNDA GEL", "Funda de asiento", False, None),
    (r"^FUNDA DE (CAMBIO|FRENO)|^TERMINAL(ES)? (DE |PARA |P/)FUNDA", "Funda de cable", False, None),
    (r"^TERMINALES P/CABLES|^CABLE", "Cable", False, None),
    (r"^DUCTO|PIN Y OLIVA|^CONECTOR P/FRENO", "Freno", False, None),
    (r"^(PAR DE )?PASTILLAS?\b|^PATIN", "Pastilla de freno", False, None),
    (r"FRENO|^CALIPER", "Freno", False, None),
    (r"^CANO (PARA )?ASIENTO", "Caño de asiento", False, None),
    (r"^COLLAR|^CIERRE RAPIDO AJUSTA ASIENTO", "Collar de asiento", False, None),
    (r"^CIERR+E RAPIDO", "Cierre rápido", False, None),
    (r"^FUSIBLE", "Fusible", False, None),
    (r"^ASIENTO", "Asiento", False, None),
    # --- Accesorios
    (r"^(MINI ?)?INFLAD", "Inflador", False, None),
    (r"^CASCO", "Casco", False, None),
    (r"\bLU(Z|CES)\b", "Luz", False, None),
    (r"^PILA", "Pila", False, None),
    (r"PORTA ?CARAMANOLA", "Portacaramañola", False, None),
    (r"CARAMANOLA", "Caramañola", False, None),
    (r"^SHAKER", "Shaker", False, None),
    (r"RODILLO", "Rodillo", False, None),
    (r"^LENTES?\b|^MARCO .*LENTE", "Lente", False, None),
    (r"^ESPEJO", "Espejo", False, None),
    (r"^TIMBRE|^BOCINA", "Timbre", False, None),
    (r"PROTECTOR DE VAINA|CUBREVAINA", "Protector de vaina", False, None),
    (r"^PIE DE \w+", "Pie de apoyo", False, None),
    (r"PORTAEQUIPAJE|PORTAPAQUETE", "Portapaquete", False, None),
    (r"PORTA ?BICICLETAS?", "Portabicicleta", False, None),
    (r"GUARDABARROS", "Guardabarros", False, None),
    (r"SENSOR", "Sensor", False, None),
    (r"^CUADRO", "Cuadro", False, None),
    # --- Indumentaria
    (r"CHALECO", "Chaleco", False, None),
    (r"CAMPERA|ROMPEVIENTO|^IMPERMEABLE", "Campera", False, None),
    (r"CUBRE ZAPATILLAS?|PUNTERA", "Cubre zapatilla", False, None),
    (r"ZAPATILLA|ZAPATO", "Zapatilla", False, None),
    (r"GUANTES?\b", "Guante", False, None),
    (r"\bMEDIAS?\b", "Media", False, None),
    (r"CUELL(O|ITO)S?", "Cuello", False, None),
    (r"GORR(A|O)", "Gorra", False, None),
    (r"MANGUITAS?|^MANGAS$", "Manguita", False, None),
    (r"PIERNITAS|PIERNAS|PERNERAS", "Pernera", False, None),
    (r"SUDADERAS?", "Sudadera", False, None),
    (r"\bJERSE[YT]\b|\bMALL?I?OT\b", "Jersey", False, None),
    (r"REMERAS?", "Remera", False, None),
    (r"CALZA", "Calza", False, None),
    (r"ENTERITO|^BODY", "Enterito", False, None),
    (r"JOGGING", "Jogging", False, None),
    # --- Nutricional
    (r"(ENDURANCE|ENERGY) GEL|HYDROGEL", "Gel energético", False, None),
    (r"HYDROMAX", "Bebida isotónica", False, None),
    (r"RECOVERY", "Recuperador", False, None),
    (r"EXTREME ENERGY", "Bebida energética", False, None),
    (r"WHEY|PROTEIN", "Proteína", False, None),
    (r"^AMINO|BCAA|GLUTAMINA|^BETA \d", "Aminoácido", False, None),
    (r"CREATINA", "Creatina", False, None),
    (r"CAFFEINE|CAFEINA", "Cafeína", False, None),
    (r"PRE WORK", "Pre-entreno", False, None),
    (r"COLLAGEN|COLAGENO", "Colágeno", False, None),
    (r"PROSALTS", "Sales minerales", False, None),
]
REGLAS = [(re.compile(p), c, d, m) for p, c, d, m in R]

# Hoja "natural" de cada categoría, para detectar posibles hojas equivocadas.
HOGAR = {}
for c in ("Calza Jersey Remera Campera Chaleco Sudadera Guante Media Cuello Gorra Zapatilla "
          "Pernera Manguita Enterito Jogging").split():
    HOGAR[c] = "Indumentaria"
HOGAR["Cubre zapatilla"] = "Indumentaria"
for c in ["Gel energético", "Bebida isotónica", "Recuperador", "Bebida energética", "Proteína",
          "Aminoácido", "Creatina", "Cafeína", "Pre-entreno", "Quemador de grasa", "Colágeno",
          "Sales minerales"]:
    HOGAR[c] = "Nutricional"
HOGAR["Computadora"] = "Computadoras"
HOGAR["Cuadro"] = "Cuadros"
for c in ["Cámara", "Válvula", "Cubierta", "Maza", "Eje", "Juego de dirección", "Cable",
          "Funda de cable", "Freno", "Pastilla de freno", "Cadena", "Piñón", "Pata de cambio",
          "Ruedita de cambio", "Descarrilador", "Shifter", "Manija integrada", "Plato y palanca",
          "Caja pedalera", "Tensor de cadena", "Grupo", "Pedal", "Rueda", "Llanta", "Rayo",
          "Horquilla", "Fusible", "Cierre rápido", "Tornillo"]:
    HOGAR[c] = "Repuestos"
for c in ["Inflador", "Casco", "Luz", "Pila", "Caramañola", "Portacaramañola", "Bolso", "Mochila",
          "Soporte", "Rodillo", "Lente", "Espejo", "Timbre", "Herramienta", "Lubricante", "Limpieza",
          "Protector de vaina", "Pie de apoyo", "Portapaquete", "Portabicicleta",
          "Candado", "Funda de asiento", "Kit de reparación", "Líquido antipinchazo", "Kit tubeless",
          "Rueda estabilizadora", "Silla para niño"]:
    HOGAR[c] = "Accesorios"
# Sin hogar fijo (aparecen con sentido en más de una hoja): Asiento, Puño, Cinta de manubrio,
# Stem, Manubrio, Caño de asiento, Collar de asiento, Traba de pedal, Sensor, Shaker.


def clasificar(nombre):
    n = normalizar(nombre)
    n2, desp = n, 0
    for p in PREFIJOS_MARCA:
        if n2.startswith(p):
            n2, desp = n2[len(p):], len(p)
            break
    orig = re.sub(r"\s+", " ", str(nombre or "").upper()).strip()
    if len(orig) != len(n):
        orig = n
    for rx, cat, dud, mot in REGLAS:
        m = rx.search(n2)
        if m:
            ini = m.start()
            fin = ini + len(m.group(0).rstrip(" ./,"))
            while ini > 0 and n2[ini - 1].isalnum():
                ini -= 1
            while fin < len(n2) and n2[fin].isalnum():
                fin += 1
            if fin < len(n2) and n2[fin] == ".":
                fin += 1
            variante = orig[desp + ini:desp + fin].strip()
            if mot is None:
                mot = f"El nombre dice «{variante}»"
                if normalizar(cat) not in n2 and normalizar(cat).rstrip("S") not in n2:
                    mot += f" (agrupado en {cat})"
            return cat, dud, mot, variante
    return "Sin categoría", True, "Ninguna regla reconoce el nombre", ""


def leer(libro):
    wb = openpyxl.load_workbook(libro, read_only=True)
    hojas, productos, todas = [], [], []
    for ws in wb.worksheets:
        todas.append(ws.title)
        if ws.title in EXCLUIDAS or ws.title.startswith(PREFIJO_BICIS):
            continue
        filas = ws.iter_rows(values_only=True)
        enc = [str(h).strip() if h is not None else None for h in next(filas)]
        if not {"CodigoDux", "NombreProducto", "Categoria"} <= set(enc):
            continue
        iC, iN, iK = enc.index("CodigoDux"), enc.index("NombreProducto"), enc.index("Categoria")
        hojas.append(ws.title)
        for f, r in enumerate(filas, start=2):
            cod = r[iC] if iC < len(r) else None
            if cod is None or str(cod).strip() == "":
                continue
            productos.append(dict(hoja=ws.title, fila=f, cod=str(cod).strip(),
                                  nombre=re.sub(r"\s+", " ", str(r[iN] or "")).strip(),
                                  actual=r[iK] if iK < len(r) else None))
    wb.close()
    return todas, hojas, productos


AMARILLO = PatternFill("solid", fgColor="FFF2CC")
ENC_FILL = PatternFill("solid", fgColor="1F4E78")
ENC_FONT = Font(bold=True, color="FFFFFF")


def encabezar(ws, cols, anchos):
    ws.append(cols)
    for i, c in enumerate(ws[1], start=1):
        c.fill, c.font = ENC_FILL, ENC_FONT
        c.alignment = Alignment(vertical="center", wrap_text=True)
        ws.column_dimensions[c.column_letter].width = anchos[i - 1]
    ws.freeze_panes = "A2"


def main(libro, salida):
    todas, hojas, prods = leer(libro)
    for p in prods:
        p["cat"], p["dud"], p["mot"], p["var"] = clasificar(p["nombre"])
        hogar = HOGAR.get(p["cat"])
        p["equiv"] = hogar if hogar and hogar != p["hoja"] else None
        if p["equiv"]:
            p["mot"] += f". Posible hoja equivocada: esta categoría suele ir en «{p['equiv']}»"

    wb = openpyxl.Workbook()
    # ---- Resumen
    ws = wb.active
    ws.title = "Resumen"
    encabezar(ws, ["CategoriaPropuesta", "Cantidad", "Hojas de origen", "Ejemplos",
                   "Variantes agrupadas (texto del nombre)", "Dudosos"],
              [24, 10, 34, 80, 48, 10])
    grupos = defaultdict(list)
    for p in prods:
        grupos[p["cat"]].append(p)
    for cat, lst in sorted(grupos.items(), key=lambda kv: (-len(kv[1]), kv[0])):
        hojas_c = Counter(p["hoja"] for p in lst)
        ej = list(OrderedDict.fromkeys(p["nombre"] for p in lst if not p["dud"]))[:3] or \
            list(OrderedDict.fromkeys(p["nombre"] for p in lst))[:3]
        variantes = sorted({p["var"] for p in lst if not p["dud"] and p["var"]})
        ws.append([cat, len(lst), ", ".join(f"{h} ({n})" for h, n in hojas_c.most_common()),
                   " | ".join(ej), ", ".join(variantes), sum(p["dud"] for p in lst)])
        if all(p["dud"] for p in lst):
            for c in ws[ws.max_row]:
                c.fill = AMARILLO
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(vertical="top", wrap_text=True)
    ws.auto_filter.ref = ws.dimensions
    ws.append([])
    ws.append(["Total", len(prods), f"{len(hojas)} hojas", f"{len(grupos)} categorías",
               "", sum(p["dud"] for p in prods)])
    for c in ws[ws.max_row]:
        c.font = Font(bold=True)

    # ---- Una pestaña por hoja
    cols = ["Hoja", "Fila", "CodigoDux", "NombreProducto", "CategoriaActual", "CategoriaPropuesta",
            "Motivo", "Dudoso", "Aplicar"]
    for h in hojas:
        ws = wb.create_sheet(h[:31])
        encabezar(ws, cols, [14, 7, 18, 60, 16, 22, 70, 9, 9])
        dv = DataValidation(type="list", formula1='"SI,NO"', allow_blank=False)
        ws.add_data_validation(dv)
        for p in (x for x in prods if x["hoja"] == h):
            ws.append([p["hoja"], p["fila"], p["cod"], p["nombre"], p["actual"], p["cat"],
                       p["mot"], "SI" if p["dud"] else "NO", "NO" if p["dud"] else "SI"])
            if p["dud"]:
                for c in ws[ws.max_row]:
                    c.fill = AMARILLO
        if ws.max_row > 1:
            dv.add(f"H2:I{ws.max_row}")
        ws.auto_filter.ref = ws.dimensions

    # ---- Posibles hojas equivocadas
    ws = wb.create_sheet("PosibleHojaEquivocada")
    encabezar(ws, ["Hoja", "Fila", "CodigoDux", "NombreProducto", "CategoriaPropuesta",
                   "HojaSugerida"], [14, 7, 18, 70, 22, 16])
    for p in prods:
        if p["equiv"]:
            ws.append([p["hoja"], p["fila"], p["cod"], p["nombre"], p["cat"], p["equiv"]])
    ws.auto_filter.ref = ws.dimensions

    # ---- Info
    ws = wb.create_sheet("Info")
    info = [
        ["Revisión de categorías — hojas que no son de bicicletas"],
        [f"Generado: {datetime.now():%d/%m/%Y %H:%M}. Fuente: {libro} (solo lectura, sin cambios)."],
        [f"Hojas analizadas: {', '.join(hojas)}"],
        [f"Hojas excluidas: {', '.join(t for t in todas if t not in hojas)}"],
        ["Fila de producto = CodigoDux no vacío."],
        ["Criterio: la categoría dice qué es el producto según su nombre; singular, mayúscula inicial y tildes; "
         "sin categorías por marca, rodado ni color; sinónimos unificados (ver Resumen, columna Variantes)."],
        ["Dudoso=SI (amarillo): nombre poco claro o con dos categorías posibles; viene con Aplicar=NO."],
        ["Para cambiar una propuesta, editá CategoriaPropuesta y poné Aplicar=SI; solo se aplicarán las filas con Aplicar=SI."],
        ["PosibleHojaEquivocada: productos cuya categoría suele ir en otra hoja (solo informativo)."],
    ]
    for r in info:
        ws.append(r)
    ws.column_dimensions["A"].width = 140
    wb.save(salida)

    # ---- Resumen por consola
    print("Hojas:", hojas)
    print("Productos:", len(prods), "Categorías:", len(grupos), "Dudosos:", sum(p["dud"] for p in prods))
    for cat, lst in sorted(grupos.items(), key=lambda kv: -len(kv[1])):
        print(f"  {cat:24} {len(lst):4}  dud={sum(p['dud'] for p in lst)}  {dict(Counter(p['hoja'] for p in lst))}")
        print("      variantes:", sorted({p['var'] for p in lst if p['var']}))
    print("Sin categoría:", [p["nombre"] for p in prods if p["cat"] == "Sin categoría"])
    dup = defaultdict(list)
    for p in prods:
        dup[normalizar(p["nombre"])].append(f"{p['hoja']}!{p['fila']}")
    dups = {k: v for k, v in dup.items() if len(v) > 1}
    entre = {k: v for k, v in dups.items() if len({x.split('!')[0] for x in v}) > 1}
    print("Nombres repetidos:", len(dups), "- entre hojas distintas:", len(entre))
    for k, v in entre.items():
        print("   ", k, v)
    eq = Counter((p["hoja"], p["cat"], p["equiv"]) for p in prods if p["equiv"])
    print("Posibles hojas equivocadas:", sum(eq.values()))
    for (h, c, e), n in sorted(eq.items()):
        print(f"  {h} -> {e}: {c} x{n}")


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
