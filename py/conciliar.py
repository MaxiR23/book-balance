#!/usr/bin/env python3
"""
Conciliacion bancaria automatica.

Cruza una columna de importes del libro contable contra una columna de importes
del extracto bancario en tres fases:

  Fase 1  - Matches exactos al centavo (uno a uno, respetando duplicados).
  Fase 2A - Matches con diferencia de centavos (tolerancia configurable).
  Fase 2B - Combinaciones exactas: 1 movimiento de una hoja = suma de N de la
            otra, en ambas direcciones, con ventana de fechas.

PRINCIPIO DE DISENO: nada se descarta en silencio.
Toda fila con importe numerico termina en alguna hoja del Excel de salida.
Si una fila se excluye, aparece en la hoja "Excluidos" con el motivo exacto y
la regla que la saco. Un importe no puede evaporarse.

Uso basico:
    python conciliar.py libro.xlsx --excluir-color-tema 6

Averiguar que colores hay antes de excluir:
    python conciliar.py libro.xlsx --inspeccionar

Excluir conceptos (flag repetible, admite comas en el texto):
    python conciliar.py libro.xlsx \
        --excluir-concepto "Carga Saldo Inicial Banco Frances - INGRESO SALDO ANTERIOR" \
        --excluir-concepto "Otro concepto, con coma incluida"

Ver todas las opciones:
    python conciliar.py -h

Requiere: openpyxl  (pip install openpyxl)
"""

import argparse
import sys
from collections import Counter, defaultdict
from datetime import datetime

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter, column_index_from_string
except ImportError:
    sys.exit("Falta openpyxl. Instalar con: pip install openpyxl")


FORMATOS_FECHA = ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%d/%m/%y", "%d-%m-%y")


# ----------------------------- utilidades -----------------------------

def parsear_fecha(valor):
    if valor is None:
        return None
    if isinstance(valor, datetime):
        return valor
    s = str(valor).strip()
    for fmt in FORMATOS_FECHA:
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            pass
    return None


def a_centavos(v):
    return int(round(v * 100))


def parsear_filas(spec):
    """Convierte '394,420,460-461' en un set de enteros."""
    filas = set()
    if not spec:
        return filas
    for parte in spec.split(","):
        parte = parte.strip()
        if not parte:
            continue
        if "-" in parte:
            a, b = parte.split("-", 1)
            filas.update(range(int(a), int(b) + 1))
        else:
            filas.add(int(parte))
    return filas


def clave_color(celda):
    """Clave comparable del relleno solido: ('tema', n, tint) o ('rgb', 'FFXXXXXX')."""
    f = celda.fill
    if f is None or f.patternType != "solid":
        return None
    fg = f.fgColor
    if getattr(fg, "type", None) == "theme":
        return ("tema", fg.theme, round(fg.tint, 4))
    if getattr(fg, "type", None) == "rgb" and isinstance(fg.rgb, str):
        return ("rgb", fg.rgb.upper())
    return None


def color_legible(clave):
    if clave is None:
        return "sin relleno"
    if clave[0] == "tema":
        return "tema %d (tint %.2f)" % (clave[1], clave[2])
    return "rgb %s" % clave[1]


def colores_de_fila(ws_f, r, columnas):
    """Claves de color presentes en las celdas relevantes (fecha/concepto/importe)."""
    claves = set()
    for c in columnas:
        k = clave_color(ws_f.cell(r, c))
        if k is not None:
            claves.add(k)
    return claves


# ----------------------------- inspeccion -----------------------------

def inspeccionar(ws_f, ws_v, hoja, col_importe, col_fecha, col_concepto, fila_desde):
    """Lista los colores presentes en las celdas relevantes, con ejemplos.

    Sirve para averiguar que valor pasarle a --excluir-color-tema o
    --excluir-color-rgb sin tener que adivinarlo. Mira fecha, concepto e
    importe de cada fila, igual que la regla de exclusion.
    """
    cols = [column_index_from_string(c) for c in (col_fecha, col_concepto, col_importe)]
    ci = cols[2]

    por_color = defaultdict(list)
    for r in range(fila_desde, ws_v.max_row + 1):
        v = ws_v.cell(r, ci).value
        if not isinstance(v, (int, float)):
            continue
        claves = colores_de_fila(ws_f, r, cols)
        if not claves:
            por_color[None].append((r, float(v)))
        for k in claves:
            por_color[k].append((r, float(v)))

    print("Colores en %s (celdas de fecha/concepto/importe con importe numerico):" % hoja)
    for clave, filas in sorted(por_color.items(),
                               key=lambda kv: -len(kv[1])):
        total = sum(v for _, v in filas)
        ejemplos = ", ".join("f%d" % r for r, _ in filas[:6])
        print("  %-28s %4d filas  $%16s   %s%s"
              % (color_legible(clave), len(filas), format(total, ",.2f"),
                 ejemplos, " ..." if len(filas) > 6 else ""))
        if clave and clave[0] == "tema":
            print("      excluir con: --excluir-color-tema %d" % clave[1])
        elif clave and clave[0] == "rgb":
            print("      excluir con: --excluir-color-rgb %s" % clave[1])
    return por_color


# ----------------------------- carga de datos -----------------------------

def cargar_movimientos(ws_v, ws_f, hoja, col_importe, col_fecha, col_concepto,
                       fila_desde, excluir_filas, excluir_temas, excluir_rgb,
                       excluir_conceptos, incluir_ceros=False):
    """Devuelve (movimientos, excluidos).

    Cada excluido es un dict con el motivo textual de por que quedo afuera.
    Toda fila con importe numerico cae en una de las dos listas: ninguna
    desaparece.
    """
    ci = column_index_from_string(col_importe)
    cf = column_index_from_string(col_fecha)
    cc = column_index_from_string(col_concepto)
    cols = [cf, cc, ci]

    movs, excluidos = [], []

    for r in range(fila_desde, ws_v.max_row + 1):
        v = ws_v.cell(r, ci).value
        if not isinstance(v, (int, float)) or isinstance(v, bool):
            continue

        conc = str(ws_v.cell(r, cc).value or "").strip()
        fecha_raw = ws_v.cell(r, cf).value
        item = {"fila": r, "imp": round(float(v), 2), "fecha": fecha_raw,
                "conc": conc, "d": parsear_fecha(fecha_raw), "hoja": hoja}

        # 1. Exclusion explicita por numero de fila.
        if r in excluir_filas:
            item["motivo"] = "Fila indicada a mano (--excluir-filas)"
            excluidos.append(item)
            continue

        # 2. Exclusion explicita por color de relleno en fecha, concepto o importe.
        claves = colores_de_fila(ws_f, r, cols)
        excluida_color = None
        for k in claves:
            if (k[0] == "tema" and k[1] in excluir_temas) or \
               (k[0] == "rgb" and k[1] in excluir_rgb):
                excluida_color = k
                break
        if excluida_color:
            item["motivo"] = "Color de relleno: %s" % color_legible(excluida_color)
            excluidos.append(item)
            continue

        # 3. Exclusion por concepto. Coincidencia EXACTA del concepto completo,
        #    no subcadena: un asiento cuyo texto contenga la palabra no se toca.
        cnorm = conc.lower()
        exacto = next((e for e in excluir_conceptos if cnorm == e.lower()), None)
        if exacto:
            item["motivo"] = "Concepto exacto '%s' (--excluir-concepto)" % exacto
            excluidos.append(item)
            continue

        # 4. Fila de totales de la planilla: sin fecha valida y sin concepto.
        #    Es estructural, no depende de como este redactado el texto.
        if item["d"] is None and not conc:
            item["motivo"] = "Fila sin fecha ni concepto (total de la planilla)"
            excluidos.append(item)
            continue

        # 5. Importe cero: matchea trivialmente con cualquier otro cero y solo
        #    mete ruido. Se excluye salvo pedido explicito.
        if item["imp"] == 0 and not incluir_ceros:
            item["motivo"] = "Importe cero (usar --incluir-ceros para conciliarlos)"
            excluidos.append(item)
            continue

        movs.append(item)

    return movs, excluidos


# ----------------------------- fase 1: exactos -----------------------------

def fase1_exactos(lado1, lado2):
    c1 = Counter(x["imp"] for x in lado1)
    c2 = Counter(x["imp"] for x in lado2)
    comunes = c1 & c2

    def tomar(lista, cnt):
        """Separa la lista en (tomados, resto) segun el contador, en orden.

        El resto son exactamente los items NO tomados: asi un movimiento nunca
        puede figurar a la vez como matcheado y como pendiente, ni desaparecer.
        """
        tomados, resto, rest = [], [], Counter(cnt)
        for x in lista:
            if rest.get(x["imp"], 0) > 0:
                rest[x["imp"]] -= 1
                tomados.append(x)
            else:
                resto.append(x)
        return tomados, resto

    m1, pend1 = tomar(lado1, comunes)
    m2, pend2 = tomar(lado2, comunes)
    pool = defaultdict(list)
    for x in m2:
        pool[x["imp"]].append(x)
    pares = [(a, pool[a["imp"]].pop(0)) for a in m1]
    return pares, pend1, pend2


# ----------------------------- fase 2A: centavos -----------------------------

def fase2a_centavos(pend1, pend2, tolerancia):
    candidatos = sorted(
        (abs(a["imp"] - b["imp"]), i, j)
        for i, a in enumerate(pend1)
        for j, b in enumerate(pend2)
        if 0 < abs(a["imp"] - b["imp"]) <= tolerancia
    )
    u1, u2, pares = set(), set(), []
    for _, i, j in candidatos:
        if i in u1 or j in u2:
            continue
        u1.add(i)
        u2.add(j)
        pares.append((pend1[i], pend2[j], round(pend1[i]["imp"] - pend2[j]["imp"], 2)))
    rem1 = [x for k, x in enumerate(pend1) if k not in u1]
    rem2 = [x for k, x in enumerate(pend2) if k not in u2]
    return pares, rem1, rem2


# ----------------------------- fase 2B: combinaciones -----------------------------

def subset_exacto(objetivo, cand, max_k, presupuesto):
    """cand: lista de (valor_cents, item) ordenada DESC. Devuelve items o None.

    Solo trabaja con valores positivos (los negativos se filtran antes):
    con importes negativos la poda por suma dejaria de ser valida.
    """
    vals = [v for v, _ in cand]
    n = len(vals)
    suf = [0] * (n + 1)
    for i in range(n - 1, -1, -1):
        suf[i] = suf[i + 1] + vals[i]
    nodos = [0]

    def rec(i, resto, k, sel):
        nodos[0] += 1
        if nodos[0] > presupuesto:
            return None
        if resto == 0:
            return sel if k >= 2 else None
        if i >= n or k >= max_k or suf[i] < resto:
            return None
        for j in range(i, n):
            v = vals[j]
            if v > resto:
                continue
            if suf[j] < resto:
                return None
            r = rec(j + 1, resto - v, k + 1, sel + [j])
            if r is not None:
                return r
        return None

    idx = rec(0, objetivo, 0, [])
    return [cand[i][1] for i in idx] if idx else None


def fase2b_combinaciones(targets, pool, ventana_dias, max_items, presupuesto):
    """Solo considera targets y candidatos con importe positivo: el algoritmo
    de subconjuntos no es valido con signos mezclados."""
    resultados, usados = [], set()
    for t in sorted(targets, key=lambda x: -x["imp"]):
        if t["imp"] <= 0:
            continue
        cand = [(a_centavos(p["imp"]), p) for p in pool
                if id(p) not in usados
                and 0 < a_centavos(p["imp"]) < a_centavos(t["imp"])
                and (t["d"] is None or p["d"] is None
                     or abs((p["d"] - t["d"]).days) <= ventana_dias)]
        if len(cand) < 2:
            continue
        cand.sort(key=lambda x: -x[0])
        combo = subset_exacto(a_centavos(t["imp"]), cand, max_items, presupuesto)
        if combo:
            usados.update(id(c) for c in combo)
            resultados.append((t, combo))
    return resultados, usados


def confianza(t, combo):
    if any("ajuste" in c["conc"].lower() for c in combo):
        return "BAJA"
    if t["d"] is None:
        return "BAJA"
    difs = [abs((c["d"] - t["d"]).days) for c in combo if c["d"]]
    if not difs:
        return "BAJA"
    if max(difs) <= 1:
        return "ALTA"
    if max(difs) <= 3 and len(combo) <= 4:
        return "MEDIA"
    return "BAJA"


# ----------------------------- pipeline -----------------------------

def conciliar(lado1, lado2, tolerancia=1.0, ventana_dias=4, max_items=10,
              presupuesto=400000, hasta_fase="2b"):
    """Corre las fases sobre listas de movimientos ya cargadas.

    Devuelve un dict con pares, centavos, resA, resB, rem1f, rem2f.
    Separado de la carga y del Excel para poder testearlo directo.
    """
    pares, pend1, pend2 = fase1_exactos(lado1, lado2)
    if hasta_fase == "1":
        return {"pares": pares, "centavos": [], "resA": [], "resB": [],
                "rem1f": pend1, "rem2f": pend2}

    centavos, rem1, rem2 = fase2a_centavos(pend1, pend2, tolerancia)
    if hasta_fase == "2a":
        return {"pares": pares, "centavos": centavos, "resA": [], "resB": [],
                "rem1f": rem1, "rem2f": rem2}

    resA, usadosA = fase2b_combinaciones(rem1, rem2, ventana_dias, max_items, presupuesto)
    usados1 = set(id(t) for t, _ in resA)
    rem1b = [x for x in rem1 if id(x) not in usados1]
    rem2b = [x for x in rem2 if id(x) not in usadosA]
    resB, usadosB = fase2b_combinaciones(rem2b, rem1b, ventana_dias, max_items, presupuesto)
    usados2 = set(id(t) for t, _ in resB)

    rem1f = [x for x in rem1 if id(x) not in usados1 and id(x) not in usadosB]
    rem2f = [x for x in rem2 if id(x) not in usadosA and id(x) not in usados2]
    return {"pares": pares, "centavos": centavos, "resA": resA, "resB": resB,
            "rem1f": rem1f, "rem2f": rem2f}


def verificar_invariantes(lado1, lado2, res):
    """Chequeos internos: si alguno falla, hay un bug. Devuelve lista de errores."""
    errores = []

    def ids(lista):
        return set(id(x) for x in lista)

    usados1 = (ids([a for a, _ in res["pares"]])
               | ids([a for a, _, _ in res["centavos"]])
               | ids([t for t, _ in res["resA"]])
               | ids([c for _, combo in res["resB"] for c in combo])
               | ids(res["rem1f"]))
    usados2 = (ids([b for _, b in res["pares"]])
               | ids([b for _, b, _ in res["centavos"]])
               | ids([t for t, _ in res["resB"]])
               | ids([c for _, combo in res["resA"] for c in combo])
               | ids(res["rem2f"]))

    if usados1 != ids(lado1):
        errores.append("Libro: %d movimientos no estan en exactamente una categoria"
                       % len(usados1 ^ ids(lado1)))
    if usados2 != ids(lado2):
        errores.append("Extracto: %d movimientos no estan en exactamente una categoria"
                       % len(usados2 ^ ids(lado2)))

    for a, b in res["pares"]:
        if a_centavos(a["imp"]) != a_centavos(b["imp"]):
            errores.append("Par exacto que no coincide: f%d vs f%d" % (a["fila"], b["fila"]))
    for t, combo in res["resA"] + res["resB"]:
        if a_centavos(t["imp"]) != sum(a_centavos(c["imp"]) for c in combo):
            errores.append("Combinacion que no suma: target f%d" % t["fila"])
    return errores


# ----------------------------- salida excel -----------------------------

FA = "Arial"
NUM = "#,##0.00"


def _estilos():
    return {
        "tit": Font(name=FA, bold=True, size=13),
        "hdr": Font(name=FA, bold=True, color="FFFFFF"),
        "std": Font(name=FA),
        "bold": Font(name=FA, bold=True),
        "fill_hdr": PatternFill("solid", fgColor="305496"),
        "ALTA": PatternFill("solid", fgColor="C6EFCE"),
        "MEDIA": PatternFill("solid", fgColor="FFEB9C"),
        "BAJA": PatternFill("solid", fgColor="FFC7CE"),
        "thin": Border(*[Side(style="thin", color="BFBFBF")] * 4),
    }


def _hoja(wb, e, nombre, headers, anchos):
    ws = wb.create_sheet(nombre)
    for i, (h, a) in enumerate(zip(headers, anchos), 1):
        c = ws.cell(1, i, h)
        c.font = e["hdr"]
        c.fill = e["fill_hdr"]
        c.border = e["thin"]
        ws.column_dimensions[get_column_letter(i)].width = a
    ws.freeze_panes = "A2"
    return ws


def _fila(ws, e, r, vals, numcols=()):
    for i, v in enumerate(vals, 1):
        c = ws.cell(r, i, v)
        c.font = e["std"]
        c.border = e["thin"]
        if i in numcols:
            c.number_format = NUM


def _total(ws, e, r, col_txt, col_num):
    ws.cell(r, col_txt, "TOTAL").font = e["bold"]
    letra = get_column_letter(col_num)
    c = ws.cell(r, col_num, "=SUM(%s2:%s%d)" % (letra, letra, r - 1))
    c.font = e["bold"]
    c.number_format = NUM


def generar_excel(salida, encabezado, opciones, lado1, lado2, exc1, exc2, res):
    e = _estilos()
    wb = openpyxl.Workbook()

    ws = wb.active
    ws.title = "Resumen"
    for col, ancho in (("A", 58), ("B", 12), ("C", 20)):
        ws.column_dimensions[col].width = ancho
    ws["A1"] = "CONCILIACION BANCARIA"
    ws["A1"].font = e["tit"]
    ws["A2"] = encabezado
    ws["A2"].font = e["std"]

    n_exc = len(exc1) + len(exc2)
    imp_exc = sum(x["imp"] for x in exc1 + exc2)
    datos = [
        ("", "Cant.", "Importe"),
        ("Movimientos libro (conciliables)", len(lado1), sum(x["imp"] for x in lado1)),
        ("Movimientos extracto (conciliables)", len(lado2), sum(x["imp"] for x in lado2)),
        ("Filas excluidas (ver hoja Excluidos)", n_exc, imp_exc),
        ("", "", ""),
        ("Fase 1 - Matcheados exactos (pares)", len(res["pares"]),
         sum(a["imp"] for a, _ in res["pares"])),
        ("Fase 2A - Por centavos (pares)", len(res["centavos"]),
         sum(a["imp"] for a, _, _ in res["centavos"])),
        ("Fase 2B - 1 libro = N extracto (grupos)", len(res["resA"]),
         sum(t["imp"] for t, _ in res["resA"])),
        ("Fase 2B - 1 extracto = N libro (grupos)", len(res["resB"]),
         sum(t["imp"] for t, _ in res["resB"])),
        ("", "", ""),
        ("PENDIENTES libro", len(res["rem1f"]), sum(x["imp"] for x in res["rem1f"])),
        ("PENDIENTES extracto", len(res["rem2f"]), sum(x["imp"] for x in res["rem2f"])),
    ]
    r = 4
    for a, b, c in datos:
        ws.cell(r, 1, a).font = e["bold"] if a else e["std"]
        ws.cell(r, 2, b).font = e["std"]
        cc = ws.cell(r, 3, c)
        cc.font = e["std"]
        if isinstance(c, float):
            cc.number_format = NUM
        r += 1

    r += 1
    ws.cell(r, 1, "CONTROL - toda fila con importe esta contabilizada").font = e["bold"]
    r += 1
    for etiqueta, movs, exc in (("Libro", lado1, exc1), ("Extracto", lado2, exc2)):
        ws.cell(r, 1, "%s: conciliables + excluidos" % etiqueta).font = e["std"]
        ws.cell(r, 2, len(movs) + len(exc)).font = e["std"]
        cc = ws.cell(r, 3, sum(x["imp"] for x in movs) + sum(x["imp"] for x in exc))
        cc.font = e["std"]
        cc.number_format = NUM
        r += 1

    r += 1
    for n in opciones:
        ws.cell(r, 1, n).font = e["std"]
        r += 1

    ws = _hoja(wb, e, "Excluidos",
               ["Hoja", "Fila", "Fecha", "Concepto", "Importe", "Motivo de exclusion"],
               [10, 8, 12, 55, 16, 50])
    r = 2
    for x in exc1 + exc2:
        _fila(ws, e, r, [x["hoja"], x["fila"], x["fecha"], x["conc"], x["imp"], x["motivo"]], (5,))
        r += 1
    if r > 2:
        _total(ws, e, r, 4, 5)

    ws = _hoja(wb, e, "Match exacto",
               ["Fila L", "Fecha L", "Concepto L", "Importe", "Fila E", "Fecha E", "Concepto E"],
               [8, 12, 52, 16, 8, 12, 38])
    r = 2
    for a, b in res["pares"]:
        _fila(ws, e, r, [a["fila"], a["fecha"], a["conc"], a["imp"],
                         b["fila"], b["fecha"], b["conc"]], (4,))
        r += 1
    _total(ws, e, r, 3, 4)

    ws = _hoja(wb, e, "Dif centavos",
               ["Fila L", "Fecha L", "Concepto L", "Importe L",
                "Fila E", "Fecha E", "Concepto E", "Importe E", "Diferencia"],
               [8, 12, 48, 16, 8, 12, 34, 16, 13])
    r = 2
    for a, b, _d in res["centavos"]:
        _fila(ws, e, r, [a["fila"], a["fecha"], a["conc"], a["imp"],
                         b["fila"], b["fecha"], b["conc"], b["imp"],
                         "=D%d-H%d" % (r, r)], (4, 8, 9))
        r += 1

    ws = _hoja(wb, e, "Combinaciones",
               ["Grupo", "Direccion", "Confianza", "Lado", "Fila", "Fecha",
                "Concepto", "Importe", "Control grupo"],
               [7, 21, 11, 7, 8, 12, 50, 16, 15])
    r, g = 2, 0
    for direccion, resx, lado_t, lado_c in (("1 libro = N extracto", res["resA"], "L", "E"),
                                            ("1 extracto = N libro", res["resB"], "E", "L")):
        for t, combo in resx:
            g += 1
            conf = confianza(t, combo)
            r0 = r
            _fila(ws, e, r, [g, direccion, conf, lado_t, t["fila"], t["fecha"],
                             t["conc"], t["imp"], ""], (8,))
            for cix in range(1, 10):
                ws.cell(r, cix).fill = e[conf]
            ws.cell(r, 7).font = e["bold"]
            ws.cell(r, 8).font = e["bold"]
            r += 1
            for c_ in combo:
                _fila(ws, e, r, [g, "", "", lado_c, c_["fila"], c_["fecha"],
                                 c_["conc"], c_["imp"], ""], (8,))
                r += 1
            cc = ws.cell(r0, 9, "=H%d-SUM(H%d:H%d)" % (r0, r0 + 1, r - 1))
            cc.number_format = NUM
            cc.font = e["bold"]
            cc.fill = e[conf]
            cc.border = e["thin"]

    for nombre, lista, anchos in (("Pendientes libro", res["rem1f"], [8, 12, 60, 18]),
                                  ("Pendientes extracto", res["rem2f"], [8, 12, 45, 18])):
        ws = _hoja(wb, e, nombre, ["Fila", "Fecha", "Concepto", "Importe"], anchos)
        r = 2
        for x in sorted(lista, key=lambda z: z["fila"]):
            _fila(ws, e, r, [x["fila"], x["fecha"], x["conc"], x["imp"]], (4,))
            r += 1
        _total(ws, e, r, 3, 4)

    wb.save(salida)


# ----------------------------- main -----------------------------

def main(argv=None):
    p = argparse.ArgumentParser(
        description="Conciliacion bancaria automatica. Nada se descarta en silencio: "
                    "toda fila excluida figura en la hoja Excluidos con su motivo.",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter)
    p.add_argument("archivo", help="Archivo .xlsx de entrada")
    p.add_argument("-o", "--salida", default="conciliacion.xlsx", help="Archivo .xlsx de salida")

    p.add_argument("--inspeccionar", action="store_true",
                   help="Solo listar los colores presentes en cada hoja y salir. "
                        "Usalo para averiguar que pasarle a --excluir-color-tema/rgb")

    p.add_argument("--hoja1", default="Hoja1", help="Hoja del libro contable")
    p.add_argument("--col1", default="C", help="Columna de importes del libro")
    p.add_argument("--fecha1", default="A", help="Columna de fecha del libro")
    p.add_argument("--conc1", default="B", help="Columna de concepto del libro")
    p.add_argument("--desde1", type=int, default=7, help="Primera fila de datos del libro")

    p.add_argument("--hoja2", default="Hoja2", help="Hoja del extracto bancario")
    p.add_argument("--col2", default="G", help="Columna de importes del extracto")
    p.add_argument("--fecha2", default="A", help="Columna de fecha del extracto")
    p.add_argument("--conc2", default="C", help="Columna de concepto del extracto")
    p.add_argument("--desde2", type=int, default=4, help="Primera fila de datos del extracto")

    p.add_argument("--hasta-fase", choices=["1", "2a", "2b"], default="2b",
                   help="Hasta que fase correr: 1 = solo exactos, 2a = + centavos, "
                        "2b = + combinaciones")
    p.add_argument("--tolerancia", type=float, default=1.0,
                   help="Diferencia maxima en pesos para la fase de centavos")
    p.add_argument("--ventana-dias", type=int, default=4,
                   help="Ventana de fechas para buscar combinaciones")
    p.add_argument("--max-items", type=int, default=10,
                   help="Maxima cantidad de movimientos por combinacion")
    p.add_argument("--presupuesto-nodos", type=int, default=400000,
                   help="Tope de nodos por busqueda de combinacion (evita que explote)")

    p.add_argument("--excluir-filas1", default="",
                   help="Filas del libro a excluir a mano, ej: 394,420,460-461")
    p.add_argument("--excluir-filas2", default="",
                   help="Filas del extracto a excluir a mano, ej: 466")
    p.add_argument("--excluir-color-tema", default="",
                   help="Colores de tema a excluir en ambas hojas, separados por coma, ej: 6")
    p.add_argument("--excluir-color-rgb", default="",
                   help="Colores RGB a excluir en ambas hojas, ej: FFFFFF00")
    p.add_argument("--excluir-concepto", action="append", default=[],
                   metavar="TEXTO",
                   help="Concepto a excluir (repetible, admite comas en el texto). "
                        "Coincidencia EXACTA del concepto completo, no parcial")
    p.add_argument("--incluir-ceros", action="store_true",
                   help="Conciliar tambien movimientos de importe 0 (por defecto se excluyen)")

    args = p.parse_args(argv)

    # Cargar los workbooks UNA sola vez (valores y formato).
    wb_val = openpyxl.load_workbook(args.archivo, data_only=True)
    wb_fmt = openpyxl.load_workbook(args.archivo)
    for h in (args.hoja1, args.hoja2):
        if h not in wb_val.sheetnames:
            sys.exit("La hoja '%s' no existe en %s. Hojas: %s"
                     % (h, args.archivo, wb_val.sheetnames))

    if args.inspeccionar:
        inspeccionar(wb_fmt[args.hoja1], wb_val[args.hoja1], args.hoja1,
                     args.col1, args.fecha1, args.conc1, args.desde1)
        print()
        inspeccionar(wb_fmt[args.hoja2], wb_val[args.hoja2], args.hoja2,
                     args.col2, args.fecha2, args.conc2, args.desde2)
        return 0

    excluir_temas = {int(x.strip()) for x in args.excluir_color_tema.split(",") if x.strip()}
    excluir_rgb = {x.strip().upper() for x in args.excluir_color_rgb.split(",") if x.strip()}
    excluir_conceptos = [s for s in (c.strip() for c in args.excluir_concepto) if s]

    lado1, exc1 = cargar_movimientos(
        wb_val[args.hoja1], wb_fmt[args.hoja1], args.hoja1,
        args.col1, args.fecha1, args.conc1, args.desde1,
        parsear_filas(args.excluir_filas1), excluir_temas, excluir_rgb,
        excluir_conceptos, args.incluir_ceros)
    lado2, exc2 = cargar_movimientos(
        wb_val[args.hoja2], wb_fmt[args.hoja2], args.hoja2,
        args.col2, args.fecha2, args.conc2, args.desde2,
        parsear_filas(args.excluir_filas2), excluir_temas, excluir_rgb,
        excluir_conceptos, args.incluir_ceros)

    print("Libro:    %d movimientos conciliables, $%s"
          % (len(lado1), format(sum(x["imp"] for x in lado1), ",.2f")))
    print("Extracto: %d movimientos conciliables, $%s"
          % (len(lado2), format(sum(x["imp"] for x in lado2), ",.2f")))
    if exc1 or exc2:
        print("Excluidas %d filas por $%s:"
              % (len(exc1) + len(exc2),
                 format(sum(x["imp"] for x in exc1 + exc2), ",.2f")))
        for x in exc1 + exc2:
            print("   %s f%-5d $%16s  %s" % (x["hoja"], x["fila"],
                                             format(x["imp"], ",.2f"), x["motivo"]))

    res = conciliar(lado1, lado2, args.tolerancia, args.ventana_dias,
                    args.max_items, args.presupuesto_nodos, args.hasta_fase)

    print("Fase 1:  %d pares exactos, $%s"
          % (len(res["pares"]), format(sum(a["imp"] for a, _ in res["pares"]), ",.2f")))
    if args.hasta_fase in ("2a", "2b"):
        print("Fase 2A: %d pares por centavos" % len(res["centavos"]))
    if args.hasta_fase == "2b":
        print("Fase 2B: %d grupos (1 libro = N extracto) + %d grupos (1 extracto = N libro)"
              % (len(res["resA"]), len(res["resB"])))
    print("Pendientes: libro %d ($%s), extracto %d ($%s)"
          % (len(res["rem1f"]), format(sum(x["imp"] for x in res["rem1f"]), ",.2f"),
             len(res["rem2f"]), format(sum(x["imp"] for x in res["rem2f"]), ",.2f")))

    errores = verificar_invariantes(lado1, lado2, res)
    if errores:
        for err in errores:
            print("ERROR INTERNO: %s" % err, file=sys.stderr)
        sys.exit("La conciliacion tiene inconsistencias internas. No se genero el Excel.")

    encabezado = "%s | %s!%s (libro) vs %s!%s (extracto) | hasta fase %s" % (
        args.archivo, args.hoja1, args.col1, args.hoja2, args.col2, args.hasta_fase)
    opciones = [
        "REGLAS DE EXCLUSION APLICADAS (todo lo excluido figura en la hoja Excluidos):",
        "  Filas a mano: libro [%s]  extracto [%s]" % (args.excluir_filas1 or "-",
                                                       args.excluir_filas2 or "-"),
        "  Colores de tema: %s" % (args.excluir_color_tema or "ninguno"),
        "  Colores RGB: %s" % (args.excluir_color_rgb or "ninguno"),
        "  Conceptos (coincidencia EXACTA, no parcial): %s"
        % ("; ".join(excluir_conceptos) or "ninguno"),
        "  Filas sin fecha ni concepto: siempre (totales de la planilla)",
        "  Importes cero: %s" % ("incluidos" if args.incluir_ceros else "excluidos"),
        "",
        "Confianza de combinaciones: ALTA = fechas a 1 dia o menos; "
        "MEDIA = hasta 3 dias y 4 items o menos; BAJA = revisar a mano.",
        "Las combinaciones son exactas al centavo pero pueden ser coincidencia "
        "numerica. Revisar siempre las BAJA antes de darlas por buenas.",
    ]
    generar_excel(args.salida, encabezado, opciones, lado1, lado2, exc1, exc2, res)
    print("Generado: %s" % args.salida)
    return 0


if __name__ == "__main__":
    sys.exit(main())
