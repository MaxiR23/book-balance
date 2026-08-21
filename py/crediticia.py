#!/usr/bin/env python3
# INFO: Conciliacion crediticia por numero de lote: resumenes docx del banco
# (Visa/Mastercard/...) contra el Excel de ventas. Importa de conciliar.py
# sin modificarlo; parser docx en stdlib pura (zipfile + xml.etree).
# PASO A PASO:
# 1. parsear_resumen(): lee las tablas del docx -> renglones de liquidacion.
# 2. cargar_ventas(): lee el xlsx de ventas (centavos enteros).
# 3. conciliar_crediticia(): una fila por lote+tarjeta (subset_exacto) y
#    una POR VENTA pendiente; observaciones por reglas deterministas.
# 4. verificar_invariantes(): incluye el cruce contra el TOTAL PRESENTADO
#    impreso en el propio resumen; si algo no cierra, no hay Excel.
# 5. generar_excel(): tres hojas con autofiltro y totales SUBTOTAL.
"""
Conciliacion crediticia automatica (tarjetas de credito).

Cruza los resumenes de liquidacion del banco (docx, uno por tarjeta) contra
la planilla de ventas con tarjeta (xlsx), usando el numero de LOTE como clave:

  1. Parsea cada resumen docx y extrae, por lote: tarjeta, liquidacion,
     fechas, cantidad de ventas y monto presentado. Tambien contracargos.
  2. Agrupa las ventas del xlsx por lote.
  3. Por cada lote y tarjeta busca la combinacion EXACTA de ventas del
     Excel que suma lo presentado (reutiliza subset_exacto de conciliar.py).
     Un lote repartido entre dos tarjetas queda en dos filas separadas.
  4. Las ventas que ninguna tarjeta liquido quedan como PENDIENTES, una
     fila por venta, conservando fecha, lote y descripcion.

PRINCIPIO DE DISENO (el mismo de conciliar.py): nada se descarta en
silencio y ningun peso puede evaporarse. verificar_invariantes() controla
que cada venta termine en exactamente un lugar y que las sumas cierren,
incluso contra el "TOTAL PRESENTADO" impreso en el propio resumen.

Uso basico:
    python crediticia.py ventas.xlsx Visa_Julio.docx Mastercard_Julio.docx

La tarjeta de cada resumen se deduce del nombre del archivo (visa, master,
cabal, naranja, amex, maestro). Si el nombre no la dice, indicarla a mano
en el mismo orden que los archivos:
    python crediticia.py ventas.xlsx res1.docx res2.docx --tarjetas Visa,Mastercard

Ver todas las opciones:
    python crediticia.py -h

Requiere: openpyxl (pip install openpyxl). Los docx se leen con la
biblioteca estandar (zipfile + xml.etree), sin dependencias extra.

Este modulo importa de conciliar.py y NO lo modifica: los tests de la
bancaria siguen valiendo tal cual.
"""

import argparse
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from statistics import median

try:
    import openpyxl
except ImportError:
    sys.exit("Falta openpyxl. Instalar con: pip install openpyxl")

import conciliar as C

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W}

RE_MONTO = re.compile(r"^\$?\s*(-)?\s*([\d\.]+,\d{2})$")
RE_ETIQUETA = re.compile(r"Arancel|Serv\.Costos|Deduc\.Impositivas")
RE_PIE = re.compile(r"SE ACREDITO EN|DESGLOSE DE DESCUENTOS")
RE_TOTAL_DECLARADO = re.compile(
    r"TOTAL\s+PRESENTADO\s+\$\D{0,80}?(-?\s*[\d\.]+,\d{2})")
RE_TOKEN = re.compile(
    r"(FECHA DE PAGO (\d{2}/\d{2}))"
    r"|(Fecha de presentaci[o\u00f3]n (\d{2}/\d{2}))"
    r"|(Liq\. N[\u00b0o] (\d+) - Lote N[\u00b0o] (\d+))"
    r"|(Liq\. N[\u00b0o] (\d+) (\d+) Contracargos? en (\d+) pagos?)"
    r"|((\d+) Ventas? en (\d+) pagos?)")

MARCAS = (("visa", "Visa"), ("master", "Mastercard"), ("maestro", "Maestro"),
          ("cabal", "Cabal"), ("naranja", "Naranja"), ("amex", "Amex"),
          ("american", "Amex"))


# ----------------------------- utilidades -----------------------------

def parsear_monto(texto):
    """'$ 1.234,56' -> 123456 centavos (int). Devuelve None si no es monto."""
    m = RE_MONTO.match(texto.strip())
    if not m:
        return None
    v = int(m.group(2).replace(".", "").replace(",", ""))
    return -v if m.group(1) else v


def detectar_tarjeta(nombre_archivo):
    """Marca de tarjeta a partir del nombre del archivo, o el nombre pelado."""
    bajo = nombre_archivo.lower()
    for clave, marca in MARCAS:
        if clave in bajo:
            return marca
    pelado = re.sub(r"\.[^.]+$", "", nombre_archivo)
    return pelado or nombre_archivo


# ----------------------------- parser del resumen docx -----------------------------

def _celdas_tabla(tbl):
    """Celdas no vacias de una tabla como (columna_real, texto), en orden.

    La columna real acumula gridSpan, porque en estos resumenes las celdas
    combinadas corren de lugar a las siguientes.
    """
    celdas = []
    for tr in tbl.findall("w:tr", NS):
        col = 0
        for tc in tr.findall("w:tc", NS):
            span = tc.find("w:tcPr/w:gridSpan", NS)
            span = int(span.get("{%s}val" % W)) if span is not None else 1
            texto = " ".join(t.text or "" for t in tc.iter("{%s}t" % W))
            texto = re.sub(r"\s+", " ", texto).strip()
            if texto:
                celdas.append((col, texto))
            col += span
    return celdas


def _columna_montos(celdas):
    """Columna del 'monto presentado' en una tabla, o None si no se deduce.

    Regla: es la columna anterior a la de etiquetas de descuentos (Arancel,
    Serv.Costos, Deduc.Impositivas). Si la tabla no trae etiquetas (paginas
    de continuacion), es la primera columna con montos a la derecha de la
    narrativa.
    """
    etiquetas = [c for c, t in celdas if RE_ETIQUETA.search(t)]
    if etiquetas:
        return min(etiquetas) - 1
    narrativa = [c for c, t in celdas if RE_TOKEN.search(t) or "Total del d" in t]
    montos = [c for c, t in celdas if parsear_monto(t) is not None]
    if not (narrativa and montos):
        return None
    a_la_derecha = [c for c in montos if c > max(narrativa)]
    return min(a_la_derecha) if a_la_derecha else None


def parsear_resumen(datos, tarjeta):
    """Extrae las liquidaciones de un resumen docx (bytes).

    Devuelve (entradas, total_declarado_cents | None). Cada entrada:
      tarjeta, lote (int, None en contracargos), liq, tipo ('Venta' o
      'Contracargo'), fecha_pago, fecha_pres (texto dd/mm), ventas, plan,
      monto (centavos).

    Los montos se asignan a las entradas por orden de aparicion (FIFO): en
    el resumen, cada monto presentado aparece despues de su renglon de
    lote. El monto de 'Total del dia' llega cuando ya no hay entradas
    esperando y se ignora; el total general del resumen se devuelve aparte
    para que verificar_invariantes() lo controle.
    """
    xml = zipfile.ZipFile(_como_stream(datos)).read("word/document.xml")
    raiz = ET.fromstring(xml)

    entradas, esperando = [], []
    fecha_pago = fecha_pres = None
    for tbl in raiz.iter("{%s}tbl" % W):
        celdas = _celdas_tabla(tbl)
        corte = next((i for i, (c, t) in enumerate(celdas) if RE_PIE.search(t)),
                     len(celdas))
        celdas = celdas[:corte]
        col_montos = _columna_montos(celdas)
        if col_montos is None:
            continue
        for col, texto in celdas:
            if col == col_montos:
                monto = parsear_monto(texto)
                if monto is not None:
                    if esperando:
                        esperando.pop(0)["monto"] = monto
                    continue
            if col < col_montos:
                for m in RE_TOKEN.finditer(texto):
                    if m.group(1):
                        fecha_pago = m.group(2)
                    elif m.group(3):
                        fecha_pres = m.group(4)
                    elif m.group(5):
                        e = {"tarjeta": tarjeta, "lote": int(m.group(7)),
                             "liq": m.group(6), "tipo": "Venta",
                             "fecha_pago": fecha_pago, "fecha_pres": fecha_pres,
                             "ventas": None, "plan": None, "monto": None}
                        entradas.append(e)
                        esperando.append(e)
                    elif m.group(8):
                        e = {"tarjeta": tarjeta, "lote": None,
                             "liq": m.group(9), "tipo": "Contracargo",
                             "fecha_pago": fecha_pago, "fecha_pres": fecha_pres,
                             "ventas": int(m.group(10)),
                             "plan": "%s pago/s" % m.group(11), "monto": None}
                        entradas.append(e)
                        esperando.append(e)
                    elif m.group(12):
                        if entradas and entradas[-1]["ventas"] is None:
                            entradas[-1]["ventas"] = int(m.group(13))
                            entradas[-1]["plan"] = "%s pago/s" % m.group(14)

    texto_plano = re.sub(r"<[^>]+>", " ", xml.decode("utf-8", "ignore"))
    texto_plano = re.sub(r"\s+", " ", texto_plano)
    m = RE_TOTAL_DECLARADO.search(texto_plano)
    declarado = parsear_monto("$ " + m.group(1).replace(" ", "")) if m else None
    return entradas, declarado


def _como_stream(datos):
    if isinstance(datos, (bytes, bytearray)):
        import io
        return io.BytesIO(datos)
    return datos


# ----------------------------- carga de ventas (xlsx) -----------------------------

def cargar_ventas(datos, hoja=None, col_fecha="A", col_desc="B", col_lote="C",
                  col_importe="D", fila_desde=None):
    """Ventas del Excel como lista de dicts: fila, fecha, desc, lote, imp (cents).

    Si fila_desde es None, los datos empiezan despues de la primera fila
    que contenga la palabra LOTE (el encabezado de la planilla).
    """
    from openpyxl.utils import column_index_from_string

    wb = openpyxl.load_workbook(_como_stream(datos), data_only=True,
                                read_only=True)
    ws = wb[hoja] if hoja else wb.active
    ci = {k: column_index_from_string(v) for k, v in
          (("fecha", col_fecha), ("desc", col_desc),
           ("lote", col_lote), ("imp", col_importe))}

    ventas = []
    encabezado_visto = fila_desde is not None
    for r, fila in enumerate(ws.iter_rows(values_only=True), 1):
        if fila_desde is not None and r < fila_desde:
            continue
        if not encabezado_visto:
            if any("LOTE" in str(v).strip().upper()
                   for v in fila if v is not None):
                encabezado_visto = True
            continue
        lote = fila[ci["lote"] - 1] if len(fila) >= ci["lote"] else None
        imp = fila[ci["imp"] - 1] if len(fila) >= ci["imp"] else None
        if lote is None or not isinstance(imp, (int, float)) \
                or isinstance(imp, bool):
            continue
        fecha = fila[ci["fecha"] - 1] if len(fila) >= ci["fecha"] else None
        desc = fila[ci["desc"] - 1] if len(fila) >= ci["desc"] else None
        ventas.append({"fila": r, "fecha": C.parsear_fecha(fecha),
                       "desc": str(desc).strip() if desc is not None else "",
                       "lote": int(lote), "imp": C.a_centavos(float(imp))})
    wb.close()
    return ventas


# ----------------------------- conciliacion -----------------------------

def _emparejar(disponibles, objetivo, cantidad, max_items, presupuesto):
    """Indices de las ventas disponibles que suman exacto el objetivo, o None.

    subset_exacto exige grupos de 2 o mas, asi que la venta unica exacta se
    prueba primero (preferida ademas cuando el resumen dice '1 Venta').
    """
    if objetivo <= 0:
        return None
    unicas = [i for i, v in enumerate(disponibles) if v["imp"] == objetivo]
    if unicas and cantidad in (None, 1):
        return [unicas[0]]
    candidatos = sorted(
        ((v["imp"], i) for i, v in enumerate(disponibles) if 0 < v["imp"] <= objetivo),
        key=lambda x: -x[0])
    combo = C.subset_exacto(objetivo, candidatos, max_items, presupuesto)
    if combo is not None:
        return combo
    return [unicas[0]] if unicas else None


def conciliar_crediticia(ventas, entradas, max_items=12, presupuesto=400000,
                         factor_atipico=5):
    """Cruza ventas del Excel contra entradas de los resumenes, por lote.

    Devuelve un dict con:
      filas: una por lote+tarjeta conciliado, y una POR VENTA pendiente.
      contracargos: entradas tipo Contracargo.
      notas: observaciones generales deducidas por reglas (sin magia).
    """
    contracargos = [e for e in entradas if e["tipo"] == "Contracargo"]
    liquidado = defaultdict(lambda: defaultdict(
        lambda: {"monto": 0, "ventas": 0}))
    for e in entradas:
        if e["tipo"] != "Venta":
            continue
        agr = liquidado[e["lote"]][e["tarjeta"]]
        agr["monto"] += e["monto"] or 0
        agr["ventas"] += e["ventas"] or 0

    ventas_por_lote = defaultdict(list)
    for v in ventas:
        ventas_por_lote[v["lote"]].append(v)

    mediana_venta = median(v["imp"] for v in ventas) if ventas else 0
    umbral_atipico = mediana_venta * factor_atipico

    filas = []
    lotes = sorted(set(liquidado) | set(ventas_por_lote))
    for lote in lotes:
        disponibles = list(ventas_por_lote.get(lote, []))
        tarjetas = liquidado.get(lote, {})
        # menos ventas primero: la asignacion mas restringida se resuelve antes
        for tj in sorted(tarjetas, key=lambda t: (tarjetas[t]["ventas"], t)):
            agr = tarjetas[tj]
            combo = _emparejar(disponibles, agr["monto"], agr["ventas"],
                               max_items, presupuesto)
            if disponibles and combo is not None:
                asignadas = [disponibles[i] for i in combo]
                for i in sorted(combo, reverse=True):
                    disponibles.pop(i)
                filas.append({"lote": lote, "tarjeta": tj, "fecha": None,
                              "cant_excel": len(asignadas),
                              "excel": sum(v["imp"] for v in asignadas),
                              "cant_resumen": agr["ventas"],
                              "presentado": agr["monto"], "estado": "OK",
                              "obs": ""})
            elif not ventas_por_lote.get(lote):
                filas.append({"lote": lote, "tarjeta": tj, "fecha": None,
                              "cant_excel": None, "excel": None,
                              "cant_resumen": agr["ventas"],
                              "presentado": agr["monto"],
                              "estado": "SOLO EN RESUMEN",
                              "obs": "Lote liquidado por el banco sin "
                                     "registro en el Excel"})
            else:
                filas.append({"lote": lote, "tarjeta": tj, "fecha": None,
                              "cant_excel": None, "excel": None,
                              "cant_resumen": agr["ventas"],
                              "presentado": agr["monto"],
                              "estado": "DIFERENCIA",
                              "obs": "Ninguna combinacion de ventas del "
                                     "Excel suma lo presentado"})
        for v in disponibles:  # pendientes: una fila por venta
            obs = "Sin liquidar en este periodo; verificar en el resumen "\
                  "del mes siguiente"
            if v["desc"]:
                obs = v["desc"] + " - " + obs
            if umbral_atipico and v["imp"] > umbral_atipico:
                obs += ". MONTO ATIPICO para este Excel: confirmar que sea "\
                       "una venta con tarjeta y no otro medio de pago"
            filas.append({"lote": lote, "tarjeta": "Sin identificar",
                          "fecha": v["fecha"], "cant_excel": 1,
                          "excel": v["imp"], "cant_resumen": None,
                          "presentado": None, "estado": "PENDIENTE",
                          "obs": obs})

    return {"filas": filas, "contracargos": contracargos,
            "notas": _notas(filas, contracargos)}


def _notas(filas, contracargos):
    """Observaciones generales por reglas deterministas."""
    notas = []
    por_lote = defaultdict(set)
    for f in filas:
        if f["estado"] == "OK":
            por_lote[f["lote"]].add(f["tarjeta"])
    compartidos = sorted(l for l, ts in por_lote.items() if len(ts) > 1)
    if compartidos:
        notas.append(
            "Lotes repartidos entre dos tarjetas (una fila por tarjeta): %s. "
            "La separacion busca la combinacion exacta de ventas del Excel "
            "que suma lo presentado por cada una."
            % ", ".join(str(l) for l in compartidos))

    huerfanos = [f for f in filas if f["estado"] == "SOLO EN RESUMEN"]
    usados = set()
    for f in huerfanos:
        pareja = next((c for c in contracargos
                       if id(c) not in usados and c["monto"] is not None
                       and -c["monto"] == f["presentado"]), None)
        if pareja is not None:
            usados.add(id(pareja))
            f["obs"] += ". Se compensa con el contracargo de la Liq. %s "\
                        "(pago %s): efecto neto cero" \
                        % (pareja["liq"], pareja["fecha_pago"] or "?")
            notas.append(
                "Lote %s (solo en resumen, %s) se anula con el contracargo "
                "de %s de la Liq. %s: venta revertida por el banco."
                % (f["lote"], _pesos(f["presentado"]),
                   _pesos(pareja["monto"]), pareja["liq"]))

    pendientes = [f for f in filas if f["estado"] == "PENDIENTE"]
    if pendientes:
        notas.append(
            "%d ventas pendientes por %s, listadas una por una con su fecha "
            "y lote. Suelen ser presentaciones de fin de mes que liquidan "
            "en el resumen siguiente: guardar este archivo para cruzarlas."
            % (len(pendientes), _pesos(sum(f["excel"] for f in pendientes))))
    atipicos = [f for f in pendientes if "MONTO ATIPICO" in f["obs"]]
    for f in atipicos:
        notas.append(
            "Venta pendiente atipica en lote %s por %s (muy por encima de "
            "las ventas habituales del Excel): confirmar el medio de pago."
            % (f["lote"], _pesos(f["excel"])))
    if contracargos:
        notas.append("Contracargos en los resumenes: %s." % "; ".join(
            "Liq. %s por %s (pago %s)" % (c["liq"], _pesos(c["monto"]),
                                          c["fecha_pago"] or "?")
            for c in contracargos))
    return notas


def _pesos(cents):
    if cents is None:
        return "$ ?"
    signo = "-" if cents < 0 else ""
    entero, dec = divmod(abs(cents), 100)
    return "%s$ %s,%02d" % (signo, format(entero, ",").replace(",", "."), dec)


# ----------------------------- invariantes -----------------------------

def verificar_invariantes(ventas, entradas, resultado, declarados=()):
    """Controles que deben cumplirse siempre. Lista de errores (vacia = ok).

    declarados: pares (tarjeta, total_cents) leidos del propio resumen
    ('TOTAL PRESENTADO $'), para controlar el parser contra el documento.
    """
    errores = []
    filas = resultado["filas"]

    total_ventas = sum(v["imp"] for v in ventas)
    total_filas_excel = sum(f["excel"] or 0 for f in filas)
    if total_ventas != total_filas_excel:
        errores.append("El total del Excel (%s) no coincide con lo repartido "
                       "en las filas (%s)" % (_pesos(total_ventas),
                                              _pesos(total_filas_excel)))

    cant_ventas = len(ventas)
    cant_repartida = sum(f["cant_excel"] or 0 for f in filas)
    if cant_ventas != cant_repartida:
        errores.append("Hay %d ventas en el Excel pero las filas reparten %d:"
                       " alguna venta se perdio o se conto dos veces"
                       % (cant_ventas, cant_repartida))

    total_entradas = sum(e["monto"] or 0 for e in entradas
                         if e["tipo"] == "Venta")
    total_presentado = sum(f["presentado"] or 0 for f in filas)
    if total_entradas != total_presentado:
        errores.append("Lo presentado en los resumenes (%s) no coincide con "
                       "las filas (%s)" % (_pesos(total_entradas),
                                           _pesos(total_presentado)))

    sin_monto = [e for e in entradas if e["monto"] is None]
    if sin_monto:
        errores.append("%d renglones del resumen quedaron sin monto asignado "
                       "(lotes %s): revisar el formato del docx"
                       % (len(sin_monto),
                          ", ".join(str(e["lote"]) for e in sin_monto)))

    for tarjeta, declarado in declarados:
        if declarado is None:
            continue
        parseado = sum(e["monto"] or 0 for e in entradas
                       if e["tarjeta"] == tarjeta)
        if parseado != declarado:
            errores.append(
                "%s: el resumen declara TOTAL PRESENTADO %s pero el parser "
                "sumo %s" % (tarjeta, _pesos(declarado), _pesos(parseado)))

    for f in filas:
        if f["estado"] == "OK" and f["excel"] != f["presentado"]:
            errores.append("Fila OK del lote %s (%s) con montos distintos"
                           % (f["lote"], f["tarjeta"]))
    return errores


# ----------------------------- salida excel -----------------------------

HOJA_CONC = "Conciliacion"


def generar_excel(salida, titulo, ventas, entradas, resultado):
    """Excel de tres hojas: Conciliacion (con autofiltro y totales SUBTOTAL
    que respetan el filtro), Detalle resumenes y Resumen con las notas."""
    filas = resultado["filas"]
    contracargos = resultado["contracargos"]
    e = C._estilos()
    rellenos = {"OK": e["ALTA"], "PENDIENTE": e["MEDIA"],
                "DIFERENCIA": e["BAJA"], "SOLO EN RESUMEN": e["BAJA"]}

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    ws = C._hoja(wb, e, HOJA_CONC,
                 ["Lote", "Tarjeta", "Fecha venta", "Ventas Excel",
                  "Importe Excel", "Ventas Resumen", "Presentado Resumen",
                  "Diferencia", "Estado", "Observacion"],
                 [7, 15, 12, 12, 15, 14, 17, 15, 16, 55])
    r = 2
    for f in filas:
        C._fila(ws, e, r,
                [f["lote"], f["tarjeta"], f["fecha"], f["cant_excel"],
                 _opc(f["excel"]), f["cant_resumen"], _opc(f["presentado"]),
                 "=IFERROR(E%d,0)-IFERROR(G%d,0)" % (r, r),
                 f["estado"], f["obs"]],
                numcols=(5, 7, 8))
        ws.cell(r, 3).number_format = "DD/MM/YYYY"
        ws.cell(r, 9).fill = rellenos[f["estado"]]
        ws.cell(r, 9).font = e["bold"]
        r += 1
    ultima = r - 1
    ws.auto_filter.ref = "A1:J%d" % ultima
    r += 1
    ws.cell(r, 1, "TOTALES (segun el filtro aplicado)").font = e["bold"]
    for col in (4, 5, 6, 7, 8):
        letra = openpyxl.utils.get_column_letter(col)
        c = ws.cell(r, col, "=SUBTOTAL(109,%s2:%s%d)" % (letra, letra, ultima))
        c.font = e["bold"]
        c.border = e["thin"]
        if col in (5, 7, 8):
            c.number_format = C.NUM
    fila_totales = r

    ws2 = C._hoja(wb, e, "Detalle resumenes",
                  ["Tarjeta", "Lote", "Tipo", "Liq. N", "Fecha present.",
                   "Fecha pago", "Ventas", "Plan", "Monto presentado"],
                  [13, 7, 13, 11, 14, 11, 8, 10, 17])
    r = 2
    for x in sorted(entradas, key=lambda x: (x["tarjeta"],
                                             x["lote"] if x["lote"] is not None
                                             else 10 ** 9)):
        C._fila(ws2, e, r,
                [x["tarjeta"], x["lote"], x["tipo"], x["liq"],
                 x["fecha_pres"], x["fecha_pago"], x["ventas"], x["plan"],
                 _opc(x["monto"])], numcols=(9,))
        r += 1
    ws2.auto_filter.ref = "A1:I%d" % (r - 1)
    ws2.cell(r + 1, 8, "TOTAL (segun filtro)").font = e["bold"]
    c = ws2.cell(r + 1, 9, "=SUBTOTAL(109,I2:I%d)" % (r - 1))
    c.font = e["bold"]
    c.number_format = C.NUM

    ws3 = wb.create_sheet("Resumen")
    ws3.column_dimensions["A"].width = 100
    ws3.column_dimensions["B"].width = 18
    ws3.cell(1, 1, titulo).font = e["tit"]

    def linea(r, texto, formula=None, num=False):
        ws3.cell(r, 1, texto).font = e["std"]
        if formula is not None:
            c = ws3.cell(r, 2, formula)
            c.font = e["std"]
            if num:
                c.number_format = C.NUM

    ref = "'%s'!" % HOJA_CONC
    linea(3, "Total registrado en el Excel de ventas",
          "=SUM(%sE2:E%d)" % (ref, ultima), True)
    linea(4, "Total presentado en los resumenes",
          "=SUM(%sG2:G%d)" % (ref, ultima), True)
    linea(5, "Diferencia global", "=B3-B4", True)
    linea(7, "Filas OK (lote y tarjeta conciliados)",
          '=COUNTIF(%sI2:I%d,"OK")' % (ref, ultima))
    linea(8, "Filas con diferencia",
          '=COUNTIF(%sI2:I%d,"DIFERENCIA")' % (ref, ultima))
    linea(9, "Ventas pendientes (una fila por venta)",
          '=COUNTIF(%sI2:I%d,"PENDIENTE")' % (ref, ultima))
    linea(10, "Monto pendiente",
          '=SUMIF(%sI2:I%d,"PENDIENTE",%sE2:E%d)' % (ref, ultima, ref, ultima),
          True)
    linea(11, "Filas solo en resumen",
          '=COUNTIF(%sI2:I%d,"SOLO EN RESUMEN")' % (ref, ultima))
    ws3.cell(13, 1, "Observaciones").font = e["bold"]
    r = 14
    for nota in resultado["notas"]:
        linea(r, "- " + nota)
        r += 1
    r += 1
    linea(r, "Las dos primeras hojas tienen autofiltro: al filtrar por "
             "Tarjeta, Estado o Lote, los TOTALES se recalculan solos.")

    wb.save(salida)
    return fila_totales


def _opc(cents):
    return cents / 100 if cents is not None else None


# ----------------------------- main -----------------------------

def main(argv=None):
    p = argparse.ArgumentParser(
        description="Conciliacion crediticia: resumenes docx del banco "
                    "contra el Excel de ventas, por numero de lote.")
    p.add_argument("ventas", help="Excel (.xlsx) con las ventas con tarjeta")
    p.add_argument("resumenes", nargs="+",
                   help="Resumenes de liquidacion (.docx), uno por tarjeta")
    p.add_argument("--tarjetas",
                   help="Nombres de tarjeta separados por coma, en el mismo "
                        "orden que los archivos (si el nombre del archivo "
                        "no dice la marca)")
    p.add_argument("--salida", default="conciliacion_crediticia.xlsx")
    p.add_argument("--titulo", default="CONCILIACION CREDITICIA")
    p.add_argument("--hoja", help="Hoja del Excel de ventas (default: activa)")
    p.add_argument("--col-fecha", default="A")
    p.add_argument("--col-desc", default="B")
    p.add_argument("--col-lote", default="C")
    p.add_argument("--col-importe", default="D")
    p.add_argument("--desde", type=int,
                   help="Primera fila de datos (default: despues del "
                        "encabezado que dice LOTE)")
    p.add_argument("--max-items", type=int, default=12)
    p.add_argument("--presupuesto", type=int, default=400000)
    a = p.parse_args(argv)

    nombres = ([t.strip() for t in a.tarjetas.split(",")]
               if a.tarjetas else None)
    if nombres and len(nombres) != len(a.resumenes):
        sys.exit("--tarjetas tiene %d nombres pero hay %d resumenes"
                 % (len(nombres), len(a.resumenes)))

    entradas, declarados = [], []
    for i, ruta in enumerate(a.resumenes):
        tarjeta = nombres[i] if nombres else detectar_tarjeta(
            ruta.replace("\\", "/").rsplit("/", 1)[-1])
        with open(ruta, "rb") as fh:
            parte, declarado = parsear_resumen(fh.read(), tarjeta)
        entradas.extend(parte)
        declarados.append((tarjeta, declarado))
        print("%-12s %3d renglones, presentado %s%s"
              % (tarjeta, len(parte),
                 _pesos(sum(e["monto"] or 0 for e in parte)),
                 "" if declarado is None
                 else " (declara %s)" % _pesos(declarado)))

    ventas = cargar_ventas(a.ventas, a.hoja, a.col_fecha, a.col_desc,
                           a.col_lote, a.col_importe, a.desde)
    print("Excel        %3d ventas, total %s"
          % (len(ventas), _pesos(sum(v["imp"] for v in ventas))))

    resultado = conciliar_crediticia(ventas, entradas,
                                     max_items=a.max_items,
                                     presupuesto=a.presupuesto)
    errores = verificar_invariantes(ventas, entradas, resultado, declarados)
    if errores:
        print("\nSE DETUVO: la conciliacion no supera sus propios controles:")
        for err in errores:
            print("  - " + err)
        return 1

    filas = resultado["filas"]
    conteo = lambda est: sum(1 for f in filas if f["estado"] == est)
    print("\nOK %d | pendientes %d | diferencias %d | solo en resumen %d"
          % (conteo("OK"), conteo("PENDIENTE"), conteo("DIFERENCIA"),
             conteo("SOLO EN RESUMEN")))
    for nota in resultado["notas"]:
        print("  - " + nota)

    generar_excel(a.salida, a.titulo, ventas, entradas, resultado)
    print("\nExcel generado: " + a.salida)
    return 0


if __name__ == "__main__":
    sys.exit(main())
