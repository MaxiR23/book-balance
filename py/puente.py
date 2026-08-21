# INFO: Adaptador Pyodide: unico archivo que la web llama; traduce bytes
# y dicts JS hacia conciliar.py (banco) y crediticia.py (tarjetas).
# PASO A PASO:
# 1. hojas() e inspeccionar(): datos para poblar la interfaz.
# 2. ejecutar(): conciliacion bancaria completa -> resumen + xlsx base64.
# 3. ejecutar_crediticia(): idem para tarjetas, con sus invariantes.
"""
Puente entre la interfaz web y los modulos de conciliacion.

conciliar.py y crediticia.py son los modulos testeados y no se modifican:
este archivo solo los adapta para el navegador (Pyodide): recibe los bytes
de los archivos subidos y una configuracion en dict, y devuelve estructuras
simples (listas y dicts) que JavaScript puede consumir, mas el Excel de
salida como bytes.
"""

import base64
import colorsys
import io
import re
import zipfile
from collections import defaultdict

import openpyxl

import conciliar as C
import crediticia as CR


def _paleta_tema(data):
    """Colores del tema del archivo (dk1, lt1, dk2, lt2, accent1..6) en hex."""
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            xml = z.read("xl/theme/theme1.xml").decode("utf-8", "ignore")
        pares = re.findall(
            r'<a:srgbClr val="([0-9A-Fa-f]{6})"/>|<a:sysClr[^>]*lastClr="([0-9A-Fa-f]{6})"',
            xml)
        return [(a or b).upper() for a, b in pares][:12]
    except Exception:
        return []


def _aplicar_tint(hexcolor, tint):
    """Aclara (tint > 0) u oscurece (tint < 0) un color como lo hace Excel."""
    r, g, b = (int(hexcolor[i:i + 2], 16) for i in (0, 2, 4))
    if tint >= 0:
        r, g, b = (round(c + (255 - c) * tint) for c in (r, g, b))
    else:
        r, g, b = (round(c * (1 + tint)) for c in (r, g, b))
    return "%02X%02X%02X" % (r, g, b)


def _hex_de_clave(clave, paleta):
    """Hex de 6 digitos para una clave de color de conciliar.py, o None."""
    if clave is None:
        return None
    if clave[0] == "rgb":
        return clave[1][-6:].upper()
    if clave[0] == "tema" and paleta and clave[1] < len(paleta):
        return _aplicar_tint(paleta[clave[1]], clave[2])
    return None


def _nombre_color(hexcolor):
    """Nombre simple en castellano para que cualquiera reconozca el color."""
    if hexcolor is None:
        return "Color del archivo"
    r, g, b = (int(hexcolor[i:i + 2], 16) / 255 for i in (0, 2, 4))
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    h *= 360
    if s < 0.12 or l > 0.96:
        if l > 0.93:
            return "Blanco"
        if l > 0.75:
            return "Gris claro"
        if l > 0.4:
            return "Gris"
        if l > 0.12:
            return "Gris oscuro"
        return "Negro"
    if h < 15 or h >= 345:
        base = "Rojo"
    elif h < 40:
        base = "Naranja"
    elif h < 70:
        base = "Amarillo"
    elif h < 160:
        base = "Verde"
    elif h < 200:
        base = "Celeste"
    elif h < 260:
        base = "Azul"
    elif h < 300:
        base = "Violeta"
    else:
        base = "Rosa"
    if l > 0.75:
        return base + " claro"
    if l < 0.3:
        return base + " oscuro"
    return base


def _abrir(data):
    """Abre el workbook dos veces: valores calculados y formato (colores)."""
    wb_val = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    wb_fmt = openpyxl.load_workbook(io.BytesIO(data))
    return wb_val, wb_fmt


def _cols(cfg, lado):
    return (cfg["col%d" % lado], cfg["fecha%d" % lado],
            cfg["conc%d" % lado], int(cfg["desde%d" % lado]))


def hojas(data):
    """Nombres de hojas del archivo, para poblar los selects de la interfaz."""
    wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True)
    nombres = list(wb.sheetnames)
    wb.close()
    return nombres


def inspeccionar(data, cfg):
    """Colores presentes en cada hoja, como lista de dicts para la interfaz.

    Mira las celdas de fecha, concepto e importe de cada fila con importe
    numerico, igual que la regla de exclusion de conciliar.py.
    """
    from openpyxl.utils import column_index_from_string

    wb_val, wb_fmt = _abrir(data)
    paleta = _paleta_tema(data)
    resultado = []
    for lado in (1, 2):
        hoja = cfg["hoja%d" % lado]
        col_imp, col_fecha, col_conc, desde = _cols(cfg, lado)
        ws_v, ws_f = wb_val[hoja], wb_fmt[hoja]
        cols = [column_index_from_string(c) for c in (col_fecha, col_conc, col_imp)]
        ci = cols[2]

        por_color = defaultdict(list)
        for r in range(desde, ws_v.max_row + 1):
            v = ws_v.cell(r, ci).value
            if not isinstance(v, (int, float)) or isinstance(v, bool):
                continue
            claves = C.colores_de_fila(ws_f, r, cols)
            if not claves:
                por_color[None].append((r, float(v)))
            for k in claves:
                por_color[k].append((r, float(v)))

        colores = []
        for clave, filas in sorted(por_color.items(),
                                   key=lambda kv: -len(kv[1])):
            hexcolor = _hex_de_clave(clave, paleta)
            entrada = {
                "etiqueta": C.color_legible(clave),
                "hex": ("#" + hexcolor) if hexcolor else None,
                "nombre": ("Sin pintar" if clave is None
                           else _nombre_color(hexcolor)),
                "cantidad": len(filas),
                "total": round(sum(v for _, v in filas), 2),
                "ejemplos": [r for r, _ in filas[:6]],
                "excluible": clave is not None,
            }
            if clave is not None:
                entrada["tipo"] = clave[0]
                entrada["valor"] = str(clave[1])
            colores.append(entrada)
        resultado.append({"hoja": hoja, "colores": colores})
    return resultado


def ejecutar(data, cfg):
    """Corre la conciliacion completa y devuelve resumen + Excel en base64.

    cfg es un dict con las mismas opciones que los flags del CLI:
      hoja1, col1, fecha1, conc1, desde1, hoja2, col2, fecha2, conc2, desde2,
      tolerancia, ventana_dias, max_items, presupuesto, hasta_fase,
      excluir_filas1, excluir_filas2 (strings tipo "394,420-421"),
      excluir_temas (lista de int), excluir_rgb (lista de str),
      conceptos (lista de str), incluir_ceros (bool).
    """
    wb_val, wb_fmt = _abrir(data)

    excluir_temas = {int(t) for t in cfg.get("excluir_temas", [])}
    excluir_rgb = {str(x).upper() for x in cfg.get("excluir_rgb", [])}
    conceptos = [s for s in (str(c).strip() for c in cfg.get("conceptos", [])) if s]
    incluir_ceros = bool(cfg.get("incluir_ceros", False))

    lados, excs = [], []
    for lado in (1, 2):
        hoja = cfg["hoja%d" % lado]
        col_imp, col_fecha, col_conc, desde = _cols(cfg, lado)
        movs, exc = C.cargar_movimientos(
            wb_val[hoja], wb_fmt[hoja], hoja, col_imp, col_fecha, col_conc,
            desde, C.parsear_filas(cfg.get("excluir_filas%d" % lado, "")),
            excluir_temas, excluir_rgb, conceptos, incluir_ceros)
        lados.append(movs)
        excs.append(exc)
    lado1, lado2 = lados
    exc1, exc2 = excs

    res = C.conciliar(lado1, lado2,
                      tolerancia=float(cfg.get("tolerancia", 1.0)),
                      ventana_dias=int(cfg.get("ventana_dias", 4)),
                      max_items=int(cfg.get("max_items", 10)),
                      presupuesto=int(cfg.get("presupuesto", 400000)),
                      hasta_fase=str(cfg.get("hasta_fase", "2b")))

    errores = C.verificar_invariantes(lado1, lado2, res)
    if errores:
        return {"ok": False, "errores": errores}

    encabezado = "%s!%s (libro) vs %s!%s (extracto) | hasta fase %s" % (
        cfg["hoja1"], cfg["col1"], cfg["hoja2"], cfg["col2"],
        cfg.get("hasta_fase", "2b"))
    opciones = [
        "REGLAS DE EXCLUSION APLICADAS (todo lo excluido figura en la hoja Excluidos):",
        "  Filas a mano: libro [%s]  extracto [%s]"
        % (cfg.get("excluir_filas1") or "-", cfg.get("excluir_filas2") or "-"),
        "  Colores de tema: %s" % (", ".join(str(t) for t in sorted(excluir_temas)) or "ninguno"),
        "  Colores RGB: %s" % (", ".join(sorted(excluir_rgb)) or "ninguno"),
        "  Conceptos (coincidencia EXACTA, no parcial): %s" % ("; ".join(conceptos) or "ninguno"),
        "  Filas sin fecha ni concepto: siempre (totales de la planilla)",
        "  Importes cero: %s" % ("incluidos" if incluir_ceros else "excluidos"),
        "",
        "Confianza de combinaciones: ALTA = fechas a 1 dia o menos; "
        "MEDIA = hasta 3 dias y 4 items o menos; BAJA = revisar a mano.",
        "Las combinaciones son exactas al centavo pero pueden ser coincidencia "
        "numerica. Revisar siempre las BAJA antes de darlas por buenas.",
    ]
    buffer = io.BytesIO()
    C.generar_excel(buffer, encabezado, opciones, lado1, lado2, exc1, exc2, res)

    def suma(items):
        return round(sum(x["imp"] for x in items), 2)

    def item_liviano(x):
        return {"fila": x["fila"], "hoja": x["hoja"], "imp": x["imp"],
                "fecha": str(x["fecha"] or ""), "conc": x["conc"],
                "motivo": x.get("motivo", "")}

    resumen = {
        "ok": True,
        "libro": {"cantidad": len(lado1), "total": suma(lado1)},
        "extracto": {"cantidad": len(lado2), "total": suma(lado2)},
        "excluidos": [item_liviano(x) for x in exc1 + exc2],
        "fase1": {"pares": len(res["pares"]),
                  "total": suma([a for a, _ in res["pares"]])},
        "fase2a": {"pares": len(res["centavos"]),
                   "total": suma([a for a, _, _ in res["centavos"]])},
        "fase2b": {"gruposA": len(res["resA"]), "gruposB": len(res["resB"]),
                   "total": suma([t for t, _ in res["resA"]])
                            + suma([t for t, _ in res["resB"]])},
        "pendientes_libro": {"cantidad": len(res["rem1f"]), "total": suma(res["rem1f"])},
        "pendientes_extracto": {"cantidad": len(res["rem2f"]), "total": suma(res["rem2f"])},
        "xlsx_b64": base64.b64encode(buffer.getvalue()).decode("ascii"),
    }
    return resumen


# ----------------------- conciliacion crediticia (tarjetas) -----------------------

def tarjetas_de_archivos(nombres):
    """Marca detectada para cada nombre de resumen, para precargar la UI."""
    return [CR.detectar_tarjeta(n) for n in nombres]


def ejecutar_crediticia(ventas_datos, resumenes, cfg):
    """Corre la conciliacion crediticia y devuelve resumen + Excel en base64.

    ventas_datos: bytes del xlsx de ventas.
    resumenes: lista de dicts {"nombre": str, "tarjeta": str, "datos": bytes}.
    cfg: hoja (opcional), col_fecha, col_desc, col_lote, col_importe,
         desde (opcional), titulo, max_items, presupuesto.
    """
    entradas, declarados = [], []
    for r in resumenes:
        tarjeta = (r.get("tarjeta") or "").strip() \
            or CR.detectar_tarjeta(r["nombre"])
        parte, declarado = CR.parsear_resumen(bytes(r["datos"]), tarjeta)
        entradas.extend(parte)
        declarados.append((tarjeta, declarado))

    ventas = CR.cargar_ventas(
        bytes(ventas_datos), cfg.get("hoja") or None,
        cfg.get("col_fecha", "A"), cfg.get("col_desc", "B"),
        cfg.get("col_lote", "C"), cfg.get("col_importe", "D"),
        int(cfg["desde"]) if cfg.get("desde") else None)
    if not ventas:
        return {"ok": False, "errores": [
            "No se encontraron ventas en el Excel. Revisar la hoja, las "
            "columnas y que haya un encabezado con la palabra LOTE."]}
    if not entradas:
        return {"ok": False, "errores": [
            "No se encontraron liquidaciones en los resumenes. Verificar "
            "que sean los docx del banco, con renglones 'Liq. N - Lote N'."]}

    resultado = CR.conciliar_crediticia(
        ventas, entradas,
        max_items=int(cfg.get("max_items", 12)),
        presupuesto=int(cfg.get("presupuesto", 400000)))
    errores = CR.verificar_invariantes(ventas, entradas, resultado, declarados)
    if errores:
        return {"ok": False, "errores": errores}

    buffer = io.BytesIO()
    CR.generar_excel(buffer, cfg.get("titulo", "CONCILIACION CREDITICIA"),
                     ventas, entradas, resultado)

    filas = resultado["filas"]

    def cents(v):
        return (v or 0) / 100

    def bloque(estado):
        sel = [f for f in filas if f["estado"] == estado]
        return {"cantidad": len(sel),
                "total": cents(sum(f["excel"] or 0 for f in sel)),
                "presentado": cents(sum(f["presentado"] or 0 for f in sel))}

    por_tarjeta = defaultdict(lambda: {"renglones": 0, "presentado": 0})
    for e in entradas:
        if e["tipo"] != "Venta":
            continue
        t = por_tarjeta[e["tarjeta"]]
        t["renglones"] += 1
        t["presentado"] += e["monto"] or 0

    pendientes = [{"lote": f["lote"],
                   "fecha": str(f["fecha"].date()) if f["fecha"] else "",
                   "imp": cents(f["excel"]), "obs": f["obs"]}
                  for f in filas if f["estado"] == "PENDIENTE"]

    return {
        "ok": True,
        "ventas": {"cantidad": len(ventas),
                   "total": cents(sum(v["imp"] for v in ventas))},
        "tarjetas": [{"nombre": n, "renglones": t["renglones"],
                      "presentado": cents(t["presentado"])}
                     for n, t in sorted(por_tarjeta.items())],
        "ok_": bloque("OK"),
        "pendientes": bloque("PENDIENTE"),
        "diferencias": bloque("DIFERENCIA"),
        "solo_resumen": bloque("SOLO EN RESUMEN"),
        "contracargos": [{"liq": c["liq"], "fecha_pago": c["fecha_pago"],
                          "imp": cents(c["monto"])}
                         for c in resultado["contracargos"]],
        "detalle_pendientes": pendientes,
        "notas": resultado["notas"],
        "xlsx_b64": base64.b64encode(buffer.getvalue()).decode("ascii"),
    }
