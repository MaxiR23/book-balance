// INFO: Modo Tarjetas: conciliacion crediticia (resumenes docx del banco vs
// Excel de ventas, por lote). Es el ultimo script: al final dispara
// iniciarMotor() de comun.js, cuando ya estan todos los listeners.
// PASO A PASO:
// 1. tjRecibirVentas() / tjRecibirResumenes(): cargan archivos y detectan
//    la marca de cada resumen (editable en la lista).
// 2. tjConciliar(): llama puente.ejecutar_crediticia() via Pyodide.
// 3. tjMostrarResultado(): cinta, observaciones y tabla de pendientes.

"use strict";

let tjVentasBytes = null;
let tjVentasNombre = "";
let tjResumenes = [];        // [{nombre, datos: Uint8Array, tarjeta}]
let tjResultadoXlsxB64 = null;

function tjHabilitarBoton() {
  $("tj-btn-conciliar").disabled = !(tjVentasBytes && tjResumenes.length);
}

/* ----------------------------- paso 1: archivos ----------------------------- */

async function tjRecibirVentas(archivo) {
  if (!archivo) return;
  if (!archivo.name.toLowerCase().endsWith(".xlsx")) {
    mostrarError("El Excel de ventas tiene que ser .xlsx. El elegido es: " + archivo.name);
    return;
  }
  limpiarError();
  tjVentasNombre = archivo.name;
  tjVentasBytes = new Uint8Array(await archivo.arrayBuffer());
  $("tj-zona-ventas").classList.add("cargado");
  $("tj-texto-ventas").innerHTML = archivo.name +
    "<br><small>Tocá de nuevo para cambiar de archivo</small>";

  // Poblar el select de hoja (opcional: por defecto usa la hoja activa).
  const hojas = hojasDeExcel(tjVentasBytes);
  const sel = $("tj-hoja");
  sel.innerHTML = '<option value="">(hoja activa)</option>';
  for (const h of hojas) {
    const op = document.createElement("option");
    op.value = op.textContent = h;
    sel.appendChild(op);
  }
  tjHabilitarBoton();
}

async function tjRecibirResumenes(lista) {
  limpiarError();
  for (const archivo of lista) {
    if (!archivo.name.toLowerCase().endsWith(".docx")) {
      mostrarError("Los resúmenes tienen que ser .docx. Se ignoró: " + archivo.name);
      continue;
    }
    if (tjResumenes.some((r) => r.nombre === archivo.name)) continue;
    tjResumenes.push({
      nombre: archivo.name,
      datos: new Uint8Array(await archivo.arrayBuffer()),
      tarjeta: "",
    });
  }
  if (tjResumenes.length) {
    pyodide.globals.set("js_nombres",
      JSON.stringify(tjResumenes.map((r) => r.nombre)));
    const marcas = JSON.parse(pyodide.runPython(
      "import json, puente; " +
      "json.dumps(puente.tarjetas_de_archivos(json.loads(js_nombres)))"));
    tjResumenes.forEach((r, i) => { if (!r.tarjeta) r.tarjeta = marcas[i]; });
  }
  tjPintarResumenes();
  tjHabilitarBoton();
}

function tjPintarResumenes() {
  const lista = $("tj-lista-resumenes");
  lista.innerHTML = "";
  tjResumenes.forEach((r, i) => {
    const chip = document.createElement("div");
    chip.className = "chip-color";
    const detalle = document.createElement("span");
    detalle.className = "chip-detalle";
    detalle.innerHTML = "<strong>" + r.nombre + "</strong>";
    const etiqueta = document.createElement("label");
    etiqueta.className = "tarjeta-editable";
    etiqueta.innerHTML = "Tarjeta ";
    const input = document.createElement("input");
    input.value = r.tarjeta;
    input.size = 12;
    input.addEventListener("input", () => { r.tarjeta = input.value; });
    etiqueta.appendChild(input);
    const quitar = document.createElement("button");
    quitar.type = "button";
    quitar.className = "secundario chico";
    quitar.textContent = "Quitar";
    quitar.addEventListener("click", () => {
      tjResumenes.splice(i, 1);
      tjPintarResumenes();
      tjHabilitarBoton();
    });
    chip.appendChild(detalle);
    chip.appendChild(etiqueta);
    chip.appendChild(quitar);
    lista.appendChild(chip);
  });
}

/* ----------------------------- paso 2: conciliar y mostrar ----------------------------- */

function tjConciliar() {
  limpiarError();
  const boton = $("tj-btn-conciliar");
  boton.disabled = true;
  boton.textContent = "Conciliando…";

  // setTimeout para que el navegador pinte el estado del boton antes del calculo.
  setTimeout(() => {
    try {
      const cfg = {
        hoja: $("tj-hoja").value,
        col_fecha: $("tj-col-fecha").value.trim().toUpperCase() || "A",
        col_desc: $("tj-col-desc").value.trim().toUpperCase() || "B",
        col_lote: $("tj-col-lote").value.trim().toUpperCase() || "C",
        col_importe: $("tj-col-importe").value.trim().toUpperCase() || "D",
        desde: parseInt($("tj-desde").value, 10) || null,
        titulo: "CONCILIACION CREDITICIA - " + tjVentasNombre,
      };
      pyodide.globals.set("js_ventas", tjVentasBytes);
      pyodide.globals.set("js_resumenes", tjResumenes);
      pyodide.globals.set("js_cfg", JSON.stringify(cfg));
      const salida = pyodide.runPython(`
import json
import puente
_res = [dict(r) for r in js_resumenes.to_py()]
json.dumps(puente.ejecutar_crediticia(
    bytes(js_ventas.to_py()), _res, json.loads(js_cfg)))
`);
      const res = JSON.parse(salida);
      if (!res.ok) {
        mostrarError("La conciliación no superó sus propios controles y se " +
          "detuvo para no entregar un resultado dudoso: " + res.errores.join("; "));
        return;
      }
      tjMostrarResultado(res);
    } catch (err) {
      mostrarError("Algo falló durante el cálculo. Detalle técnico: " + err.message);
    } finally {
      boton.disabled = false;
      boton.textContent = "Conciliar tarjetas";
    }
  }, 30);
}

function tjMostrarResultado(res) {
  tjResultadoXlsxB64 = res.xlsx_b64;

  const lineas = [];
  const linea = (izq, der, clase) =>
    lineas.push('<div class="linea ' + (clase || "") + '"><span>' + izq +
                "</span><span>" + der + "</span></div>");

  lineas.push('<div class="titulo-cinta">Tarjetas · ' + tjVentasNombre + "</div>");
  linea("Ventas Excel", res.ventas.cantidad + " ventas · " + formatearPesos(res.ventas.total));
  for (const t of res.tarjetas) {
    linea("Presentado " + t.nombre,
          t.renglones + " liq · " + formatearPesos(t.presentado));
  }
  lineas.push('<div class="separador"></div>');
  linea("Conciliado OK", res.ok_.cantidad + " filas · " + formatearPesos(res.ok_.total),
        "conciliado");
  linea("PENDIENTES", res.pendientes.cantidad + " ventas · " +
        formatearPesos(res.pendientes.total),
        res.pendientes.cantidad ? "pendiente" : "conciliado");
  if (res.diferencias.cantidad) {
    linea("DIFERENCIAS", res.diferencias.cantidad + " filas", "pendiente");
  }
  if (res.solo_resumen.cantidad) {
    linea("Solo en resumen", res.solo_resumen.cantidad + " filas · " +
          formatearPesos(res.solo_resumen.presentado), "pendiente");
  }
  for (const c of res.contracargos) {
    linea("Contracargo Liq. " + c.liq, formatearPesos(c.imp), "pendiente");
  }
  $("tj-cinta").innerHTML = lineas.join("");

  const notas = $("tj-notas");
  notas.innerHTML = "";
  for (const n of res.notas) {
    const li = document.createElement("li");
    li.textContent = n;
    notas.appendChild(li);
  }

  const cuerpo = $("tj-tabla-pendientes").querySelector("tbody");
  cuerpo.innerHTML = "";
  for (const p of res.detalle_pendientes) {
    const tr = document.createElement("tr");
    tr.innerHTML = "<td>" + p.lote + "</td><td>" + p.fecha +
      '</td><td class="num">' + formatearPesos(p.imp) + "</td><td>" + p.obs + "</td>";
    cuerpo.appendChild(tr);
  }
  $("tj-detalle-pendientes").classList.toggle("oculto",
    !res.detalle_pendientes.length);

  $("tj-paso-resultado").classList.remove("oculto");
  $("tj-paso-resultado").scrollIntoView({ behavior: "smooth", block: "start" });
}

function tjDescargar() {
  if (!tjResultadoXlsxB64) return;
  descargarBase64(tjResultadoXlsxB64, "conciliacion tarjetas - " + tjVentasNombre);
}

/* ----------------------------- eventos del modo tarjetas ----------------------------- */

$("tj-input-ventas").addEventListener("change", (e) => tjRecibirVentas(e.target.files[0]));
$("tj-input-resumenes").addEventListener("change", (e) => {
  tjRecibirResumenes(Array.from(e.target.files));
  e.target.value = "";
});

for (const [idZona, manejador] of [
  ["tj-zona-ventas", (fs) => tjRecibirVentas(fs[0])],
  ["tj-zona-resumenes", (fs) => tjRecibirResumenes(fs)],
]) {
  const z = $(idZona);
  z.addEventListener("dragover", (e) => { e.preventDefault(); z.classList.add("arrastrando"); });
  z.addEventListener("dragleave", () => z.classList.remove("arrastrando"));
  z.addEventListener("drop", (e) => {
    e.preventDefault();
    z.classList.remove("arrastrando");
    if (!$("tj-input-ventas").disabled) manejador(Array.from(e.dataTransfer.files));
  });
}

$("tj-btn-conciliar").addEventListener("click", tjConciliar);
$("tj-btn-descargar").addEventListener("click", tjDescargar);

/* Arranque: ultimo script, todos los listeners ya registrados. */
iniciarMotor();
