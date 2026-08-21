// INFO: Modo Banco: la conciliacion bancaria original (libro vs extracto).
// Es el mismo codigo del app.js historico, reubicado sin cambios de logica;
// solo la descarga usa el helper compartido descargarBase64() de comun.js.
// PASO A PASO:
// 1. recibirArchivo(): lee el xlsx, puebla los selects de hojas.
// 2. analizarColores(): lista los colores del archivo para excluir.
// 3. conciliar(): llama puente.ejecutar() y muestra la cinta de resultado.

"use strict";

let archivoBytes = null;
let archivoNombre = "";
let resultadoXlsxB64 = null;

/* Llama una funcion de puente.py pasando los bytes del archivo y una
   configuracion; ida y vuelta en JSON para evitar proxies vivos. */
function llamarPuente(funcion, cfg) {
  pyodide.globals.set("js_datos", archivoBytes);
  pyodide.globals.set("js_cfg", JSON.stringify(cfg));
  const salida = pyodide.runPython(`
import json
import puente
json.dumps(puente.${funcion}(bytes(js_datos.to_py()), json.loads(js_cfg)))
`);
  return JSON.parse(salida);
}

function leerConfigHojas() {
  return {
    hoja1: $("hoja1").value, col1: $("col1").value.trim().toUpperCase(),
    fecha1: $("fecha1").value.trim().toUpperCase(),
    conc1: $("conc1").value.trim().toUpperCase(),
    desde1: parseInt($("desde1").value, 10) || 1,
    hoja2: $("hoja2").value, col2: $("col2").value.trim().toUpperCase(),
    fecha2: $("fecha2").value.trim().toUpperCase(),
    conc2: $("conc2").value.trim().toUpperCase(),
    desde2: parseInt($("desde2").value, 10) || 1,
  };
}

/* ----------------------------- paso 1: archivo ----------------------------- */

async function recibirArchivo(archivo) {
  if (!archivo) return;
  if (!archivo.name.toLowerCase().endsWith(".xlsx")) {
    mostrarError("El archivo tiene que ser un Excel .xlsx. El elegido es: " + archivo.name);
    return;
  }
  limpiarError();
  archivoNombre = archivo.name;
  archivoBytes = new Uint8Array(await archivo.arrayBuffer());
  $("zona-archivo").classList.add("cargado");
  $("zona-texto").innerHTML = archivo.name +
    "<br><small>Tocá de nuevo para cambiar de archivo</small>";

  // Poblar los selects de hojas con las del archivo real.
  const hojas = hojasDeExcel(archivoBytes);
  for (const [sel, defecto] of [[$("hoja1"), "Hoja1"], [$("hoja2"), "Hoja2"]]) {
    sel.innerHTML = "";
    for (const h of hojas) {
      const op = document.createElement("option");
      op.value = op.textContent = h;
      sel.appendChild(op);
    }
    if (hojas.includes(defecto)) sel.value = defecto;
  }
  if (hojas.length > 1 && $("hoja1").value === $("hoja2").value) {
    $("hoja2").selectedIndex = 1;
  }

  analizarColores();
}

function analizarColores() {
  limpiarError();
  let inspeccion;
  try {
    inspeccion = llamarPuente("inspeccionar", leerConfigHojas());
  } catch (err) {
    mostrarError(
      "No se pudo leer el archivo con esa configuración de hojas y columnas. " +
      "Revisá «Dónde están los datos» en el Paso 1. Detalle: " + err.message);
    return;
  }

  const lista = $("lista-colores");
  lista.innerHTML = "";
  let hayColores = false;

  for (const hoja of inspeccion) {
    const titulo = document.createElement("p");
    titulo.className = "chip-hoja";
    titulo.textContent = "Hoja " + hoja.hoja;
    lista.appendChild(titulo);

    for (const c of hoja.colores) {
      const chip = document.createElement("label");
      chip.className = "chip-color";
      chip.title = c.etiqueta;
      const check = document.createElement("input");
      check.type = "checkbox";
      if (c.excluible) {
        check.dataset.tipo = c.tipo;
        check.dataset.valor = c.valor;
        hayColores = true;
      } else {
        check.disabled = true;
      }
      const muestra = document.createElement("span");
      muestra.className = "muestra-color";
      if (c.hex) {
        muestra.style.background = c.hex;
      } else {
        muestra.classList.add("sin-pintar");
      }
      const detalle = document.createElement("span");
      detalle.className = "chip-detalle";
      detalle.innerHTML =
        "<strong>" + c.nombre + "</strong> — " + c.cantidad + " fila" +
        (c.cantidad === 1 ? "" : "s") + " por " + formatearPesos(c.total) +
        '<br><span class="mono">ej: filas ' + c.ejemplos.join(", ") +
        (c.cantidad > c.ejemplos.length ? "…" : "") + "</span>";
      chip.appendChild(check);
      chip.appendChild(muestra);
      chip.appendChild(detalle);
      lista.appendChild(chip);
    }
  }
  if (!hayColores) {
    const p = document.createElement("p");
    p.className = "ayuda";
    p.textContent = "No hay filas pintadas en este archivo: nada para excluir por color.";
    lista.appendChild(p);
  }

  $("paso-reglas").classList.remove("oculto");
  $("paso-resultado").classList.add("oculto");
  $("paso-reglas").scrollIntoView({ behavior: "smooth", block: "start" });
}

/* ----------------------------- paso 2 y 3: conciliar ----------------------------- */

function conciliar() {
  limpiarError();
  const boton = $("btn-conciliar");
  boton.disabled = true;
  boton.textContent = "Conciliando…";

  // setTimeout para que el navegador pinte el estado del boton antes del calculo.
  setTimeout(() => {
    try {
      const cfg = leerConfigHojas();
      cfg.excluir_temas = [];
      cfg.excluir_rgb = [];
      for (const check of document.querySelectorAll("#lista-colores input:checked")) {
        if (check.dataset.tipo === "tema") cfg.excluir_temas.push(parseInt(check.dataset.valor, 10));
        if (check.dataset.tipo === "rgb") cfg.excluir_rgb.push(check.dataset.valor);
      }
      cfg.conceptos = $("conceptos").value.split("\n").map((s) => s.trim()).filter(Boolean);
      cfg.excluir_filas1 = $("excluir-filas1").value.trim();
      cfg.excluir_filas2 = $("excluir-filas2").value.trim();
      cfg.hasta_fase = $("hasta-fase").value;
      cfg.tolerancia = parseFloat($("tolerancia").value) || 0;
      cfg.ventana_dias = parseInt($("ventana").value, 10) || 0;
      cfg.max_items = parseInt($("max-items").value, 10) || 2;
      cfg.incluir_ceros = $("incluir-ceros").checked;

      const res = llamarPuente("ejecutar", cfg);
      if (!res.ok) {
        mostrarError("La conciliación detectó inconsistencias internas y se detuvo " +
          "para no entregar un resultado dudoso: " + res.errores.join("; "));
        return;
      }
      mostrarResultado(res, cfg.hasta_fase);
    } catch (err) {
      mostrarError("Algo falló durante el cálculo. Detalle técnico: " + err.message);
    } finally {
      boton.disabled = false;
      boton.textContent = "Conciliar";
    }
  }, 30);
}

function mostrarResultado(res, hastaFase) {
  resultadoXlsxB64 = res.xlsx_b64;

  const lineas = [];
  const linea = (izq, der, clase) =>
    lineas.push('<div class="linea ' + (clase || "") + '"><span>' + izq +
                "</span><span>" + der + "</span></div>");

  lineas.push('<div class="titulo-cinta">Conciliación · ' + archivoNombre + "</div>");
  linea("Libro", res.libro.cantidad + " mov · " + formatearPesos(res.libro.total));
  linea("Extracto", res.extracto.cantidad + " mov · " + formatearPesos(res.extracto.total));
  linea("Excluidos", res.excluidos.length + " filas");
  lineas.push('<div class="separador"></div>');
  linea("F1 exactos", res.fase1.pares + " pares · " + formatearPesos(res.fase1.total), "conciliado");
  if (hastaFase !== "1") {
    linea("F2A centavos", res.fase2a.pares + " pares", "conciliado");
  }
  if (hastaFase === "2b") {
    linea("F2B combinaciones",
          (res.fase2b.gruposA + res.fase2b.gruposB) + " grupos · " +
          formatearPesos(res.fase2b.total), "conciliado");
  }
  lineas.push('<div class="separador"></div>');
  linea("PENDIENTE libro",
        res.pendientes_libro.cantidad + " mov · " + formatearPesos(res.pendientes_libro.total),
        res.pendientes_libro.cantidad ? "pendiente" : "conciliado");
  linea("PENDIENTE extracto",
        res.pendientes_extracto.cantidad + " mov · " + formatearPesos(res.pendientes_extracto.total),
        res.pendientes_extracto.cantidad ? "pendiente" : "conciliado");
  $("cinta").innerHTML = lineas.join("");

  const cuerpo = $("tabla-excluidos").querySelector("tbody");
  cuerpo.innerHTML = "";
  for (const x of res.excluidos) {
    const tr = document.createElement("tr");
    tr.innerHTML = "<td>" + x.hoja + "</td><td>" + x.fila +
      '</td><td class="num">' + formatearPesos(x.imp) + "</td><td>" + x.motivo + "</td>";
    cuerpo.appendChild(tr);
  }

  $("paso-resultado").classList.remove("oculto");
  $("paso-resultado").scrollIntoView({ behavior: "smooth", block: "start" });
}

function descargar() {
  if (!resultadoXlsxB64) return;
  descargarBase64(resultadoXlsxB64, "conciliacion - " + archivoNombre);
}

/* ----------------------------- eventos del modo banco ----------------------------- */

$("input-archivo").addEventListener("change", (e) => recibirArchivo(e.target.files[0]));

const zona = $("zona-archivo");
zona.addEventListener("dragover", (e) => { e.preventDefault(); zona.classList.add("arrastrando"); });
zona.addEventListener("dragleave", () => zona.classList.remove("arrastrando"));
zona.addEventListener("drop", (e) => {
  e.preventDefault();
  zona.classList.remove("arrastrando");
  if (!$("input-archivo").disabled) recibirArchivo(e.dataTransfer.files[0]);
});

$("btn-reanalizar").addEventListener("click", () => {
  if (archivoBytes) analizarColores();
});
$("btn-conciliar").addEventListener("click", conciliar);
$("btn-descargar").addEventListener("click", descargar);
