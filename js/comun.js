// INFO: Utilidades compartidas de la mini web: formato de pesos, errores,
// carga del motor Pyodide (con los tres modulos py/) y el selector de modo
// Banco / Tarjetas. Se carga PRIMERO: banco.js y tarjetas.js usan lo de aca.
// PASO A PASO:
// 1. Helpers de DOM, formato y caja de error.
// 2. iniciarMotor(): descarga Pyodide, instala openpyxl y carga los .py.
// 3. cambiarModo(): muestra una vista y oculta la otra.
// El arranque (iniciarMotor()) lo dispara tarjetas.js, el ultimo script,
// para conservar el orden original: primero todos los listeners, despues
// el motor.

"use strict";

const $ = (id) => document.getElementById(id);

let pyodide = null;

/* ----------------------------- utilidades ----------------------------- */

function formatearPesos(n) {
  return "$ " + n.toLocaleString("es-AR", {
    minimumFractionDigits: 2, maximumFractionDigits: 2,
  });
}

function mostrarError(mensaje) {
  const caja = $("caja-error");
  caja.textContent = mensaje;
  caja.classList.remove("oculto");
  caja.scrollIntoView({ behavior: "smooth", block: "center" });
}

function limpiarError() {
  $("caja-error").classList.add("oculto");
}

function descargarBase64(b64, nombre) {
  const binario = atob(b64);
  const bytes = new Uint8Array(binario.length);
  for (let i = 0; i < binario.length; i++) bytes[i] = binario.charCodeAt(i);
  const blob = new Blob([bytes], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  const enlace = document.createElement("a");
  enlace.href = URL.createObjectURL(blob);
  enlace.download = nombre;
  enlace.click();
  URL.revokeObjectURL(enlace.href);
}

/* Nombres de hojas de un xlsx (bytes), para poblar selects de la interfaz. */
function hojasDeExcel(bytes) {
  pyodide.globals.set("js_datos", bytes);
  return JSON.parse(pyodide.runPython(
    "import json, puente; json.dumps(puente.hojas(bytes(js_datos.to_py())))"));
}

/* ----------------------------- arranque ----------------------------- */

async function iniciarMotor() {
  const estado = $("estado-motor");
  const texto = $("estado-motor-texto");
  try {
    texto.textContent = "Descargando el motor de cálculo (solo la primera vez)…";
    pyodide = await loadPyodide();

    texto.textContent = "Instalando el lector de Excel…";
    await pyodide.loadPackage("micropip");
    const micropip = pyodide.pyimport("micropip");
    await micropip.install("openpyxl");

    texto.textContent = "Cargando los algoritmos de conciliación…";
    for (const nombre of ["conciliar.py", "crediticia.py", "puente.py"]) {
      const r = await fetch("py/" + nombre);
      if (!r.ok) throw new Error("No se pudo cargar py/" + nombre);
      pyodide.FS.writeFile(nombre, await r.text());
    }
    pyodide.runPython("import conciliar, crediticia, puente");

    estado.classList.add("oculto");
    $("input-archivo").disabled = false;
    $("tj-input-ventas").disabled = false;
    $("tj-input-resumenes").disabled = false;
  } catch (err) {
    estado.classList.add("oculto");
    mostrarError(
      "No se pudo preparar el motor de cálculo. Revisá la conexión a internet " +
      "y recargá la página. Detalle técnico: " + err.message);
  }
}

/* ----------------------------- cambio de modo ----------------------------- */

function cambiarModo(modo) {
  limpiarError();
  $("vista-banco").classList.toggle("oculto", modo !== "banco");
  $("vista-tarjetas").classList.toggle("oculto", modo !== "tarjetas");
  $("modo-banco").classList.toggle("activo", modo === "banco");
  $("modo-tarjetas").classList.toggle("activo", modo === "tarjetas");
}

$("modo-banco").addEventListener("click", () => cambiarModo("banco"));
$("modo-tarjetas").addEventListener("click", () => cambiarModo("tarjetas"));
