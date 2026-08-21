# Conciliaciones — mini web

Interfaz web para `conciliar.py` (banco) y `crediticia.py` (tarjetas).
Todo el cálculo corre **en el navegador** (Python vía Pyodide): los archivos
nunca salen del dispositivo. No hay servidor, base de datos ni cuentas.

## Las dos herramientas

- **Banco**: cruza el libro contable contra el extracto bancario por
  importes, en fases (exactos, centavos, combinaciones).
- **Tarjetas**: cruza los resúmenes de liquidación del banco (.docx de
  Visa, Mastercard, etc.) contra el Excel de ventas con tarjeta, usando el
  número de LOTE como clave. Separa los lotes repartidos entre dos
  tarjetas y lista las ventas pendientes una por una.

## Estructura

```
index.html       Página (pestañas Banco / Tarjetas)
estilos.css      Estilos
js/comun.js      Utilidades compartidas, carga de Pyodide y selector de modo
js/banco.js      Lógica de la pestaña Banco (la original)
js/tarjetas.js   Lógica de la pestaña Tarjetas (y el arranque del motor)
py/conciliar.py  Algoritmo del banco (el mismo del CLI, testeado con test_conciliar.py)
py/crediticia.py Algoritmo de tarjetas (el mismo del CLI, testeado con test_crediticia.py)
py/puente.py     Adaptador entre la web y los dos módulos
```

Los scripts se cargan en orden (comun -> banco -> tarjetas): comun.js define
los helpers y el motor, cada pestaña vive en su archivo, y tarjetas.js
dispara el arranque al final, con todos los listeners ya registrados.

`conciliar.py` y `crediticia.py` son la fuente de verdad: si mejorás un
algoritmo, copiás el archivo acá y la web queda actualizada. Los tests
siguen corriendo con `python test_conciliar.py` y `python test_crediticia.py`
del proyecto CLI. `crediticia.py` importa de `conciliar.py`, así que en
`py/` tienen que estar los dos.

Los .docx se leen con la biblioteca estándar de Python (zipfile +
xml.etree): la pestaña de tarjetas no descarga ningún paquete extra.

## Importante: no funciona con doble clic

Abrir `index.html` directo desde la carpeta (URL `file://`) NO funciona,
porque el navegador bloquea la carga de los archivos `py/`. Hace falta
servirlo por http:

### Probar en tu máquina

```bash
cd conciliacion-web
python -m http.server 8000
```

y abrir http://localhost:8000

### Publicar gratis (para pasar un link)

- **Netlify Drop** (lo más rápido): entrar a https://app.netlify.com/drop
  y arrastrar la carpeta completa. Devuelve una URL pública en segundos.
- **GitHub Pages**: subir la carpeta a un repo, Settings -> Pages ->
  Deploy from branch. La URL queda `https://<usuario>.github.io/<repo>/`.

En ambos casos, "publicar" solo distribuye los archivos de la página:
los Excel y docx que suba cada usuario se procesan localmente en su
navegador.

## Requisitos del lado del usuario

Navegador moderno (Chrome, Edge, Firefox, Safari) con internet para la
primera carga (~15 MB de Pyodide, después queda en caché). Funciona en
celular, aunque el Excel resultante se revisa más cómodo en una compu.

## Uso — pestaña Banco

1. **Paso 1 — Archivo:** elegir el `.xlsx`. Las hojas se detectan solas;
   columnas y fila inicial vienen precargadas para nuestro formato y se
   pueden cambiar en "Dónde están los datos".
2. **Paso 2 — Reglas:** la página lista los colores que encontró (con
   cantidad de filas y total) para tildar cuáles excluir; también se pueden
   excluir conceptos exactos (uno por renglón) y filas puntuales. En
   "Ajustes finos": hasta qué fase correr, tolerancia de centavos, ventana
   de fechas, etc.
3. **Paso 3 — Resultado:** resumen en pantalla y botón para descargar el
   Excel completo (matcheados, centavos, combinaciones con confianza,
   pendientes y excluidos con motivo).

## Uso — pestaña Tarjetas

1. **Paso 1 — Archivos:** elegir el Excel de ventas (.xlsx) y los
   resúmenes del banco (.docx), uno por tarjeta. La marca se deduce del
   nombre del archivo (Visa, Mastercard…) y se puede corregir a mano.
   Las columnas del Excel vienen precargadas para nuestra planilla
   (fecha A, descripción B, lote C, importe D).
2. **Paso 2 — Resultado:** resumen en pantalla con lo presentado por cada
   tarjeta, lo conciliado y los pendientes; las observaciones (deducidas
   por reglas fijas, sin IA); y el botón para descargar el Excel de tres
   hojas: Conciliacion (con autofiltro y totales que respetan el filtro),
   Detalle resumenes y Resumen.

Principio de las dos herramientas: **nada se descarta en silencio** y,
si los controles internos no cierran (incluido el cruce contra el "TOTAL
PRESENTADO" impreso en cada resumen), se detienen con un error en vez de
entregar un resultado dudoso.
