# GEMCO · Cumplimiento de proveedores

Panel web que muestra el cumplimiento de proveedores de GEMCO (facturación + backorder contra forecast) a partir del Excel consolidado *Cumplimiento proveedores – Consolidado*. Usa la misma arquitectura que el panel EERR-GEMCO.

**Panel:** https://juan-martin-g.github.io/GEMCO-Cumplimiento-Proveedores/

## Arquitectura

- **Sitio estático** (HTML, JS y Chart.js) en `docs/`, servido por GitHub Pages desde `main` y la carpeta `/docs`. No hay servidor ni Python corriendo en vivo.
- **Datos precalculados:** `generar_datos.py` lee el Excel desde `data/raw/`, recalcula y valida cada fila de las BBDD, aplica la lógica de negocio, concilia contra las hojas de marca, compara contra la versión anterior y deja el resultado en `docs/datos/` (un JSON por año y por año fiscal, más un índice). El navegador solo lee esos JSON y dibuja.
- **Vistas internas:** las pestañas **Conciliación**, **Cambios vs versión anterior** y **Cómo se calcula** no aparecen en el panel. Para revisarlas al actualizar, agrega `?vista=interna` a la URL (`…/panel.html?vista=interna`). Sin ese parámetro el panel quita del documento esas pestañas, sus secciones, el link de conciliación de la cabecera y el banner de conciliación. Sus datos se siguen generando y publicando en `index.json`, y `generar_datos.py` sigue conciliando, validando y armando el reporte de cambios igual, y falla si algo no cuadra. Es solo presentación: no es una restricción de acceso.
- **Login:** `docs/index.html` pide un correo autorizado y un código de 6 dígitos enviado con EmailJS. `docs/panel.html` revisa la sesión al cargar y, si no existe, redirige al login.
- **El Excel nunca se sube:** `.gitignore` excluye `data/raw/*.xlsx` y cualquier `.xlsx`, `.xls` o `.csv` del repo, incluidas las subcarpetas.

```
docs/
  index.html               login (correo autorizado + código EmailJS)
  login.js                 configuración de EmailJS, autorizados y flujo del login
  panel.html               panel (Resumen y Ficha; con ?vista=interna también Conciliación, Cambios vs versión anterior y Cómo se calcula)
  app.js                   interfaz del panel; lee docs/datos/ a medida que se necesita
  styles.css               estilos, modo claro/oscuro, responsive
  datos/                   datos precalculados (los genera generar_datos.py; se borran y reescriben completos)
    index.json             metadatos, años y años fiscales disponibles, validaciones, conciliación, cuadre, cambios
    <año>.json             año calendario: solo filas y BO de OC de ese año (2023.json … 2026.json)
    fiscal_<a>-<b>.json    año fiscal USA Jul-a – Jun-b, solo marcas con año fiscal
data/raw/                  Excel vigente: AAAAMMDD <nombre>.xlsx (NO se sube)
data/raw/old/              versiones anteriores (NO se suben; la más reciente se usa para el reporte de cambios)
reportes/                  cambios_<anterior>_a_<actual>.md con el detalle por documento (NO se sube)
generar_datos.py           recálculo y validación de las BBDD + cálculos + conciliación + cambios → JSON
tests/                     pytest: valores de referencia (20261209), años, cuadre, selección, validaciones y comparación
requirements.txt
```

## Actualización semanal

1. Mueve el Excel anterior de `data/raw/` a `data/raw/old/`.
2. Deja el nuevo en `data/raw/` con la fecha al inicio del nombre: `AAAAMMDD Cumplimiento proveedores - Consolidado.xlsx`.
3. En el Excel, extiende las fórmulas de `BBDD Facturacion` y `BBDD BO abiertas` hasta la última fila (también si insertaste filas al medio).
4. Categoriza los folios y productos nuevos en `Diccionario Categorias` (folio en B → categoría en C; producto en G → categoría en H).
5. Guarda en Excel, para que queden calculados los valores de las fórmulas.
6. Corre `python generar_datos.py` y revisa las validaciones y el reporte `reportes/cambios_<anterior>_a_<actual>.md`.
7. Corre los tests: `pytest tests/ -v`.
8. Publica:

```bash
git status            # deben ir docs/datos/*.json y NINGÚN .xlsx ni reportes/
git add -A
git commit -m "Datos de cumplimiento al AAAA-MM-DD"
git push
```

> **Nota:** en `Parametros Moneda` los tipos de cambio se escriben **con coma decimal** (por ejemplo `0,00092`), como número. Si queda como texto (por ejemplo `"0.00092"` escrito con punto en un Excel chileno), `generar_datos.py` se detiene e indica la celda.

- **Si algo no cuadra,** `generar_datos.py` termina con error y **no escribe el JSON**, así que el panel sigue mostrando los datos anteriores. La consola indica la fila exacta de Excel, con su folio u OC.
- **Selección del archivo:** se usa el `.xlsx` de `data/raw/` (no recursivo) cuyo nombre empieza con la fecha `AAAAMMDD` más reciente, **según el nombre** y no según la fecha de modificación. Los archivos `~$…` se ignoran y `data/raw/old/` nunca se usa como fuente. El script termina con error si no hay archivos válidos, si la fecha del nombre no es válida o si hay dos archivos con la misma fecha. Si hay más de un `.xlsx` válido, avisa cuál usó y que los demás deberían ir a `old/`.
- **`--permitir-sin-categoria`:** sigue adelante aunque haya documentos sin categoría estándar, mostrando la advertencia en el panel.
- **Tests de referencia:** corresponden al archivo **20261209** (lo buscan en `data/raw/` o `data/raw/old/`). Cuando valides un archivo nuevo, actualiza `ARCHIVO_REFERENCIA` y las tablas `CALENDARIO_CON_FORECAST`, `CALENDARIO_SIN_FORECAST`, `FISCAL`, `FACTURACION_2025`, `FACTURACION_2024` y `FOLIOS_2025_SIN_CATEGORIA` en `tests/test_generar_datos.py`. No ajustes los números para que pasen: si no coinciden, el error está en el código o en el Excel.
- **Instalación (una vez):** `pip install -r requirements.txt`.
- **Para ver el panel en local:** `python -m http.server -d docs` y abre `http://localhost:8000`. Si abres el archivo directo (`file://`), el navegador no permite leer el JSON.

### `FORECAST_PENDIENTE`

Al inicio de `generar_datos.py`, `FORECAST_PENDIENTE = {2025}` lista los **años calendario** cuyo forecast en las hojas todavía no es el definitivo. Para esos años las hojas se concilian igual, celda por celda, pero el panel muestra "Forecast pendiente" y "—" en forecast y cumplimiento, y el JSON no lleva esos valores. Cuando el forecast esté listo, quita el año del conjunto y vuelve a generar.

### `INCLUIR_DETALLE`

Al inicio de `generar_datos.py`:

- `INCLUIR_DETALLE = True` (por defecto): el JSON incluye las tablas de **BO abiertas** y de **facturas** (OC, productos, precios, folios, comentarios).
- `INCLUIR_DETALLE = False`: el JSON lleva **solo agregados** (montos por mes, trimestre y categoría, cumplimiento, conciliación) y el panel oculta esas tablas.

## ⚠️ Hoja duplicada: "BBDD Facturacion " (con espacio al final)

| Hoja | Estado | Uso |
|---|---|---|
| `BBDD Facturacion` (sin espacio) | visible | **la correcta**: la usan todas las fórmulas (2023–2026) |
| `BBDD Facturacion ` (con espacio final) | oculta | base antigua de 2025 con otras columnas. **No se lee nunca.** |

El script busca la hoja por **nombre exacto** (sin trim) y valida sus encabezados. Si falta alguno, se detiene con error. `BBDD BO abiertas` pasa por la misma validación. El panel muestra el nombre exacto de la hoja leída, su número de filas y su fecha de corte. Si cambian los nombres de hojas o columnas, ajusta las constantes al inicio de `generar_datos.py`.

## Cálculos (replican el Excel)

| Métrica | Cálculo | Equivalente Excel |
|---|---|---|
| Facturación | Σ `Total moneda marca` de BBDD Facturacion con Proveedor (trim) = marca, y año/mes de la fecha de contabilización | fila 3 |
| Backorder | Σ `Total moneda marca` de BBDD BO abiertas con Marca (trim) = marca, y año/mes de la fecha OC | fila 4 |
| Fact + BO | Facturación + Backorder | fila 5 |
| Forecast | input manual de la fila 6 (mes, trimestre y total) | fila 6 |
| Cumplimiento trimestral | Fact+BO del trimestre / Forecast del trimestre | fila 7 (E, I, M, Q) |
| Cumplimiento anual | Fact+BO total / Forecast total | R7 |
| **Cumplimiento YTD** *(calculada por la app)* | Fact+BO de enero al mes de corte / Forecast de enero al mes de corte (incluye el mes de corte completo) | no existe en el Excel |

- **Hojas de marca:** solo se leen las **visibles** (A2 = "Item" y A6 = "Forecast"). La clave de marca es A1 con trim, no el nombre de la hoja. Las hojas se agrupan por marca (A1) y año (fila 1): "Steelco" y "Steelco 2025" son la misma marca en dos años. Dos hojas para el mismo período bloquean, salvo un bloque fiscal que sea copia idéntica celda por celda de otro (hoy "Pentax 2025" repite el Jul-25 – Jun-26 de "Pentax 2026"): se concilia una sola vez.
- **Bloque fiscal USA** (hoy en Pentax, G-Flex y Durr Dental): se detecta buscando "Item" en la fila 2 a la derecha de la columna S y usa los pares año/mes de sus filas 1–2.

### Selector de año

- **Años:** se detectan solos (años con facturas, BO u hojas). El selector de la cabecera los lista y por defecto abre el año de la fecha de corte más reciente. El año elegido queda en la URL (`?anio=2025`) y en `localStorage` (`cumpl_anio`); un año que no existe se ignora.
- **Alcance:** aplica a Resumen y Ficha (KPIs, gráficos, tablas de BO y facturas, categorías y Vista Excel). Las vistas internas (Conciliación y Cambios) no dependen del año. `?vista=interna` se conserva junto a `?anio=`. En la ficha, *Año fiscal USA* ofrece los años fiscales disponibles, desde el primero completo dentro de la base hasta el en curso; por defecto, el que termina en el año elegido.
- **Años con y sin hoja:** si el Excel tiene hoja de ese año para la marca, se concilia celda por celda. Si no, el bloque se calcula con la misma lógica, sin forecast ("—"). **El panel no muestra esta distinción:** en Resumen y Ficha (textos, etiquetas, tooltips, Vista Excel y selectores de año calendario y fiscal) un período con hoja y uno calculado por la app se ven igual. Solo se ve en Conciliación (`?vista=interna`). Las marcas sin facturas ni BO en un año no aparecen en ese año.
- **Backorder de años anteriores:** el BO de un período es el de las OC de ese período que **siguen pendientes hoy** (la base solo tiene el BO actual). El panel no muestra un aviso por esto; está explicado en *Cómo se calcula* (vista interna).
- **Carga diferida:** el panel baja `index.json`, el archivo del año o año fiscal que se está viendo y los dos años de *Comparar años* (por defecto, el año del corte y el anterior). Los demás años se bajan solo al abrir el detalle de una marca en *Comparar años*.
- **Forecast vacío o 0** = sin forecast: se muestra "—", nunca 0 %. Si los 3 meses de un trimestre están vacíos y el trimestre tiene valor, cada mes recibe trimestre/3, marcado como *derivado*.
- **Categorías:** facturación por "Categoria" y BO por "Grupo". Las estándar son Equipos, Repuestos, Accesorios y Consumibles. Cualquier otro valor va a **Sin categoría**, que se muestra y no se descarta.
- **Montos:** se suma siempre "Total moneda marca". Cada marca se reporta en su moneda, y la vista general compara solo porcentajes y conteos.
- **Conversión de moneda:** las marcas con documentos convertidos (Moneda del documento ≠ Moneda marca) muestran el monto original, el TC de "Parametros Moneda" y el monto convertido.
- **Fecha de corte:** es la máxima fecha de cada BBDD. Q4 se marca *parcial* mientras el corte sea anterior a diciembre. Los años anteriores al corte se muestran completos.

### Comparar años (Resumen)

Sección al final del Resumen que compara las **compras (facturación)** de cada marca entre dos años. Es independiente del selector de año de la cabecera.

- **Controles:** *Año A* (base) y *Año B*. Por defecto, el año del corte contra el anterior (hoy 2025 vs 2026). También hay un filtro de marcas (todas por defecto) y la casilla *Solo marcas con movimiento en ambos años* (compras distintas de 0 en los dos años, dentro del período comparado).
- **Mismo período** (activado por defecto): si uno de los dos años está incompleto (el del corte, cuando el corte no es 31-dic), ambos se comparan del 1 de enero al mismo día y mes del corte. El período se muestra junto al interruptor (ej. "Ene–07 dic"). Si se desactiva, se comparan años completos y una nota avisa que el año en curso está incompleto. Si los dos años están completos, el interruptor no cambia nada.
- **Tabla:** una fila por marca con moneda, compras A, compras B, diferencia (B − A), variación % = (B − A) / A y tendencia. La barra de tendencia se llena con ±100% o más. Si una marca no tuvo compras en un año se muestra "—" y no se calcula la variación % (tampoco si A es 0). La diferencia sí se muestra, tomando como 0 el año sin compras. Es ordenable y, por defecto, va por variación % de mayor a menor; las variaciones sin calcular van al final. **Nunca se suman montos entre marcas: no hay fila de total.** No incluye backorder.
- **Detalle (clic en una marca):** compras de la marca en todos los años con el mismo período (los dos años elegidos destacados), compras por mes A vs B (con *Mismo período*, el mes del corte va parcial en ambos años y los meses siguientes quedan vacíos) y una tabla con los datos de los gráficos. El **desglose por categoría** (Equipos, Repuestos, Accesorios, Consumibles, Sin categoría) se muestra solo si los dos años tienen las categorías completas. Esos años se definen en la constante `ANIOS_CON_CATEGORIAS` de `generar_datos.py` (hoy 2025 y 2026); el año del corte se agrega siempre. Si hay filas sin categoría, se ven en *Sin categoría*.
- **Datos:** cada `<año>.json` trae por marca `compras.anual` y `compras.alCorte` (total, 12 meses y categorías, sin folios), e `index.json` trae `meta.compras` (corte, año incompleto y años con categorías).
- **Tests:** la suma por marca con *Mismo período* es igual a la suma de facturas entre el 1-ene y el día y mes del corte de cada año, leída directo del Excel. Sin *Mismo período* es igual al total anual. La lógica del panel (`Comparar` en `app.js`, corrida con node) no calcula la variación con A = 0 y no genera fila de total.

## Recálculo de las BBDD (sin depender de las columnas con fórmula)

Para cada fila con datos de `BBDD Facturacion` y `BBDD BO abiertas`, el script recalcula en Python todo lo que hoy calculan las fórmulas, a partir de los datos crudos:

| Dato | Cómo se recalcula |
|---|---|
| Marca | `Parametros Proveedor`: nombre del proveedor (A) → marca (B), con trim. |
| Año y Mes | Desde la fecha. |
| Categoría | `Diccionario Categorias`. Facturación: folio (B) → categoría (C). BO: producto (G) → categoría (H). Los números y textos se comparan normalizados, así que un folio guardado como texto encuentra al mismo folio numérico. Con códigos repetidos se usa la primera aparición (como XLOOKUP) y se avisa si las categorías difieren. |
| Moneda marca, TC y Total moneda marca | `Parametros Moneda`: A:B (marca → moneda de reporte) y D:E (`ORIGEN>DESTINO` → multiplicador). Si la moneda de la fila está vacía o es igual a la de reporte, TC = 1. En BO, `Total Neto ME = Precio × Cantidad pdte`. |

- **Comparación fila por fila:** lo recalculado se compara contra el valor cacheado de cada columna con fórmula. Si una fila tiene la fórmula vacía o un valor distinto, el script indica la fila exacta de Excel, con su folio u OC, y termina con error. Un caso real: al insertar facturas al medio de la base, quedaron filas sin fórmulas y una marca perdió facturación sin que ninguna hoja de marca lo mostrara.
- **Única excepción:** una fila con Cantidad pdte = 0 y monto 0 donde solo difiere la categoría queda como aviso, porque no mueve ningún número.
- **Filas ignoradas:** las filas sin ningún dato crudo, como las filas del final con fórmulas arrastradas, se ignoran.
- **Panel:** usa los valores recalculados.

## Validaciones (solo marcas con hoja visible)

- **Categorías (estricto):** la facturación del año de corte y del año fiscal en curso, y el BO pendiente de esos meses, debe estar en Equipos, Repuestos, Accesorios o Consumibles. Las filas que no cumplen se listan con fila, marca, fecha, folio u OC, producto, descripción y monto. Es error por defecto, o advertencia con `--permitir-sin-categoria` (o si el monto es 0).
- **Categorías (años anteriores):** solo aviso, separado por causa: "folio no está en el Diccionario", "categoría vacía en el Diccionario" o "categoría no estándar" (por ejemplo "Implantes"). Esas filas van a **Sin categoría**.
- **Control de cuadre:** por marca, la suma de los años del panel debe ser igual al total de la base, en facturación y en BO pendiente. Si no cuadra, bloquea. La tabla se ve en la pestaña Conciliación (`?vista=interna`).
- **Avisos de la exportación** (no bloquean): forecast idéntico celda por celda entre dos períodos de la misma marca; línea de BO pendiente de una marca con hoja sin "Referencia"; fecha máxima del BO más de 30 días antes que la de facturación (exportación posiblemente cortada); mismo folio del mismo proveedor registrado más de una vez (se suman todos).
- **Monedas:** cada documento debe estar en la moneda de reporte de su marca o tener un tipo de cambio definido. Si no, es error. Ejemplo real: Steelco tiene una línea en CLP (OC 1588/26), que hoy se convierte con `CLP>EUR`.
- **Parametros Moneda:** todos los tipos de cambio deben ser numéricos. Un TC guardado como texto es error, con la celda indicada.
- **Marcas sin hoja:** las marcas sin hoja de marca visible no se validan.

## Conciliación

`generar_datos.py` compara lo recalculado con los valores cacheados de **cada celda** de cada hoja de marca visible y de cada bloque (calendario y fiscal):

- **Filas comparadas:** 3 a 7 (Facturación, Backorder, Fact+BO, Forecast y Cumplimiento, este último solo en Q1–Q4 y Total), 11 a 15 (BO por categoría) y 19 a 23 (facturación por categoría).
- **Columnas:** meses, trimestres, total y % de participación. En el bloque calendario son B–S; en el fiscal, las equivalentes.
- **Celdas comparadas:** 253 por bloque con hoja. Con el archivo 20261209 son 19 bloques (12 de 2026, 4 de 2025 y 3 fiscales Jul-25 – Jun-26): 4.807 celdas. Los períodos sin hoja se listan aparte como calculados por la app.
- **Forecast mensual:** se compara contra la celda del Excel. Un mes derivado (trimestre/3) es una celda vacía en el Excel.

La tolerancia es 0,01 en montos y 0,0001 en %. Si una celda no cuadra, el script falla e indica la hoja y la celda exactas. La pestaña **Conciliación** del panel (`?vista=interna`) muestra el conteo por bloque y la tabla resumen. Una estructura de hoja inesperada o fechas inválidas también bloquean la publicación.

### Vista Excel en la ficha

La ficha de cada marca empieza con la tabla **"Vista Excel"**, con solo el título del período debajo (por ejemplo "Año fiscal USA (Jul-24 – Jun-25)"). Replica el formato de la hoja de marca: bloque principal, BO por categoría y facturación por categoría, con meses, trimestres, total y % de participación. Responde al selector *Año calendario / Año fiscal USA*.

- **Tooltips:** cada celda explica su cálculo con la fila del formato, sin nombrar una hoja concreta, por ejemplo `Fila 4 · Abr · Σ BBDD BO abiertas 'Total moneda marca' | Marca=Steelco, Año OC=2026, Mes=abril`.
- **Sin forecast:** la fila Forecast muestra "—" en todas las celdas (meses, trimestres y total) y el cumplimiento "—".
- **Formato:**
  - trimestres sombreados y Total en negrita;
  - Cumplimiento con el semáforo; sin forecast muestra "—";
  - forecast derivado en cursiva;
  - meses posteriores al corte en gris y Q4 marcado como *parcial*.
- **En el celular:** la tabla se desplaza dentro de su recuadro con la columna de etiquetas fija.
- **Copiar tabla:** el botón copia el bloque visible como texto separado por tabulaciones, para pegarlo en Excel.

## Cambios vs versión anterior

- **Versión anterior:** es el archivo de fecha más reciente en `data/raw/old/` que sea anterior al actual. Si no hay, el paso se omite con un aviso.
- **Qué se compara:** ambas versiones se calculan con la misma lógica y se comparan por marca, período y mes (forecast y cumplimiento no se comparan en años con forecast pendiente): Facturación, BO, Fact+BO y cumplimientos trimestrales y anuales.

Cada diferencia se explica con los documentos que la causan: folios agregados, eliminados o modificados (con la OC que mencionan en Comentarios) y líneas de OC (Referencia + Producto) con cambio en Cantidad pdte o monto. La suma del detalle explica exactamente la diferencia del mes. Cada documento se clasifica así:

| Clase | Casos |
|---|---|
| ✔ **ESPERABLE** | BO que baja porque se facturó (hay una factura nueva que menciona la OC) · factura nueva posterior al corte anterior · OC nueva |
| ⚠ **REVISAR** | folio nuevo con fecha retroactiva · folio que desaparece, cambia de monto o de fecha · BO que sube en una OC antigua · BO que baja o desaparece sin una factura nueva que mencione la OC · cambio de categoría · cambio de forecast · cambio en `Parametros Moneda` |

- **Tipo de cambio:** un cambio de tipo de cambio, o la incorporación de una marca a `Parametros Moneda`, cambia montos sin que cambien los documentos. Se reporta como causa aparte.
- **Reporte detallado:** queda en `reportes/cambios_<anterior>_a_<actual>.md`, que no se sube.
- **En el JSON:** solo va un resumen por marca y mes, sin OC, productos ni precios, para la pestaña **Cambios vs versión anterior** del panel (`?vista=interna`).

## Control de acceso

1. `index.html` compara el correo (sin distinguir mayúsculas) con `ACCESO.autorizados` en `docs/login.js`.
2. Si el correo está autorizado, genera un código de 6 dígitos que vence en 15 minutos y lo envía con EmailJS. El envío tiene un timeout de 15 segundos y muestra "No se pudo enviar el código: <motivo>" si falla. Hay que esperar 45 segundos entre reenvíos.
3. Con el código correcto, guarda `cumpl_auth` en `sessionStorage` y abre `panel.html`. El flag es **propio de este sitio**: EERR usa `eerr_auth`. Ambos sitios comparten el dominio `juan-martin-g.github.io`, así que con un mismo flag entrar a uno daría acceso al otro.
4. La sesión se pierde con **Cerrar sesión** o al cerrar la pestaña.

Para agregar o quitar personas, edita `ACCESO.autorizados` en `docs/login.js` y haz push. El navegador debe poder llegar a `api.emailjs.com`, y algunas redes o firewalls lo bloquean.

## Limitaciones (decisión informada)

- **Los JSON son públicos.** Los archivos de `docs/datos/` se pueden descargar directo por su URL (`…/GEMCO-Cumplimiento-Proveedores/datos/2026.json`) y además está en el repo público con todo su historial. Cualquiera que lo busque ve los números sin pasar por el login. Con `INCLUIR_DETALLE = False` se publica menos (sin OC, productos ni precios), pero los agregados siguen siendo públicos. Los JSON de versiones anteriores quedan en el historial de git.
- **El login es solo una barrera básica,** no seguridad real. Todo se valida en el navegador: el código se genera y se verifica en el cliente, y la lista de correos y la Public Key de EmailJS quedan visibles en el código fuente. Sirve para evitar accesos casuales e indexación (`noindex`), no para proteger los datos frente a alguien decidido.
- **Valores cacheados:** las BBDD se recalculan en Python, pero la conciliación y la comparación fila por fila usan los valores cacheados del Excel. Por eso el archivo debe estar guardado desde Excel con las fórmulas calculadas.
- **Reporte de cambios:** la clasificación ESPERABLE/REVISAR se basa en reglas. Para saber si un BO bajó porque se facturó, busca facturas nuevas que mencionen la OC en Comentarios u "Orden de compra" (formato `1450/26`). Un BO recibido sin factura, o una factura que no menciona la OC, queda como REVISAR.
- **YTD:** incluye el mes de corte completo, aunque ese mes todavía no termine.
- **BO por período:** el BO de cada período considera solo las OC fechadas dentro del período, igual que el Excel. Para años anteriores es el BO que sigue pendiente hoy, no el que existía en ese momento.
- **Conexión a internet:** el panel necesita internet para cargar Chart.js (cdnjs) y el SDK de EmailJS (jsDelivr), ambos con verificación SRI.
