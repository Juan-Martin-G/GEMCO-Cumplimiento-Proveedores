"""
Tests de generar_datos.py

- Regresión con los valores de referencia validados contra el Excel 20261209
  (datos desde 2023, una hoja por marca y año). Requieren ese archivo en
  data/raw/ o data/raw/old/; si no está, se omiten.
- Selección del archivo, validaciones, reglas de negocio, años y comparación entre
  versiones con libros sintéticos (no requieren el Excel real).

    pytest tests/ -v
"""

import json
import re
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path

import openpyxl
import pytest

import generar_datos as gd

RAIZ = Path(__file__).resolve().parent.parent
ARCHIVO_REFERENCIA = "20261209"


# ──────────────────────────────────────────────────────────────────────
# Excel real de referencia (20261209)
# ──────────────────────────────────────────────────────────────────────

def _excel_referencia():
    raw = RAIZ / "data" / "raw"
    carpetas = [raw] + [p for p in raw.iterdir() if p.is_dir()] if raw.is_dir() else []
    for c in carpetas:
        for p in c.glob(f"{ARCHIVO_REFERENCIA}*.xlsx"):
            if not p.name.startswith("~$"):
                return p
    return None


@pytest.fixture(scope="module")
def res():
    ruta = _excel_referencia()
    if ruta is None:
        pytest.skip(f"No está el Excel {ARCHIVO_REFERENCIA} en data/raw/ ni en data/raw/old/.")
    return gd.calcular(ruta)


@pytest.fixture(scope="module")
def datos(res):
    return gd.serializar(res, incluir_detalle=True)


def periodo(datos, archivo):
    return datos["archivos"][archivo]


def marca(datos, nombre, archivo="2026.json"):
    return next(m for m in periodo(datos, archivo)["marcas"] if m["nombre"] == nombre)


def bloque(datos, nombre, archivo="2026.json"):
    return marca(datos, nombre, archivo)["bloque"]["calc"]


def pct(v, decimales=1):
    return None if v is None else round(v * 100, decimales)


# Año calendario 2026 · marca, moneda, fact, bo, forecast, cumpl anual, trimestres (None = sin forecast)
CALENDARIO_CON_FORECAST = [
    ("Steelco", "EUR", 1700699, 82507.06, 1250000, 142.7, [86.4, 50.8, 197.6, 235.9]),
    ("Melag", "EUR", 297401, 66875.4, 520200, 70.0, [146.3, 141.9, 30.9, 59.4]),
    ("Pentax", "USD", 824952, 14564.74, 1249999.2, 67.2, [97.2, 59.2, 79.9, 32.4]),
    ("Eurosets", "EUR", 842992, 1095067.75, 800000, 242.3, [71.5, 97.4, 131.4, 668.7]),
    ("Creo Medical", "USD", 94133, 49891, 90000, 160.0, [41.6, None, None, None]),
    ("Bien Air", "USD", 58514.4, 0, 50400, 116.1, [104.3, 83.5, 249.6, 27.1]),
]

CALENDARIO_SIN_FORECAST = [
    ("DDC Dolphin", 53479, 0),
    ("Yipak", 147402, 0),
    ("Franklab", 3913, 10930.8),
    ("G-Flex", 80574.2, 1102),
    ("Durr Dental", 89614, 0),
    ("Normmed", 34522.1, 0),
]

# Fiscal Jul-25 – Jun-26: marca, fact, bo, cumpl anual, trimestres
FISCAL = [
    ("Pentax", 1211512, 0, 96.9, [62.6, 168.7, 97.2, 59.2]),
    ("G-Flex", 149250.4, 0, None, [None, None, None, None]),
    ("Durr Dental", 41870, 0, None, [None, None, None, None]),
]

# Facturación por año (moneda de cada marca), validada con el usuario
FACTURACION_2025 = {
    "Steelco": 845160, "Melag": 252815, "Pentax": 1256663, "Eurosets": 725582, "Creo Medical": 376501,
    "G-Flex": 171041.4, "Yipak": 130098, "Bien Air": 41815, "DDC Dolphin": 14756, "Normmed": 14013,
    "Franklab": 10815, "Durr Dental": 4118,
}
FACTURACION_2024 = {"Pentax": 1546502, "Steelco": 868109, "Eurosets": 483968}   # Pentax incluye la factura de Pentax Medical Inc

# Facturas 2025 sin categoría que deben quedar con aviso. Con el Excel 20261209 ya están todas
# categorizadas (las últimas: Eurosets 250000435, 250000934 y 250001243 → Consumibles).
FOLIOS_2025_SIN_CATEGORIA = set()


@pytest.mark.parametrize("nombre,moneda,fact,bo,fc,cumpl,trims", CALENDARIO_CON_FORECAST)
def test_calendario_con_forecast(datos, nombre, moneda, fact, bo, fc, cumpl, trims):
    c = bloque(datos, nombre)
    assert marca(datos, nombre)["moneda"] == moneda
    assert c["total"]["fact"] == pytest.approx(fact, abs=0.01)
    assert c["total"]["bo"] == pytest.approx(bo, abs=0.01)
    assert c["total"]["fc"] == pytest.approx(fc, abs=0.01)
    assert pct(c["total"]["cumpl"]) == cumpl
    assert [pct(t["cumpl"]) for t in c["trims"]] == trims


@pytest.mark.parametrize("nombre,fact,bo", CALENDARIO_SIN_FORECAST)
def test_calendario_sin_forecast(datos, nombre, fact, bo):
    c = bloque(datos, nombre)
    assert c["total"]["fact"] == pytest.approx(fact, abs=0.01)
    assert c["total"]["bo"] == pytest.approx(bo, abs=0.01)
    assert c["tieneForecast"] is False
    # Sin forecast = "—" (None), nunca 0 %
    assert c["total"]["cumpl"] is None and c["ytd"]["cumpl"] is None
    assert all(t["cumpl"] is None for t in c["trims"])


@pytest.mark.parametrize("nombre,fact,bo,cumpl,trims", FISCAL)
def test_bloque_fiscal(datos, nombre, fact, bo, cumpl, trims):
    b = marca(datos, nombre, "fiscal_2025-2026.json")["bloque"]
    assert b["titulo"] == "Año fiscal USA (Jul-25 – Jun-26)" and b["origen"] == "excel"
    c = b["calc"]
    assert c["total"]["fact"] == pytest.approx(fact, abs=0.01)
    assert c["total"]["bo"] == pytest.approx(bo, abs=0.01)
    assert pct(c["total"]["cumpl"]) == cumpl
    assert [pct(t["cumpl"]) for t in c["trims"]] == trims


@pytest.mark.parametrize("nombre,fact", FACTURACION_2025.items())
def test_facturacion_2025(datos, nombre, fact):
    assert bloque(datos, nombre, "2025.json")["total"]["fact"] == pytest.approx(fact, abs=0.01)


@pytest.mark.parametrize("nombre,fact", FACTURACION_2024.items())
def test_facturacion_2024(datos, nombre, fact):
    assert bloque(datos, nombre, "2024.json")["total"]["fact"] == pytest.approx(fact, abs=0.01)


def test_columna_etiquetas_fiscal(datos):
    col = {x["marca"]: (x["hoja"], gd.col_letra(x["c0"])) for x in datos["index"]["conciliacion"] if x["tipo"] == "fiscal"}
    assert col == {"Pentax": ("Pentax 2026", "U"), "G-Flex": ("G-Flex", "V"), "Durr Dental": ("Durr Dental", "U")}


def test_conciliacion_y_validaciones(datos):
    r = datos["index"]["resumen"]
    # 253 celdas por bloque (filas 3–7, 11–15 y 19–23) × 19 bloques con hoja:
    # 12 de 2026 + 4 de 2025 (Steelco, Melag, Pentax, Normmed) + 3 fiscales (el de "Pentax 2025" es copia y se concilia una vez)
    assert r["bloquesConHoja"] == 19
    assert r["comparaciones"] == 253 * 19
    assert r["diferencias"] == 0
    assert r["erroresBloqueantes"] == 0


BLOQUES = ([(n, "cal-2026") for n in [
    "Steelco", "Melag", "DDC Dolphin", "Yipak", "Franklab", "Pentax", "Creo Medical",
    "G-Flex", "Bien Air", "Durr Dental", "Eurosets", "Normmed"]]
    + [(n, "cal-2025") for n in ["Steelco", "Melag", "Pentax", "Normmed"]]
    + [(n, "fis-2025-2026") for n in ["Pentax", "G-Flex", "Durr Dental"]])


def _archivo(id_bloque):
    return f"{id_bloque[4:]}.json" if id_bloque.startswith("cal-") else f"fiscal_{id_bloque[4:]}.json"


@pytest.mark.parametrize("nombre,id_bloque", BLOQUES)
def test_vista_excel_cuadra_celda_a_celda(datos, nombre, id_bloque):
    conc = next(x for x in datos["index"]["conciliacion"] if x["marca"] == nombre and x["id"] == id_bloque)
    assert conc["celdas"]["n"] == 253
    assert conc["celdas"]["fallas"] == []
    b = marca(datos, nombre, _archivo(id_bloque))["bloque"]
    assert b["id"] == id_bloque and b["celdas"] == {"n": 253, "ok": 253}
    vx = b["vista"]
    assert [c["etiqueta"] for c in vx["columnas"]][:5] == (["Ene", "Feb", "Mar", "Q1", "Abr"] if id_bloque.startswith("cal") else ["Jul", "Ago", "Sep", "Q1", "Oct"])
    assert [f["fila"] for f in vx["filas"]] == [3, 4, 5, 6, 7, 11, 12, 13, 14, 15, 19, 20, 21, 22, 23]
    # Totales de la vista = totales de la ficha
    fila = {f["clave"]: f for f in vx["filas"]}
    assert fila["fact"]["valores"][-1] == pytest.approx(b["calc"]["total"]["fact"])
    assert fila["bo_total"]["valores"][-1] + 0 == pytest.approx(sum(b["calc"]["catB"][c] for c in gd.CATEGORIAS))
    if not b["calc"]["tieneForecast"]:
        assert all(v is None for v in fila["cumpl"]["valores"])        # sin forecast: "—", nunca 0 %


def test_lee_hoja_exacta_e_ignora_filas_vacias(datos):
    meta = datos["index"]["meta"]
    assert meta["fact"]["hoja"] == "BBDD Facturacion"
    assert meta["fact"]["filas"] == 1445
    assert meta["bo"]["filas"] == 1936          # sin las filas finales que solo tienen fórmulas
    assert meta["fechaArchivo"] == "2026-12-09"
    assert any("BBDD␣Facturacion␣" in p["titulo"] for p in datos["index"]["problemas"])


def test_hojas_de_marca_agrupadas_por_marca_y_anio(datos):
    hojas = {m["nombre"]: m["hojas"] for m in datos["index"]["marcas"]}
    assert list(hojas) == ["Steelco", "Melag", "DDC Dolphin", "Yipak", "Franklab", "Pentax", "Creo Medical",
                           "G-Flex", "Bien Air", "Durr Dental", "Eurosets", "Normmed"]
    assert hojas["Steelco"] == ["Steelco", "Steelco 2025"]
    assert hojas["Pentax"] == ["Pentax 2026", "Pentax 2025"]
    assert hojas["Creo Medical"] == ["Creomedical"] and hojas["Bien Air"] == ["Bien Air "]
    assert marca(datos, "Steelco", "2025.json")["bloque"]["hoja"] == "Steelco 2025"
    assert marca(datos, "Steelco", "2026.json")["bloque"]["hoja"] == "Steelco"
    # El bloque fiscal de "Pentax 2025" es copia del de "Pentax 2026": se concilia una sola vez
    assert any(p["nivel"] == "info" and '"Pentax 2025"' in p["titulo"] and "copia idéntica" in p["titulo"] for p in datos["index"]["problemas"])


def test_conversion_de_moneda(datos):
    eu = marca(datos, "Eurosets")
    assert {"orig": "USD", "dest": "EUR", "tc": 0.9} in eu["bloque"]["paresConversion"]
    f = next(r for r in eu["detalle"]["facturas"] if r["folio"] == "260001299")
    assert f["monedaOrig"] == "USD" and f["montoOrig"] == 5000 and f["total"] == pytest.approx(4500)
    ba = marca(datos, "Bien Air")
    f = next(r for r in ba["detalle"]["facturas"] if r["folio"] == "266002687")
    assert f["monedaOrig"] == "EUR" and f["total"] == pytest.approx(3045 * 1.12)


def test_ytd_es_enero_a_mes_de_corte(datos):
    c = bloque(datos, "Steelco")
    y = c["ytd"]
    assert y["nMeses"] == 12 and y["hasta"] == {"anio": 2026, "mes": 11}      # corte 10-12-2026
    assert y["cumpl"] == pytest.approx(y["factbo"] / y["fc"])
    assert [t["estado"] for t in c["trims"]] == ["cerrado", "cerrado", "cerrado", "cerrado"]
    # En un año anterior el YTD es el año completo
    y24 = bloque(datos, "Steelco", "2024.json")["ytd"]
    assert y24["nMeses"] == 12 and y24["completo"] is True


def test_sin_detalle_no_incluye_oc_productos_ni_precios(res, datos):
    linea = marca(datos, "Steelco")["detalle"]["bo"][0]            # una línea real de BO pendiente
    d = gd.serializar(res, incluir_detalle=False)
    assert all("detalle" not in m for a in d["archivos"].values() for m in a["marcas"])
    texto = json.dumps(d, ensure_ascii=False, default=str)
    for campo in ('"referencia"', '"producto"', '"precio"', '"folio"', '"descripcion"', linea["referencia"], linea["producto"]):
        assert campo not in texto


# ──────────────────────────────────────────────────────────────────────
# Selector de año y JSON por año
# ──────────────────────────────────────────────────────────────────────

def test_selector_lista_exactamente_los_anios_de_la_base(datos):
    idx = datos["index"]
    assert [a["anio"] for a in idx["anios"]] == [2023, 2024, 2025, 2026]
    assert idx["meta"]["anioDefecto"] == 2026 == idx["meta"]["anioCorte"]
    assert {a["archivo"] for a in idx["anios"]} | {f["archivo"] for f in idx["fiscales"]} == set(datos["archivos"])
    assert [f["id"] for f in idx["fiscales"]] == ["2023-2024", "2024-2025", "2025-2026", "2026-2027"]
    # Sin movimientos (ni facturas ni BO) y sin hoja: no aparecen en ese año
    a = {x["anio"]: x for x in idx["anios"]}
    assert a[2024]["sinMovimientos"] == ["DDC Dolphin"] and a[2023]["sinMovimientos"] == ["Creo Medical"]
    assert a[2025]["conHoja"] == ["Steelco", "Melag", "Pentax", "Normmed"]


def _total_excel(ruta, hoja, col_marca, col_total):
    """Σ de la columna "Total moneda marca" por marca, leída directo del cache del Excel (independiente del recálculo)."""
    ws = openpyxl.load_workbook(ruta, data_only=True, read_only=True)[hoja]
    filas = ws.iter_rows(values_only=True)
    enc = [gd.txt(h) for h in next(filas)]
    im, it = enc.index(col_marca), enc.index(col_total)
    tot = defaultdict(float)
    for f in filas:
        if isinstance(f[it], (int, float)):
            tot[gd.clave(f[im])] += f[it]
    return tot


def test_suma_de_anios_igual_total_base_por_marca(datos):
    ruta = _excel_referencia()
    base_f = _total_excel(ruta, gd.HOJA_FACTURACION, "Proveedor", "Total moneda marca")
    base_b = _total_excel(ruta, gd.HOJA_BO, "Marca", "Total moneda marca")
    for m in datos["index"]["marcas"]:
        suma_f = sum(x["bloque"]["calc"]["total"]["fact"] for a in datos["index"]["anios"]
                     for x in datos["archivos"][a["archivo"]]["marcas"] if x["clave"] == m["clave"])
        suma_b = sum(x["bloque"]["calc"]["total"]["bo"] for a in datos["index"]["anios"]
                     for x in datos["archivos"][a["archivo"]]["marcas"] if x["clave"] == m["clave"])
        assert suma_f == pytest.approx(base_f[m["clave"]], abs=0.01), m["nombre"]
        assert suma_b == pytest.approx(base_b[m["clave"]], abs=0.01), m["nombre"]
    assert all(c["ok"] for c in datos["index"]["cuadre"]) and len(datos["index"]["cuadre"]) == 12


# ── Comparar años (Resumen): compras por marca ──

def _facturas_excel(ruta):
    """(marca, fecha, total) de cada factura, leído directo del cache del Excel (independiente del recálculo)."""
    ws = openpyxl.load_workbook(ruta, data_only=True, read_only=True)[gd.HOJA_FACTURACION]
    filas = ws.iter_rows(values_only=True)
    enc = [gd.txt(h) for h in next(filas)]
    im, ifec, it = enc.index("Proveedor"), enc.index("Fecha de contabilización"), enc.index("Total moneda marca")
    return [(gd.clave(f[im]), f[ifec], f[it]) for f in filas
            if isinstance(f[it], (int, float)) and isinstance(f[ifec], (datetime, date))]


def _compras_excel(datos, hasta_corte):
    corte = datetime.strptime(datos["index"]["meta"]["compras"]["corte"], "%Y-%m-%d")
    tot = defaultdict(float)
    for mc, fecha, total in _facturas_excel(_excel_referencia()):
        if not hasta_corte or (fecha.month, fecha.day) <= (corte.month, corte.day):
            tot[(mc, fecha.year)] += total
    return tot


def _compras_json(datos, clave_compras):
    return {(m["clave"], a["anio"]): m["compras"][clave_compras]["total"]
            for a in datos["index"]["anios"] for m in datos["archivos"][a["archivo"]]["marcas"]}


def test_comparar_mismo_periodo_igual_facturas_hasta_el_dia_y_mes_del_corte(datos):
    meta = datos["index"]["meta"]["compras"]
    assert meta["corte"] == datos["index"]["meta"]["fact"]["corte"] == "2026-12-07"
    assert meta["anioIncompleto"] == 2026
    esperado, json_ = _compras_excel(datos, hasta_corte=True), _compras_json(datos, "alCorte")
    claves_marca = {m["clave"] for m in datos["index"]["marcas"]}
    for (mc, anio), total in esperado.items():
        if mc in claves_marca:                                  # solo marcas con hoja (las del panel)
            assert json_.get((mc, anio), 0.0) == pytest.approx(total, abs=0.01), (mc, anio)
    for k, v in json_.items():
        assert v == pytest.approx(esperado.get(k, 0.0), abs=0.01), k
    # Referencias: Ene–07 dic de cada año
    assert json_[("steelco", 2025)] == pytest.approx(845143) and json_[("steelco", 2026)] == pytest.approx(1700699)
    assert json_[("pentax", 2024)] == pytest.approx(939168)


def test_comparar_anio_completo_igual_total_anual(datos):
    esperado, json_ = _compras_excel(datos, hasta_corte=False), _compras_json(datos, "anual")
    for k, v in json_.items():
        assert v == pytest.approx(esperado.get(k, 0.0), abs=0.01), k
    for a in datos["index"]["anios"]:
        for m in datos["archivos"][a["archivo"]]["marcas"]:
            c = m["compras"]
            assert c["anual"]["total"] == pytest.approx(m["bloque"]["calc"]["total"]["fact"], abs=0.01)
            assert sum(c["anual"]["meses"]) == pytest.approx(c["anual"]["total"], abs=0.01)
            assert sum(c["anual"]["cat"].values()) == pytest.approx(c["anual"]["total"], abs=0.01)
            assert sum(c["alCorte"]["cat"].values()) == pytest.approx(c["alCorte"]["total"], abs=0.01)
    assert json_[("pentax", 2024)] == pytest.approx(1546502)        # = facturación 2024 del panel
    assert datos["index"]["meta"]["compras"]["aniosConCategorias"] == [2025, 2026]


def test_comparar_logica_del_panel(datos, tmp_path):
    """Corre la lógica pura de docs/app.js (objeto Comparar) con Node sobre los JSON reales."""
    import shutil
    import subprocess
    if not shutil.which("node"):
        pytest.skip("Node no está instalado: no se puede probar la lógica JS del panel.")
    for nombre, contenido in {**datos["archivos"], "index.json": datos["index"]}.items():
        (tmp_path / nombre).write_text(json.dumps(contenido, ensure_ascii=False), encoding="utf-8")
    script = tmp_path / "prueba.js"
    script.write_text(r"""
const assert = require('assert');
const fs = require('fs');
const path = require('path');
const { Comparar } = require(process.argv[2]);
const dir = process.argv[3];
const leer = f => JSON.parse(fs.readFileSync(path.join(dir, f), 'utf8'));
const idx = leer('index.json');
const per = Object.fromEntries(idx.anios.map(a => [a.anio, leer(a.archivo)]));
const info = { anioIncompleto: idx.meta.compras.anioIncompleto };
const total = (anio, clave, k) => { const m = per[anio].marcas.find(x => x.clave === clave); return m ? m.compras[k].total : 0; };

// "Mismo período": solo si uno de los años está incompleto (2026)
assert.strictEqual(Comparar.usaCorte(info, 2025, 2026, true), true);
assert.strictEqual(Comparar.usaCorte(info, 2023, 2024, true), false);
assert.strictEqual(Comparar.usaCorte(info, 2025, 2026, false), false);

// Variación %: no se calcula si A es 0 o si falta un año
assert.strictEqual(Comparar.variacion(0, 100), null);
assert.strictEqual(Comparar.variacion(null, 100), null);
assert.strictEqual(Comparar.variacion(100, null), null);
assert.strictEqual(Comparar.variacion(100, 150), 0.5);
const falso = (clave, t) => ({ marcas: [{ clave, compras: { anual: { total: t, meses: [], cat: {} }, alCorte: { total: t, meses: [], cat: {} } } }] });
const [r0] = Comparar.filas([{ clave: 'x', nombre: 'X', moneda: 'EUR' }], falso('x', 0), falso('x', 500), false);
assert.strictEqual(r0.a, null); assert.strictEqual(r0.pct, null); assert.strictEqual(r0.dif, 500);

for (const [a, b, mismo] of [[2025, 2026, true], [2025, 2026, false], [2023, 2024, true]]) {
  const alCorte = Comparar.usaCorte(info, a, b, mismo);
  const k = alCorte ? 'alCorte' : 'anual';
  const filas = Comparar.filas(idx.marcas, per[a], per[b], alCorte);
  // Una fila por marca y ninguna fila de total entre marcas
  assert.strictEqual(filas.length, idx.marcas.length);
  assert.deepStrictEqual(filas.map(r => r.clave).sort(), idx.marcas.map(m => m.clave).sort());
  assert.ok(filas.every(r => !/total/i.test(r.nombre) && idx.marcas.some(m => m.clave === r.clave && m.nombre === r.nombre)));
  for (const r of filas) {
    const ta = total(a, r.clave, k), tb = total(b, r.clave, k);
    assert.strictEqual(r.a, ta ? ta : null, `${r.nombre} ${a}`);
    assert.strictEqual(r.b, tb ? tb : null, `${r.nombre} ${b}`);
    if (!ta || !tb) assert.strictEqual(r.pct, null, `${r.nombre}: sin variación si falta un año`);
    else assert.ok(Math.abs(r.pct - (tb - ta) / ta) < 1e-12);
  }
}
// Steelco Ene–07 dic: 845.143 (2025) → 1.700.699 (2026)
const st = Comparar.filas(idx.marcas, per[2025], per[2026], true).find(r => r.clave === 'steelco');
assert.ok(Math.abs(st.a - 845143) < 0.01 && Math.abs(st.b - 1700699) < 0.01);
// Orden por variación %: vacíos al final
const ord = Comparar.ordenar(Comparar.filas(idx.marcas, per[2023], per[2024], false), 'pct', -1);
const vacios = ord.findIndex(r => r.pct == null);
assert.ok(vacios === -1 || ord.slice(vacios).every(r => r.pct == null));
assert.strictEqual(Comparar.etiquetaPeriodo(new Date(2026, 11, 7), true), 'Ene–07 dic');
assert.strictEqual(Comparar.etiquetaPeriodo(new Date(2026, 11, 7), false), 'Ene–Dic');
console.log('ok');
""", encoding="utf-8")
    r = subprocess.run(["node", str(script), str(RAIZ / "docs" / "app.js"), str(tmp_path)], capture_output=True, text=True, encoding="utf-8")
    assert r.returncode == 0 and r.stdout.strip() == "ok", r.stderr or r.stdout


def test_anio_sin_forecast_muestra_guion(datos):
    # 2023 y 2024: sin hoja → sin forecast; cumplimiento "—" (None), nunca 0 %
    for archivo in ("2023.json", "2024.json"):
        p = periodo(datos, archivo)
        assert p["forecastPendiente"] is False
        for m in p["marcas"]:
            b = m["bloque"]
            assert b["origen"] == "app" and b["hoja"] is None and b["rotulo"] == gd.ROTULO_APP
            assert b["calc"]["tieneForecast"] is False and b["calc"]["total"]["cumpl"] is None
            assert all(t["cumpl"] is None for t in b["calc"]["trims"])
    # 2025: forecast pendiente → no se publica forecast ni cumplimiento, aunque la hoja lo tenga
    p = periodo(datos, "2025.json")
    assert p["forecastPendiente"] is True and 2025 in gd.FORECAST_PENDIENTE
    for m in p["marcas"]:
        b, c = m["bloque"], m["bloque"]["calc"]
        assert b["forecastPendiente"] is True and c["tieneForecast"] is False
        assert c["total"]["fc"] is None and c["total"]["cumpl"] is None and c["ytd"]["cumpl"] is None
        assert all(t["fc"] is None and t["cumpl"] is None for t in c["trims"]) and all(x["fc"] is None for x in c["meses"])
        fila = {f["clave"]: f for f in b["vista"]["filas"]}
        assert all(v is None for v in fila["forecast"]["valores"] + fila["cumpl"]["valores"] + fila["forecast"]["celda"])
    # …pero la hoja se concilia igual (celdas de forecast incluidas), sin publicar el valor
    conc = next(x for x in datos["index"]["conciliacion"] if x["marca"] == "Steelco" and x["id"] == "cal-2025")
    fc = next(i for i in conc["conc"] if i["fila"] == 6)
    assert fc["ok"] and fc["oculto"] and fc["excel"] is None and fc["app"] is None


def test_json_de_cada_anio_solo_contiene_ese_anio(datos):
    for a in datos["index"]["anios"]:
        p = periodo(datos, a["archivo"])
        anio = a["anio"]
        assert p["anio"] == anio and p["marcas"]
        for m in p["marcas"]:
            b = m["bloque"]
            assert {x["anio"] for x in b["meses"]} == {anio}
            assert {x["anio"] for x in b["calc"]["meses"]} == {anio}
            assert {c["anio"] for c in b["vista"]["columnas"] if c["tipo"] == "mes"} == {anio}
            for r in m["detalle"]["facturas"] + m["detalle"]["bo"]:
                assert r["anio"] == anio and r["fecha"].startswith(str(anio))
    for f in datos["index"]["fiscales"]:
        p = periodo(datos, f["archivo"])
        ini, fin = f["ini"]["anio"] * 12 + f["ini"]["mes"], f["fin"]["anio"] * 12 + f["fin"]["mes"]
        for m in p["marcas"]:
            for r in m["detalle"]["facturas"] + m["detalle"]["bo"]:
                assert ini <= r["anio"] * 12 + r["mes"] <= fin


def test_categorias_por_anio(res):
    probs = res["problemas"]
    assert not [p for p in probs if p.get("bloqueante")]
    assert any(p["nivel"] == "ok" and p["titulo"].startswith("Categorías 2026 y año fiscal en curso (Jul-26 – Jun-27)") for p in probs)
    # 2025: aviso (no bloquea) con exactamente los folios con categoría vacía pendientes de revisar en SAP
    avisos_2025 = [p for p in probs if p.get("anio") == 2025]
    assert all(p["nivel"] == "aviso" for p in avisos_2025)
    folios = {re.search(r"folio (\S+)", f).group(1) for p in avisos_2025 for f in p["filas"]}
    assert folios == FOLIOS_2025_SIN_CATEGORIA
    if not FOLIOS_2025_SIN_CATEGORIA:
        assert avisos_2025 == []
    # 2023 y 2024: avisos separados por motivo; "Implantes" = categoría no estándar (aviso)
    motivos = {(p["anio"], p["titulo"].split(" · ")[1].split(":")[0]) for p in probs if p.get("anio") in (2023, 2024)}
    assert (2024, "categoría no estándar") in motivos and (2024, "folio no está en el Diccionario") in motivos
    implantes = next(p for p in probs if p.get("anio") == 2024 and "no estándar" in p["titulo"])
    assert all('"Implantes"' in f for f in implantes["filas"])


def test_validaciones_de_exportacion(res):
    probs = {p["titulo"]: p for p in res["problemas"]}
    fc = next(p for t, p in probs.items() if t.startswith("Forecast idéntico"))
    assert fc["nivel"] == "aviso" and any(f.startswith("Steelco: Año calendario 2025") for f in fc["filas"])
    dup = next(p for t, p in probs.items() if "registrados más de una vez" in t)
    assert dup["nivel"] == "aviso" and any("folio 250001244" in f and "ANULA DOCUMENTO" in f for f in dup["filas"])
    assert any(p["nivel"] == "ok" and "tienen \"Referencia\"" in t for t, p in probs.items())
    assert any(p["nivel"] == "ok" and t.startswith("Fechas máximas") for t, p in probs.items())


# ──────────────────────────────────────────────────────────────────────
# Selección del archivo
# ──────────────────────────────────────────────────────────────────────

def _tocar(carpeta: Path, *nombres):
    carpeta.mkdir(parents=True, exist_ok=True)
    for n in nombres:
        (carpeta / n).write_bytes(b"")


def test_seleccion_elige_el_mas_reciente_por_nombre(tmp_path):
    _tocar(tmp_path, "20261109 Consolidado.xlsx", "20261026 Consolidado.xlsx", "otro.xlsx")
    # La fecha de modificación no importa: se toca el más antiguo al final.
    (tmp_path / "20261026 Consolidado.xlsx").write_bytes(b"x")
    sel = gd.seleccionar_actual(tmp_path)
    assert sel["ruta"].name == "20261109 Consolidado.xlsx"
    assert sel["fecha"] == date(2026, 11, 9)
    assert len(sel["avisos"]) == 1 and "old" in sel["avisos"][0]


def test_seleccion_ignora_old_y_temporales(tmp_path):
    _tocar(tmp_path, "20261026 Consolidado.xlsx", "~$20261231 bloqueo.xlsx")
    _tocar(tmp_path / "old", "20261231 Futuro.xlsx")
    sel = gd.seleccionar_actual(tmp_path)
    assert sel["ruta"].name == "20261026 Consolidado.xlsx"
    assert sel["avisos"] == []


def test_seleccion_falla_con_fechas_duplicadas(tmp_path):
    _tocar(tmp_path, "20261109 A.xlsx", "20261109 B.xlsx")
    with pytest.raises(gd.ErrorCarga, match="misma fecha"):
        gd.seleccionar_actual(tmp_path)


def test_seleccion_falla_sin_archivos(tmp_path):
    _tocar(tmp_path, "Consolidado.xlsx")
    _tocar(tmp_path / "Old", "20261026 A.xlsx")
    with pytest.raises(gd.ErrorCarga, match="No hay archivos válidos"):
        gd.seleccionar_actual(tmp_path)


def test_seleccion_falla_con_fecha_invalida(tmp_path):
    _tocar(tmp_path, "20261341 Consolidado.xlsx")
    with pytest.raises(gd.ErrorCarga, match="no es válida"):
        gd.seleccionar_actual(tmp_path)


def test_seleccion_anterior_en_old(tmp_path):
    _tocar(tmp_path, "20261109 A.xlsx")
    _tocar(tmp_path / "Old", "20261026 A.xlsx", "20261012 A.xlsx", "20261201 Futuro.xlsx")
    ant = gd.seleccionar_anterior(date(2026, 11, 9), tmp_path)
    assert ant["ruta"].name == "20261026 A.xlsx"
    assert gd.seleccionar_anterior(date(2026, 1, 1), tmp_path) is None


# ──────────────────────────────────────────────────────────────────────
# Libro sintético
# ──────────────────────────────────────────────────────────────────────

MESES_HOJA = ["Enero", "Febrero", "Marzo", " Q1 ", "Abril", "Mayo", "Junio", " Q2 ", "Julio", "Agosto",
              "Septiembre", " Q3 ", "Octubre", "Noviembre", "Diciembre", " Q4 ", " Total "]
PROVEEDORES = {"MARCA X SA": "Marca X ", "OTRA SA": "Otra"}
FOLIOS = {1: ("Equipos", 2026), 2: (None, 2026), 3: ("Repuestos", 2026), 4: ("Repuestos", 2026), 5: ("Consumibles", 2026)}
PRODUCTOS = {"P1": "Repuestos", "P2": "Equipos"}


def _fact(folio, fecha, monto, nombre="MARCA X SA", moneda="EUR", comentarios=""):
    return {"nombre": nombre, "fecha": fecha, "folio": folio, "monto": monto, "moneda": moneda, "comentarios": comentarios}


def _bo(oc, producto, fecha, cantidad, precio, nombre="MARCA X SA", moneda="EUR"):
    return {"nombre": nombre, "fecha": fecha, "oc": oc, "producto": producto, "cantidad": cantidad, "precio": precio, "moneda": moneda}


def _moneda_tc(moneda, marca, monedas, pares):
    mm = monedas.get(marca.strip(), moneda)
    if not moneda or moneda == mm:
        return mm, 1
    tc = pares.get(f"{moneda}>{mm}", "FALTA TC")
    return mm, tc


def construir_libro(ruta, facturas, bo, monedas=None, pares=None, borrar=None, hoja_fact="BBDD Facturacion", anios_hoja=(2026,)):
    """Escribe un libro con los valores que Excel habría cacheado (borrar=(tipo, i, col) deja una celda vacía).
    anios_hoja: una hoja de marca por año ("MarcaX" para el primero, "MarcaX <año>" para los demás)."""
    monedas = {"Marca X": "EUR"} if monedas is None else monedas
    pares = {"USD>EUR": 0.9} if pares is None else pares
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = hoja_fact
    ws.append(gd.ENCABEZADOS_FACTURACION)
    for i, f in enumerate(facturas):
        marca = PROVEEDORES.get(f["nombre"], "")
        cat, anio_oc = FOLIOS.get(f["folio"], ("ERROR", "error"))
        mm, tc = _moneda_tc(f["moneda"], marca, monedas, pares)
        fila = {"nombre": f["nombre"], "marca": marca, "fecha": f["fecha"], "anio": f["fecha"].year,
                "mes": gd.MESES[f["fecha"].month - 1], "folio": f["folio"], "comentarios": f["comentarios"], "oc": None,
                "anio_oc": anio_oc, "cat": 0 if cat is None else cat, "moneda_orig": f["moneda"], "monto_orig": f["monto"],
                "moneda_marca": mm, "tc": tc, "total": f["monto"] * tc if isinstance(tc, (int, float)) else "#VALUE!"}
        if borrar and borrar[0] == "fact" and borrar[1] == i:
            fila[borrar[2]] = None
        ws.append([fila[k] for k in gd.COLUMNAS_FACT])
    wbo = wb.create_sheet("BBDD BO abiertas")
    wbo.append(gd.ENCABEZADOS_BO)
    for i, b in enumerate(bo):
        marca = PROVEEDORES.get(b["nombre"], "")
        mm, tc = _moneda_tc(b["moneda"], marca, monedas, pares)
        neto = b["cantidad"] * b["precio"]
        fila = {"fecha": b["fecha"], "anio": b["fecha"].year, "mes": gd.MESES[b["fecha"].month - 1], "nombre": b["nombre"],
                "referencia": b["oc"], "producto": b["producto"], "descripcion": "Prod", "cat": PRODUCTOS.get(b["producto"], "ERROR"),
                "marca": marca, "cantidad": b["cantidad"], "moneda_orig": b["moneda"], "precio": b["precio"], "monto_orig": neto,
                "moneda_marca": mm, "tc": tc, "total": neto * tc if isinstance(tc, (int, float)) else "#VALUE!"}
        if borrar and borrar[0] == "bo" and borrar[1] == i:
            fila[borrar[2]] = None
        wbo.append([fila[k] for k in gd.COLUMNAS_BO])
    # Filas finales con fórmulas pero sin datos: deben ignorarse
    wbo.append([None, 2026, "enero", None, None, None, None, "ERROR", "", None, None, None, 0, 0, 1, 0])

    pp = wb.create_sheet("Parametros Proveedor")
    pp.append(["Nombre de cliente/proveedor", "Proveedor"])
    for k, v in PROVEEDORES.items():
        pp.append([k, v])
    dic = wb.create_sheet("Diccionario Categorias")
    dic["B1"], dic["G1"] = "BBDD Facturacion", "BBDD BO"
    dic["B3"], dic["C3"], dic["D3"], dic["G3"], dic["H3"] = "Numero de Folio", "Categoria", "Año OC", "Producto", "Categoria"
    for r, (folio, (cat, anio)) in enumerate(FOLIOS.items(), start=4):
        dic.cell(r, 2, folio), dic.cell(r, 3, cat), dic.cell(r, 4, anio)
    for r, (prod, cat) in enumerate(PRODUCTOS.items(), start=4):
        dic.cell(r, 7, prod), dic.cell(r, 8, cat)
    pm = wb.create_sheet("Parametros Moneda")
    pm.append(["Marca", "Moneda reporte", None, "Par", "Tipo de cambio"])
    filas_pm = max(len(monedas), len(pares))
    for i in range(filas_pm):
        mk = list(monedas.items())[i] if i < len(monedas) else (None, None)
        pr = list(pares.items())[i] if i < len(pares) else (None, None)
        pm.append([mk[0], mk[1], None, pr[0], pr[1]])

    for k, anio in enumerate(anios_hoja):
        hm = wb.create_sheet("MarcaX" if k == 0 else f"MarcaX {anio}" + (" bis" if anio in anios_hoja[:k] else ""))
        hm["A1"], hm["A2"], hm["A6"] = "Marca X", " Item ", "Forecast "
        for i, etiqueta in enumerate(MESES_HOJA, start=2):
            hm.cell(row=1, column=i, value=anio)
            hm.cell(row=2, column=i, value=etiqueta)
        hm["E6"], hm["R6"] = 300, 300            # forecast solo trimestral en Q1
        for r, etiqueta in zip([11, 12, 13, 14, 15, 19, 20, 21, 22, 23], ["EQUIPOS", "REPUESTOS", "ACCESORIOS", "CONSUMIBLES", "Total"] * 2):
            hm[f"A{r}"] = etiqueta
    oc = wb.create_sheet("Oculta")
    oc["A1"], oc["A2"], oc["A6"] = "Otra", " Item ", "Forecast "
    oc.sheet_state = "hidden"
    wb.save(ruta)
    return ruta


FACTURAS_BASE = [
    _fact(1, datetime(2026, 2, 10), 100),
    _fact(1, datetime(2026, 2, 10), 999, nombre="OTRA SA"),        # otra marca
    _fact(3, datetime(2026, 3, 5), 7),
]
BO_BASE = [_bo("0001/26", "P1", datetime(2026, 5, 5), 2, 25)]


def _bloqueantes(res, conciliacion=False):
    # La hoja de marca sintética no tiene valores cacheados: salvo que se pida, se ignora la conciliación celda a celda.
    return [p for p in res["problemas"] if p.get("bloqueante") and (conciliacion or "celdas de las hojas de marca" not in p["titulo"])]


def test_sintetico_reglas(tmp_path):
    res = gd.calcular(construir_libro(tmp_path / "20261109 s.xlsx", FACTURAS_BASE, BO_BASE))
    assert _bloqueantes(res) == []
    assert [m["nombre"] for m in res["marcas"]] == ["Marca X"]   # la hoja oculta no se lee
    c = res["marcas"][0]["bloques"][0]["calc"]
    assert c["total"]["fact"] == 107          # Proveedor "Marca X " se compara con trim
    assert c["total"]["bo"] == 50
    assert [m["fc"] for m in c["meses"][:3]] == [100, 100, 100]   # forecast derivado = trimestre / 3
    assert all(m["fcDerivado"] for m in c["meses"][:3])
    assert c["trims"][0]["cumpl"] == pytest.approx(107 / 300)
    assert [t["cumpl"] for t in c["trims"][1:]] == [None, None, None]
    assert c["ytd"]["nMeses"] == 5 and c["ytd"]["cumpl"] == pytest.approx(157 / 300)
    assert [t["estado"] for t in c["trims"]] == ["cerrado", "parcial", "futuro", "futuro"]


def test_sintetico_folio_texto_encuentra_folio_numerico(tmp_path):
    facturas = [_fact("3", datetime(2026, 3, 5), 7)]      # folio guardado como texto
    res = gd.calcular(construir_libro(tmp_path / "20261109 s.xlsx", facturas, []))
    reg = next(r for r in res["registros_f"])
    assert reg["cat"] == "Repuestos"


def test_sintetico_sin_categoria_es_error_salvo_flag(tmp_path):
    facturas = FACTURAS_BASE + [_fact(2, datetime(2026, 4, 1), 5)]   # folio 2 sin categoría en el diccionario
    ruta = construir_libro(tmp_path / "20261109 s.xlsx", facturas, BO_BASE)
    res = gd.calcular(ruta)
    assert any("sin categoría estándar" in p["titulo"] for p in _bloqueantes(res))
    res = gd.calcular(ruta, permitir_sin_categoria=True)
    assert _bloqueantes(res) == []
    assert any(p["nivel"] == "aviso" and "sin categoría estándar" in p["titulo"] for p in res["problemas"])


def test_sintetico_fila_sin_formula_falla(tmp_path):
    # La factura de la fila 4 de Excel (índice 2) quedó sin la fórmula de "Total moneda marca".
    res = gd.calcular(construir_libro(tmp_path / "20261109 s.xlsx", FACTURAS_BASE, BO_BASE, borrar=("fact", 2, "total")))
    errores = [p for p in _bloqueantes(res) if "no coincide con el recalculado" in p["titulo"]]
    assert errores and "fila 4" in errores[0]["detalle"] and "folio 3" in errores[0]["detalle"]
    assert "falta la fórmula" in errores[0]["detalle"]


def test_sintetico_tipo_de_cambio_como_texto_falla(tmp_path):
    res = gd.calcular(construir_libro(tmp_path / "20261109 s.xlsx", FACTURAS_BASE, BO_BASE, pares={"USD>EUR": "0.9"}))
    errores = [p for p in _bloqueantes(res) if "tipos de cambio no numéricos" in p["titulo"]]
    assert errores and "Parametros Moneda!E2" in errores[0]["detalle"]


def test_sintetico_moneda_sin_tipo_de_cambio_falla(tmp_path):
    facturas = FACTURAS_BASE + [_fact(4, datetime(2026, 4, 1), 50, moneda="CLP")]   # no hay par CLP>EUR
    res = gd.calcular(construir_libro(tmp_path / "20261109 s.xlsx", facturas, BO_BASE))
    assert any("sin tipo de cambio" in p["titulo"] for p in _bloqueantes(res))


def _escribir_hoja_marca(ruta, res, alterar=None):
    """Escribe en la hoja de marca los valores que Excel habría cacheado (alterar=(celda, valor) cambia uno)."""
    b = res["marcas"][0]["bloques"][0]
    vx = b["vista"]
    wb = openpyxl.load_workbook(ruta)
    ws = wb["MarcaX"]
    for f in vx["filas"]:
        for j, c in enumerate(vx["columnas"]):
            if f["clave"] == "cumpl" and c["tipo"] == "mes":
                continue
            v = f["celda"][j] if f["clave"] == "forecast" and c["tipo"] == "mes" else f["valores"][j]
            ws[f'{c["col"]}{f["fila"]}'] = 0 if v is None else v
        if "pct" in f:
            ws[f'{vx["colParticipacion"]}{f["fila"]}'] = f["pct"]
    for r, etiqueta in zip([11, 12, 13, 14, 15, 19, 20, 21, 22, 23], ["EQUIPOS", "REPUESTOS", "ACCESORIOS", "CONSUMIBLES", "Total"] * 2):
        ws[f"A{r}"] = etiqueta
    if alterar:
        ws[alterar[0]] = alterar[1]
    wb.save(ruta)


def test_sintetico_celda_de_hoja_de_marca_que_no_cuadra_falla(tmp_path):
    ruta = construir_libro(tmp_path / "20261109 s.xlsx", FACTURAS_BASE, BO_BASE)
    _escribir_hoja_marca(ruta, gd.calcular(ruta))
    res = gd.calcular(ruta)
    assert res["resumen"]["diferencias"] == 0 and res["resumen"]["comparaciones"] == 253
    # Se altera una celda de facturación por categoría (Repuestos · Mar = D20)
    _escribir_hoja_marca(ruta, res, alterar=("D20", 999))
    res = gd.calcular(ruta)
    assert res["resumen"]["diferencias"] == 1
    error = next(p for p in _bloqueantes(res, conciliacion=True) if "no cuadran" in p["titulo"])
    assert "MarcaX!D20 (Repuestos · Mar)" in error["detalle"]


def test_sintetico_hoja_con_espacio_falla(tmp_path):
    ruta = construir_libro(tmp_path / "20261109 s.xlsx", FACTURAS_BASE, BO_BASE, hoja_fact="BBDD Facturacion ")
    with pytest.raises(gd.ErrorCarga, match="nombre exacto"):
        gd.calcular(ruta)


# ──────────────────────────────────────────────────────────────────────
# Comparación entre versiones
# ──────────────────────────────────────────────────────────────────────

def _comparar(tmp_path, facturas_ant, bo_ant, facturas_act, bo_act):
    ant = gd.calcular(construir_libro(tmp_path / "20261026 a.xlsx", facturas_ant, bo_ant))
    act = gd.calcular(construir_libro(tmp_path / "20261109 b.xlsx", facturas_act, bo_act))
    return gd.comparar_versiones(ant, act)


def test_comparacion_bo_facturado_es_esperable(tmp_path):
    # La línea de BO de la OC 0001/26 se factura: el BO baja y aparece una factura nueva que menciona la OC.
    bo_act = [_bo("0001/26", "P1", datetime(2026, 5, 5), 0, 25)]
    fact_act = FACTURAS_BASE + [_fact(4, datetime(2026, 5, 20), 50, comentarios="INV 4 ; PO 0001/26")]
    cmp = _comparar(tmp_path, FACTURAS_BASE, BO_BASE, fact_act, bo_act)
    mayo = next(f for f in cmp["filas"] if f["marca"] == "Marca X" and (f["anio"], f["mes"]) == (2026, 4))
    assert mayo["estado"] == "esperable"
    assert mayo["bo"]["dif"] == -50 and mayo["fact"]["dif"] == 50
    assert mayo["bo"]["explicado"] and mayo["fact"]["explicado"]
    causas = {(i["tipo"], i["causa"]) for i in mayo["items"]}
    assert ("bo", "BO recibido/facturado (factura nueva que menciona la OC)") in causas
    assert ("fact", "Factura nueva posterior al corte anterior") in causas


def test_comparacion_factura_retroactiva_es_revisar(tmp_path):
    # Folio nuevo con fecha de febrero, anterior al corte de la versión vieja (05-05-2026).
    fact_act = FACTURAS_BASE + [_fact(5, datetime(2026, 2, 15), 80)]
    cmp = _comparar(tmp_path, FACTURAS_BASE, BO_BASE, fact_act, BO_BASE)
    feb = next(f for f in cmp["filas"] if (f["anio"], f["mes"]) == (2026, 1))
    assert feb["estado"] == "revisar"
    assert feb["fact"]["dif"] == 80 and feb["fact"]["explicado"]
    assert feb["items"][0]["causa"] == "Folio nuevo con fecha retroactiva (anterior al corte anterior)"
    assert "Folio 5" in feb["items"][0]["doc"]


def test_comparacion_bo_desaparece_sin_factura_es_revisar(tmp_path):
    bo_act = [_bo("0001/26", "P1", datetime(2026, 5, 5), 0, 25)]
    cmp = _comparar(tmp_path, FACTURAS_BASE, BO_BASE, FACTURAS_BASE, bo_act)
    mayo = next(f for f in cmp["filas"] if (f["anio"], f["mes"]) == (2026, 4))
    assert mayo["estado"] == "revisar"
    assert mayo["items"][0]["causa"] == "BO que desaparece sin factura nueva que mencione la OC"


def test_comparacion_linea_nueva_en_oc_reciente_es_esperable_y_en_oc_antigua_revisar(tmp_path):
    # Corte de BO de la versión vieja: 05-05-2026.
    bo_ant = BO_BASE + [_bo("0002/26", "P1", datetime(2026, 3, 1), 1, 10)]
    bo_act = bo_ant + [
        _bo("0001/26", "P2", datetime(2026, 5, 5), 1, 30),   # flete agregado a una OC de la misma semana
        _bo("0002/26", "P2", datetime(2026, 3, 1), 1, 20),   # línea nueva en una OC de 65 días antes del corte
    ]
    cmp = _comparar(tmp_path, FACTURAS_BASE, bo_ant, FACTURAS_BASE, bo_act)
    mayo = next(f for f in cmp["filas"] if (f["anio"], f["mes"]) == (2026, 4))
    assert mayo["estado"] == "esperable"
    assert mayo["items"][0]["causa"].startswith("Línea nueva o aumento en OC reciente")
    marzo = next(f for f in cmp["filas"] if (f["anio"], f["mes"]) == (2026, 2))
    assert marzo["estado"] == "revisar"
    assert marzo["items"][0]["causa"] == "BO que sube en una OC antigua"


def test_comparacion_probable_factura_sin_referencia_de_oc(tmp_path):
    # El BO de 50 desaparece y llega una única factura nueva de 49,8 que no menciona ninguna OC.
    bo_act = [_bo("0001/26", "P1", datetime(2026, 5, 5), 0, 25)]
    fact_act = FACTURAS_BASE + [_fact(4, datetime(2026, 5, 20), 49.8, comentarios="Fact.proveedores - 0005P")]
    cmp = _comparar(tmp_path, FACTURAS_BASE, BO_BASE, fact_act, bo_act)
    mayo = next(f for f in cmp["filas"] if (f["anio"], f["mes"]) == (2026, 4))
    item = next(i for i in mayo["items"] if i["tipo"] == "bo")
    assert item["causa"] == "Probable factura sin referencia de OC"
    assert item["clase"] == "esperable" and item["aviso"] is True
    assert "probable folio 4" in item["doc"]
    assert mayo["estado"] == "esperable" and mayo["aviso"] is True
    resumen = gd.resumen_cambios_json(cmp)
    assert "folio" not in json.dumps(resumen, ensure_ascii=False).lower()   # el folio no se publica


def test_comparacion_dos_facturas_candidatas_sigue_en_revisar(tmp_path):
    bo_act = [_bo("0001/26", "P1", datetime(2026, 5, 5), 0, 25)]
    fact_act = FACTURAS_BASE + [_fact(4, datetime(2026, 5, 20), 50, comentarios="sin ref"),
                                _fact(5, datetime(2026, 5, 21), 50.3, comentarios="sin ref")]
    cmp = _comparar(tmp_path, FACTURAS_BASE, BO_BASE, fact_act, bo_act)
    mayo = next(f for f in cmp["filas"] if (f["anio"], f["mes"]) == (2026, 4))
    item = next(i for i in mayo["items"] if i["tipo"] == "bo")
    assert item["clase"] == "revisar" and "2 facturas sin OC" in item["doc"]


def test_comparacion_cambio_de_tipo_de_cambio(tmp_path):
    facturas = FACTURAS_BASE + [_fact(4, datetime(2026, 4, 1), 100, moneda="USD")]
    ant = gd.calcular(construir_libro(tmp_path / "20261026 a.xlsx", facturas, BO_BASE, pares={"USD>EUR": 0.9}))
    act = gd.calcular(construir_libro(tmp_path / "20261109 b.xlsx", facturas, BO_BASE, pares={"USD>EUR": 0.95}))
    cmp = gd.comparar_versiones(ant, act)
    abril = next(f for f in cmp["filas"] if (f["anio"], f["mes"]) == (2026, 3))
    assert abril["fact"]["dif"] == pytest.approx(5)
    assert abril["items"][0]["causa"] == "Cambio de tipo de cambio (Parametros Moneda)"
    assert any("USD>EUR" in p for p in cmp["parametros"])


# ──────────────────────────────────────────────────────────────────────
# Años, categorías por año y validaciones de exportación (libro sintético)
# ──────────────────────────────────────────────────────────────────────

def test_sintetico_anios_con_y_sin_hoja_y_categorias_por_anio(tmp_path):
    facturas = FACTURAS_BASE + [_fact(2, datetime(2025, 6, 1), 40),      # 2025: folio con categoría vacía → aviso
                                _fact(9, datetime(2024, 3, 1), 10)]      # 2024: folio fuera del Diccionario → aviso
    res = gd.calcular(construir_libro(tmp_path / "20261109 s.xlsx", facturas, BO_BASE))
    assert _bloqueantes(res) == []
    assert res["anios"] == [2024, 2025, 2026]
    m = res["marcas"][0]
    assert [(b["id"], b["origen"]) for b in m["bloques"]] == [("cal-2024", "app"), ("cal-2025", "app"), ("cal-2026", "excel")]
    avisos = {p["anio"]: p for p in res["problemas"] if p.get("anio")}
    assert avisos[2025]["nivel"] == "aviso" and "categoría vacía en el Diccionario" in avisos[2025]["titulo"]
    assert avisos[2024]["nivel"] == "aviso" and "folio no está en el Diccionario" in avisos[2024]["titulo"]
    assert all(c["ok"] for c in res["cuadre"]) and res["cuadre"][0]["sumaFact"] == 157
    d = gd.serializar(res)
    assert d["archivos"]["2024.json"]["marcas"][0]["bloque"]["rotulo"] == gd.ROTULO_APP
    assert d["archivos"]["2026.json"]["marcas"][0]["bloque"]["hoja"] == "MarcaX"


def test_sintetico_sin_categoria_monto_cero_en_anio_de_corte_es_aviso(tmp_path):
    facturas = FACTURAS_BASE + [_fact(2, datetime(2026, 4, 1), 0)]
    res = gd.calcular(construir_libro(tmp_path / "20261109 s.xlsx", facturas, BO_BASE))
    assert _bloqueantes(res) == []
    assert any(p["nivel"] == "aviso" and "con monto 0 sin categoría estándar" in p["titulo"] for p in res["problemas"])


def test_sintetico_dos_hojas_del_mismo_anio_es_error(tmp_path):
    res = gd.calcular(construir_libro(tmp_path / "20261109 s.xlsx", FACTURAS_BASE, BO_BASE, anios_hoja=[2026, 2026]))
    assert any("dos hojas para el mismo período" in p["titulo"] for p in _bloqueantes(res))


def test_sintetico_forecast_identico_entre_anios_es_aviso(tmp_path):
    facturas = FACTURAS_BASE + [_fact(5, datetime(2025, 2, 1), 10)]
    res = gd.calcular(construir_libro(tmp_path / "20261109 s.xlsx", facturas, BO_BASE, anios_hoja=[2026, 2025]))
    assert [b["hoja"] for b in res["marcas"][0]["bloques"]] == ["MarcaX 2025", "MarcaX"]
    p = next(p for p in res["problemas"] if p["titulo"].startswith("Forecast idéntico"))
    assert p["nivel"] == "aviso" and not p.get("bloqueante")


def test_sintetico_bo_cortado_es_aviso(tmp_path):
    facturas = FACTURAS_BASE + [_fact(4, datetime(2026, 7, 20), 5)]      # el BO termina el 05-05-2026
    res = gd.calcular(construir_libro(tmp_path / "20261109 s.xlsx", facturas, BO_BASE))
    p = next(p for p in res["problemas"] if "exportación del BO puede estar cortada" in p["titulo"])
    assert p["nivel"] == "aviso" and not p.get("bloqueante")


def test_sintetico_bo_pendiente_sin_referencia_es_aviso(tmp_path):
    bo = BO_BASE + [_bo(None, "P2", datetime(2026, 5, 6), 1, 10)]
    res = gd.calcular(construir_libro(tmp_path / "20261109 s.xlsx", FACTURAS_BASE, bo))
    p = next(p for p in res["problemas"] if 'sin "Referencia"' in p["titulo"])
    assert p["nivel"] == "aviso" and "OC (vacía)" in p["filas"][0]


def test_sintetico_folio_repetido_es_aviso(tmp_path):
    facturas = FACTURAS_BASE + [_fact(3, datetime(2026, 3, 20), 7, comentarios="ANULA DOCUMENTO")]
    res = gd.calcular(construir_libro(tmp_path / "20261109 s.xlsx", facturas, BO_BASE))
    p = next(p for p in res["problemas"] if "registrados más de una vez" in p["titulo"])
    assert p["nivel"] == "aviso" and "folio 3" in p["filas"][0] and "ANULA DOCUMENTO" in p["filas"][0]
    assert res["marcas"][0]["bloques"][0]["calc"]["total"]["fact"] == 114     # hoy se suman los dos registros


# ──────────────────────────────────────────────────────────────────────
# JSON publicado
# ──────────────────────────────────────────────────────────────────────

def test_json_publicado_es_valido_y_conciliado():
    carpeta = RAIZ / gd.CARPETA_DATOS
    if not (carpeta / "index.json").exists():
        pytest.skip("Aún no se generó docs/datos/index.json.")
    idx = json.loads((carpeta / "index.json").read_text(encoding="utf-8"))
    assert idx["resumen"]["diferencias"] == 0 and idx["resumen"]["erroresBloqueantes"] == 0
    assert idx["meta"]["fact"]["hoja"] == "BBDD Facturacion"
    assert idx["meta"]["fechaArchivo"] == datetime.strptime(idx["meta"]["archivo"][:8], "%Y%m%d").strftime("%Y-%m-%d")
    archivos = [a["archivo"] for a in idx["anios"]] + [f["archivo"] for f in idx["fiscales"]]
    assert sorted(p.name for p in carpeta.glob("*.json")) == sorted(archivos + ["index.json"])
    assert not (RAIZ / "docs" / "datos_cumplimiento.json").exists()            # el JSON único anterior ya no se usa
    for nombre in archivos + ["index.json"]:                                    # el aviso de BO de años anteriores se eliminó
        texto = (carpeta / nombre).read_text(encoding="utf-8")
        assert "avisoBO" not in texto and "siguen pendientes hoy" not in texto
    for a in idx["anios"]:
        p = json.loads((carpeta / a["archivo"]).read_text(encoding="utf-8"))
        assert p["anio"] == a["anio"]
        assert all(("detalle" in m) == idx["meta"]["incluirDetalle"] for m in p["marcas"])
        assert all(x["anio"] == a["anio"] for m in p["marcas"] for x in m["bloque"]["meses"])
    if idx.get("cambios"):
        # El resumen de cambios no publica OC, productos ni precios
        texto = json.dumps(idx["cambios"], ensure_ascii=False)
        assert not re.search(r"\d{1,6}/\d{2}", texto)      # números de OC (p. ej. 1588/26)
        assert not re.search(r"[Ff]olio \d", texto)        # números de folio (la causa "Folio que cambia de monto" sí se publica)
        for campo in ('"doc"', '"referencia"', '"producto"', '"precio"', '"folio"'):
            assert campo not in texto
