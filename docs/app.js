/*
 * Cumplimiento de proveedores · GEMCO — panel
 * Lee los datos precalculados por generar_datos.py (carpeta datos/):
 *   datos/index.json          → metadatos, validaciones, conciliación, cuadre, cambios y lista de años
 *   datos/<año>.json          → año calendario (se descarga al elegir el año)
 *   datos/fiscal_<a>-<b>.json → año fiscal USA (se descarga al elegirlo en la ficha)
 *
 * Estructura:
 *   CONFIG → parámetros de presentación (semáforo, formato)
 *   Util   → utilidades de meses y celdas
 *   Datos  → carga de los JSON (lazy, con caché) y adaptación al modelo que usa la interfaz
 *   UI     → vistas, gráficos y tablas
 */
'use strict';

const CONFIG = {
  // Semáforo de cumplimiento (fracciones: 0.8 = 80 %).
  //   cumplimiento < amarilloDesde              → rojo
  //   amarilloDesde ≤ cumplimiento < verdeDesde → amarillo
  //   cumplimiento ≥ verdeDesde                 → verde
  //   sin forecast                              → gris
  semaforo: { amarilloDesde: 0.80, verdeDesde: 1.00 },
  carpetaDatos: 'datos/',
  archivoIndice: 'index.json',
  claveAnio: 'cumpl_anio',          // localStorage: último año elegido
  locale: 'es-CL',
};

/* ===================================================================== */
/*  Util                                                                 */
/* ===================================================================== */

const Util = (() => {
  const MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto',
    'septiembre', 'octubre', 'noviembre', 'diciembre'];
  const MESES_CORTOS = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep', 'Oct', 'Nov', 'Dic'];
  // Desplazamientos relativos a la columna de etiquetas ("Item") de cada bloque.
  const LAYOUT = { meses: [1, 2, 3, 5, 6, 7, 9, 10, 11, 13, 14, 15], trimestres: [4, 8, 12, 16], total: 17 };

  function colLetra(c) {
    let s = '';
    for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
    return s;
  }
  const refHoja = h => (/^[A-Za-z0-9_]+$/.test(h) ? h : `'${h.replace(/'/g, "''")}'`);
  const mesCorto = (anio, mes) => `${MESES_CORTOS[mes]}-${String(anio).slice(2)}`;
  const soloDia = d => new Date(d.getFullYear(), d.getMonth(), d.getDate());
  // 'YYYY-MM-DD' → Date local (sin desfase de zona horaria)
  const fecha = s => {
    if (!s) return null;
    const [y, m, d] = s.split('-').map(Number);
    return new Date(y, m - 1, d);
  };

  return { MESES, MESES_CORTOS, LAYOUT, colLetra, refHoja, mesCorto, soloDia, fecha };
})();

/* ===================================================================== */
/*  Datos                                                                */
/* ===================================================================== */

const Datos = (() => {
  // index.json → modelo base de la interfaz (fechas como Date).
  function adaptar(j) {
    const m = j.meta;
    return {
      meta: m,
      archivo: m.archivo,
      fechaArchivo: m.fechaArchivo,
      generado: m.generado ? new Date(m.generado) : null,
      cambios: j.cambios,
      incluirDetalle: !!m.incluirDetalle,
      hojas: m.hojas,
      tolerancia: m.tolerancia,
      categorias: m.categorias,
      sinCategoria: m.sinCategoria,
      textos: m.textos,
      fact: { nombre: m.fact.hoja, filas: m.fact.filas, corte: Util.fecha(m.fact.corte) },
      bo: { nombre: m.bo.hoja, filas: m.bo.filas, corte: Util.fecha(m.bo.corte) },
      corte: Util.fecha(m.corte),
      anioCorte: m.anioCorte,
      anioDefecto: m.anioDefecto,
      parametros: j.parametros,
      problemas: j.problemas,
      resumen: j.resumen,
      ocultas: j.ocultas,
      anios: j.anios,
      fiscales: j.fiscales,
      marcas: j.marcas,
      conciliacion: j.conciliacion,
      cuadre: j.cuadre,
      compras: m.compras ? { ...m.compras, corte: Util.fecha(m.compras.corte) } : null,
    };
  }

  // <año>.json o fiscal_<a>-<b>.json → filas de detalle con fechas como Date, dentro de cada bloque.
  function adaptarPeriodo(j) {
    const filaF = r => ({ ...r, fecha: Util.fecha(r.fecha) });
    j.marcas.forEach(mc => {
      const c = mc.bloque.calc;
      c.filasF = mc.detalle ? mc.detalle.facturas.map(filaF) : [];
      c.filasB = mc.detalle ? mc.detalle.bo.map(filaF) : [];
    });
    return j;
  }

  async function bajar(archivo) {
    const url = CONFIG.carpetaDatos + archivo;
    let resp;
    try {
      resp = await fetch(url, { cache: 'no-store' });
    } catch (e) {
      throw new Error(location.protocol === 'file:'
        ? 'Abriste el panel como archivo local: el navegador no permite leer el JSON así. Usa un servidor local (python -m http.server -d docs) o la página publicada.'
        : `No se pudo descargar ${url} (${e.message}).`);
    }
    if (!resp.ok) throw new Error(`No se pudo descargar ${url} (HTTP ${resp.status}). ¿Se corrió generar_datos.py y se hizo push?`);
    return resp.json();
  }

  const cache = {};
  // Carga perezosa: cada período se descarga una sola vez (si falla, se reintenta la próxima vez).
  function cargarPeriodo(archivo) {
    if (!cache[archivo]) {
      cache[archivo] = bajar(archivo).then(adaptarPeriodo).catch(e => { delete cache[archivo]; throw e; });
    }
    return cache[archivo];
  }

  async function cargar() {
    return adaptar(await bajar(CONFIG.archivoIndice));
  }

  return { cargar, adaptar, cargarPeriodo };
})();

/* ===================================================================== */
/*  Comparar años (Resumen): compras = facturación, por marca y moneda    */
/* ===================================================================== */
// Lógica pura (sin DOM), probada también con Node desde tests/. Nunca suma montos entre marcas.
const Comparar = (() => {
  const EPS = 0.005;
  // ¿Se compara hasta el mismo día y mes del corte? Solo con "Mismo período" activo y si uno de los dos años está incompleto.
  const usaCorte = (info, anioA, anioB, mismo) => !!(mismo && info && info.anioIncompleto
    && (anioA === info.anioIncompleto || anioB === info.anioIncompleto));

  // Compras de una marca en un año (<año>.json); null = sin compras en el período ("—").
  function compras(periodo, clave, alCorte) {
    const m = periodo && periodo.marcas.find(x => x.clave === clave);
    const c = m && m.compras && (alCorte ? m.compras.alCorte : m.compras.anual);
    return c && Math.abs(c.total) >= EPS ? c : null;
  }

  // Variación % de B respecto de A: solo si hubo compras en los dos años (A = 0 o sin compras → null).
  const variacion = (a, b) => (a != null && b != null && a > EPS ? (b - a) / a : null);

  // Una fila por marca (nunca una fila de total: las marcas están en monedas distintas).
  function filas(marcas, perA, perB, alCorte) {
    return marcas.map(m => {
      const ca = compras(perA, m.clave, alCorte);
      const cb = compras(perB, m.clave, alCorte);
      const a = ca ? ca.total : null;
      const b = cb ? cb.total : null;
      return {
        clave: m.clave, nombre: m.nombre, moneda: m.moneda, a, b,
        dif: a == null && b == null ? null : (b || 0) - (a || 0),
        pct: variacion(a, b),
      };
    });
  }

  // Orden por columna; los vacíos ("—") siempre al final.
  function ordenar(fs, k, dir) {
    return [...fs].sort((x, y) => {
      const p = x[k], q = y[k];
      if (typeof p === 'string' || typeof q === 'string') return dir * String(p || '').localeCompare(String(q || ''), 'es');
      if (p == null && q == null) return x.nombre.localeCompare(y.nombre, 'es');
      if (p == null) return 1;
      if (q == null) return -1;
      return dir * (p - q) || x.nombre.localeCompare(y.nombre, 'es');
    });
  }

  // "Ene–07 dic" (hasta el día y mes del corte) o "Ene–Dic" (año completo).
  function etiquetaPeriodo(corte, alCorte) {
    if (!alCorte || !corte) return 'Ene–Dic';
    return `Ene–${String(corte.getDate()).padStart(2, '0')} ${Util.MESES_CORTOS[corte.getMonth()].toLowerCase()}`;
  }

  // Meses para el gráfico mensual: con corte, los meses posteriores al mes de corte quedan vacíos (null).
  function meses(c, alCorte, corte) {
    return Array.from({ length: 12 }, (_, i) => {
      if (alCorte && corte && i > corte.getMonth()) return null;
      return c ? c.meses[i] : 0;
    });
  }

  return { usaCorte, compras, variacion, filas, ordenar, etiquetaPeriodo, meses };
})();


/* ===================================================================== */
/*  UI                                                                   */
/* ===================================================================== */

const UI = (() => {
  let modelo = null;
  // ?vista=interna habilita las pestañas de revisión (Conciliación, Cambios, Cómo se calcula).
  const VISTA_INTERNA = (() => { try { return new URLSearchParams(location.search).get('vista') === 'interna'; } catch (e) { return false; } })();
  const VISTAS_INTERNAS = ['conciliacion', 'cambios', 'metodo'];
  const estado = {
    vista: 'resumen', anio: null, marca: null,        // marca = clave (A1 normalizado)
    modo: 'calendario', fiscal: null,                 // ficha: año calendario o fiscal (id "2025-2026")
    soloForecast: false, orden: { k: 'ytd', dir: -1 },
    soloDif: false, soloRevisar: false,
    // Comparar años (Resumen): independiente del selector de año de la cabecera.
    comp: { a: null, b: null, mismo: true, marcas: null /* Set de claves; null = todas */, ambos: false,
      orden: { k: 'pct', dir: -1 }, detalle: null, filtroAbierto: false },
  };
  const periodos = {};        // archivo → datos del período ya descargados
  let turno = 0;              // evita pintar una vista vieja si se cambia de año mientras se descarga
  const charts = {};

  const $ = (s, r = document) => r.querySelector(s);
  const $$ = (s, r = document) => [...r.querySelectorAll(s)];
  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, ch => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[ch]));

  /* ---------- Formatos es-CL ---------- */
  const nf = new Intl.NumberFormat(CONFIG.locale, { maximumFractionDigits: 2 });
  const nf0 = new Intl.NumberFormat(CONFIG.locale, { maximumFractionDigits: 0 });
  const nf1 = new Intl.NumberFormat(CONFIG.locale, { minimumFractionDigits: 1, maximumFractionDigits: 1 });
  const nfTC = new Intl.NumberFormat(CONFIG.locale, { maximumFractionDigits: 6 });
  const nfCompacto = new Intl.NumberFormat(CONFIG.locale, { notation: 'compact', maximumFractionDigits: 1 });
  const fmt = v => (v == null || !Number.isFinite(v) ? '—' : nf.format(v));
  const fmtPct = v => (v == null || !Number.isFinite(v) ? '—' : `${nf1.format(v * 100)}%`);
  const fmtTC = v => (v == null ? '—' : nfTC.format(v));
  const pad = n => String(n).padStart(2, '0');
  const fmtFecha = d => (d ? `${pad(d.getDate())}-${pad(d.getMonth() + 1)}-${d.getFullYear()}` : '—');
  const mesLargo = (m) => `${Util.MESES[m.mes]} ${m.anio}`;

  /* ---------- Semáforo ---------- */
  const ICONO = { verde: '✓', amarillo: '!', rojo: '✕', gris: '–' };
  function semaforo(v) {
    if (v == null || !Number.isFinite(v)) return 'gris';
    if (v < CONFIG.semaforo.amarilloDesde) return 'rojo';
    if (v < CONFIG.semaforo.verdeDesde) return 'amarillo';
    return 'verde';
  }
  const etiquetaSemaforo = e => ({
    verde: `≥ ${fmtPct(CONFIG.semaforo.verdeDesde)}`,
    amarillo: `${fmtPct(CONFIG.semaforo.amarilloDesde)} – ${fmtPct(CONFIG.semaforo.verdeDesde)}`,
    rojo: `< ${fmtPct(CONFIG.semaforo.amarilloDesde)}`,
    gris: 'Sin forecast',
  }[e]);
  const chip = (v, tip) => {
    const e = semaforo(v);
    const contenido = v == null ? '<span class="sr">Sin forecast</span><span aria-hidden="true">—</span>' : `<span aria-hidden="true">${ICONO[e]}</span>${fmtPct(v)}`;
    return `<span class="chip chip-${e}"${tip ? ` data-tip="${esc(tip)}" tabindex="0"` : ''}>${contenido}</span>`;
  };
  const info = tip => `<button type="button" class="info" data-tip="${esc(tip)}" aria-label="Origen del dato">i</button>`;

  const css = v => getComputedStyle(document.documentElement).getPropertyValue(v).trim();

  /* ---------- Período (año calendario / fiscal) ---------- */
  const anioBloque = b => b.meses[0].anio;
  const textoPendiente = b => `Forecast pendiente: el forecast de ${b.tipo === 'calendario' ? anioBloque(b) : b.titulo} cargado en el Excel aún no es el definitivo, así que no se muestra ni se calcula el cumplimiento ("—").`;
  const infoAnio = a => modelo.anios.find(x => x.anio === a);
  const archivoAnio = a => (infoAnio(a) || {}).archivo;
  const infoFiscal = id => modelo.fiscales.find(f => f.id === id);
  const fiscalesMarca = clave => {
    const mi = modelo.marcas.find(m => m.clave === clave);
    return mi ? modelo.fiscales.filter(f => mi.fiscales.includes(f.id)) : [];
  };
  // Año fiscal por defecto para el año elegido: el que termina ese año; si no existe, el más cercano.
  function fiscalPorDefecto(clave, anio) {
    const fs = fiscalesMarca(clave);
    if (!fs.length) return null;
    const exacto = fs.find(f => f.fin.anio === anio) || fs.find(f => f.ini.anio === anio);
    if (exacto) return exacto.id;
    return (anio < fs[0].ini.anio ? fs[0] : fs[fs.length - 1]).id;
  }

  /* ---------- Textos de origen (tooltips) ----------
     Resumen y Ficha no muestran si un período viene de una hoja del Excel o lo calcula la app:
     los tooltips citan filas del formato de hoja de marca, nunca una hoja concreta.
     Esa distinción solo se ve en Conciliación (?vista=interna). */
  function descPeriodo(b) {
    const ini = b.meses[0], fin = b.meses[11];
    return b.tipo === 'calendario' ? `Año=${ini.anio}` : `${Util.mesCorto(ini.anio, ini.mes)} a ${Util.mesCorto(fin.anio, fin.mes)} (pares Año/Mes de las filas 1–2)`;
  }
  const equivale = (marca, b, fila) => ` · fila ${fila} (columna Total)`;
  function textoConversion(marca, b) {
    if (!b.convierte) return '';
    const pares = b.paresConversion.map(p => `${p.orig}>${p.dest} × ${fmtTC(p.tc)}`);
    return `\nIncluye documentos convertidos a ${marca.moneda} (${pares.join(', ')}, TC de "${modelo.hojas.moneda}"). Ver recuadro "Conversión de moneda".`;
  }
  function origen(marca, b, campo) {
    const p = descPeriodo(b);
    const conv = textoConversion(marca, b);
    switch (campo) {
      case 'fact': return `Σ ${modelo.hojas.facturacion} col 'Total moneda marca' | Proveedor=${marca.nombre}, ${p}${equivale(marca, b, 3)}${conv}`;
      case 'bo': return `Σ ${modelo.hojas.bo} col 'Total moneda marca' | Marca=${marca.nombre}, Año OC y Mes de la fecha OC, ${p}${equivale(marca, b, 4)}\nSolo OC del período: BO de OC de otros años no entra, igual que en el Excel. Filas con Cantidad pdte = 0 suman 0.${conv}`;
      case 'factbo': return `Facturación + Backorder${equivale(marca, b, 5)}${conv}`;
      case 'fc': return b.forecastPendiente ? textoPendiente(b) : 'Total del Forecast (fila 6, columna Total)';
      case 'cumpl': return b.forecastPendiente ? textoPendiente(b) : 'Fact+BO total / Forecast total (fila 7, columna Total)\nCompara lo acumulado contra los 12 meses de forecast.';
      case 'ytd': {
        const y = b.calc.ytd;
        if (!y.hasta) return 'El período aún no comienza a la fecha de corte.';
        return `Métrica nueva (no existe en el Excel).\nFact+BO de ${mesLargo(y.desde)} a ${mesLargo(y.hasta)} / Σ Forecast mensual del mismo rango.\nIncluye el mes de corte completo (corte ${fmtFecha(modelo.corte)}), aunque el mes no haya terminado.`;
      }
      default: return '';
    }
  }

  /* ---------- Tooltip propio (hover, foco y toque) ---------- */
  function initTooltips() {
    const tip = $('#tooltip');
    let actual = null;
    const mostrar = el => {
      actual = el;
      tip.textContent = el.dataset.tip;
      tip.hidden = false;
      const r = el.getBoundingClientRect();
      const w = tip.offsetWidth, h = tip.offsetHeight;
      let x = Math.min(Math.max(8, r.left + r.width / 2 - w / 2), window.innerWidth - w - 8);
      let y = r.bottom + 8;
      if (y + h > window.innerHeight - 8) y = Math.max(8, r.top - h - 8);
      tip.style.left = `${x}px`;
      tip.style.top = `${y}px`;
    };
    const ocultar = () => { actual = null; tip.hidden = true; };
    document.addEventListener('mouseover', e => {
      const el = e.target.closest('[data-tip]');
      if (el && el !== actual) mostrar(el);
      else if (!el && actual && !actual.matches(':focus')) ocultar();
    });
    document.addEventListener('focusin', e => { const el = e.target.closest('[data-tip]'); if (el) mostrar(el); });
    document.addEventListener('focusout', ocultar);
    document.addEventListener('click', e => {
      const el = e.target.closest('[data-tip]');
      if (!el) ocultar();
      else if (el.matches('.info')) { e.preventDefault(); if (actual === el && !tip.hidden) ocultar(); else mostrar(el); }
    });
    window.addEventListener('scroll', ocultar, { passive: true });
    document.addEventListener('keydown', e => { if (e.key === 'Escape') ocultar(); });
  }

  /* ---------- Tema claro / oscuro ---------- */
  function temaActual() {
    const t = document.documentElement.dataset.theme;
    if (t) return t;
    return window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light';
  }
  function initTema() {
    $('#btn-tema').addEventListener('click', () => {
      const nuevo = temaActual() === 'dark' ? 'light' : 'dark';
      document.documentElement.dataset.theme = nuevo;
      try { localStorage.setItem('tema', nuevo); } catch (e) { /* sin almacenamiento */ }
      actualizarBotonTema();
      if (modelo) renderVista();
    });
    if (window.matchMedia) {
      window.matchMedia('(prefers-color-scheme: dark)').addEventListener('change', () => { if (modelo && !document.documentElement.dataset.theme) renderVista(); });
    }
    actualizarBotonTema();
  }
  function actualizarBotonTema() {
    const b = $('#btn-tema');
    const oscuro = temaActual() === 'dark';
    b.setAttribute('aria-label', oscuro ? 'Cambiar a modo claro' : 'Cambiar a modo oscuro');
    b.textContent = oscuro ? '☀' : '☾';
  }

  /* ---------- Carga de datos (JSON precalculado) ---------- */
  async function cargarDatos() {
    const st = $('#estado-carga');
    try {
      modelo = await Datos.cargar();
      estado.marca = modelo.marcas[0].clave;
      estado.anio = anioInicial();
      guardarAnio(estado.anio);
      // Comparar años: por defecto, el año anterior (A) contra el año actual (B).
      const disponibles = modelo.anios.map(a => a.anio);
      estado.comp.b = disponibles.includes(modelo.anioDefecto) ? modelo.anioDefecto : disponibles[disponibles.length - 1];
      estado.comp.a = Math.max(...disponibles.filter(a => a < estado.comp.b), -Infinity);
      if (!Number.isFinite(estado.comp.a)) estado.comp.a = estado.comp.b;
      $('#carga').hidden = true;
      $('#app').hidden = false;
      $('#tabs').hidden = false;
      renderSelectorAnio();
      renderMeta();
      irA(estado.vista);
    } catch (err) {
      console.error(err);
      st.className = 'estado-carga error';
      st.textContent = err.message;
    }
  }

  /* ---------- Selector de año (global, en la cabecera) ---------- */
  // Prioridad: ?anio= en la URL → último año elegido (localStorage) → año de la fecha de corte más reciente.
  function anioInicial() {
    const validos = modelo.anios.map(a => a.anio);
    const desdeUrl = Number(new URLSearchParams(location.search).get('anio'));
    if (validos.includes(desdeUrl)) return desdeUrl;
    let guardado = null;
    try { guardado = Number(localStorage.getItem(CONFIG.claveAnio)); } catch (e) { /* sin almacenamiento */ }
    if (validos.includes(guardado)) return guardado;
    return validos.includes(modelo.anioDefecto) ? modelo.anioDefecto : validos[validos.length - 1];
  }
  function guardarAnio(a) {
    try { localStorage.setItem(CONFIG.claveAnio, String(a)); } catch (e) { /* sin almacenamiento */ }
    try {
      const u = new URL(location.href);
      u.searchParams.set('anio', String(a));
      history.replaceState(history.state, '', u);
    } catch (e) { /* URL no modificable (p. ej. file://) */ }
  }
  function renderSelectorAnio() {
    const sel = $('#sel-anio');
    sel.innerHTML = [...modelo.anios].reverse().map(a => `<option value="${a.anio}" ${a.anio === estado.anio ? 'selected' : ''}>${a.anio}</option>`).join('');
    $('#sel-anio-wrap').hidden = false;
    sel.addEventListener('change', () => cambiarAnio(Number(sel.value)));
  }
  function cambiarAnio(a) {
    if (a === estado.anio) return;
    estado.anio = a;
    estado.fiscal = fiscalPorDefecto(estado.marca, a);
    guardarAnio(a);
    $('#sel-anio').value = String(a);
    renderVista();
  }

  /* ---------- Cabecera de datos + banner ---------- */
  function renderMeta() {
    const m = modelo;
    $('#meta').innerHTML = `
      <div class="meta-item meta-datos"><span class="meta-v"><strong>Datos al ${esc(m.fechaArchivo || '—')}</strong> (archivo: ${esc(m.archivo)})</span></div>
      <div class="meta-item"><span class="meta-k">Generado</span><span class="meta-v">${m.generado ? `${fmtFecha(m.generado)} ${pad(m.generado.getHours())}:${pad(m.generado.getMinutes())}` : '—'}</span></div>
      <div class="meta-item"><span class="meta-k">Facturación</span><span class="meta-v">hoja <code>"${esc(m.fact.nombre)}"</code> · ${nf0.format(m.fact.filas)} filas · corte <strong>${fmtFecha(m.fact.corte)}</strong></span></div>
      <div class="meta-item"><span class="meta-k">Backorder</span><span class="meta-v">hoja <code>"${esc(m.bo.nombre)}"</code> · ${nf0.format(m.bo.filas)} filas · corte <strong>${fmtFecha(m.bo.corte)}</strong></span></div>
      ${VISTA_INTERNA ? `<div class="meta-item"><span class="meta-k">Conciliación</span><span class="meta-v"><button type="button" class="link" data-ir="conciliacion">${m.resumen.diferencias ? `✕ ${nf0.format(m.resumen.diferencias)} diferencias` : `✔ ${nf0.format(m.resumen.ok)}/${nf0.format(m.resumen.comparaciones)} cuadran`}</button></span></div>` : ''}`;
    const r = m.resumen;
    const banner = $('#banner');
    if (VISTA_INTERNA && (r.diferencias || r.errores)) {
      const partes = [];
      if (r.diferencias) partes.push(`${r.diferencias} ${r.diferencias === 1 ? 'valor no cuadra' : 'valores no cuadran'} con el Excel`);
      if (r.errores) partes.push(`${r.errores} ${r.errores === 1 ? 'error' : 'errores'} de datos`);
      banner.innerHTML = `<span aria-hidden="true">⚠</span> Conciliación: ${partes.join(' y ')}. <button type="button" class="link" data-ir="conciliacion">Ver detalle</button>`;
      banner.hidden = false;
    } else {
      banner.hidden = true;
    }
  }

  /* ---------- Navegación ---------- */
  function initTabs() {
    document.addEventListener('click', e => {
      const t = e.target.closest('[data-ir]');
      if (t) { e.preventDefault(); irA(t.dataset.ir); }
    });
  }
  function irA(vista) {
    if (VISTAS_INTERNAS.includes(vista) && !VISTA_INTERNA) vista = 'resumen';
    estado.vista = vista;
    $$('#tabs [role=tab]').forEach(b => b.setAttribute('aria-selected', String(b.dataset.ir === vista)));
    $$('.vista').forEach(v => { v.hidden = v.id !== `vista-${vista}`; });
    renderVista();
    window.scrollTo({ top: 0 });
  }
  // Archivos de período que necesita la vista actual (Resumen: el año; Ficha: el año y, en modo fiscal, el año fiscal).
  function archivosVista() {
    if (estado.vista !== 'resumen' && estado.vista !== 'ficha') return [];
    const arch = [archivoAnio(estado.anio)];
    if (estado.vista === 'ficha') normalizarFicha();
    if (estado.vista === 'ficha' && estado.modo === 'fiscal') {
      const f = infoFiscal(estado.fiscal);
      if (f) arch.push(f.archivo);
    }
    return arch.filter(Boolean);
  }
  async function renderVista() {
    Object.keys(charts).forEach(k => { charts[k].destroy(); delete charts[k]; });
    if (!modelo) return;
    const miTurno = ++turno;
    const faltan = archivosVista().filter(a => !periodos[a]);
    if (faltan.length) {
      const v = $(`#vista-${estado.vista}`);
      v.innerHTML = `<p class="estado-carga" role="status">Cargando ${esc(estado.anio)}…</p>`;
      try {
        const datos = await Promise.all(faltan.map(a => Datos.cargarPeriodo(a)));
        faltan.forEach((a, i) => { periodos[a] = datos[i]; });
      } catch (err) {
        console.error(err);
        if (miTurno === turno) v.innerHTML = `<p class="estado-carga error">${esc(err.message)}</p>`;
        return;
      }
      if (miTurno !== turno) return;
    }
    if (typeof Chart !== 'undefined') {
      Chart.defaults.font.family = css('--font');
      Chart.defaults.color = css('--ink-2');
      Chart.defaults.borderColor = css('--grid');
    }
    ({ resumen: renderResumen, ficha: renderFicha, conciliacion: renderConciliacion, cambios: renderCambios, metodo: renderMetodo })[estado.vista]();
  }

  /* ---------- Plugins Chart.js propios ---------- */
  const pluginMeta = {
    id: 'meta',
    afterDatasetsDraw(chart, args, o) {
      if (!o || o.valor == null) return;
      const esc_ = chart.scales[o.eje];
      const a = chart.chartArea;
      const p = esc_.getPixelForValue(o.valor);
      const { ctx } = chart;
      ctx.save();
      ctx.strokeStyle = o.color; ctx.lineWidth = 1.5; ctx.setLineDash([5, 4]);
      ctx.beginPath();
      if (o.eje === 'x') { ctx.moveTo(p, a.top); ctx.lineTo(p, a.bottom); } else { ctx.moveTo(a.left, p); ctx.lineTo(a.right, p); }
      ctx.stroke();
      ctx.setLineDash([]);
      ctx.fillStyle = o.color; ctx.font = `600 11px ${css('--font')}`;
      if (o.eje === 'x') { ctx.textAlign = 'left'; ctx.textBaseline = 'top'; ctx.fillText(o.texto, p + 4, a.top); } else { ctx.textAlign = 'left'; ctx.textBaseline = 'bottom'; ctx.fillText(o.texto, a.left + 4, p - 3); }
      ctx.restore();
    },
  };
  const pluginEtiquetas = {
    id: 'etiquetas',
    afterDatasetsDraw(chart, args, o) {
      if (!o || !o.fmt) return;
      const { ctx } = chart;
      ctx.save();
      ctx.font = `600 11px ${css('--font')}`; ctx.fillStyle = o.color;
      chart.data.datasets.forEach((ds, i) => {
        if (o.datasets && !o.datasets.includes(i)) return;
        const meta = chart.getDatasetMeta(i);
        if (meta.hidden) return;
        meta.data.forEach((el, j) => {
          const v = ds.data[j];
          if (v == null) return;
          if (chart.options.indexAxis === 'y') { ctx.textAlign = 'left'; ctx.textBaseline = 'middle'; ctx.fillText(o.fmt(v, j, i), el.x + 5, el.y); } else { ctx.textAlign = 'center'; ctx.textBaseline = 'bottom'; ctx.fillText(o.fmt(v, j, i), el.x, el.y - 4); }
        });
      });
      ctx.restore();
    },
  };
  const colorEstado = e => css(`--st-${e}`);
  const sinChart = () => typeof Chart === 'undefined';

  /* ---------- Vista Resumen ---------- */
  function filasResumen(periodo) {
    return periodo.marcas.map(m => {
      const b = m.bloque;
      const c = b.calc;
      return { m, nombre: m.nombre, moneda: m.moneda, fact: c.total.fact, bo: c.total.bo, factbo: c.total.factbo,
        fc: c.tieneForecast ? c.total.fc : null, cumpl: c.total.cumpl, ytd: c.ytd.cumpl, trims: c.trims, b };
    });
  }
  const textoForecast = r => (r.b.forecastPendiente ? `<span class="muted" data-tip="${esc(textoPendiente(r.b))}">Forecast pendiente</span>` : '<span class="muted">sin forecast</span>');

  function miniBarras(r) {
    if (!r.trims) return '';
    return `<div class="minibarras" role="img" aria-label="Cumplimiento por trimestre: ${r.trims.map(t => `${t.nombre} ${fmtPct(t.cumpl)}`).join(', ')}">${r.trims.map(t => {
      const e = semaforo(t.cumpl);
      const h = t.cumpl == null ? 6 : Math.max(4, Math.min(t.cumpl, 2) / 2 * 100);
      const parcial = t.estado === 'parcial';
      const tip = `${t.nombre}${parcial ? ' (parcial: el trimestre no ha terminado)' : t.estado === 'futuro' ? ' (futuro)' : ''}: ${t.cumpl == null ? 'sin forecast' : fmtPct(t.cumpl)}\nFact+BO ${fmt(t.factbo)} / Forecast ${fmt(t.fc)} ${r.moneda}`;
      return `<span class="mb${parcial ? ' parcial' : ''}" data-tip="${esc(tip)}"><span class="mb-col"><span class="mb-bar mb-${e}" style="height:${h}%"></span></span><span class="mb-l">${t.nombre}${parcial ? '<sup>p</sup>' : ''}</span></span>`;
    }).join('')}</div>`;
  }

  function renderResumen() {
    const v = $('#vista-resumen');
    const periodo = periodos[archivoAnio(estado.anio)];
    const ia = infoAnio(estado.anio);
    let filas = filasResumen(periodo);
    const total = filas.length;
    const conFc = filas.filter(r => r.fc != null);
    const cuenta = e => conFc.filter(r => semaforo(r.ytd) === e).length;
    const corte = modelo.corte;
    if (estado.soloForecast) filas = conFc;
    const { k, dir } = estado.orden;
    filas = [...filas].sort((a, b) => {
      const x = a[k], y = b[k];
      if (typeof x === 'string' || typeof y === 'string') return dir * String(x || '').localeCompare(String(y || ''), 'es');
      if (x == null && y == null) return a.nombre.localeCompare(b.nombre, 'es');
      if (x == null) return 1;
      if (y == null) return -1;
      return dir * (x - y);
    });
    const anio = periodo.anio;
    const esCorte = periodo.esCorte;
    const mesCorte = !esCorte ? 'diciembre' : corte ? Util.MESES[corte.getMonth()] : '';
    const cols = [
      ['nombre', 'Marca', 'text'], ['moneda', 'Moneda', 'text'], ['fact', 'Facturación', 'num'], ['bo', 'BO abierto', 'num'],
      ['factbo', 'Fact + BO', 'num'], ['fc', 'Forecast anual', 'num'], ['cumpl', 'Cumpl. anual (Excel)', 'num'],
      ['ytd', 'Cumpl. YTD (app)', 'num'],
    ];
    const sinFcTxt = periodo.forecastPendiente
      ? `<p class="vacio">Forecast pendiente: el forecast de ${esc(anio)} cargado en el Excel aún no es el definitivo, así que no se muestra el cumplimiento ("—").</p>`
      : `<p class="vacio">Ninguna marca tiene forecast en ${esc(anio)}: se muestran solo Facturación y BO.</p>`;
    v.innerHTML = `
      <div class="encabezado-vista">
        <div>
          <h1>Resumen ${esc(anio)}</h1>
          <p class="sub">Año calendario por marca, cada una en su moneda. Entre marcas solo se comparan porcentajes y conteos.
            ${ia.sinMovimientos.length ? ` Sin facturas ni BO en ${esc(anio)}: ${esc(ia.sinMovimientos.join(', '))}.` : ''}</p>
        </div>
      </div>
      <div class="stats">
        <div class="stat"><span class="stat-v">${total}</span><span class="stat-k">marcas con datos</span></div>
        <div class="stat"><span class="stat-v">${conFc.length}</span><span class="stat-k">con forecast</span></div>
        <div class="stat"><span class="stat-v"><span class="dot dot-verde" aria-hidden="true">${ICONO.verde}</span>${cuenta('verde')}</span><span class="stat-k">YTD ${esc(etiquetaSemaforo('verde'))}</span></div>
        <div class="stat"><span class="stat-v"><span class="dot dot-amarillo" aria-hidden="true">${ICONO.amarillo}</span>${cuenta('amarillo')}</span><span class="stat-k">YTD ${esc(etiquetaSemaforo('amarillo'))}</span></div>
        <div class="stat"><span class="stat-v"><span class="dot dot-rojo" aria-hidden="true">${ICONO.rojo}</span>${cuenta('rojo')}</span><span class="stat-k">YTD ${esc(etiquetaSemaforo('rojo'))}</span></div>
      </div>
      <section class="panel">
        <div class="panel-h">
          <h2>Cumplimiento por marca</h2>
          <p class="nota">YTD (calculado por la app, enero a ${esc(mesCorte)} incluido${esCorte ? '' : ': año completo'}) vs. anual del Excel (acumulado / 12 meses de forecast). Clic en una barra para abrir la ficha.</p>
        </div>
        ${conFc.length ? `<div class="chart-box" style="height:${Math.max(180, conFc.length * 64 + 60)}px"><canvas id="ch-resumen" aria-label="Gráfico de cumplimiento por marca"></canvas></div>` : sinFcTxt}
      </section>
      <section class="panel">
        <div class="panel-h panel-h-fila">
          <h2>Detalle por marca</h2>
          <div class="controles">
            <label class="check"><input type="checkbox" id="solo-fc" ${estado.soloForecast ? 'checked' : ''}> Solo con forecast</label>
            <label class="orden-movil">Ordenar
              <select id="orden-sel">${cols.map(([ck, cl]) => `<option value="${ck}" ${ck === k ? 'selected' : ''}>${esc(cl)}</option>`).join('')}</select>
              <button type="button" class="btn-sec btn-mini" id="orden-dir" aria-label="Invertir orden">${dir > 0 ? '↑' : '↓'}</button>
            </label>
          </div>
        </div>
        <div class="leyenda-semaforo">${['verde', 'amarillo', 'rojo', 'gris'].map(e => `<span class="chip chip-${e}"><span aria-hidden="true">${ICONO[e]}</span>${esc(etiquetaSemaforo(e))}</span>`).join('')}<span class="nota">Semáforo configurable en <code>CONFIG.semaforo</code> (app.js). <sup>p</sup> = trimestre parcial.</span></div>
        <div class="tabla-wrap">
          <table class="tabla tabla-resumen">
            <thead><tr>${cols.map(([ck, cl, t]) => `<th scope="col" class="${t === 'num' ? 'n' : ''}" aria-sort="${ck === k ? (dir > 0 ? 'ascending' : 'descending') : 'none'}"><button type="button" data-orden="${ck}">${esc(cl)}${ck === k ? `<span aria-hidden="true">${dir > 0 ? ' ↑' : ' ↓'}</span>` : ''}</button></th>`).join('')}<th scope="col">Q1 – Q4</th></tr></thead>
            <tbody>${filas.map(r => `
              <tr class="fila-click" data-marca="${esc(r.m.clave)}" tabindex="0">
                <td data-l="Marca" class="marca-cel"><span class="marca-n">${esc(r.nombre)}</span>${r.b.convierte ? `<span class="tag" data-tip="${esc(`Incluye documentos convertidos a ${r.moneda}.${textoConversion(r.m, r.b)}`)}">conv.</span>` : ''}</td>
                <td data-l="Moneda">${esc(r.moneda)}</td>
                <td data-l="Facturación" class="n" data-tip="${esc(origen(r.m, r.b, 'fact'))}">${fmt(r.fact)}</td>
                <td data-l="BO abierto" class="n" data-tip="${esc(origen(r.m, r.b, 'bo'))}">${fmt(r.bo)}</td>
                <td data-l="Fact + BO" class="n" data-tip="${esc(origen(r.m, r.b, 'factbo'))}">${fmt(r.factbo)}</td>
                <td data-l="Forecast anual" class="n"${r.fc == null ? '' : ` data-tip="${esc(origen(r.m, r.b, 'fc'))}"`}>${r.fc == null ? textoForecast(r) : fmt(r.fc)}</td>
                <td data-l="Cumpl. anual (Excel)" class="n">${chip(r.cumpl, origen(r.m, r.b, 'cumpl'))}</td>
                <td data-l="Cumpl. YTD (app)" class="n">${chip(r.ytd, origen(r.m, r.b, 'ytd'))}</td>
                <td data-l="Q1 – Q4">${r.fc == null ? '<span class="muted">—</span>' : miniBarras(r)}</td>
              </tr>`).join('')}
            </tbody>
          </table>
        </div>
      </section>
      <section class="panel comparar" id="comparar" aria-labelledby="comp-h"></section>`;

    $('#solo-fc').addEventListener('change', e => { estado.soloForecast = e.target.checked; renderResumen(); });
    $('#orden-sel').addEventListener('change', e => { estado.orden = { k: e.target.value, dir: estado.orden.dir }; renderResumen(); });
    $('#orden-dir').addEventListener('click', () => { estado.orden.dir *= -1; renderResumen(); });
    $$('[data-orden]', v).forEach(b => b.addEventListener('click', () => {
      const ck = b.dataset.orden;
      estado.orden = { k: ck, dir: estado.orden.k === ck ? -estado.orden.dir : (ck === 'nombre' || ck === 'moneda' ? 1 : -1) };
      renderResumen();
    }));
    $$('.fila-click', v).forEach(tr => {
      const abrir = () => { estado.marca = tr.dataset.marca; estado.modo = 'calendario'; irA('ficha'); };
      tr.addEventListener('click', e => { if (!e.target.closest('.info')) abrir(); });
      tr.addEventListener('keydown', e => { if (e.key === 'Enter') abrir(); });
    });

    if (conFc.length && !sinChart()) {
      const orden = [...conFc].sort((a, b) => (b.ytd ?? -1) - (a.ytd ?? -1));
      charts.resumen = new Chart($('#ch-resumen'), {
        type: 'bar',
        data: {
          labels: orden.map(r => r.nombre),
          datasets: [
            { label: 'Cumplimiento YTD (app)', data: orden.map(r => r.ytd == null ? null : r.ytd * 100), backgroundColor: css('--s1'), borderRadius: 4, maxBarThickness: 18, categoryPercentage: 0.75, barPercentage: 0.9 },
            { label: 'Cumplimiento anual (Excel)', data: orden.map(r => r.cumpl == null ? null : r.cumpl * 100), backgroundColor: css('--ref'), borderRadius: 4, maxBarThickness: 18, categoryPercentage: 0.75, barPercentage: 0.9 },
          ],
        },
        options: {
          indexAxis: 'y', responsive: true, maintainAspectRatio: false,
          layout: { padding: { right: 48 } },
          scales: {
            x: { beginAtZero: true, grid: { color: css('--grid') }, ticks: { callback: x => `${x}%` } },
            y: { grid: { display: false }, ticks: { color: css('--ink-1'), font: { weight: 600 } } },
          },
          plugins: {
            legend: { position: 'top', align: 'start', labels: { boxWidth: 12, boxHeight: 12, useBorderRadius: true, borderRadius: 3 } },
            tooltip: { callbacks: { label: c => `${c.dataset.label}: ${fmtPct(c.parsed.x / 100)}`, afterBody: items => { const r = orden[items[0].dataIndex]; return `Semáforo YTD: ${etiquetaSemaforo(semaforo(r.ytd))}`; } } },
            meta: { valor: 100, eje: 'x', color: css('--ink-2'), texto: '100%' },
            etiquetas: { color: css('--ink-2'), fmt: v => fmtPct(v / 100) },
          },
          onClick: (e, els) => { if (els.length) { estado.marca = orden[els[0].index].m.clave; estado.modo = 'calendario'; irA('ficha'); } },
          onHover: (e, els) => { e.native.target.style.cursor = els.length ? 'pointer' : 'default'; },
        },
        plugins: [pluginMeta, pluginEtiquetas],
      });
    }
    renderComparar();
  }

  /* ---------- Resumen · Comparar años ---------- */
  let compTurno = 0;
  async function cargarArchivos(lista) {
    const faltan = [...new Set(lista.filter(a => a && !periodos[a]))];
    const datos = await Promise.all(faltan.map(a => Datos.cargarPeriodo(a)));
    faltan.forEach((a, i) => { periodos[a] = datos[i]; });
  }
  const signo = v => (v > 0 ? '+' : v < 0 ? '−' : '');
  const fmtDif = v => (v == null ? '—' : `${signo(v)}${nf.format(Math.abs(v))}`);
  const fmtVar = v => (v == null || !Number.isFinite(v) ? '—' : `${signo(v)}${nf1.format(Math.abs(v) * 100)}%`);
  const celdaMonto = v => (v == null ? '<span class="muted" data-tip="Sin compras en el período">—</span>' : fmt(v));
  // La barra crece con la variación % y llega al tope en ±100% (más allá queda llena), para que una
  // marca con +2.000% no deje al resto con barras vacías.
  function tendencia(r) {
    if (r.dif == null || Math.abs(r.dif) < 0.005) return '<span class="muted">—</span>';
    const sube = r.dif > 0;
    const ancho = r.pct == null ? 0 : Math.max(4, Math.min(1, Math.abs(r.pct)) * 100);
    return `<span class="tend ${sube ? 'tend-sube' : 'tend-baja'}" role="img" aria-label="${sube ? 'Sube' : 'Baja'}${r.pct == null ? '' : ` ${fmtVar(r.pct)}`}">
      <span class="tend-flecha" aria-hidden="true">${sube ? '▲' : '▼'}</span>${r.pct == null ? '' : `<span class="tend-barra"><span style="width:${ancho}%"></span></span>`}</span>`;
  }

  async function renderComparar() {
    const host = $('#comparar');
    if (!host) return;
    const s = estado.comp;
    const mio = ++compTurno;
    const faltan = [archivoAnio(s.a), archivoAnio(s.b)].filter(a => a && !periodos[a]);
    if (faltan.length) {
      host.innerHTML = `<div class="panel-h"><h2 id="comp-h">Comparar años</h2></div><p class="estado-carga" role="status">Cargando ${esc([s.a, s.b].join(' y '))}…</p>`;
      try {
        await cargarArchivos(faltan);
      } catch (err) {
        console.error(err);
        if (mio === compTurno && host.isConnected) host.innerHTML = `<div class="panel-h"><h2 id="comp-h">Comparar años</h2></div><p class="estado-carga error">${esc(err.message)}</p>`;
        return;
      }
      if (mio !== compTurno || !host.isConnected) return;
    }
    pintarComparar(host);
  }

  function pintarComparar(host) {
    ['compAnios', 'compMeses'].forEach(k => { if (charts[k]) { charts[k].destroy(); delete charts[k]; } });
    const s = estado.comp;
    const info = modelo.compras || {};
    const alCorte = Comparar.usaCorte(info, s.a, s.b, s.mismo);
    const periodoTxt = Comparar.etiquetaPeriodo(info.corte, alCorte);
    const incompleto = [s.a, s.b].includes(info.anioIncompleto) ? info.anioIncompleto : null;
    let fs = Comparar.filas(modelo.marcas, periodos[archivoAnio(s.a)], periodos[archivoAnio(s.b)], alCorte);
    if (s.marcas) fs = fs.filter(r => s.marcas.has(r.clave));
    if (s.ambos) fs = fs.filter(r => r.a != null && r.b != null);
    fs = Comparar.ordenar(fs, s.orden.k, s.orden.dir);
    const anios = [...modelo.anios].map(a => a.anio).reverse();
    const selAnio = (id, val) => `<select id="${id}">${anios.map(a => `<option value="${a}" ${a === val ? 'selected' : ''}>${a}</option>`).join('')}</select>`;
    const dd = info.corte ? `${info.corte.getDate()} de ${Util.MESES[info.corte.getMonth()]}` : '';
    const notaPeriodo = alCorte
      ? `Se comparan las compras del 1 de enero al ${esc(dd)} de cada año, porque ${esc(incompleto)} tiene datos hasta el ${esc(fmtFecha(info.corte))}.`
      : incompleto
        ? `<strong>${esc(incompleto)} está incompleto</strong> (datos hasta el ${esc(fmtFecha(info.corte))}): se compara contra el año completo ${esc(incompleto === s.a ? s.b : s.a)}.`
        : 'Los dos años están completos: se comparan de enero a diciembre.';
    const nSel = s.marcas ? s.marcas.size : modelo.marcas.length;
    const cols = [
      ['nombre', 'Marca', 'text'], ['moneda', 'Moneda', 'text'], ['a', `Compras ${s.a}`, 'num'], ['b', `Compras ${s.b}`, 'num'],
      ['dif', `Diferencia (${s.b} − ${s.a})`, 'num'], ['pct', 'Variación %', 'num'],
    ];
    const { k, dir } = s.orden;
    host.innerHTML = `
      <div class="panel-h">
        <h2 id="comp-h">Comparar años</h2>
        <p class="nota">Compras (facturación) por marca, cada una en su moneda. No se suman montos entre marcas ni se incluye el backorder (el de años anteriores no es histórico).</p>
      </div>
      <div class="comp-controles">
        <label class="campo campo-anio"><span>Año A</span>${selAnio('comp-a', s.a)}</label>
        <label class="campo campo-anio"><span>Año B</span>${selAnio('comp-b', s.b)}</label>
        <label class="interruptor"><input type="checkbox" role="switch" id="comp-mismo" ${s.mismo ? 'checked' : ''}><span class="interruptor-ui" aria-hidden="true"></span>Mismo período
          <span class="periodo-tag" id="comp-periodo" data-tip="Período comparado en los dos años">${esc(periodoTxt)}</span></label>
        <details class="filtro-marcas" id="comp-filtro" ${s.filtroAbierto ? 'open' : ''}>
          <summary>Marcas: ${nSel === modelo.marcas.length ? 'todas' : `${nSel} de ${modelo.marcas.length}`}</summary>
          <div class="filtro-pop">
            <div class="filtro-acciones"><button type="button" class="link" data-filtro="todas">Todas</button><button type="button" class="link" data-filtro="ninguna">Ninguna</button></div>
            ${modelo.marcas.map(m => `<label class="check"><input type="checkbox" data-marca-filtro="${esc(m.clave)}" ${!s.marcas || s.marcas.has(m.clave) ? 'checked' : ''}> ${esc(m.nombre)}</label>`).join('')}
          </div>
        </details>
        <label class="check"><input type="checkbox" id="comp-ambos" ${s.ambos ? 'checked' : ''}> Solo marcas con movimiento en ambos años</label>
      </div>
      <p class="nota comp-nota" id="comp-nota">${notaPeriodo}</p>
      <div class="tabla-wrap comp-wrap">
        <table class="tabla tabla-comp" id="tabla-comp">
          <thead><tr>${cols.map(([ck, cl, t]) => `<th scope="col" class="${t === 'num' ? 'n' : ''}${ck === 'nombre' ? ' col-fija' : ''}" aria-sort="${ck === k ? (dir > 0 ? 'ascending' : 'descending') : 'none'}"><button type="button" data-comp-orden="${ck}">${esc(cl)}${ck === k ? `<span aria-hidden="true">${dir > 0 ? ' ↑' : ' ↓'}</span>` : ''}</button></th>`).join('')}<th scope="col">Tendencia</th></tr></thead>
          <tbody>${fs.map(r => `
            <tr class="fila-click${r.clave === s.detalle ? ' fila-sel' : ''}" data-comp="${esc(r.clave)}" tabindex="0" aria-expanded="${r.clave === s.detalle}">
              <th scope="row" class="col-fija">${esc(r.nombre)}</th>
              <td>${esc(r.moneda)}</td>
              <td class="n">${celdaMonto(r.a)}</td>
              <td class="n">${celdaMonto(r.b)}</td>
              <td class="n">${r.dif == null ? '<span class="muted">—</span>' : fmtDif(r.dif)}</td>
              <td class="n">${r.pct == null ? `<span class="muted"${r.a == null || r.b == null ? ' data-tip="Sin compras en uno de los años: no se calcula la variación"' : ''}>—</span>` : fmtVar(r.pct)}</td>
              <td>${tendencia(r)}</td>
            </tr>`).join('') || `<tr><td colspan="7" class="vacio">No hay marcas que cumplan el filtro.</td></tr>`}
          </tbody>
        </table>
      </div>
      <p class="nota">Clic en una marca para ver su detalle. Variación % = (${esc(s.b)} − ${esc(s.a)}) / ${esc(s.a)}; "—" si la marca no tuvo compras en uno de los años. La barra de tendencia se llena con una variación de ±100% o más.</p>
      <div id="comp-detalle"></div>`;

    const rehacer = () => renderComparar();
    $('#comp-a', host).addEventListener('change', e => { s.a = Number(e.target.value); rehacer(); });
    $('#comp-b', host).addEventListener('change', e => { s.b = Number(e.target.value); rehacer(); });
    $('#comp-mismo', host).addEventListener('change', e => { s.mismo = e.target.checked; rehacer(); });
    $('#comp-ambos', host).addEventListener('change', e => { s.ambos = e.target.checked; rehacer(); });
    $('#comp-filtro', host).addEventListener('toggle', e => { s.filtroAbierto = e.target.open; });
    $$('[data-filtro]', host).forEach(b => b.addEventListener('click', () => {
      s.marcas = b.dataset.filtro === 'todas' ? null : new Set();
      rehacer();
    }));
    $$('[data-marca-filtro]', host).forEach(cb => cb.addEventListener('change', () => {
      const sel = new Set($$('[data-marca-filtro]', host).filter(x => x.checked).map(x => x.dataset.marcaFiltro));
      s.marcas = sel.size === modelo.marcas.length ? null : sel;
      rehacer();
    }));
    $$('[data-comp-orden]', host).forEach(b => b.addEventListener('click', () => {
      const ck = b.dataset.compOrden;
      s.orden = { k: ck, dir: s.orden.k === ck ? -s.orden.dir : (ck === 'nombre' || ck === 'moneda' ? 1 : -1) };
      rehacer();
    }));
    $$('[data-comp]', host).forEach(tr => {
      const abrir = () => {
        s.detalle = s.detalle === tr.dataset.comp ? null : tr.dataset.comp;
        renderComparar().then(() => { const d = $('#comp-detalle'); if (s.detalle && d) d.scrollIntoView({ block: 'nearest', behavior: 'smooth' }); });
      };
      tr.addEventListener('click', abrir);
      tr.addEventListener('keydown', e => { if (e.key === 'Enter') abrir(); });
    });
    if (s.detalle) detalleComparar($('#comp-detalle', host), alCorte, periodoTxt);
  }

  // Detalle de una marca: compras por año (todos los años) y por mes (A vs B), y desglose por categoría.
  async function detalleComparar(cont, alCorte, periodoTxt) {
    const s = estado.comp;
    const m = modelo.marcas.find(x => x.clave === s.detalle);
    if (!m || !cont) return;
    const mio = compTurno;
    const todos = modelo.anios.map(a => a.anio);
    const faltan = todos.map(archivoAnio).filter(a => a && !periodos[a]);
    const cab = `<div class="comp-detalle-h"><div><h3>${esc(m.nombre)} <span class="moneda-chip">${esc(m.moneda)}</span></h3>
        <p class="nota">Compras ${esc(periodoTxt)} en ${esc(m.moneda)}.</p></div>
        <button type="button" class="btn-sec btn-mini" id="comp-cerrar">Cerrar</button></div>`;
    if (faltan.length) {
      cont.innerHTML = `${cab}<p class="estado-carga" role="status">Cargando años…</p>`;
      try { await cargarArchivos(faltan); } catch (err) {
        console.error(err);
        if (mio === compTurno && cont.isConnected) cont.innerHTML = `${cab}<p class="estado-carga error">${esc(err.message)}</p>`;
        return;
      }
      if (mio !== compTurno || !cont.isConnected) return;
    }
    const info = modelo.compras || {};
    const c = anio => Comparar.compras(periodos[archivoAnio(anio)], m.clave, alCorte);
    const porAnio = todos.map(a => { const x = c(a); return x ? x.total : null; });
    const cA = c(s.a), cB = c(s.b);
    const mesesA = Comparar.meses(cA, alCorte, info.corte);
    const mesesB = Comparar.meses(cB, alCorte, info.corte);
    const conCat = (info.aniosConCategorias || []).includes(s.a) && (info.aniosConCategorias || []).includes(s.b);
    const cats = [...modelo.categorias, modelo.sinCategoria];
    const catA = k => (cA ? cA.cat[k] : 0), catB = k => (cB ? cB.cat[k] : 0);
    const filaCat = (nombre, a, b, clase = '') => `<tr class="${clase}"><th scope="row" class="col-fija">${esc(nombre)}</th><td class="n">${fmt(a)}</td><td class="n">${fmt(b)}</td><td class="n">${fmtDif(b - a)}</td><td class="n">${fmtVar(Comparar.variacion(a || null, b || null))}</td></tr>`;
    const desglose = conCat
      ? `<div class="tabla-wrap comp-wrap"><table class="tabla tabla-comp tabla-comp-cat">
          <thead><tr><th scope="col" class="col-fija">Categoría</th><th scope="col" class="n">${esc(s.a)}</th><th scope="col" class="n">${esc(s.b)}</th><th scope="col" class="n">Diferencia</th><th scope="col" class="n">Variación %</th></tr></thead>
          <tbody>${cats.map(k => filaCat(k, catA(k), catB(k), k === modelo.sinCategoria ? 'sin-cat' : '')).join('')}
            ${filaCat(`Total ${m.nombre}`, cA ? cA.total : 0, cB ? cB.total : 0, 'fila-total-marca')}</tbody>
        </table></div>`
      : `<p class="nota">El desglose por categoría se muestra cuando los dos años tienen sus categorías completas (hoy: ${esc((info.aniosConCategorias || []).join(' y ') || '—')}).</p>`;
    cont.innerHTML = `${cab}
      <div class="comp-graficos">
        <div><h4>Compras por año · ${esc(periodoTxt)}</h4>
          <div class="leyenda-html"><span><i class="sw sw-a"></i>Año A (${esc(s.a)})</span><span><i class="sw sw-b"></i>Año B (${esc(s.b)})</span><span><i class="sw sw-otro"></i>Otros años</span></div>
          <div class="chart-box" style="height:240px"><canvas id="ch-comp-anios" aria-label="Compras de ${esc(m.nombre)} por año"></canvas></div></div>
        <div><h4>Compras por mes · ${esc(s.a)} vs ${esc(s.b)}</h4>
          <div class="chart-box" style="height:262px"><canvas id="ch-comp-meses" aria-label="Compras de ${esc(m.nombre)} por mes, ${esc(s.a)} y ${esc(s.b)}"></canvas></div></div>
      </div>
      <details class="tabla-acc"><summary>Ver datos de los gráficos en tabla</summary>
        <div class="tabla-wrap comp-wrap"><table class="tabla tabla-comp">
          <thead><tr><th scope="col" class="col-fija">Año</th><th scope="col" class="n">Compras ${esc(periodoTxt)}</th></tr></thead>
          <tbody>${todos.map((a, i) => `<tr><th scope="row" class="col-fija">${a}</th><td class="n">${celdaMonto(porAnio[i])}</td></tr>`).join('')}</tbody>
        </table></div>
        <div class="tabla-wrap comp-wrap"><table class="tabla tabla-comp">
          <thead><tr><th scope="col" class="col-fija">Mes</th><th scope="col" class="n">${esc(s.a)}</th><th scope="col" class="n">${esc(s.b)}</th><th scope="col" class="n">Diferencia</th></tr></thead>
          <tbody>${Util.MESES_CORTOS.map((mm, i) => `<tr><th scope="row" class="col-fija">${mm}</th><td class="n">${fmt(mesesA[i])}</td><td class="n">${fmt(mesesB[i])}</td><td class="n">${mesesA[i] == null ? '—' : fmtDif(mesesB[i] - mesesA[i])}</td></tr>`).join('')}</tbody>
        </table></div>
      </details>
      <h4>Desglose por categoría</h4>
      ${desglose}`;
    $('#comp-cerrar', cont).addEventListener('click', () => { s.detalle = null; renderComparar(); });

    if (sinChart()) return;
    const colA = css('--cmp-a'), colB = css('--s1'), colOtro = css('--ref');
    const tick = v => nfCompacto.format(v);
    charts.compAnios = new Chart($('#ch-comp-anios', cont), {
      type: 'bar',
      data: { labels: todos.map(String), datasets: [{ label: `Compras ${periodoTxt}`, data: porAnio,
        backgroundColor: todos.map(a => (a === s.a ? colA : a === s.b ? colB : colOtro)), borderRadius: 4, maxBarThickness: 56 }] },
      options: {
        responsive: true, maintainAspectRatio: false, layout: { padding: { top: 18 } },
        scales: { y: { beginAtZero: true, grid: { color: css('--grid') }, ticks: { callback: tick } }, x: { grid: { display: false } } },
        plugins: {
          legend: { display: false },
          tooltip: { callbacks: { label: x => `${fmt(x.parsed.y)} ${m.moneda}` } },
          etiquetas: { color: css('--ink-2'), fmt: v => tick(v) },
        },
      },
      plugins: [pluginEtiquetas],
    });
    charts.compMeses = new Chart($('#ch-comp-meses', cont), {
      type: 'bar',
      data: { labels: Util.MESES_CORTOS, datasets: [
        { label: String(s.a), data: mesesA, backgroundColor: colA, borderRadius: 4, maxBarThickness: 18, categoryPercentage: 0.8, barPercentage: 0.9 },
        { label: String(s.b), data: mesesB, backgroundColor: colB, borderRadius: 4, maxBarThickness: 18, categoryPercentage: 0.8, barPercentage: 0.9 },
      ] },
      options: {
        responsive: true, maintainAspectRatio: false, interaction: { mode: 'index', intersect: false },
        scales: { y: { beginAtZero: true, grid: { color: css('--grid') }, ticks: { callback: tick } }, x: { grid: { display: false } } },
        plugins: {
          legend: { position: 'top', align: 'start', labels: { boxWidth: 12, boxHeight: 12, useBorderRadius: true, borderRadius: 3 } },
          tooltip: { callbacks: { label: x => `${x.dataset.label}: ${x.parsed.y == null ? '—' : `${fmt(x.parsed.y)} ${m.moneda}`}` } },
        },
      },
    });
  }

  /* ---------- Vista Ficha ---------- */
  // Marca y bloque del período elegido (año calendario del selector global o año fiscal de la ficha).
  function normalizarFicha() {
    const mi = modelo.marcas.find(m => m.clave === estado.marca) || modelo.marcas[0];
    estado.marca = mi.clave;
    if (!mi.tieneFiscal) estado.modo = 'calendario';
    if (estado.modo === 'fiscal' && !mi.fiscales.includes(estado.fiscal)) estado.fiscal = fiscalPorDefecto(mi.clave, estado.anio);
    return mi;
  }
  function periodoFicha() {
    const mi = normalizarFicha();
    const archivo = estado.modo === 'fiscal' ? infoFiscal(estado.fiscal).archivo : archivoAnio(estado.anio);
    const periodo = periodos[archivo];
    const marca = periodo && periodo.marcas.find(m => m.clave === mi.clave);
    return { mi, periodo, marca };
  }

  function renderFicha() {
    const v = $('#vista-ficha');
    const { mi, periodo, marca } = periodoFicha();
    const fiscales = fiscalesMarca(mi.clave);
    const selector = `
      <div class="ficha-tools">
        <label class="campo"><span>Marca</span>
          <select id="sel-marca">${modelo.marcas.map(m => `<option value="${esc(m.clave)}" ${m === mi ? 'selected' : ''}>${esc(m.nombre)}</option>`).join('')}</select>
        </label>
        ${mi.tieneFiscal ? `<div class="segmentado" role="group" aria-label="Período">
            <button type="button" data-modo="calendario" aria-pressed="${estado.modo === 'calendario'}">Año calendario ${esc(estado.anio)}</button>
            <button type="button" data-modo="fiscal" aria-pressed="${estado.modo === 'fiscal'}">Año fiscal USA</button>
          </div>
          ${estado.modo === 'fiscal' ? `<label class="campo"><span>Año fiscal</span>
            <select id="sel-fiscal">${fiscales.map(f => `<option value="${esc(f.id)}" ${f.id === estado.fiscal ? 'selected' : ''}>${esc(f.etiqueta)}</option>`).join('')}</select>
          </label>` : ''}` : ''}
      </div>`;

    if (!marca) {
      v.innerHTML = `${selector}<div class="encabezado-vista"><div><h1>${esc(mi.nombre)} <span class="moneda-chip">${esc(mi.moneda)}</span></h1>
        <p class="sub">${esc(periodo.titulo)}</p></div></div>
        <section class="panel"><p class="vacio">${esc(mi.nombre)} no tiene facturas ni BO en ${esc(periodo.titulo.replace('Año calendario ', ''))}.</p></section>`;
      bindFicha(v);
      return;
    }

    const b = marca.bloque;
    const c = b.calc;
    const mon = marca.moneda;
    const y = c.ytd;
    const ytdTitulo = b.tipo === 'calendario'
      ? `Cumplimiento YTD${y.hasta ? ` (${Util.MESES_CORTOS[y.desde.mes].toLowerCase()}–${Util.MESES_CORTOS[y.hasta.mes].toLowerCase()})` : ''}`
      : `Cumplimiento acumulado${y.completo ? ' (período completo)' : ''}`;
    const kpi = (titulo, valorHtml, tip, extra = '') => `
      <div class="kpi"><div class="kpi-k">${esc(titulo)} ${info(tip)}</div><div class="kpi-v">${valorHtml}</div>${extra ? `<div class="kpi-x">${extra}</div>` : ''}</div>`;
    const monto = v_ => `${fmt(v_)} <span class="mon">${esc(mon)}</span>`;
    const trimParcial = c.trims.find(t => t.estado === 'parcial');
    const sinFcKpis = b.forecastPendiente
      ? `${kpi('Forecast', '<span class="muted">Forecast pendiente</span>', textoPendiente(b))}
         ${kpi('Cumplimiento anual', chip(null), textoPendiente(b))}`
      : `${kpi('Forecast', '<span class="muted">sin forecast</span>', 'No hay forecast para este período. No se calcula cumplimiento: se muestra "—", nunca 0%.')}
         ${kpi('Cumplimiento anual', chip(null), 'Sin forecast: no hay cumplimiento ("—", nunca 0%).')}`;
    const sinFcTrim = b.forecastPendiente ? 'Forecast pendiente: no se muestra el cumplimiento trimestral.' : 'Sin forecast: no hay cumplimiento trimestral.';

    v.innerHTML = `
      ${selector}
      <div class="encabezado-vista">
        <div>
          <h1>${esc(marca.nombre)} <span class="moneda-chip">${esc(mon)}</span></h1>
          <p class="sub">${esc(b.titulo)}${c.tieneForecast ? '' : b.forecastPendiente ? ' · <strong>forecast pendiente</strong>' : ' · <strong>sin forecast</strong>: solo Facturación y BO'}</p>
        </div>
      </div>
      ${renderVistaExcel(marca, b, c)}
      <div class="kpis">
        ${kpi('Facturación', monto(c.total.fact), origen(marca, b, 'fact'))}
        ${kpi('Backorder abierto', monto(c.total.bo), origen(marca, b, 'bo'))}
        ${kpi('Fact + BO', monto(c.total.factbo), origen(marca, b, 'factbo'))}
        ${c.tieneForecast ? `
          ${kpi('Forecast anual', monto(c.total.fc), origen(marca, b, 'fc'))}
          ${kpi('Cumplimiento anual (Excel)', chip(c.total.cumpl), origen(marca, b, 'cumpl'), 'acumulado / 12 meses de forecast')}
          ${kpi(ytdTitulo, chip(y.cumpl), origen(marca, b, 'ytd'), y.hasta ? `Fact+BO ${fmt(y.factbo)} / Fc ${fmt(y.fc)}` : '')}
        ` : sinFcKpis}
      </div>
      ${renderConversion(marca, b)}
      <div class="grid-2">
        <section class="panel panel-ancho">
          <div class="panel-h"><h2>Facturación + Backorder mensual${c.tieneForecast ? ' vs. Forecast' : ''}</h2>
            <p class="nota">Montos en ${esc(mon)}. ${c.hayDerivado ? 'Forecast punteado = derivado (trimestre / 3) porque las celdas mensuales están vacías.' : ''}</p></div>
          <div class="chart-box" style="height:300px"><canvas id="ch-mensual" aria-label="Gráfico mensual"></canvas></div>
          ${tablaMensualAccesible(c, mon)}
        </section>
        <section class="panel">
          <div class="panel-h"><h2>Cumplimiento trimestral</h2>
            <p class="nota">Fact+BO del trimestre / Forecast del trimestre (fila 7).${trimParcial ? ` ${trimParcial.nombre} es <strong>parcial</strong>: el corte (${fmtFecha(modelo.corte)}) es anterior al fin del trimestre.` : ''}</p></div>
          ${c.trims.some(t => t.cumpl != null) ? '<div class="chart-box" style="height:260px"><canvas id="ch-trim" aria-label="Gráfico de cumplimiento trimestral"></canvas></div>' : `<p class="vacio">${sinFcTrim}</p>`}
          <table class="tabla tabla-mini"><thead><tr><th>Trim.</th><th class="n">Fact+BO</th><th class="n">Forecast</th><th class="n">Cumpl.</th></tr></thead>
          <tbody>${c.trims.map((t, q) => `<tr><td>${t.nombre}${t.estado === 'parcial' ? ' <span class="tag">parcial</span>' : t.estado === 'futuro' ? ' <span class="tag">futuro</span>' : ''}</td><td class="n">${fmt(t.factbo)}</td><td class="n">${t.fc > 0 ? fmt(t.fc) : '—'}</td><td class="n">${chip(t.cumpl, b.forecastPendiente ? textoPendiente(b) : `Fact+BO ${t.nombre} / Forecast ${t.nombre} (fila 7)`)}</td></tr>`).join('')}</tbody></table>
        </section>
      </div>
      ${renderCategorias(marca, b, c)}
      ${modelo.incluirDetalle ? `<section class="panel">
        <div class="panel-h"><h2>Backorder abierto</h2><p class="nota">Líneas con Cantidad pdte &gt; 0 de OC con fecha en ${esc(b.tipo === 'calendario' ? anioBloque(b) : b.titulo.replace('Año fiscal USA ', 'el año fiscal '))}. Antigüedad en días a la fecha de corte de BO (${fmtFecha(modelo.bo.corte)}).${notaBOOtrosAnios(marca, b)}</p></div>
        <div id="tabla-bo"></div>
      </section>
      <section class="panel">
        <div class="panel-h"><h2>Facturas del período</h2><p class="nota">${esc(b.titulo)}. Monto = "Total moneda marca" (lo que suma la hoja).</p></div>
        <div id="tabla-fact"></div>
      </section>` : '<p class="nota detalle-omitido">El detalle de BO abiertas y facturas no se publica (generar_datos.py con INCLUIR_DETALLE = False).</p>'}`;

    bindFicha(v);
    if (modelo.incluirDetalle) {
      renderTablaBO(marca, c);
      renderTablaFact(marca, c);
    }
    chartsFicha(marca, b, c);
    const btnCopiar = $('#vx-copiar', v);
    if (btnCopiar) {
      btnCopiar.addEventListener('click', async () => {
        const ok = await copiarTexto(vistaExcelTSV(marca, b));
        btnCopiar.textContent = ok ? '✔ Copiada' : 'No se pudo copiar';
        setTimeout(() => { btnCopiar.textContent = 'Copiar tabla'; }, 1800);
      });
    }
  }

  // BO pendiente de la marca en OC de otros años (del control de cuadre del índice).
  function notaBOOtrosAnios(marca, b) {
    if (b.tipo !== 'calendario') return '';
    const cu = modelo.cuadre.find(x => x.clave === marca.clave);
    if (!cu) return '';
    const otros = Object.entries(cu.anios).filter(([a, x]) => Number(a) !== anioBloque(b) && Math.abs(x.bo) > 0.005);
    return otros.length ? ` BO pendiente de OC de otros años: ${otros.map(([a, x]) => `${a}: ${fmt(x.bo)} ${marca.moneda}`).join(' · ')} (elige ese año arriba).` : '';
  }

  /* ---------- Vista Excel: réplica de la hoja de marca ---------- */
  function renderVistaExcel(marca, b, c) {
    const vx = b.vista;
    if (!vx) return '';
    const pend = b.forecastPendiente;
    const corteIdx = modelo.corte ? modelo.corte.getFullYear() * 12 + modelo.corte.getMonth() : Infinity;
    const cols = vx.columnas;
    const futura = col => (col.tipo === 'mes' ? col.anio * 12 + col.mes > corteIdx
      : col.tipo === 'trim' ? c.trims[col.q].estado === 'futuro' : false);
    const clase = col => [col.tipo === 'trim' ? 'q' : '', col.tipo === 'total' ? 'tot' : '', futura(col) ? 'fut' : ''].filter(Boolean).join(' ');
    const mesesDeQ = q => cols.filter(x => x.tipo === 'mes' && Math.floor(x.i / 3) === q).map(x => x.etiqueta).join(' + ');
    const periodo = col => `Año=${col.anio}, Mes=${Util.MESES[col.mes]}`;
    const periodoBO = col => `Año OC=${col.anio}, Mes=${Util.MESES[col.mes]}`;
    const fact = `Σ ${modelo.hojas.facturacion} 'Total moneda marca' | Proveedor=${marca.nombre}`;
    const bo = `Σ ${modelo.hojas.bo} 'Total moneda marca' | Marca=${marca.nombre}`;
    const sinFc = !c.tieneForecast;

    function tip(f, col, j) {
      const ref = `Fila ${f.fila} · ${col.etiqueta}`;
      if (pend && (f.clave === 'forecast' || f.clave === 'cumpl')) return `${ref} · ${textoPendiente(b)}`;
      let d;
      if (col.tipo === 'trim' && f.clave !== 'cumpl') d = `= ${mesesDeQ(col.q)}`;
      else if (col.tipo === 'total' && f.clave !== 'cumpl') d = '= Q1 + Q2 + Q3 + Q4';
      else if (f.clave === 'fact') d = `${fact}, ${periodo(col)}`;
      else if (f.clave === 'bo') d = `${bo}, ${periodoBO(col)}`;
      else if (f.clave === 'factbo') d = '= Facturación + Backorder (fila 3 + fila 4)';
      else if (f.clave === 'forecast') d = sinFc ? 'sin forecast' : f.derivado[j] ? `derivado: ${cols.find(x => x.tipo === 'trim' && x.q === Math.floor(col.i / 3)).etiqueta} / 3 (el mes no tiene forecast propio)` : 'Forecast del mes (fila 6)';
      else if (f.clave === 'cumpl') d = '= Fact+BO / Forecast (IFERROR(…;0) en el Excel; sin forecast = —)';
      else if (f.clave.endsWith('_total')) d = '= suma de las 4 categorías';
      else if (f.seccion === 'bo') d = `${bo}, Grupo=${f.etiqueta}, ${periodoBO(col)}`;
      else d = `${fact}, Categoria=${f.etiqueta}, ${periodo(col)}`;
      return `${ref} · ${d}`;
    }
    function celda(f, col, j) {
      const v = f.valores[j];
      const cls = clase(col);
      if (f.clave === 'cumpl') {
        if (col.tipo === 'mes') return `<td class="${cls}"></td>`;
        return `<td class="${cls}">${chip(sinFc && col.tipo === 'total' ? null : v, tip(f, col, j))}</td>`;
      }
      const der = f.derivado && f.derivado[j];
      // Sin forecast: "—" en toda la fila (también trimestres y total), venga o no el período de una hoja.
      const txt = v == null || (sinFc && f.clave === 'forecast') ?'<span class="muted">—</span>' : der ? `<em class="der">${fmt(v)}</em>` : fmt(v);
      return `<td class="${cls}" data-tip="${esc(tip(f, col, j) + (der ? ' · derivado' : ''))}">${txt}</td>`;
    }
    const cabecera = (titulo, conPct) => `<tr class="vx-h"><th class="lbl" scope="col">${esc(titulo)}</th>${cols.map(col => {
      const parcial = col.tipo === 'trim' && c.trims[col.q].estado === 'parcial';
      return `<th scope="col" class="${clase(col)}">${esc(col.etiqueta)}${parcial ? '<br><span class="tag tag-parcial">parcial</span>' : ''}</th>`;
    }).join('')}<th scope="col" class="pct">${conPct ? '<abbr title="% participación (columna S del Excel)">% part.</abbr>' : ''}</th></tr>`;
    const filaHtml = f => `<tr class="vx-${f.clave}${f.clave.endsWith('_total') ? ' vx-total' : ''}"><th scope="row" class="lbl">${esc(f.etiqueta)}</th>${cols.map((col, j) => celda(f, col, j)).join('')}${'pct' in f
      ? `<td class="pct" data-tip="${esc(`% participación · = Total de la fila / Total ${f.seccion === 'bo' ? 'Backorder (fila 4)' : 'Facturación (fila 3)'}`)}">${(f.seccion === 'bo' ? c.total.bo : c.total.fact) ? fmtPct(f.pct) : '<span class="muted">—</span>'}</td>`
      : '<td class="pct"></td>'}</tr>`;
    const seccion = s => vx.filas.filter(f => f.seccion === s).map(filaHtml).join('');
    return `<section class="panel vista-excel">
      <div class="panel-h panel-h-fila"><div>
        <h2>Vista Excel <span class="moneda-chip">${esc(marca.moneda)}</span></h2>
        <p class="nota">${esc(b.titulo)}</p></div>
        <button type="button" class="btn-sec" id="vx-copiar">Copiar tabla</button>
      </div>
      <div class="vx-wrap"><table class="tabla-vx">
        <thead>${cabecera('Item', false)}</thead>
        <tbody>${seccion('principal')}</tbody>
        <tbody>${cabecera('Backorder por categoría', true)}${seccion('bo')}</tbody>
        <tbody>${cabecera('Facturación por categoría', true)}${seccion('fact')}</tbody>
      </table></div>
      <p class="nota vx-leyenda"><span class="vx-muestra q"></span> trimestre · <strong>Total</strong> · <em>cursiva</em> = forecast derivado (trimestre / 3) · <span class="fut">gris</span> = posterior al corte (${fmtFecha(modelo.corte)})</p>
    </section>`;
  }

  // Texto separado por tabulaciones (decimales con coma) para pegar en Excel.
  function vistaExcelTSV(marca, b) {
    const vx = b.vista;
    const num = v => (v == null ? '' : String(Math.round(v * 1e6) / 1e6).replace('.', ','));
    const pct = v => (v == null ? '' : `${String(Math.round(v * 1e6) / 1e4).replace('.', ',')}%`);
    const lineas = [`Vista Excel (${marca.moneda}) · ${b.titulo}${b.forecastPendiente ? ' · forecast pendiente' : ''}`];
    const cab = t => [t, ...vx.columnas.map(c => c.etiqueta), t === 'Item' ? '' : '% participación'].join('\t');
    for (const [s, titulo] of [['principal', 'Item'], ['bo', 'Backorder por categoría'], ['fact', 'Facturación por categoría']]) {
      lineas.push(cab(titulo));
      for (const f of vx.filas.filter(x => x.seccion === s)) {
        const vals = f.valores.map((v, j) => (!b.calc.tieneForecast && f.clave === 'forecast' ? '' : f.clave === 'cumpl' ? (vx.columnas[j].tipo === 'mes' ? '' : pct(v)) : num(v)));
        lineas.push([f.etiqueta, ...vals, 'pct' in f ? pct(f.pct) : ''].join('\t'));
      }
    }
    return lineas.join('\r\n');
  }

  async function copiarTexto(texto) {
    try {
      await navigator.clipboard.writeText(texto);
      return true;
    } catch (e) {
      const ta = document.createElement('textarea');
      ta.value = texto;
      ta.style.position = 'fixed';
      ta.style.opacity = '0';
      document.body.appendChild(ta);
      ta.select();
      const ok = document.execCommand('copy');
      ta.remove();
      return ok;
    }
  }

  function bindFicha(v) {
    $('#sel-marca', v).addEventListener('change', e => { estado.marca = e.target.value; renderVista(); });
    $$('[data-modo]', v).forEach(btn => btn.addEventListener('click', () => {
      estado.modo = btn.dataset.modo;
      if (estado.modo === 'fiscal') estado.fiscal = fiscalPorDefecto(estado.marca, estado.anio);
      renderVista();
    }));
    const selF = $('#sel-fiscal', v);
    if (selF) selF.addEventListener('change', e => { estado.fiscal = e.target.value; renderVista(); });
  }

  function tablaMensualAccesible(c, mon) {
    return `<details class="tabla-acc"><summary>Ver datos del gráfico en tabla</summary><div class="tabla-wrap"><table class="tabla tabla-mini">
      <thead><tr><th>Mes</th><th class="n">Facturación</th><th class="n">Backorder</th><th class="n">Fact+BO</th><th class="n">Forecast</th></tr></thead>
      <tbody>${c.meses.map(m => `<tr><td>${esc(m.etiqueta)}</td><td class="n">${fmt(m.fact)}</td><td class="n">${fmt(m.bo)}</td><td class="n">${fmt(m.factbo)}</td><td class="n">${m.fc ? fmt(m.fc) + (m.fcDerivado ? ' <span class="tag">derivado</span>' : '') : '—'}</td></tr>`).join('')}</tbody>
    </table></div><p class="nota">Montos en ${esc(mon)}.</p></details>`;
  }

  function renderConversion(marca, b) {
    if (!b.convierte) return '';
    const filas = b.conversion.map(f => ({ ...f, etiqueta: f.base }));
    const hayEnPeriodo = filas.some(f => f.convertido);
    const pares = Object.entries(modelo.parametros.pares);
    return `<section class="panel panel-conv">
      <div class="panel-h"><h2><span aria-hidden="true">⇄</span> Conversión de moneda</h2>
        <p class="nota">${esc(marca.nombre)} se reporta en <strong>${esc(marca.moneda)}</strong>. Los documentos en otra moneda se multiplican por el TC de la hoja "${esc(modelo.hojas.moneda)}" (columnas D:E). ${hayEnPeriodo ? '' : '<strong>En este período no hay documentos convertidos.</strong>'}</p></div>
      <div class="tabla-wrap"><table class="tabla tabla-mini">
        <thead><tr><th>Base</th><th>Moneda original</th><th class="n">Docs</th><th class="n">Monto original</th><th class="n">TC usado</th><th class="n">Monto convertido (${esc(marca.moneda)})</th></tr></thead>
        <tbody>${filas.map(f => `<tr class="${f.convertido ? 'resaltar' : ''}"><td>${esc(f.etiqueta)}</td><td>${esc(f.moneda)}${f.convertido ? ` <span class="tag">→ ${esc(marca.moneda)}</span>` : ''}</td><td class="n">${f.n}</td><td class="n">${fmt(f.orig)}</td><td class="n">${f.tcs.map(fmtTC).join(' / ')}</td><td class="n">${fmt(f.conv)}</td></tr>`).join('') || '<tr><td colspan="6" class="muted">Sin documentos en el período.</td></tr>'}</tbody>
      </table></div>
      <p class="nota">Tipos de cambio en "${esc(modelo.hojas.moneda)}": ${pares.map(([p, x]) => `${esc(p)} = ${fmtTC(x.tc)} (${esc(x.celda)})`).join(' · ') || '—'}. En BO, el monto original es "Total Neto ME" = Precio × Cantidad pdte.</p>
    </section>`;
  }

  function renderCategorias(marca, b, c) {
    const cats = [...modelo.categorias, modelo.sinCategoria];
    const totF = c.total.fact, totB = c.total.bo;
    const max = Math.max(1, ...cats.map(k => Math.max(Math.abs(c.catF[k]), Math.abs(c.catB[k]))));
    const barra = (v_, clase) => `<span class="cat-bar"><span class="${clase}" style="width:${Math.abs(v_) / max * 100}%"></span></span>`;
    const raw = obj => Object.entries(obj).map(([k, v_]) => `${k}: ${fmt(v_)}`).join(' · ');
    const eq = fila => `Fila ${fila} (columna Total)`;
    const filaCat = (k, i) => {
      const sin = k === modelo.sinCategoria;
      const tipF = sin ? `Valores de "Categoria" fuera de las 4 estándar: ${raw(c.rawF) || 'ninguno'}.\nNo existe en la hoja (no suma en la fila 23).` : eq(19 + i);
      const tipB = sin ? `Valores de "Grupo" fuera de las 4 estándar: ${raw(c.rawB) || 'ninguno'}.\nNo existe en la hoja (no suma en la fila 15).` : eq(11 + i);
      return `<tr class="${sin ? 'sin-cat' : ''}"><th scope="row">${esc(k)}</th>
        <td class="n" data-tip="${esc(tipF)}">${fmt(c.catF[k])}</td><td class="n muted">${totF ? fmtPct(c.catF[k] / totF) : '—'}</td><td class="bar-cel">${barra(c.catF[k], 'cb-f')}</td>
        <td class="n" data-tip="${esc(tipB)}">${fmt(c.catB[k])}</td><td class="n muted">${totB ? fmtPct(c.catB[k] / totB) : '—'}</td><td class="bar-cel">${barra(c.catB[k], 'cb-b')}</td></tr>`;
    };
    const s4 = cat => modelo.categorias.reduce((s, k) => s + cat[k], 0);
    return `<section class="panel">
      <div class="panel-h"><h2>Desglose por categoría</h2><p class="nota">Facturación por "Categoria"; BO por "Grupo". Montos en ${esc(marca.moneda)}. % sobre el total de la fila 3 / 4 (como la columna S).</p></div>
      <div class="tabla-wrap"><table class="tabla tabla-cat">
        <thead><tr><th>Categoría</th><th class="n">Facturación</th><th class="n">%</th><th></th><th class="n">Backorder</th><th class="n">%</th><th></th></tr></thead>
        <tbody>${cats.map(filaCat).join('')}</tbody>
        <tfoot>
          <tr><th scope="row">Total 4 categorías</th><td class="n" data-tip="${esc(eq(23))}">${fmt(s4(c.catF))}</td><td></td><td></td><td class="n" data-tip="${esc(eq(15))}">${fmt(s4(c.catB))}</td><td></td><td></td></tr>
          <tr><th scope="row">Total general</th><td class="n">${fmt(totF)}</td><td></td><td></td><td class="n">${fmt(totB)}</td><td></td><td></td></tr>
        </tfoot>
      </table></div></section>`;
  }

  function chartsFicha(marca, b, c) {
    if (sinChart()) return;
    const mon = marca.moneda;
    const surface = css('--surface');
    const datasets = [
      { label: 'Facturación', data: c.meses.map(m => m.fact), backgroundColor: css('--s1'), stack: 's', borderColor: surface, borderWidth: { top: 0, bottom: 0, left: 0, right: 0 }, maxBarThickness: 40 },
      { label: 'Backorder', data: c.meses.map(m => m.bo), backgroundColor: css('--s2'), stack: 's', borderColor: surface, borderWidth: { bottom: 2, top: 0, left: 0, right: 0 }, borderSkipped: false, borderRadius: { topLeft: 4, topRight: 4 }, maxBarThickness: 40 },
    ];
    if (c.tieneForecast) {
      const der = c.meses.map(m => m.fcDerivado);
      datasets.push({
        type: 'line', label: 'Forecast', data: c.meses.map(m => m.fc || null), stack: 'fc',
        borderColor: css('--ink-1'), backgroundColor: css('--ink-1'), borderWidth: 2, pointRadius: 4, pointHoverRadius: 6,
        pointBackgroundColor: c.meses.map(m => (m.fcDerivado ? surface : css('--ink-1'))), pointBorderWidth: 2,
        segment: { borderDash: s => (der[s.p0DataIndex] || der[s.p1DataIndex] ? [6, 4] : undefined) },
        spanGaps: false, order: -1,
      });
    }
    charts.mensual = new Chart($('#ch-mensual'), {
      type: 'bar',
      data: { labels: c.meses.map(m => m.etiqueta), datasets },
      options: {
        responsive: true, maintainAspectRatio: false,
        interaction: { mode: 'index', intersect: false },
        scales: {
          x: { stacked: true, grid: { display: false } },
          y: { stacked: true, beginAtZero: true, grid: { color: css('--grid') }, ticks: { callback: x => nfCompacto.format(x) } },
        },
        plugins: {
          legend: { position: 'top', align: 'start', labels: { boxWidth: 12, boxHeight: 12, useBorderRadius: true, borderRadius: 3 } },
          tooltip: {
            callbacks: {
              label: t => `${t.dataset.label}: ${fmt(t.parsed.y)} ${mon}${t.dataset.label === 'Forecast' && c.meses[t.dataIndex].fcDerivado ? ' (derivado: trimestre/3)' : ''}`,
              footer: items => `Fact+BO: ${fmt(c.meses[items[0].dataIndex].factbo)} ${mon}`,
            },
          },
        },
      },
    });

    if (!$('#ch-trim')) return;
    const etiquetas = c.trims.map(t => (t.estado === 'parcial' ? `${t.nombre} (parcial)` : t.nombre));
    const valores = c.trims.map(t => (t.cumpl == null ? null : t.cumpl * 100));
    charts.trim = new Chart($('#ch-trim'), {
      type: 'bar',
      data: { labels: etiquetas, datasets: [{ label: 'Cumplimiento', data: valores, backgroundColor: c.trims.map(t => colorEstado(semaforo(t.cumpl))), borderRadius: 4, maxBarThickness: 56 }] },
      options: {
        responsive: true, maintainAspectRatio: false,
        layout: { padding: { top: 18 } },
        scales: {
          y: { beginAtZero: true, suggestedMax: 120, grid: { color: css('--grid') }, ticks: { callback: x => `${x}%` } },
          x: { grid: { display: false } },
        },
        plugins: {
          legend: { display: false },
          tooltip: { callbacks: { label: t => { const q = c.trims[t.dataIndex]; return [`Cumplimiento: ${fmtPct(q.cumpl)}`, `Fact+BO ${fmt(q.factbo)} / Forecast ${fmt(q.fc)} ${mon}`, `Semáforo: ${etiquetaSemaforo(semaforo(q.cumpl))}`]; } } },
          meta: { valor: 100, eje: 'y', color: css('--ink-2'), texto: '100%' },
          etiquetas: { color: css('--ink-1'), fmt: x => fmtPct(x / 100) },
        },
      },
      plugins: [pluginMeta, pluginEtiquetas],
    });
  }

  /* ---------- Tablas con búsqueda, orden y CSV ---------- */
  function tablaDatos(cont, def) {
    const st = { q: '', k: def.orden.k, dir: def.orden.dir };
    cont.innerHTML = `<div class="tabla-tools">
        <input type="search" placeholder="Buscar…" aria-label="Buscar en ${esc(def.titulo)}">
        <span class="cuenta muted"></span>
        <button type="button" class="btn-sec">Exportar CSV</button>
      </div>
      <div class="tabla-wrap tabla-scroll"><table class="tabla tabla-datos"><thead></thead><tbody></tbody><tfoot></tfoot></table></div>`;
    const tbody = $('tbody', cont), thead = $('thead', cont), tfoot = $('tfoot', cont);
    const textoFila = r => def.columnas.map(c => {
      const x = c.v(r);
      return x instanceof Date ? fmtFecha(x) : typeof x === 'number' ? `${x} ${fmt(x)}` : String(x == null ? '' : x);
    }).join(' ').toLowerCase();
    const indices = def.filas.map(r => ({ r, t: textoFila(r) }));
    function filtradas() {
      const q = st.q.trim().toLowerCase();
      const col = def.columnas.find(c => c.k === st.k);
      const res = indices.filter(x => !q || q.split(/\s+/).every(p => x.t.includes(p))).map(x => x.r);
      if (col) {
        res.sort((a, b) => {
          const x = col.v(a), y = col.v(b);
          if (x instanceof Date || typeof x === 'number') return st.dir * ((x || 0) - (y || 0));
          return st.dir * String(x || '').localeCompare(String(y || ''), 'es', { numeric: true });
        });
      }
      return res;
    }
    function render() {
      const filas = filtradas();
      thead.innerHTML = `<tr>${def.columnas.map(c => `<th scope="col" class="${c.tipo === 'num' ? 'n' : ''}" aria-sort="${c.k === st.k ? (st.dir > 0 ? 'ascending' : 'descending') : 'none'}"><button type="button" data-k="${c.k}">${esc(c.l)}${c.k === st.k ? `<span aria-hidden="true">${st.dir > 0 ? ' ↑' : ' ↓'}</span>` : ''}</button></th>`).join('')}</tr>`;
      tbody.innerHTML = filas.length ? filas.map(r => `<tr>${def.columnas.map(c => `<td class="${c.tipo === 'num' ? 'n' : ''}${c.clase ? ` ${c.clase}` : ''}" data-l="${esc(c.l)}">${c.f ? c.f(r) : esc(c.v(r))}</td>`).join('')}</tr>`).join('')
        : `<tr><td colspan="${def.columnas.length}" class="vacio">Sin filas${st.q ? ' que coincidan con la búsqueda' : ''}.</td></tr>`;
      const sumables = def.columnas.filter(c => c.suma);
      tfoot.innerHTML = sumables.length && filas.length ? `<tr>${def.columnas.map((c, i) => c.suma ? `<td class="n"><strong>${fmt(filas.reduce((s, r) => s + (c.v(r) || 0), 0))}</strong></td>` : `<td>${i === 0 ? '<strong>Total</strong>' : ''}</td>`).join('')}</tr>` : '';
      $('.cuenta', cont).textContent = `${nf0.format(filas.length)} de ${nf0.format(def.filas.length)} filas`;
      $$('[data-k]', thead).forEach(btn => btn.addEventListener('click', () => {
        const k = btn.dataset.k;
        st.dir = st.k === k ? -st.dir : 1; st.k = k; render();
      }));
    }
    $('input', cont).addEventListener('input', e => { st.q = e.target.value; render(); });
    $('.btn-sec', cont).addEventListener('click', () => exportarCSV(def.csv, def.columnas, filtradas()));
    render();
  }

  function exportarCSV(nombre, columnas, filas) {
    const celdaCSV = x => {
      let s = x instanceof Date ? fmtFecha(x) : typeof x === 'number' ? String(x).replace('.', ',') : String(x == null ? '' : x);
      if (/[";\n\r]/.test(s)) s = `"${s.replace(/"/g, '""')}"`;
      return s;
    };
    const lineas = [columnas.map(c => celdaCSV(c.l)).join(';'), ...filas.map(r => columnas.map(c => celdaCSV(c.v(r))).join(';'))];
    const blob = new Blob(['﻿' + lineas.join('\r\n')], { type: 'text/csv;charset=utf-8' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = `${nombre}.csv`;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 500);
  }

  const archivoSeguro = s => s.replace(/[^\p{L}\p{N}_-]+/gu, '_').replace(/^_|_$/g, '');

  function renderTablaBO(marca, c) {
    const corte = modelo.bo.corte ? Util.soloDia(modelo.bo.corte) : null;
    const filas = c.filasB.filter(r => r.cantidad > 0);
    const antig = r => (corte ? Math.round((corte - Util.soloDia(r.fecha)) / 864e5) : null);
    tablaDatos($('#tabla-bo'), {
      titulo: 'backorder', csv: archivoSeguro(`BO_abiertas_${marca.nombre}`), filas,
      orden: { k: 'dias', dir: -1 },
      columnas: [
        { k: 'oc', l: 'OC', v: r => r.referencia },
        { k: 'fecha', l: 'Fecha OC', v: r => r.fecha, f: r => fmtFecha(r.fecha) },
        { k: 'prod', l: 'Producto', v: r => r.producto },
        { k: 'desc', l: 'Descripción', v: r => r.descripcion, clase: 'desc' },
        { k: 'cat', l: 'Grupo', v: r => r.cat },
        { k: 'cant', l: 'Cant. pdte', tipo: 'num', v: r => r.cantidad, f: r => fmt(r.cantidad) },
        { k: 'mon', l: 'Moneda orig.', v: r => r.monedaOrig, f: r => esc(r.monedaOrig) + (r.convertido ? ' <span class="tag">conv.</span>' : '') },
        { k: 'precio', l: 'Precio', tipo: 'num', v: r => r.precio, f: r => fmt(r.precio) },
        { k: 'orig', l: 'Total orig.', tipo: 'num', v: r => r.montoOrig, f: r => fmt(r.montoOrig) },
        { k: 'tc', l: 'TC', tipo: 'num', v: r => r.tc, f: r => fmtTC(r.tc) },
        { k: 'total', l: `Total ${marca.moneda}`, tipo: 'num', suma: true, v: r => r.total, f: r => fmt(r.total) },
        { k: 'dias', l: 'Antigüedad (días)', tipo: 'num', v: antig, f: r => { const d = antig(r); return `<span class="${d > 90 ? 'dias-alto' : ''}">${fmt(d)}</span>`; } },
      ],
    });
  }

  function renderTablaFact(marca, c) {
    tablaDatos($('#tabla-fact'), {
      titulo: 'facturas', csv: archivoSeguro(`Facturas_${marca.nombre}`), filas: c.filasF,
      orden: { k: 'fecha', dir: -1 },
      columnas: [
        { k: 'fecha', l: 'Fecha', v: r => r.fecha, f: r => fmtFecha(r.fecha) },
        { k: 'folio', l: 'Folio', v: r => r.folio },
        { k: 'com', l: 'Comentarios', v: r => r.comentarios, clase: 'desc' },
        { k: 'oc', l: 'OC', v: r => r.oc },
        { k: 'cat', l: 'Categoría', v: r => r.cat, f: r => esc(r.cat) + (r.cat === modelo.sinCategoria && r.catRaw ? ` <span class="muted">(${esc(r.catRaw)})</span>` : '') },
        { k: 'mon', l: 'Moneda orig.', v: r => r.monedaOrig, f: r => esc(r.monedaOrig) + (r.convertido ? ' <span class="tag">conv.</span>' : '') },
        { k: 'orig', l: 'Monto orig.', tipo: 'num', v: r => r.montoOrig, f: r => fmt(r.montoOrig) },
        { k: 'tc', l: 'TC', tipo: 'num', v: r => r.tc, f: r => fmtTC(r.tc) },
        { k: 'total', l: `Monto ${marca.moneda}`, tipo: 'num', suma: true, v: r => r.total, f: r => fmt(r.total) },
      ],
    });
  }

  /* ---------- Vista Conciliación ---------- */
  function renderConciliacion() {
    const v = $('#vista-conciliacion');
    const r = modelo.resumen;
    const icono = { ok: '✔', info: 'ℹ', aviso: '!', error: '✕' };
    const valorCel = it => (it.oculto ? '<span class="muted">no se publica</span>' : it.excelNoNumerico ? '<span class="error-txt">no numérica</span>' : it.excelVacia ? '<span class="muted">vacía</span>' : it.tipo === 'pct' ? fmtPct(it.excel) : fmt(it.excel));
    const fmtDif = (it) => {
      if (it.ok) return '<span class="ok-txt">✔</span>';
      if (it.dif == null || !Number.isFinite(it.dif)) return '<span class="error-txt">✕ celda no numérica</span>';
      return `<span class="error-txt">✕ ${it.tipo === 'pct' ? `${it.dif > 0 ? '+' : ''}${nf.format(it.dif * 100)} pp` : `${it.dif > 0 ? '+' : ''}${fmt(it.dif)}`}</span>`;
    };
    // Períodos sin hoja (calculados por la app), por marca
    const sinHoja = nombre => [
      ...modelo.anios.filter(a => a.marcas.includes(nombre) && !a.conHoja.includes(nombre)).map(a => String(a.anio)),
      ...modelo.fiscales.filter(f => f.marcas.includes(nombre) && !f.conHoja.includes(nombre)).map(f => `fiscal ${f.etiqueta}`),
    ];
    const porMarca = [];
    modelo.conciliacion.forEach(x => {
      let g = porMarca.find(p => p.clave === x.clave);
      if (!g) porMarca.push(g = { clave: x.clave, nombre: x.marca, moneda: x.moneda, bloques: [] });
      g.bloques.push(x);
    });
    const bloquesHtml = porMarca.map(m => {
      const nCeldas = m.bloques.reduce((s, b) => s + b.celdas.n, 0);
      const dif = m.bloques.reduce((s, b) => s + b.conc.filter(i => !i.ok).length + (b.celdas.n - b.celdas.ok), 0);
      if (estado.soloDif && !dif) return '';
      const app = sinHoja(m.nombre);
      return `<section class="panel conc-marca">
        <div class="panel-h panel-h-fila"><h2>${esc(m.nombre)} <span class="muted">· ${esc(m.moneda)}</span></h2>
          <span class="chip ${dif ? 'chip-rojo' : 'chip-verde'}">${dif ? `✕ ${dif} con diferencia` : `✔ ${nf0.format(nCeldas)}/${nf0.format(nCeldas)} celdas`}</span></div>
        ${app.length ? `<p class="nota"><span class="tag tag-app">app</span> ${esc(modelo.textos.rotuloApp)}: ${esc(app.join(' · '))}.</p>` : ''}
        ${m.bloques.map(b => `
          <h3>${esc(b.titulo)} · hoja "${esc(b.hoja)}"${b.forecastPendiente ? ' <span class="tag" data-tip="El forecast de este año aún no es el definitivo: la celda se concilia, pero su valor no se publica.">forecast pendiente</span>' : ''}</h3>
          <p class="nota conc-celdas">${b.celdas.ok === b.celdas.n
            ? `<span class="ok-txt">✔ ${nf0.format(b.celdas.n)}/${nf0.format(b.celdas.n)} celdas</span> de la hoja cuadran (filas 3–7, 11–15 y 19–23, columnas ${Util.colLetra(b.c0 + 1)}–${Util.colLetra(b.c0 + 18)}). Resumen:`
            : `<span class="error-txt">✕ ${nf0.format(b.celdas.n - b.celdas.ok)} de ${nf0.format(b.celdas.n)} celdas no cuadran:</span> ${b.celdas.fallas.map(x => esc(x.celda)).join(', ')}`}</p>
          <div class="tabla-wrap"><table class="tabla tabla-conc">
            <thead><tr><th>Concepto</th><th>Celda</th><th class="n">Excel (cache)</th><th class="n">Recalculado app</th><th class="n">Resultado</th></tr></thead>
            <tbody>${b.conc.filter(it => !estado.soloDif || !it.ok).map(it => `<tr class="${it.ok ? '' : 'fila-dif'}">
              <td data-l="Concepto">${esc(it.concepto)}${it.nota ? ` ${info(it.nota)}` : ''}</td>
              <td data-l="Celda"><code>${esc(it.celda)}</code></td>
              <td data-l="Excel" class="n">${valorCel(it)}</td>
              <td data-l="App" class="n">${it.oculto ? '<span class="muted">no se publica</span>' : it.app == null ? '—' : it.tipo === 'pct' ? fmtPct(it.app) : fmt(it.app)}</td>
              <td data-l="Resultado" class="n">${fmtDif(it)}</td></tr>`).join('')}</tbody>
          </table></div>`).join('')}
      </section>`;
    }).join('');
    const anios = modelo.anios.map(a => String(a.anio));
    const nOk = modelo.cuadre.filter(c => c.ok).length;
    const cuadreHtml = `<section class="panel">
      <div class="panel-h"><h2>Control de cuadre ${nOk === modelo.cuadre.length ? '<span class="chip chip-verde">✔ cuadra</span>' : '<span class="chip chip-rojo">✕ no cuadra</span>'}</h2>
        <p class="nota">Por marca, la suma de los años (${esc(anios[0])}–${esc(anios[anios.length - 1])}) es igual al total de la base, en facturación y en BO. Montos en la moneda de cada marca.</p></div>
      <div class="tabla-wrap"><table class="tabla tabla-mini tabla-cuadre">
        <thead><tr><th>Marca</th>${anios.map(a => `<th class="n">Fact. ${esc(a)}</th>`).join('')}<th class="n">Σ años</th><th class="n">Base</th><th class="n">BO Σ años</th><th class="n">BO base</th><th></th></tr></thead>
        <tbody>${modelo.cuadre.map(c => `<tr>
          <td data-l="Marca">${esc(c.marca)} <span class="muted">${esc(c.moneda)}</span></td>
          ${anios.map(a => `<td data-l="Fact. ${esc(a)}" class="n">${c.anios[a] ? fmt(c.anios[a].fact) : '<span class="muted">—</span>'}</td>`).join('')}
          <td data-l="Σ años" class="n"><strong>${fmt(c.sumaFact)}</strong></td><td data-l="Base" class="n">${fmt(c.baseFact)}</td>
          <td data-l="BO Σ años" class="n"><strong>${fmt(c.sumaBO)}</strong></td><td data-l="BO base" class="n">${fmt(c.baseBO)}</td>
          <td>${c.ok ? '<span class="ok-txt">✔</span>' : '<span class="error-txt">✕</span>'}</td></tr>`).join('')}</tbody>
      </table></div></section>`;
    v.innerHTML = `
      <div class="encabezado-vista"><div>
        <h1>Conciliación</h1>
        <p class="sub">Resultado de generar_datos.py: lo recalculado desde las BBDD contra los valores cacheados de cada hoja de marca visible (todas las hojas de todos los años; no depende del año elegido). Los años sin hoja se calculan con la misma lógica y entran en el control de cuadre. Si algo no cuadra, el script no publica los datos. Tolerancia: ${fmt(modelo.tolerancia.monto)} en montos y ${nfTC.format(modelo.tolerancia.pct)} en % (${nf.format(modelo.tolerancia.pct * 100)} pp).</p>
      </div></div>
      <div class="stats">
        <div class="stat"><span class="stat-v">${nf0.format(r.comparaciones)}</span><span class="stat-k">celdas comparadas (${nf0.format(r.bloquesConHoja)} bloques con hoja)</span></div>
        <div class="stat"><span class="stat-v ok-txt">✔ ${nf0.format(r.ok)}</span><span class="stat-k">cuadran</span></div>
        <div class="stat"><span class="stat-v ${r.diferencias ? 'error-txt' : ''}">${r.diferencias ? '✕ ' : ''}${nf0.format(r.diferencias)}</span><span class="stat-k">con diferencia</span></div>
        <div class="stat"><span class="stat-v ${r.errores ? 'error-txt' : ''}">${nf0.format(r.errores)}</span><span class="stat-k">errores de datos</span></div>
        <div class="stat"><span class="stat-v">${nf0.format(r.avisos)}</span><span class="stat-k">avisos</span></div>
      </div>
      <section class="panel">
        <div class="panel-h"><h2>Validaciones de datos</h2></div>
        <ul class="problemas">${modelo.problemas.map(p => `<li class="problema problema-${p.nivel}"><span class="pi" aria-hidden="true">${icono[p.nivel]}</span><div>${esc(p.titulo)}${p.detalle ? `<div class="muted det">${esc(p.detalle)}</div>` : ''}</div></li>`).join('')}</ul>
      </section>
      ${cuadreHtml}
      <div class="panel-h-fila filtros"><label class="check"><input type="checkbox" id="solo-dif" ${estado.soloDif ? 'checked' : ''}> Mostrar solo diferencias</label></div>
      <div class="conc-grid">${bloquesHtml || '<p class="vacio">No hay diferencias. Todo cuadra con el Excel. ✔</p>'}</div>`;
    $('#solo-dif').addEventListener('change', e => { estado.soloDif = e.target.checked; renderConciliacion(); });
  }

  /* ---------- Vista Cómo se calcula ---------- */
  /* ---------- Vista Cambios vs versión anterior ---------- */
  function renderCambios() {
    const v = $('#vista-cambios');
    const c = modelo.cambios;
    if (!c) {
      v.innerHTML = `<div class="encabezado-vista"><div><h1>Cambios vs versión anterior</h1>
        <p class="sub">No hay una versión anterior en data/raw/old/ para comparar.</p></div></div>`;
      return;
    }
    const estadoChip = e => (e === 'revisar'
      ? '<span class="chip chip-rojo"><span aria-hidden="true">!</span>Revisar</span>'
      : '<span class="chip chip-verde"><span aria-hidden="true">✓</span>Esperable</span>');
    const dif = x => `<span class="${x > 0 ? 'dif-pos' : x < 0 ? 'dif-neg' : 'muted'}">${x > 0 ? '+' : ''}${fmt(x)}</span>`;
    const pctTxt = x => (x == null ? '—' : fmtPct(x));
    const filas = c.filas.filter(f => !estado.soloRevisar || f.estado === 'revisar');
    const nRev = c.filas.filter(f => f.estado === 'revisar').length;
    const porMarca = {};
    filas.forEach(f => { (porMarca[f.marca] = porMarca[f.marca] || []).push(f); });
    v.innerHTML = `
      <div class="encabezado-vista"><div>
        <h1>Cambios vs versión anterior</h1>
        <p class="sub">${esc(c.anterior.fecha)} → ${esc(c.actual.fecha)}. Por marca y mes, en la moneda de cada marca. El detalle de documentos (folios, OC y productos) está en <code>reportes/cambios_…md</code> y no se publica.</p>
      </div></div>
      <div class="stats">
        <div class="stat"><span class="stat-v">${nf0.format(c.filas.length)}</span><span class="stat-k">meses con cambios</span></div>
        <div class="stat"><span class="stat-v ${nRev ? 'error-txt' : 'ok-txt'}">${nf0.format(nRev)}</span><span class="stat-k">a revisar</span></div>
        <div class="stat"><span class="stat-v">${nf0.format(c.cumplimientos.length)}</span><span class="stat-k">cumplimientos que cambian</span></div>
        <div class="stat"><span class="stat-v">${nf0.format(c.forecast.length)}</span><span class="stat-k">cambios de forecast</span></div>
        <div class="stat"><span class="stat-v">${nf0.format(c.parametros.length + c.nCategorias)}</span><span class="stat-k">cambios de parámetros / categorías</span></div>
      </div>
      <div class="panel-h-fila filtros"><label class="check"><input type="checkbox" id="solo-revisar" ${estado.soloRevisar ? 'checked' : ''}> Mostrar solo lo que hay que revisar</label></div>
      ${Object.entries(porMarca).map(([marca, fs]) => `<section class="panel">
        <div class="panel-h"><h2>${esc(marca)} <span class="muted">· ${esc(fs[0].moneda)}</span></h2></div>
        <div class="tabla-wrap"><table class="tabla tabla-cambios">
          <thead><tr><th>Mes</th><th class="n">Δ Facturación</th><th class="n">Δ BO</th><th class="n">Δ Fact+BO</th><th>Estado</th><th>Causas</th></tr></thead>
          <tbody>${fs.map(f => `<tr>
            <td data-l="Mes">${esc(f.etiqueta)}</td>
            <td data-l="Δ Facturación" class="n" data-tip="${esc(`${fmt(f.fact.ant)} → ${fmt(f.fact.act)}`)}">${dif(f.fact.dif)}</td>
            <td data-l="Δ BO" class="n" data-tip="${esc(`${fmt(f.bo.ant)} → ${fmt(f.bo.act)}`)}">${dif(f.bo.dif)}</td>
            <td data-l="Δ Fact+BO" class="n">${dif(f.factbo.dif)}</td>
            <td data-l="Estado">${estadoChip(f.estado)}${f.aviso ? ' <span class="tag tag-aviso" data-tip="Esperable, pero conviene confirmarlo (por ejemplo, una factura sin referencia de OC que coincide en monto con un BO desaparecido).">con aviso</span>' : ''}${f.explicado ? '' : ' <span class="tag">sin explicar</span>'}</td>
            <td data-l="Causas" class="causas">${f.causas.map(k => `<div class="causa causa-${k.clase}${k.aviso ? ' causa-aviso' : ''}"><span>${k.clase === 'revisar' ? '⚠ ' : k.aviso ? 'ⓘ ' : ''}${esc(k.causa)}${k.n > 1 ? ` (${k.n})` : ''}</span> ${dif(k.monto)}</div>`).join('')}</td>
          </tr>`).join('')}</tbody>
        </table></div></section>`).join('') || '<p class="vacio">No hay meses con cambios para mostrar.</p>'}
      <div class="grid-2 grid-texto">
        <section class="panel"><h2>Cumplimientos que cambian</h2>
          ${c.cumplimientos.length ? `<div class="tabla-wrap"><table class="tabla tabla-mini"><thead><tr><th>Marca</th><th>Bloque</th><th>Período</th><th class="n">Antes</th><th class="n">Ahora</th></tr></thead>
          <tbody>${c.cumplimientos.map(x => `<tr><td>${esc(x.marca)}</td><td>${esc(x.bloque)}</td><td>${esc(x.nombre)}</td><td class="n">${pctTxt(x.ant)}</td><td class="n">${chip(x.act)}</td></tr>`).join('')}</tbody></table></div>` : '<p class="muted">Sin cambios.</p>'}
        </section>
        <section class="panel"><h2>Forecast, parámetros y categorías</h2>
          <p><strong>Forecast:</strong> ${c.forecast.length ? '' : 'sin cambios.'}</p>
          ${c.forecast.length ? `<ul class="lista-cambios">${c.forecast.map(x => `<li>⚠ ${esc(x.marca)} · ${esc(x.bloque)} · ${esc(x.periodo)}: ${fmt(x.ant)} → ${fmt(x.act)}</li>`).join('')}</ul>` : ''}
          <p><strong>Parametros Moneda:</strong> ${c.parametros.length ? '' : 'sin cambios.'}</p>
          ${c.parametros.length ? `<ul class="lista-cambios">${c.parametros.map(x => `<li>⚠ ${esc(x)}</li>`).join('')}</ul><p class="nota">Un cambio de tipo de cambio o una marca nueva en Parametros Moneda cambia montos sin que cambien los documentos.</p>` : ''}
          <p><strong>Categorías:</strong> ${c.nCategorias ? `⚠ ${nf0.format(c.nCategorias)} documentos cambiaron de categoría (detalle en el reporte).` : 'sin cambios.'}</p>
        </section>
      </div>`;
    $('#solo-revisar').addEventListener('change', e => { estado.soloRevisar = e.target.checked; renderCambios(); });
  }

  function renderMetodo() {
    $$('[data-cfg]').forEach(el => {
      const k = el.dataset.cfg;
      el.textContent = k === 'verde' ? fmtPct(CONFIG.semaforo.verdeDesde) : k === 'amarillo' ? fmtPct(CONFIG.semaforo.amarilloDesde)
        : k === 'tolMonto' ? fmt(modelo.tolerancia.monto) : k === 'tolPct' ? nfTC.format(modelo.tolerancia.pct) : '';
    });
    const pares = Object.entries(modelo.parametros.pares).map(([p, x]) => `${p} × ${fmtTC(x.tc)}`).join(' · ');
    const marcasMon = modelo.parametros.marcas.map(m => `${m.marca.trim()} → ${m.moneda}`).join(' · ');
    $('#metodo-moneda').textContent = `Hoy en "${modelo.hojas.moneda}": ${marcasMon || '—'}. Pares: ${pares || '—'}.`;
  }

  // Vistas internas (Conciliación, Cambios, Cómo se calcula): solo con ?vista=interna en la URL.
  // Sin el parámetro se quitan del documento, así que no queda pestaña, link ni sección.
  function initVistasInternas() {
    if (VISTA_INTERNA) $$('[data-interna]').forEach(el => { if (el.matches('[role=tab]')) el.hidden = false; });
    else $$('[data-interna]').forEach(el => el.remove());
  }

  function init() {
    initTema();
    initTooltips();
    initVistasInternas();
    cargarDatos();
    initTabs();
  }

  return { init };
})();

/* Acceso: sin sesión iniciada en index.html se vuelve al login (barrera básica, ver README). */
const SESION = { auth: 'cumpl_auth', email: 'cumpl_auth_email' };
function sesionActiva() {
  try { return sessionStorage.getItem(SESION.auth) === 'true'; } catch (e) { return false; }
}

/* Tema guardado: se aplica antes de pintar para evitar parpadeo. */
if (typeof document !== 'undefined') {
  if (!sesionActiva()) location.replace('index.html');
  try {
    const t = localStorage.getItem('tema');
    if (t === 'light' || t === 'dark') document.documentElement.dataset.theme = t;
  } catch (e) { /* sin almacenamiento */ }
  document.addEventListener('DOMContentLoaded', () => {
    UI.init();
    const salir = document.getElementById('btn-salir');
    try { salir.title = `Sesión: ${sessionStorage.getItem(SESION.email) || ''}`; } catch (e) { /* sin almacenamiento */ }
    salir.addEventListener('click', () => {
      try { Object.values(SESION).forEach(k => sessionStorage.removeItem(k)); } catch (e) { /* sin almacenamiento */ }
      location.replace('index.html');
    });
  });
}


/* Node (tests): expone la lógica pura sin tocar el DOM. En el navegador no hace nada. */
if (typeof module !== 'undefined' && module.exports) module.exports = { Util, Comparar };
