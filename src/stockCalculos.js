// ---------------------------------------------------------------------------
// Stock de Insumos: lectura y cálculos (sin React), separados del tablero para poder probarlos.
//
// Formato único del JSON de Gorrión (14/12/2026, sin compatibilidad con el anterior):
//   Admin, Socio, Fecha, Campaña, Tipo mov., Comp., Suc, Numero, Persona, Tipo, Articulo, Familia,
//   Concepto, Deposito, Dep.Contra, Ingreso, Egreso, Cant, Un., Descrip. OTA
// Una fila por artículo y depósito. Cant = Ingreso - Egreso.
// Tipos de movimiento:
//   - "Apertura de Stock"  → saldo inicial del período.
//   - "Cierre de Stock"    → cierre contable del período. NO se suma al saldo (si se sumara, todo
//                            quedaría en cero); se usa sólo para controlar contra el saldo calculado.
//   - "Movimientos de stock entre depositos" (o cualquier fila con Dep.Contra) → traslado: dos filas,
//                            egreso en el depósito de origen e ingreso en el de destino.
//   - "Consumo de Insumos en Campo" → consumo en campo (Concepto = lote y labor, Descrip. OTA = OTA).
//   - "Gastos internos de stock"    → gasto interno (combustible de máquinas, repuestos, etc.).
//   - "Ajuste ..."                  → ajuste.
//   - el resto (remitos de compras, compras con ítems, semilla clasificada...) → ingreso.
// Las cantidades nunca se suman entre unidades distintas: un artículo se identifica por
// Artículo + Unidad, y los totales se muestran separados por unidad.
// ---------------------------------------------------------------------------

export const NODO_STOCK = "stock";
export const COLS_STOCK = [
  "Admin", "Socio", "Fecha", "Campaña", "Tipo mov.", "Comp.", "Suc", "Numero", "Persona", "Tipo", "Articulo",
  "Familia", "Concepto", "Deposito", "Dep.Contra", "Ingreso", "Egreso", "Cant", "Un.", "Descrip. OTA",
];
export const REQUERIDAS_STOCK = ["Fecha", "Tipo mov.", "Articulo", "Deposito", ["Cant", "Ingreso"], "Un."];

// Encabezados: se comparan sin espacios, puntos ni acentos, sin distinguir mayúsculas
const normKey = (k) => String(k || "").normalize("NFD").replace(/[̀-ͯ]/g, "").replace(/[\s.]/g, "").toLowerCase();
const COLS_POR_CLAVE = new Map(COLS_STOCK.map((c) => [normKey(c), c]));
[["Número", "Numero"], ["Depósito", "Deposito"], ["Artículo", "Articulo"], ["Unidad", "Un."], ["Campana", "Campaña"]]
  .forEach(([a, c]) => COLS_POR_CLAVE.set(normKey(a), c));
export const alinearColumnas = (o) => {
  const r = {};
  Object.keys(o).forEach((k) => { r[COLS_POR_CLAVE.get(normKey(k)) || k] = o[k]; });
  return r;
};

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------
export const str = (v) => (v === null || v === undefined ? "" : String(v).replace(/\s+/g, " ").trim());
const parseNum = (v) => {
  if (typeof v === "number") return isNaN(v) ? NaN : v;
  let t = String(v ?? "").replace(/[^0-9,.\-]/g, "");
  if (!t) return NaN;
  const coma = t.lastIndexOf(","), punto = t.lastIndexOf(".");
  if (coma >= 0 && punto >= 0) t = coma > punto ? t.replace(/\./g, "").replace(",", ".") : t.replace(/,/g, "");
  else if (coma >= 0) t = t.replace(",", ".");
  return parseFloat(t);
};
const num = (v) => { const n = parseNum(v); return isNaN(n) ? 0 : n; };
const numOrNull = (v) => {
  if (v === null || v === undefined || String(v).trim() === "") return null;
  const n = parseNum(v);
  return isNaN(n) ? null : n;
};
// Fechas: yyyy-mm-dd (JSON de Gorrión), Date de SheetJS o dd/mm/aaaa. La fecha cero de Delphi se toma como vacía.
export const toISODate = (v) => {
  let y, m, d;
  if (v instanceof Date && !isNaN(v)) { y = v.getUTCFullYear(); m = v.getUTCMonth() + 1; d = v.getUTCDate(); }
  else if (typeof v === "string" && v.trim()) {
    const t = v.trim();
    let mm = t.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (mm) { y = +mm[1]; m = +mm[2]; d = +mm[3]; }
    else if ((mm = t.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/))) { y = +mm[3]; m = +mm[2]; d = +mm[1]; }
    else { const dt = new Date(t); if (isNaN(dt)) return ""; y = dt.getUTCFullYear(); m = dt.getUTCMonth() + 1; d = dt.getUTCDate(); }
  } else return "";
  if (!(y >= 1901)) return "";
  return `${y}-${String(m).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
};
// "-", "—" y similares en Dep.Contra = sin contrapartida
const sinGuion = (v) => { const s = str(v); return /^[-–—\s]*$/.test(s) ? "" : s; };

export function normalizeRowStock(r) {
  const ingreso = num(r["Ingreso"]), egreso = num(r["Egreso"]);
  const cant = numOrNull(r["Cant"]);
  return {
    "Admin":        str(r["Admin"]),
    "Socio":        str(r["Socio"]),
    "Fecha":        toISODate(r["Fecha"]),
    "Campaña":      str(r["Campaña"]),
    "Tipo mov.":    str(r["Tipo mov."]),
    "Comp.":        str(r["Comp."]),
    "Suc":          str(r["Suc"]),
    "Numero":       str(r["Numero"]),
    "Persona":      str(r["Persona"]),
    "Tipo":         str(r["Tipo"]),
    "Articulo":     str(r["Articulo"]),
    "Familia":      str(r["Familia"]),
    "Concepto":     str(r["Concepto"]),
    "Deposito":     str(r["Deposito"]),
    "Dep.Contra":   sinGuion(r["Dep.Contra"]),
    "Ingreso":      ingreso,
    "Egreso":       egreso,
    "Cant":         cant !== null ? cant : ingreso - egreso,
    "Un.":          str(r["Un."]),
    "Descrip. OTA": str(r["Descrip. OTA"]),
  };
}

// Clase de movimiento
export function claseMovimiento(r) {
  const t = r["Tipo mov."].toLowerCase();
  if (/apertura|saldo\s*inicial/.test(t)) return "inicial";
  if (/cierre/.test(t)) return "cierre";
  if (/ajuste/.test(t)) return "ajuste";
  if (r["Dep.Contra"] || /entre\s*dep|trasl|transf/.test(t)) return "traslado";
  if (/gasto/.test(t)) return "gasto";
  if (/consumo/.test(t)) return "consumo";
  // Remitos y compras son ingresos aunque un renglón venga en negativo (devolución): suman con su signo
  if (/remito|compra|ingreso/.test(t)) return "ingreso";
  return r["Cant"] >= 0 ? "ingreso" : "consumo";
}
// Orden y nombres de las clases (en la composición del saldo de cada artículo)
export const CLASES = {
  inicial:  { label: "Apertura" },
  ingreso:  { label: "Ingresos" },
  traslado: { label: "Traslados" },
  consumo:  { label: "Consumos en campo" },
  gasto:    { label: "Gastos internos" },
  ajuste:   { label: "Ajustes" },
  cierre:   { label: "Cierre" },
};
export const CLASES_SALDO = ["inicial", "ingreso", "traslado", "consumo", "gasto", "ajuste"];
// Nombre corto de una fila (para el kardex)
export const etiquetaClase = (r) => (r.clase === "traslado" ? (r.cant > 0 ? "Traslado recibido" : "Traslado enviado") : {
  inicial: "Apertura", ingreso: "Ingreso", consumo: "Consumo en campo", gasto: "Gasto interno", ajuste: "Ajuste", cierre: "Cierre",
}[r.clase]);

/** Filas listas para el tablero: normalizadas + campos calculados (cant, clase, familia, artKey). */
export function prepararFilas(filas) {
  return filas
    .map((r) => normalizeRowStock(alinearColumnas(r)))
    .filter((r) => r["Articulo"] && r["Deposito"])
    .map((r, i) => ({
      ...r,
      _i: i,
      cant: r["Cant"],
      clase: claseMovimiento(r),
      familia: r["Familia"] || r["Tipo"] || "(sin familia)",
      artKey: `${r["Articulo"]}||${r["Un."]}`,
    }));
}

export const sumarPorUnidad = (m, un, v) => { m.set(un, (m.get(un) || 0) + v); return m; };
const cero = (v) => (Math.abs(v) < 1e-6 ? 0 : v);

/**
 * Existencias a una fecha: saldo de cada Depósito + Artículo, con su composición por clase de
 * movimiento (apertura, ingresos, traslados, consumos, gastos, ajustes). El cierre no suma.
 * @returns [{ key, dep, art, un, artKey, tipo, familia, saldo, comp:{clase:cant}, cierre, ultIngreso, ultEgreso, movs }]
 */
export function calcularExistencias(rows) {
  const m = new Map();
  rows.forEach((r) => {
    const key = `${r["Deposito"]}||${r.artKey}`;
    if (!m.has(key)) m.set(key, {
      key, dep: r["Deposito"], art: r["Articulo"], un: r["Un."], artKey: r.artKey, tipo: r["Tipo"], familia: r.familia,
      saldo: 0, comp: {}, cierre: null, ultIngreso: "", ultEgreso: "", movs: 0,
    });
    const e = m.get(key);
    if (r.clase === "cierre") { e.cierre = (e.cierre || 0) + r.cant; return; }
    e.saldo += r.cant; e.movs += 1;
    e.comp[r.clase] = (e.comp[r.clase] || 0) + r.cant;
    if (r.clase === "ingreso" && r["Fecha"] > e.ultIngreso) e.ultIngreso = r["Fecha"];
    if (r.clase === "consumo" || r.clase === "gasto") {
      if (r["Fecha"] > e.ultEgreso) e.ultEgreso = r["Fecha"];
    }
  });
  return Array.from(m.values()).map((e) => {
    const saldo = cero(e.saldo);
    return { ...e, saldo };
  });
}

/** Artículos con su stock repartido por depósito (a partir de las existencias). */
export function existenciasPorArticulo(existencias) {
  const m = new Map();
  existencias.forEach((e) => {
    if (!m.has(e.artKey)) m.set(e.artKey, { artKey: e.artKey, art: e.art, un: e.un, tipo: e.tipo, familia: e.familia, total: 0, comp: {}, deps: [], negativos: 0, ultIngreso: "", ultEgreso: "" });
    const a = m.get(e.artKey);
    a.deps.push(e);
    a.total += e.saldo;
    if (e.saldo < 0) a.negativos += 1;
    Object.entries(e.comp).forEach(([c, v]) => { a.comp[c] = (a.comp[c] || 0) + v; });
    if (e.ultIngreso > a.ultIngreso) a.ultIngreso = e.ultIngreso;
    if (e.ultEgreso > a.ultEgreso) a.ultEgreso = e.ultEgreso;
  });
  return Array.from(m.values()).map((a) => {
    const total = cero(a.total);
    return {
      ...a, total,
      deps: a.deps.sort((x, y) => y.saldo - x.saldo || x.dep.localeCompare(y.dep)),
    };
  }).sort((a, b) => a.familia.localeCompare(b.familia) || a.art.localeCompare(b.art));
}

export function restarDias(iso, dias) {
  const d = new Date(`${iso}T00:00:00Z`);
  d.setUTCDate(d.getUTCDate() - dias);
  return d.toISOString().slice(0, 10);
}

/**
 * Resumen de un período por Depósito + Artículo: saldo inicial, movimientos del período por clase y
 * saldo final. Inicial = aperturas + todo lo anterior a "desde". Lo posterior a "hasta" no cuenta.
 * El cierre no suma. Los movimientos van con su signo (consumos, gastos y traslados enviados en negativo).
 * @returns [{ key, dep, art, un, artKey, tipo, familia, inicial, comp:{clase:cant}, final, movs }]
 */
export function resumenPeriodo(rows, { desde = "", hasta = "" } = {}) {
  const m = new Map();
  rows.forEach((r) => {
    const f = r["Fecha"];
    if (r.clase === "cierre" || (hasta && f && f > hasta)) return;
    const key = `${r["Deposito"]}||${r.artKey}`;
    if (!m.has(key)) m.set(key, {
      key, dep: r["Deposito"], art: r["Articulo"], un: r["Un."], artKey: r.artKey, tipo: r["Tipo"], familia: r.familia,
      inicial: 0, comp: {}, final: 0, movs: 0,
    });
    const e = m.get(key);
    e.final += r.cant;
    if (r.clase === "inicial" || (desde && f && f < desde)) { e.inicial += r.cant; return; }
    e.movs += 1;
    e.comp[r.clase] = (e.comp[r.clase] || 0) + r.cant;
  });
  return Array.from(m.values()).map((e) => ({
    ...e, inicial: cero(e.inicial), final: cero(e.final),
    comp: Object.fromEntries(Object.entries(e.comp).map(([c, v]) => [c, cero(v)])),
  }));
}
// Columnas del resumen por período (la apertura va en "Inicial")
export const CLASES_PERIODO = CLASES_SALDO.filter((c) => c !== "inicial");

/** Kardex: movimientos en orden de fecha con el saldo acumulado de cada artículo en cada depósito. El cierre no suma. */
export function kardex(rows) {
  const orden = [...rows].sort((a, b) => (a["Fecha"] || "").localeCompare(b["Fecha"] || "")
    || (a.clase === "inicial" ? -1 : a.clase === "cierre" ? 1 : 0) - (b.clase === "inicial" ? -1 : b.clase === "cierre" ? 1 : 0) || a._i - b._i);
  const saldos = new Map();
  return orden.map((r) => {
    const k = `${r["Deposito"]}||${r.artKey}`;
    const s = (saldos.get(k) || 0) + (r.clase === "cierre" ? 0 : r.cant);
    saldos.set(k, s);
    return { ...r, saldoArt: cero(s) };
  });
}

/** Avisos de control de datos */
export function controlDatos(rows, existencias) {
  const avisos = [];
  const neg = existencias.filter((e) => e.saldo < -0.005).sort((a, b) => a.dep.localeCompare(b.dep) || a.art.localeCompare(b.art));
  if (neg.length) avisos.push({
    key: "neg", grave: true,
    titulo: `${neg.length} ${neg.length === 1 ? "saldo negativo" : "saldos negativos"}`,
    detalle: "Artículo y depósito donde se consumió o trasladó más de lo que entró. Suele ser un traslado o una compra sin registrar, o una apertura que falta.",
    items: neg.map((e) => `${e.dep} · ${e.art}: ${fmtCant(e.saldo, e.un)}`),
  });
  // Cierre contra saldo calculado: el cierre debería dejar el saldo en cero
  const difCierre = existencias.filter((e) => e.cierre !== null && Math.abs(e.saldo + e.cierre) > 0.01);
  if (difCierre.length) avisos.push({
    key: "cierre", titulo: `${difCierre.length} ${difCierre.length === 1 ? "cierre que no coincide" : "cierres que no coinciden"} con el saldo calculado`,
    detalle: "El cierre de stock de Gorrión no es igual al saldo que resulta de los movimientos del archivo. Puede faltar algún movimiento en la exportación.",
    items: difCierre.map((e) => `${e.dep} · ${e.art}: calculado ${fmtCant(e.saldo, e.un)}, según cierre ${fmtCant(-e.cierre, e.un)}`),
  });
  const unids = new Map();
  rows.forEach((r) => { if (!unids.has(r["Articulo"])) unids.set(r["Articulo"], new Set()); unids.get(r["Articulo"]).add(r["Un."] || "(sin unidad)"); });
  const multi = Array.from(unids.entries()).filter(([, s]) => s.size > 1);
  if (multi.length) avisos.push({
    key: "un", grave: true, titulo: `${multi.length} ${multi.length === 1 ? "artículo con más de una unidad" : "artículos con más de una unidad"}`,
    detalle: "Cada unidad se muestra como un artículo aparte, porque no se pueden sumar.",
    items: multi.map(([a, s]) => `${a}: ${Array.from(s).join(", ")}`),
  });
  // Traslados: la suma de las filas de un mismo comprobante y artículo tiene que dar cero
  const tr = new Map();
  rows.filter((r) => r.clase === "traslado").forEach((r) => {
    const k = [r["Fecha"], r["Comp."], r["Suc"], r["Numero"], r.artKey].join("|");
    if (!tr.has(k)) tr.set(k, { r, suma: 0 });
    tr.get(k).suma += r.cant;
  });
  const desb = Array.from(tr.values()).filter((t) => Math.abs(t.suma) > 0.005);
  if (desb.length) avisos.push({
    key: "tr", grave: true, titulo: `${desb.length} ${desb.length === 1 ? "traslado sin su contrapartida" : "traslados sin su contrapartida"}`,
    detalle: "El ingreso en el depósito de destino no coincide con el egreso en el de origen.",
    items: desb.map(({ r, suma }) => `${fmtFecha(r["Fecha"])} · ${[r["Comp."], r["Numero"]].filter(Boolean).join(" ")} · ${r["Articulo"]}: diferencia ${fmtCant(suma, r["Un."])}`),
  });
  const sinFam = Array.from(new Set(rows.filter((r) => !r["Familia"]).map((r) => r["Articulo"]))).sort();
  if (sinFam.length) avisos.push({
    key: "fam", titulo: `${sinFam.length} ${sinFam.length === 1 ? "artículo sin familia" : "artículos sin familia"}`,
    detalle: "Se agrupan por su Tipo.", items: sinFam,
  });
  const sinFecha = rows.filter((r) => !r["Fecha"]).length;
  if (sinFecha) avisos.push({ key: "fecha", titulo: `${sinFecha} ${sinFecha === 1 ? "movimiento sin fecha" : "movimientos sin fecha"}`, detalle: "Cuentan para el saldo, pero no para los filtros por fecha.", items: [] });
  return avisos;
}

// ---------------------------------------------------------------------------
// Formatos
// ---------------------------------------------------------------------------
export const fmtNum = (n, d = 0) => new Intl.NumberFormat("es-AR", { maximumFractionDigits: d, minimumFractionDigits: d }).format(Math.abs(n || 0) < 0.5 * 10 ** -d ? 0 : n);
// Cantidades de stock: siempre con 2 decimales (pedido del usuario, 14/12/2026)
export const fmtQ = (n) => fmtNum(n, 2);
export const fmtCant = (n, un) => `${fmtQ(n)}${un ? ` ${un}` : ""}`;
export const fmtFecha = (iso) => {
  if (!iso) return "";
  const [y, m, d] = iso.split("-");
  return `${d}/${m}/${y}`;
};
// "1.234 Lts · 500 Kgs" a partir de un Map unidad → cantidad (sin las que dan cero)
export const fmtUnidades = (m, vacio = "—") => {
  const partes = Array.from(m.entries()).filter(([, v]) => Math.abs(v) > 0.005).sort((a, b) => a[0].localeCompare(b[0])).map(([u, v]) => fmtCant(v, u));
  return partes.length ? partes.join(" · ") : vacio;
};

const diasEntre = (a, b) => (a && b ? Math.round((Date.parse(`${b}T00:00:00Z`) - Date.parse(`${a}T00:00:00Z`)) / 86400000) : null);

/**
 * Recepción y uso: por artículo y depósito, cada entrada (apertura, compra, traslado recibido,
 * ajuste positivo) es una "recepción", y cada salida (consumo, gasto, traslado enviado, ajuste
 * negativo) se asigna a las recepciones en orden de llegada (FIFO). Así se ve qué se recibió y
 * dónde se usó. Lo que sale sin una recepción previa queda en "sinRecepcion". El cierre no cuenta.
 * @returns [{ key, dep, art, un, artKey, tipo, familia, lotes:[{ fila, fecha, cant, usado, usos:[{ fila, cant, dias }] }], sinRecepcion:[{ fila, cant }] }]
 */
export function recepcionYUso(rows) {
  const m = new Map();
  kardex(rows.filter((r) => r.clase !== "cierre")).forEach((r) => {
    const key = `${r["Deposito"]}||${r.artKey}`;
    if (!m.has(key)) m.set(key, { key, dep: r["Deposito"], art: r["Articulo"], un: r["Un."], artKey: r.artKey, tipo: r["Tipo"], familia: r.familia, lotes: [], sinRecepcion: [] });
    const g = m.get(key);
    if (r.cant > 0) { g.lotes.push({ fila: r, fecha: r["Fecha"], cant: r.cant, usado: 0, usos: [] }); return; }
    let q = -r.cant;
    for (const l of g.lotes) {
      if (q <= 1e-6) break;
      const libre = l.cant - l.usado;
      if (libre <= 1e-6) continue;
      const toma = Math.min(libre, q);
      l.usado += toma; q -= toma;
      l.usos.push({ fila: r, cant: toma, dias: diasEntre(l.fecha, r["Fecha"]) });
    }
    if (q > 1e-6) g.sinRecepcion.push({ fila: r, cant: q });
  });
  // Lo usado antes de que llegue la recepción (p. ej. un remito cargado tarde) se asigna a la
  // recepción siguiente que tenga saldo libre: queda con días negativos ("recibido después").
  m.forEach((g) => {
    g.sinRecepcion = g.sinRecepcion.filter((s) => {
      for (const l of g.lotes) {
        if (s.cant <= 1e-6) break;
        const libre = l.cant - l.usado;
        if (libre <= 1e-6 || (l.fecha || "") < (s.fila["Fecha"] || "")) continue;
        const toma = Math.min(libre, s.cant);
        l.usado += toma; s.cant -= toma;
        l.usos.push({ fila: s.fila, cant: toma, dias: diasEntre(l.fecha, s.fila["Fecha"]) });
      }
      return s.cant > 1e-6;
    });
    g.lotes.forEach((l) => l.usos.sort((a, b) => (a.fila["Fecha"] || "").localeCompare(b.fila["Fecha"] || "") || a.fila._i - b.fila._i));
  });
  return Array.from(m.values());
}

/**
 * Aportes de los socios (pedido del usuario, 23/12/2026). En una sociedad, "Admin" es la
 * organización y "Socio" quien aporta el stock que entra. Si Admin y Socio son iguales, es stock
 * propio de la organización (aportado antes o existencia de períodos anteriores).
 * Por artículo: aportes y devoluciones de cada socio y lo propio (ver esAporte), lo usado (consumos
 * y gastos propios) y el saldo. Ingresado - Usado = Saldo.
 * @returns [{ artKey, art, un, tipo, familia, socios:{socio:cant}, propio, ingresado, usado, saldo, aportes:[fila] }]
 */
// Regla del usuario (23/12/2026): manda el Admin y el Socio del comprobante.
//  - Socio distinto de Admin → aporte (positivo) o devolución (negativo) de ese socio, sea cual sea el tipo.
//  - Socio igual a Admin → stock propio: las entradas (apertura, ingresos, ajustes) van a "Propio" con
//    su signo, y los consumos y gastos son "Usado".
//  - Los traslados nunca son aporte: sólo cambian de depósito. El cierre no cuenta.
export const esAporte = (r) => r.clase !== "traslado" && r.clase !== "cierre"
  && (!!socioDe(r) || r.clase === "ingreso" || r.clase === "inicial" || r.clase === "ajuste");
export const socioDe = (r) => (r["Socio"] && r["Socio"] !== r["Admin"] ? r["Socio"] : "");
export function aportesPorArticulo(rows) {
  const m = new Map();
  rows.forEach((r) => {
    if (r.clase === "cierre") return;
    if (!m.has(r.artKey)) m.set(r.artKey, {
      artKey: r.artKey, art: r["Articulo"], un: r["Un."], tipo: r["Tipo"], familia: r.familia,
      socios: {}, propio: 0, ingresado: 0, usado: 0, saldo: 0, aportes: [],
    });
    const a = m.get(r.artKey);
    a.saldo += r.cant;
    if (esAporte(r)) {
      const s = socioDe(r);
      a.ingresado += r.cant; a.aportes.push(r);
      if (s) a.socios[s] = (a.socios[s] || 0) + r.cant; else a.propio += r.cant;
    } else if (r.clase === "consumo" || r.clase === "gasto") a.usado += -r.cant;
  });
  return Array.from(m.values()).map((a) => ({ ...a, saldo: cero(a.saldo) }))
    .sort((a, b) => a.familia.localeCompare(b.familia) || a.art.localeCompare(b.art));
}
