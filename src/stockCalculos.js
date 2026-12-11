// ---------------------------------------------------------------------------
// Stock de Insumos: lectura y cálculos (sin React), separados del tablero para poder probarlos.
//
// Datos: movimientos de stock que genera Gorrión, una fila por artículo y depósito.
// Reglas acordadas con el usuario (11/12/2026):
//   - Saldo inicial: una fila por Artículo/Depósito con "Saldo inicial" en Tipo mov. Si un
//     artículo no la tiene, arranca en cero.
//   - Un solo nodo por perfil (clientes/<slug>/stock), sin campaña.
//   - Precio opcional por fila. El tablero se puede ver con o sin precios (opción global).
//   - Traslados entre depósitos: dos filas, un egreso en el depósito de origen y un ingreso en
//     el de destino; Dep.Contra dice el otro depósito.
//   - Concepto: columna nueva con el lote / cultivo / OTA del consumo.
// Las cantidades nunca se suman entre unidades distintas: un artículo se identifica por
// Artículo + Unidad, y los totales se muestran separados por unidad.
// ---------------------------------------------------------------------------

export const NODO_STOCK = "stock";
export const COLS_STOCK = [
  "Fecha", "Tipo mov.", "Comp.", "Suc", "Numero", "Persona", "Tipo", "Articulo", "Familia",
  "Deposito", "Dep.Contra", "Ingreso", "Egreso", "Un.", "Concepto", "Precio",
];
export const REQUERIDAS_STOCK = ["Fecha", "Tipo mov.", "Articulo", "Deposito", "Ingreso", "Egreso", "Un."];

// Encabezados: se comparan sin espacios, puntos ni acentos, sin distinguir mayúsculas
const normKey = (k) => String(k || "").normalize("NFD").replace(/[̀-ͯ]/g, "").replace(/[\s.]/g, "").toLowerCase();
const COLS_POR_CLAVE = new Map(COLS_STOCK.map((c) => [normKey(c), c]));
// Nombres alternativos que puede mandar Gorrión
[["Número", "Numero"], ["Depósito", "Deposito"], ["Artículo", "Articulo"], ["Unidad", "Un."], ["Dep. Contra", "Dep.Contra"],
 ["Tipo de movimiento", "Tipo mov."], ["Precio unitario", "Precio"], ["PrecioU", "Precio"]]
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
  const o = {
    "Fecha":      toISODate(r["Fecha"]),
    "Tipo mov.":  str(r["Tipo mov."]),
    "Comp.":      str(r["Comp."]),
    "Suc":        str(r["Suc"]),
    "Numero":     str(r["Numero"]),
    "Persona":    str(r["Persona"]),
    "Tipo":       str(r["Tipo"]),
    "Articulo":   str(r["Articulo"]),
    "Familia":    str(r["Familia"]),
    "Deposito":   str(r["Deposito"]),
    "Dep.Contra": sinGuion(r["Dep.Contra"]),
    "Ingreso":    num(r["Ingreso"]),
    "Egreso":     num(r["Egreso"]),
    "Un.":        str(r["Un."]),
    "Concepto":   str(r["Concepto"]),
    "Precio":     numOrNull(r["Precio"]),
  };
  return o;
}

// Clase de movimiento: inicial | ingreso | consumo | ajuste | traslado
export function claseMovimiento(r) {
  const t = r["Tipo mov."].toLowerCase();
  if (/saldo\s*inicial/.test(t)) return "inicial";
  if (/ajuste/.test(t)) return "ajuste";
  if (r["Dep.Contra"] || /trasl|transf/.test(t)) return "traslado";
  if (r["Ingreso"] - r["Egreso"] >= 0) return "ingreso";
  return "consumo";
}
export const CLASES = {
  inicial:  { label: "Saldo inicial" },
  ingreso:  { label: "Ingreso" },
  consumo:  { label: "Consumo" },
  ajuste:   { label: "Ajuste" },
  traslado: { label: "Traslado" },
};

/** Filas listas para el tablero: normalizadas + campos calculados (cant, clase, familia, artKey). */
export function prepararFilas(filas) {
  return filas
    .map((r) => normalizeRowStock(alinearColumnas(r)))
    .filter((r) => r["Articulo"] && r["Deposito"])
    .map((r, i) => ({
      ...r,
      _i: i,
      cant: r["Ingreso"] - r["Egreso"],
      clase: claseMovimiento(r),
      familia: r["Familia"] || r["Tipo"] || "(sin familia)",
      artKey: `${r["Articulo"]}||${r["Un."]}`,
    }));
}

// Último precio conocido de cada artículo (por fecha, y a igual fecha la última fila)
export function preciosPorArticulo(rows) {
  const m = new Map();
  rows.forEach((r) => {
    if (!(r["Precio"] > 0)) return;
    const prev = m.get(r.artKey);
    if (!prev || (r["Fecha"] || "") >= prev.fecha) m.set(r.artKey, { precio: r["Precio"], fecha: r["Fecha"] || "" });
  });
  return new Map(Array.from(m.entries()).map(([k, v]) => [k, v.precio]));
}

// Suma por unidad: Map unidad → cantidad
export const sumarPorUnidad = (m, un, v) => { m.set(un, (m.get(un) || 0) + v); return m; };

/**
 * Existencias a una fecha: saldo de cada Depósito + Artículo.
 * @returns [{ key, dep, art, un, artKey, tipo, familia, saldo, valor, precio, ultIngreso, ultConsumo, consumo30, cobertura, movs }]
 */
export function calcularExistencias(rows, precios, fechaRef) {
  const m = new Map();
  const ref = fechaRef || rows.reduce((mx, r) => (r["Fecha"] > mx ? r["Fecha"] : mx), "");
  const desde30 = ref ? restarDias(ref, 30) : "";
  rows.forEach((r) => {
    const key = `${r["Deposito"]}||${r.artKey}`;
    if (!m.has(key)) m.set(key, {
      key, dep: r["Deposito"], art: r["Articulo"], un: r["Un."], artKey: r.artKey, tipo: r["Tipo"], familia: r.familia,
      saldo: 0, ultIngreso: "", ultConsumo: "", consumo30: 0, movs: 0,
    });
    const e = m.get(key);
    e.saldo += r.cant; e.movs += 1;
    if (r.clase === "ingreso" && r["Fecha"] > e.ultIngreso) e.ultIngreso = r["Fecha"];
    if (r.clase === "consumo") {
      if (r["Fecha"] > e.ultConsumo) e.ultConsumo = r["Fecha"];
      if (r["Fecha"] && r["Fecha"] > desde30 && r["Fecha"] <= ref) e.consumo30 += -r.cant;
    }
  });
  return Array.from(m.values()).map((e) => {
    const saldo = Math.abs(e.saldo) < 1e-6 ? 0 : e.saldo;
    const precio = precios.get(e.artKey) ?? null;
    // Cobertura: días que alcanza el saldo al ritmo de consumo de los últimos 30 días
    const cobertura = saldo > 0 && e.consumo30 > 0 ? saldo / (e.consumo30 / 30) : null;
    return { ...e, saldo, precio, valor: precio !== null ? saldo * precio : null, cobertura };
  });
}

export function restarDias(iso, dias) {
  const d = new Date(`${iso}T00:00:00Z`);
  d.setUTCDate(d.getUTCDate() - dias);
  return d.toISOString().slice(0, 10);
}

/**
 * Resumen de movimientos de un período por Depósito + Artículo (o sólo Artículo si porDeposito = false).
 * Saldo inicial = filas "Saldo inicial" + todo lo anterior a "desde".
 */
export function resumenMovimientos(rows, precios, { desde = "", hasta = "", porDeposito = true } = {}) {
  const m = new Map();
  rows.forEach((r) => {
    const f = r["Fecha"];
    if (hasta && f && f > hasta) return;
    const key = porDeposito ? `${r["Deposito"]}||${r.artKey}` : r.artKey;
    if (!m.has(key)) m.set(key, {
      key, dep: porDeposito ? r["Deposito"] : "", art: r["Articulo"], un: r["Un."], artKey: r.artKey, tipo: r["Tipo"], familia: r.familia,
      inicial: 0, ingresos: 0, consumos: 0, ajustes: 0, traslados: 0, final: 0, valorConsumo: 0, valorIngreso: 0, movs: 0,
    });
    const e = m.get(key);
    e.final += r.cant;
    if (r.clase === "inicial" || (desde && f && f < desde)) { e.inicial += r.cant; return; }
    e.movs += 1;
    const precio = r["Precio"] > 0 ? r["Precio"] : (precios.get(r.artKey) ?? 0);
    if (r.clase === "ingreso") { e.ingresos += r.cant; e.valorIngreso += r.cant * precio; }
    else if (r.clase === "consumo") { e.consumos += -r.cant; e.valorConsumo += -r.cant * precio; }
    else if (r.clase === "ajuste") e.ajustes += r.cant;
    else if (r.clase === "traslado") e.traslados += r.cant;
  });
  return Array.from(m.values()).map((e) => ({
    ...e,
    precio: precios.get(e.artKey) ?? null,
    valorFinal: precios.has(e.artKey) ? e.final * precios.get(e.artKey) : null,
  }));
}

/** Kardex de un depósito: movimientos en orden de fecha con el saldo acumulado de cada artículo. */
export function kardex(rows) {
  const orden = [...rows].sort((a, b) => (a["Fecha"] || "").localeCompare(b["Fecha"] || "")
    || (a.clase === "inicial" ? -1 : 0) - (b.clase === "inicial" ? -1 : 0) || a._i - b._i);
  const saldos = new Map();
  return orden.map((r) => {
    const k = `${r["Deposito"]}||${r.artKey}`;
    const s = (saldos.get(k) || 0) + r.cant;
    saldos.set(k, s);
    return { ...r, saldoArt: Math.abs(s) < 1e-6 ? 0 : s };
  });
}

/** Avisos de control de datos */
export function controlDatos(rows, existencias, precios, hayPrecios) {
  const avisos = [];
  const neg = existencias.filter((e) => e.saldo < -1e-6).sort((a, b) => a.dep.localeCompare(b.dep) || a.art.localeCompare(b.art));
  if (neg.length) avisos.push({
    key: "neg", grave: true,
    titulo: `${neg.length} ${neg.length === 1 ? "artículo con saldo negativo" : "artículos con saldo negativo"}`,
    detalle: "Se consumió más de lo que entró en ese depósito. Suele ser un traslado o una compra que no se registró, o un saldo inicial que falta.",
    items: neg.map((e) => `${e.dep} · ${e.art}: ${fmtCant(e.saldo, e.un)}`),
  });
  const sinFam = Array.from(new Set(rows.filter((r) => !r["Familia"]).map((r) => r["Articulo"]))).sort();
  if (sinFam.length) avisos.push({
    key: "fam", titulo: `${sinFam.length} ${sinFam.length === 1 ? "artículo sin familia" : "artículos sin familia"}`,
    detalle: "Se agrupan por su Tipo.", items: sinFam,
  });
  // Mismo artículo con unidades distintas: no se pueden sumar
  const unids = new Map();
  rows.forEach((r) => { if (!unids.has(r["Articulo"])) unids.set(r["Articulo"], new Set()); unids.get(r["Articulo"]).add(r["Un."] || "(sin unidad)"); });
  const multi = Array.from(unids.entries()).filter(([, s]) => s.size > 1);
  if (multi.length) avisos.push({
    key: "un", grave: true, titulo: `${multi.length} ${multi.length === 1 ? "artículo con más de una unidad" : "artículos con más de una unidad"}`,
    detalle: "Cada unidad se muestra como un artículo aparte, porque no se pueden sumar.",
    items: multi.map(([a, s]) => `${a}: ${Array.from(s).join(", ")}`),
  });
  // Traslados: la suma de las dos filas (egreso en origen, ingreso en destino) tiene que dar cero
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
  if (hayPrecios) {
    const sinPrecio = Array.from(new Set(rows.filter((r) => !precios.has(r.artKey)).map((r) => r["Articulo"]))).sort();
    if (sinPrecio.length) avisos.push({
      key: "precio", titulo: `${sinPrecio.length} ${sinPrecio.length === 1 ? "artículo sin precio" : "artículos sin precio"}`,
      detalle: "Con precios, su stock no suma al valor total.", items: sinPrecio,
    });
  }
  const sinFecha = rows.filter((r) => !r["Fecha"] && r.clase !== "inicial").length;
  if (sinFecha) avisos.push({ key: "fecha", titulo: `${sinFecha} ${sinFecha === 1 ? "movimiento sin fecha" : "movimientos sin fecha"}`, detalle: "Cuentan para el saldo, pero no aparecen en los gráficos por fecha.", items: [] });
  return avisos;
}

// ---------------------------------------------------------------------------
// Formatos
// ---------------------------------------------------------------------------
export const fmtNum = (n, d = 0) => new Intl.NumberFormat("es-AR", { maximumFractionDigits: d, minimumFractionDigits: d }).format(n || 0);
// Cantidades: sin decimales si es entera, si no con hasta 2
export const fmtQ = (n) => fmtNum(n, Math.abs((n || 0) - Math.round(n || 0)) < 0.005 ? 0 : 2);
export const fmtCant = (n, un) => `${fmtQ(n)}${un ? ` ${un}` : ""}`;
export const fmtUSD = (n) => new Intl.NumberFormat("es-AR", { style: "currency", currency: "USD", maximumFractionDigits: 0 }).format(n || 0);
export const fmtUSD2 = (n) => new Intl.NumberFormat("es-AR", { style: "currency", currency: "USD", maximumFractionDigits: 2 }).format(n || 0);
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
