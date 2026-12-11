import React, { useState, useMemo, useCallback, useRef, useEffect } from "react";
import * as XLSX from "xlsx";
import {
  BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer, Cell, Legend, LabelList,
} from "recharts";
import {
  Upload, RefreshCw, FileSpreadsheet, AlertCircle, Trash2, ChevronDown, ChevronUp, Download,
  ArrowUpDown, Cloud, CloudOff, LogOut, Search, X, Eye,
} from "lucide-react";
import { ref as dbRef, onValue, set as dbSet } from "firebase/database";
import { PdfMenu, generarPDF, filaGrupo, filaTotal, MODOS_PDF } from "./pdfExport.jsx";
import { leerFilasArchivo, validarColumnas, leerEncabezado, ACCEPT_ARCHIVOS } from "./lectorArchivo.js";
import { useModoMovil, usePdfMovil, LienzoPdf, modosPdfMovil, MCabecera, MSegmento, MChips, MKpis, MKpi, MTarjeta, MBarras, MLista, MFilas, MPanelFiltros, MCampoFiltro, MVerCompleto } from "./movil.jsx";
import {
  NODO_STOCK, COLS_STOCK, REQUERIDAS_STOCK, alinearColumnas, prepararFilas, preciosPorArticulo, calcularExistencias,
  resumenMovimientos, kardex, controlDatos, sumarPorUnidad, CLASES,
  fmtNum, fmtQ, fmtCant, fmtUSD, fmtUSD2, fmtFecha, fmtUnidades,
} from "./stockCalculos.js";

// ---------------------------------------------------------------------------
// Stock de Insumos (11/12/2026). Dos modos, con el mismo selector que Cultivos y Labores y Costos:
//   - Existencias: qué hay en cada depósito a una fecha y de qué está compuesto (Tipo → Familia → Artículo).
//   - Movimientos: qué entró, qué se consumió, ajustes y traslados en un período.
// Opción global con / sin precios: sin precios, los gráficos se miden en una unidad (Lts, Kgs…).
// Los cálculos están en stockCalculos.js.
// ---------------------------------------------------------------------------
const STORAGE_KEY = "stock-gorrion-v1";
const PAGE_SIZE = 30;
const PALETA = ["#4B6B3A", "#B8842E", "#2F5B66", "#A1462F", "#6E5A8A", "#8C7A3A", "#3F7F6E", "#B26A8E", "#4F6F8F", "#7C8A4B"];

const MODOS_PDF_STOCK = [
  ...MODOS_PDF.filter((m) => m.key !== "completo"),
  { key: "completo", label: "Completo", desc: "Resumen + comparativo por depósito, existencias de cada depósito y movimientos por artículo",
    opcion: { key: "kardex", label: "Incluir los movimientos de cada depósito" } },
];

const rowsFromPayload = (payload) => prepararFilas(payload.rows.map((arr) => {
  const o = {};
  payload.columns.forEach((c, i) => { o[c] = arr[i]; });
  return o;
}));

// Inicio de semana (lunes) de una fecha ISO
const lunes = (iso) => {
  const d = new Date(`${iso}T00:00:00Z`);
  const dow = (d.getUTCDay() + 6) % 7;
  d.setUTCDate(d.getUTCDate() - dow);
  return d.toISOString().slice(0, 10);
};
const MESES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"];
const etiquetaMes = (ym) => { const [y, m] = ym.split("-"); return `${MESES[+m - 1]} ${y.slice(2)}`; };

const ChartTooltip = ({ active, payload, label, formato }) => {
  if (!active || !payload || !payload.length) return null;
  return (
    <div style={{ background: "#FCFAF2", border: "1px solid #DCD2B8", borderRadius: 6, padding: "8px 10px", fontSize: 12 }}>
      {label && <div style={{ fontWeight: 600, marginBottom: 4 }}>{label}</div>}
      {payload.filter((p) => p.value).map((p, i) => (
        <div key={i} style={{ color: p.color || "#2B2118" }}>{p.name}: {formato(p.value)}</div>
      ))}
    </div>
  );
};
const BarLabel = ({ x, y, width, height, value, formato }) => {
  if (!value || width < 60) return null;
  return (
    <text x={x + width - 6} y={y + height / 2} textAnchor="end" dominantBaseline="middle" fill="#fff" fontSize={10} fontWeight={700}>
      {formato(value)}
    </text>
  );
};

const Kpi = ({ label, valor, sub, color }) => (
  <div className="agri-card" style={{ padding: 14 }}>
    <div className="agri-kpi-label">{label}</div>
    <div className="agri-kpi-value" style={{ color }}>{valor}</div>
    {sub && <div style={{ fontSize: 11, color: "var(--ink-soft)", marginTop: 2 }}>{sub}</div>}
  </div>
);
const Titulo = ({ children, derecha }) => (
  <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline", flexWrap: "wrap", gap: 6, marginBottom: 10 }}>
    <div className="agri-serif" style={{ fontSize: 15, fontWeight: 600 }}>{children}</div>
    {derecha && <div style={{ fontSize: 12, color: "var(--ink-soft)" }}>{derecha}</div>}
  </div>
);
// Barra de composición: segmentos por familia
const BarraComposicion = ({ partes, color, alto = 8 }) => {
  const total = partes.reduce((s, [, v]) => s + Math.max(0, v), 0);
  if (!(total > 0)) return <div style={{ height: alto, background: "var(--line)", borderRadius: 3 }} />;
  return (
    <div style={{ display: "flex", height: alto, borderRadius: 3, overflow: "hidden", background: "var(--line)" }}>
      {partes.filter(([, v]) => v > 0).map(([f, v]) => (
        <div key={f} title={`${f}: ${fmtNum((v / total) * 100, 0)} %`} style={{ width: `${(v / total) * 100}%`, background: color(f) }} />
      ))}
    </div>
  );
};
const colorCant = (v) => (v < -0.005 ? "var(--rust)" : undefined);

export default function DashboardStock({ slug, isAdmin, cloudDb, onLogout, clienteNombre }) {
  const pdfRootRef = useRef(null);
  const storageKey = `${STORAGE_KEY}-${slug}`;
  const cloudPath = `clientes/${slug}/${NODO_STOCK}`;

  const [rows, setRows] = useState([]);
  const [meta, setMeta] = useState(null);
  const [bootLoading, setBootLoading] = useState(true);
  const [parsing, setParsing] = useState(false);
  const [error, setError] = useState("");
  const [dragOver, setDragOver] = useState(false);
  const [syncStatus, setSyncStatus] = useState(cloudDb ? "connecting" : "local");
  const fileInputRef = useRef(null);

  // Vista y opciones globales
  const [vista, setVista] = useState("existencias");
  const [conPrecios, setConPrecios] = useState(true);
  const [unidadGraf, setUnidadGraf] = useState("");
  // Filtros
  const [tipo, setTipo] = useState("Todos");
  const [deposito, setDeposito] = useState("Todos");
  const [familia, setFamilia] = useState("Todos");
  const [buscar, setBuscar] = useState("");
  const [desde, setDesde] = useState("");
  const [hasta, setHasta] = useState("");
  // Detalle
  const [selDep, setSelDep] = useState(null);
  const [detTab, setDetTab] = useState("resumen");
  const [artKardex, setArtKardex] = useState("Todos");
  const [avisosAbiertos, setAvisosAbiertos] = useState(false);
  const [showDetalle, setShowDetalle] = useState(false);
  const [sort, setSort] = useState({ key: "Fecha", dir: "desc" });
  const [page, setPage] = useState(1);
  const [depSort, setDepSort] = useState({ key: "medida", dir: "desc" });

  // ---------- Carga: caché local y luego Firebase en vivo ----------
  useEffect(() => {
    let unsub = null;
    const aplicar = (payload) => {
      const r = rowsFromPayload(payload);
      setRows(r);
      setMeta({ fileName: payload.fileName || "", updatedAt: payload.updatedAt, rowCount: r.length, encabezado: leerEncabezado(payload.encabezado) });
    };
    try { const raw = localStorage.getItem(storageKey); if (raw) aplicar(JSON.parse(raw)); } catch (e) {}
    if (cloudDb) {
      unsub = onValue(dbRef(cloudDb, cloudPath), (snap) => {
        const payload = snap.val();
        if (payload && Array.isArray(payload.rows) && Array.isArray(payload.columns)) aplicar(payload);
        else { setRows([]); setMeta(null); }
        setSyncStatus("cloud"); setBootLoading(false);
      }, () => { setSyncStatus("error"); setBootLoading(false); });
    } else setBootLoading(false);
    return () => { if (unsub) unsub(); };
  }, [slug]); // eslint-disable-line react-hooks/exhaustive-deps

  const persist = useCallback(async (filas, fileName, encabezado) => {
    const payload = {
      columns: COLS_STOCK,
      rows: filas.map((r) => COLS_STOCK.map((c) => r[c] ?? "")),
      fileName, updatedAt: new Date().toISOString(),
      ...(encabezado ? { encabezado } : {}),
    };
    try { localStorage.setItem(storageKey, JSON.stringify(payload)); } catch (e) {}
    if (cloudDb) {
      try { await dbSet(dbRef(cloudDb, cloudPath), payload); setSyncStatus("cloud"); }
      catch (e) { setSyncStatus("error"); throw e; }
    }
  }, [slug, cloudDb]); // eslint-disable-line react-hooks/exhaustive-deps

  const handleFile = useCallback(async (file) => {
    if (!file) return;
    setParsing(true); setError("");
    try {
      const { filas, fileName, encabezado } = await leerFilasArchivo(file);
      const alineadas = filas.map(alinearColumnas);
      validarColumnas(alineadas, REQUERIDAS_STOCK);
      const preparadas = prepararFilas(alineadas);
      setRows(preparadas);
      setMeta({ fileName, updatedAt: new Date().toISOString(), rowCount: preparadas.length, encabezado });
      setTipo("Todos"); setDeposito("Todos"); setFamilia("Todos"); setBuscar(""); setDesde(""); setHasta(""); setSelDep(null);
      try { await persist(preparadas, fileName, encabezado); }
      catch (e) { setError(`El archivo se leyó, pero no se pudo guardar en la nube (${e.code || e.message}). Sólo lo ves en este navegador.`); }
    } catch (e) {
      setError("No pude leer el archivo: " + e.message);
    } finally { setParsing(false); }
  }, [persist]);

  const clearDataset = async () => {
    setRows([]); setMeta(null);
    try { localStorage.removeItem(storageKey); } catch (e) {}
    if (cloudDb) { try { await dbSet(dbRef(cloudDb, cloudPath), null); } catch (e) {} }
  };

  // ---------- Listas y opciones ----------
  const precios = useMemo(() => preciosPorArticulo(rows), [rows]);
  const hayPrecios = precios.size > 0;
  const P = hayPrecios && conPrecios;
  const unidades = useMemo(() => {
    const m = new Map();
    rows.forEach((r) => m.set(r["Un."], (m.get(r["Un."]) || 0) + 1));
    return Array.from(m.entries()).sort((a, b) => b[1] - a[1]).map(([u]) => u);
  }, [rows]);
  useEffect(() => { if (!unidades.includes(unidadGraf)) setUnidadGraf(unidades[0] || ""); }, [unidades]); // eslint-disable-line react-hooks/exhaustive-deps
  const tipos = useMemo(() => Array.from(new Set(rows.map((r) => r["Tipo"]).filter(Boolean))).sort(), [rows]);
  const depositos = useMemo(() => Array.from(new Set(rows.map((r) => r["Deposito"]))).sort(), [rows]);
  const familiasTodas = useMemo(() => Array.from(new Set(rows.map((r) => r.familia))).sort(), [rows]);
  const familias = useMemo(() => Array.from(new Set(rows.filter((r) => tipo === "Todos" || r["Tipo"] === tipo).map((r) => r.familia))).sort(), [rows, tipo]);
  useEffect(() => { if (familia !== "Todos" && !familias.includes(familia)) setFamilia("Todos"); }, [familias]); // eslint-disable-line react-hooks/exhaustive-deps
  const colorFamilia = useCallback((f) => PALETA[Math.max(0, familiasTodas.indexOf(f)) % PALETA.length], [familiasTodas]);
  const fechaMax = useMemo(() => rows.reduce((mx, r) => (r["Fecha"] > mx ? r["Fecha"] : mx), ""), [rows]);
  const fechaMin = useMemo(() => rows.reduce((mn, r) => (r["Fecha"] && (!mn || r["Fecha"] < mn) ? r["Fecha"] : mn), ""), [rows]);

  // Medida de los gráficos: US$ con precios, o la unidad elegida sin precios
  const medidaLabel = P ? "US$" : unidadGraf;
  const fmtMedida = (v) => (P ? fmtUSD(v) : fmtCant(v, unidadGraf));
  const medidaExist = (e) => (P ? Math.max(0, e.valor || 0) : (e.un === unidadGraf ? Math.max(0, e.saldo) : 0));

  // ---------- Filtrado ----------
  const buscarQ = buscar.trim().toLowerCase();
  const matchArt = (r) => !buscarQ || [r["Articulo"] ?? r.art, r.familia].some((v) => String(v || "").toLowerCase().includes(buscarQ));
  const filasBase = useMemo(() => rows.filter((r) =>
    (tipo === "Todos" || r["Tipo"] === tipo) && (deposito === "Todos" || r["Deposito"] === deposito) && (familia === "Todos" || r.familia === familia)
  ), [rows, tipo, deposito, familia]);
  const filasHasta = useMemo(() => filasBase.filter((r) => !hasta || !r["Fecha"] || r["Fecha"] <= hasta), [filasBase, hasta]);
  const fechaRef = hasta || fechaMax;

  // ---------- Existencias ----------
  const existenciasTodas = useMemo(() => calcularExistencias(filasHasta, precios, fechaRef), [filasHasta, precios, fechaRef]);
  const existencias = useMemo(() => existenciasTodas.filter((e) => Math.abs(e.saldo) > 0.005 && matchArt(e)), [existenciasTodas, buscarQ]); // eslint-disable-line react-hooks/exhaustive-deps

  const kpisExist = useMemo(() => {
    const pos = existencias.filter((e) => e.saldo > 0);
    const porUnidad = new Map();
    pos.forEach((e) => sumarPorUnidad(porUnidad, e.un, e.saldo));
    const ultimo = filasHasta.reduce((mx, r) => (r["Fecha"] > mx ? r["Fecha"] : mx), "");
    return {
      depositos: new Set(pos.map((e) => e.dep)).size,
      articulos: new Set(pos.map((e) => e.artKey)).size,
      porUnidad: Array.from(porUnidad.entries()).sort((a, b) => unidades.indexOf(a[0]) - unidades.indexOf(b[0])),
      valor: pos.reduce((s, e) => s + (e.valor || 0), 0),
      sinPrecio: new Set(pos.filter((e) => e.precio === null).map((e) => e.artKey)).size,
      negativos: existencias.filter((e) => e.saldo < 0).length,
      ultimo,
    };
  }, [existencias, filasHasta, unidades]);

  // Comparativo por depósito
  const compDepositos = useMemo(() => {
    const m = new Map();
    existencias.forEach((e) => {
      if (!m.has(e.dep)) m.set(e.dep, { dep: e.dep, articulos: 0, porUnidad: new Map(), valor: 0, sinPrecio: 0, negativos: 0, medida: 0, porFamilia: new Map(), ultimo: "" });
      const d = m.get(e.dep);
      if (e.saldo > 0) {
        d.articulos += 1;
        sumarPorUnidad(d.porUnidad, e.un, e.saldo);
        d.valor += e.valor || 0;
        if (e.precio === null) d.sinPrecio += 1;
      } else d.negativos += 1;
      const v = medidaExist(e);
      d.medida += v;
      d.porFamilia.set(e.familia, (d.porFamilia.get(e.familia) || 0) + v);
    });
    filasHasta.forEach((r) => { const d = m.get(r["Deposito"]); if (d && r["Fecha"] > d.ultimo) d.ultimo = r["Fecha"]; });
    const arr = Array.from(m.values());
    const { key, dir } = depSort;
    arr.sort((a, b) => {
      const va = a[key], vb = b[key];
      const c = typeof va === "string" ? va.localeCompare(vb) : va - vb;
      return dir === "asc" ? c : -c;
    });
    return arr;
  }, [existencias, filasHasta, P, unidadGraf, depSort]); // eslint-disable-line react-hooks/exhaustive-deps
  const toggleDepSort = (key) => setDepSort((s) => (s.key === key ? { key, dir: s.dir === "asc" ? "desc" : "asc" } : { key, dir: key === "dep" ? "asc" : "desc" }));

  // Composición del stock por familia (todas las existencias filtradas)
  const composicionFamilia = useMemo(() => {
    const m = new Map();
    existencias.forEach((e) => { const v = medidaExist(e); if (v > 0) m.set(e.familia, (m.get(e.familia) || 0) + v); });
    return Array.from(m.entries()).map(([name, value]) => ({ name, value })).sort((a, b) => b.value - a.value);
  }, [existencias, P, unidadGraf]); // eslint-disable-line react-hooks/exhaustive-deps
  const familiasEnStock = composicionFamilia.map((f) => f.name);
  const stockPorDepositoChart = useMemo(() => compDepositos
    .map((d) => { const o = { name: d.dep, total: d.medida }; d.porFamilia.forEach((v, f) => { if (v > 0) o[f] = v; }); return o; })
    .filter((o) => o.total > 0).sort((a, b) => b.total - a.total), [compDepositos]);

  // Detalle de un depósito
  const selInfo = selDep ? compDepositos.find((d) => d.dep === selDep) : null;
  useEffect(() => { if (selDep && !compDepositos.some((d) => d.dep === selDep)) setSelDep(null); }, [compDepositos]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => { setArtKardex("Todos"); }, [selDep]);
  // Resumen Tipo → Familia → Artículo de un conjunto de existencias
  const agruparExistencias = (lista) => {
    const tipos = new Map();
    lista.forEach((e) => {
      const t = e.tipo || "(sin tipo)";
      if (!tipos.has(t)) tipos.set(t, { tipo: t, porUnidad: new Map(), valor: 0, medida: 0, familias: new Map() });
      const g = tipos.get(t);
      if (!g.familias.has(e.familia)) g.familias.set(e.familia, { familia: e.familia, porUnidad: new Map(), valor: 0, medida: 0, arts: [] });
      const f = g.familias.get(e.familia);
      f.arts.push(e);
      [g, f].forEach((x) => { if (e.saldo > 0) sumarPorUnidad(x.porUnidad, e.un, e.saldo); x.valor += e.saldo > 0 ? (e.valor || 0) : 0; x.medida += medidaExist(e); });
    });
    return Array.from(tipos.values()).map((g) => ({
      ...g,
      familias: Array.from(g.familias.values()).map((f) => ({ ...f, arts: f.arts.sort((a, b) => a.art.localeCompare(b.art)) })).sort((a, b) => b.medida - a.medida || a.familia.localeCompare(b.familia)),
    })).sort((a, b) => b.medida - a.medida || a.tipo.localeCompare(b.tipo));
  };
  const selExist = useMemo(() => (selDep ? existencias.filter((e) => e.dep === selDep) : []), [existencias, selDep]);
  const selResumen = useMemo(() => agruparExistencias(selExist), [selExist, P, unidadGraf]); // eslint-disable-line react-hooks/exhaustive-deps
  const selComposicion = useMemo(() => {
    const m = new Map();
    selExist.forEach((e) => { const v = medidaExist(e); if (v > 0) m.set(e.familia, (m.get(e.familia) || 0) + v); });
    return Array.from(m.entries()).map(([name, value]) => ({ name, value })).sort((a, b) => b.value - a.value);
  }, [selExist, P, unidadGraf]); // eslint-disable-line react-hooks/exhaustive-deps
  const selKardex = useMemo(() => {
    if (!selDep) return [];
    return kardex(filasHasta.filter((r) => r["Deposito"] === selDep)).filter((r) => matchArt(r)).reverse();
  }, [filasHasta, selDep, buscarQ]); // eslint-disable-line react-hooks/exhaustive-deps
  const selArticulos = useMemo(() => Array.from(new Map(selKardex.map((r) => [r.artKey, r["Articulo"] + (unidades.length > 1 ? ` (${r["Un."]})` : "")])).entries()).sort((a, b) => a[1].localeCompare(b[1])), [selKardex, unidades]);

  // Matriz artículo × depósito
  const matriz = useMemo(() => {
    const deps = Array.from(new Set(existencias.map((e) => e.dep))).sort();
    const arts = new Map();
    existencias.forEach((e) => {
      if (!arts.has(e.artKey)) arts.set(e.artKey, { artKey: e.artKey, art: e.art, un: e.un, familia: e.familia, porDep: new Map(), total: 0 });
      const a = arts.get(e.artKey);
      a.porDep.set(e.dep, e.saldo); a.total += e.saldo;
    });
    const lista = Array.from(arts.values()).sort((a, b) => a.familia.localeCompare(b.familia) || a.art.localeCompare(b.art));
    return { deps, lista };
  }, [existencias]);

  // ---------- Movimientos ----------
  const enPeriodo = (r) => r.clase !== "inicial" && (!desde || !r["Fecha"] || r["Fecha"] >= desde) && (!hasta || !r["Fecha"] || r["Fecha"] <= hasta);
  const filasPeriodo = useMemo(() => filasBase.filter((r) => enPeriodo(r) && (!buscarQ ||
    ["Articulo", "familia", "Persona", "Concepto", "Comp.", "Numero", "Tipo mov.", "Dep.Contra"].some((k) => String(r[k] || "").toLowerCase().includes(buscarQ)))
  ), [filasBase, desde, hasta, buscarQ]); // eslint-disable-line react-hooks/exhaustive-deps
  const precioDe = (r) => (r["Precio"] > 0 ? r["Precio"] : (precios.get(r.artKey) ?? 0));
  const medidaMov = (r) => (P ? Math.abs(r.cant) * precioDe(r) : (r["Un."] === unidadGraf ? Math.abs(r.cant) : 0));

  const kpisMov = useMemo(() => {
    const k = {};
    ["ingreso", "consumo", "ajuste", "traslado"].forEach((c) => {
      const fs = filasPeriodo.filter((r) => r.clase === c);
      const porUnidad = new Map();
      // Traslados: se cuenta sólo el lado del ingreso (el egreso del otro depósito es la misma mercadería)
      fs.forEach((r) => { if (c !== "traslado" || r.cant > 0) sumarPorUnidad(porUnidad, r["Un."], c === "consumo" ? -r.cant : r.cant); });
      k[c] = { n: fs.length, porUnidad, valor: fs.reduce((s, r) => s + Math.abs(r.cant) * precioDe(r), 0) };
    });
    k.proveedores = new Set(filasPeriodo.filter((r) => r.clase === "ingreso" && r["Persona"]).map((r) => r["Persona"])).size;
    k.comprobantes = new Set(filasPeriodo.filter((r) => r.clase === "ingreso").map((r) => [r["Comp."], r["Suc"], r["Numero"], r["Persona"]].join("|"))).size;
    return k;
  }, [filasPeriodo, precios]); // eslint-disable-line react-hooks/exhaustive-deps

  // Ingresos y consumos por semana (o por mes si el período es largo)
  const evolucion = useMemo(() => {
    const fs = filasPeriodo.filter((r) => r["Fecha"] && (r.clase === "ingreso" || r.clase === "consumo"));
    if (!fs.length) return { datos: [], porMes: false };
    const min = fs.reduce((m, r) => (r["Fecha"] < m ? r["Fecha"] : m), fs[0]["Fecha"]);
    const max = fs.reduce((m, r) => (r["Fecha"] > m ? r["Fecha"] : m), fs[0]["Fecha"]);
    const porMes = (new Date(max) - new Date(min)) / 86400000 > 120;
    const clave = (f) => (porMes ? f.slice(0, 7) : lunes(f));
    const m = new Map();
    fs.forEach((r) => {
      const k = clave(r["Fecha"]);
      if (!m.has(k)) m.set(k, { k, Ingresos: 0, Consumos: 0 });
      m.get(k)[r.clase === "ingreso" ? "Ingresos" : "Consumos"] += medidaMov(r);
    });
    // Completa los períodos vacíos
    const out = [];
    let k = clave(min);
    const kMax = clave(max);
    let guard = 0;
    while (k <= kMax && guard++ < 400) {
      const b = m.get(k) || { k, Ingresos: 0, Consumos: 0 };
      out.push({ ...b, label: porMes ? etiquetaMes(k) : fmtFecha(k).slice(0, 5) });
      if (porMes) { const [y, mo] = k.split("-").map(Number); k = mo === 12 ? `${y + 1}-01` : `${y}-${String(mo + 1).padStart(2, "0")}`; }
      else { const d = new Date(`${k}T00:00:00Z`); d.setUTCDate(d.getUTCDate() + 7); k = d.toISOString().slice(0, 10); }
    }
    return { datos: out, porMes };
  }, [filasPeriodo, P, unidadGraf, precios]); // eslint-disable-line react-hooks/exhaustive-deps

  const consumosFamilia = useMemo(() => {
    const m = new Map();
    filasPeriodo.filter((r) => r.clase === "consumo").forEach((r) => { const v = medidaMov(r); if (v > 0) m.set(r.familia, (m.get(r.familia) || 0) + v); });
    return Array.from(m.entries()).map(([name, value]) => ({ name, value })).sort((a, b) => b.value - a.value);
  }, [filasPeriodo, P, unidadGraf, precios]); // eslint-disable-line react-hooks/exhaustive-deps

  const agruparMovs = (fs, clave) => {
    const m = new Map();
    fs.forEach((r) => {
      const k = clave(r);
      if (!m.has(k)) m.set(k, { nombre: k, movs: 0, comps: new Set(), arts: new Set(), porUnidad: new Map(), valor: 0, ultima: "" });
      const g = m.get(k);
      g.movs += 1; g.comps.add([r["Comp."], r["Suc"], r["Numero"]].join("|")); g.arts.add(r.artKey);
      sumarPorUnidad(g.porUnidad, r["Un."], Math.abs(r.cant));
      g.valor += Math.abs(r.cant) * precioDe(r);
      if (r["Fecha"] > g.ultima) g.ultima = r["Fecha"];
    });
    return Array.from(m.values()).sort((a, b) => (P ? b.valor - a.valor : 0) || b.movs - a.movs || a.nombre.localeCompare(b.nombre));
  };
  const comprasProveedor = useMemo(() => agruparMovs(filasPeriodo.filter((r) => r.clase === "ingreso"), (r) => r["Persona"] || "(sin proveedor)"), [filasPeriodo, P, precios]); // eslint-disable-line react-hooks/exhaustive-deps
  const hayConcepto = rows.some((r) => r["Concepto"]);
  const consumosConcepto = useMemo(() => agruparMovs(filasPeriodo.filter((r) => r.clase === "consumo"), (r) => r["Concepto"] || (hayConcepto ? "(sin concepto)" : (r["Persona"] || "(sin responsable)"))), [filasPeriodo, P, precios, hayConcepto]); // eslint-disable-line react-hooks/exhaustive-deps

  // Resumen por artículo del período (sumando los depósitos filtrados: los traslados entre ellos se compensan)
  const resumenArt = useMemo(() => resumenMovimientos(filasBase.filter((r) => matchArt(r)), precios, { desde, hasta, porDeposito: false })
    .filter((e) => Math.abs(e.inicial) > 0.005 || e.movs > 0 || Math.abs(e.final) > 0.005)
    .sort((a, b) => a.familia.localeCompare(b.familia) || a.art.localeCompare(b.art)), [filasBase, precios, desde, hasta, buscarQ]); // eslint-disable-line react-hooks/exhaustive-deps
  const ajustes = useMemo(() => filasPeriodo.filter((r) => r.clase === "ajuste").sort((a, b) => (b["Fecha"] || "").localeCompare(a["Fecha"] || "")), [filasPeriodo]);

  // Tabla de movimientos
  const sorted = useMemo(() => {
    const arr = [...filasPeriodo];
    const { key, dir } = sort;
    arr.sort((a, b) => {
      let va = a[key], vb = b[key];
      if (typeof va === "string" || typeof vb === "string") { va = String(va || "").toLowerCase(); vb = String(vb || "").toLowerCase(); }
      if (va < vb) return dir === "asc" ? -1 : 1;
      if (va > vb) return dir === "asc" ? 1 : -1;
      return a._i - b._i;
    });
    return arr;
  }, [filasPeriodo, sort]);
  useEffect(() => { setPage(1); }, [tipo, deposito, familia, buscarQ, desde, hasta]);
  const totalPages = Math.max(1, Math.ceil(sorted.length / PAGE_SIZE));
  const pageRows = sorted.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE);
  const toggleSort = (key) => setSort((s) => (s.key === key ? { key, dir: s.dir === "asc" ? "desc" : "asc" } : { key, dir: "asc" }));

  // ---------- Control de datos (sobre todos los datos, sin filtros) ----------
  const avisos = useMemo(() => controlDatos(rows, calcularExistencias(rows, precios), precios, hayPrecios), [rows, precios, hayPrecios]);

  const exportToExcel = useCallback(() => {
    const cols = COLS_STOCK.filter((c) => c !== "Precio" || hayPrecios);
    const data = sorted.map((r) => {
      const o = {};
      cols.forEach((c) => { o[c] = r[c] === null ? "" : c === "Fecha" ? fmtFecha(r[c]) : r[c]; });
      return o;
    });
    const ws = XLSX.utils.json_to_sheet(data, { header: cols });
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Stock");
    XLSX.writeFile(wb, `stock_movimientos_${new Date().toISOString().slice(0, 10)}.xlsx`);
  }, [sorted, hayPrecios]);

  // ---------- Filtros activos (texto) ----------
  const filtrosTxt = () => {
    const f = [];
    f.push(["Modo", vista === "existencias" ? "Existencias" : "Movimientos"]);
    f.push(["Precios", P ? "con precios" : "sin precios"]);
    if (tipo !== "Todos") f.push(["Tipo", tipo]);
    if (deposito !== "Todos") f.push(["Depósito", deposito]);
    if (familia !== "Todos") f.push(["Familia", familia]);
    if (buscar.trim()) f.push(["Búsqueda", `"${buscar.trim()}"`]);
    if (vista === "existencias") f.push(["Stock al", fmtFecha(fechaRef)]);
    else if (desde || hasta) f.push(["Período", `${desde ? fmtFecha(desde) : "inicio"} – ${hasta ? fmtFecha(hasta) : "hoy"}`]);
    return f;
  };

  // ---------- PDF ----------
  const exportarPDF = async (modo, opciones = {}) => {
    const sangria = (t, n = 6) => ({ content: t, styles: { cellPadding: { top: 1.4, bottom: 1.4, left: n, right: 1.4 } } });
    const tComparativo = {
      titulo: "Comparativo por depósito", nota: `Stock al ${fmtFecha(fechaRef)}. Artículos con saldo positivo.${P ? " Valor según el último precio de cada artículo." : ""}`,
      head: ["Depósito", "Artículos", "Stock", ...(P ? ["Valor"] : []), "Negativos", "Último mov."],
      align: [null, "right", "right", ...(P ? ["right"] : []), "right", null],
      body: [
        ...compDepositos.map((d) => [d.dep, fmtNum(d.articulos), fmtUnidades(d.porUnidad), ...(P ? [fmtUSD(d.valor)] : []), d.negativos ? fmtNum(d.negativos) : "-", fmtFecha(d.ultimo)]),
        filaTotal(["Total", fmtNum(kpisExist.articulos), fmtUnidades(new Map(kpisExist.porUnidad)), ...(P ? [fmtUSD(kpisExist.valor)] : []), kpisExist.negativos ? fmtNum(kpisExist.negativos) : "-", fmtFecha(kpisExist.ultimo)]),
      ],
    };
    const nCols = P ? 6 : 4;
    const tExistencias = {
      titulo: "Existencias por depósito", nota: "Depósito → Tipo → Familia → Artículo. Cobertura = días que alcanza al ritmo de consumo de los últimos 30 días.",
      head: ["Depósito / Familia / Artículo", "Saldo", "Últ. ingreso", "Cobertura", ...(P ? ["Precio", "Valor"] : [])],
      align: [null, "right", null, "right", ...(P ? ["right", "right"] : [])],
      body: compDepositos.flatMap((d) => {
        const grupos = agruparExistencias(existencias.filter((e) => e.dep === d.dep));
        return [
          filaGrupo(d.dep, nCols + 1, P ? [fmtUSD(d.valor)] : [fmtUnidades(d.porUnidad)]),
          ...grupos.flatMap((g) => g.familias.flatMap((f) => [
            [sangria(`${f.familia}${grupos.length > 1 && f.familia !== g.tipo ? ` (${g.tipo})` : ""}`, 4), { content: fmtUnidades(f.porUnidad), styles: { fontStyle: "bold" } }, "", "", ...(P ? ["", { content: fmtUSD(f.valor), styles: { fontStyle: "bold" } }] : [])],
            ...f.arts.map((e) => [sangria(e.art, 9), { content: fmtCant(e.saldo, e.un), styles: e.saldo < 0 ? { textColor: [161, 70, 47] } : {} },
              e.ultIngreso ? fmtFecha(e.ultIngreso) : "-", e.cobertura !== null ? `${fmtNum(e.cobertura)} días` : "-",
              ...(P ? [e.precio !== null ? fmtUSD2(e.precio) : "-", e.valor !== null ? fmtUSD(e.valor) : "-"] : [])]),
          ])),
        ];
      }),
    };
    const tResumenArt = {
      titulo: "Movimientos por artículo", nota: `${desde || hasta ? `Período ${desde ? fmtFecha(desde) : "inicio"} – ${hasta ? fmtFecha(hasta) : fmtFecha(fechaMax)}` : "Todo el período"}. Saldo inicial = filas de saldo inicial y movimientos anteriores al período.`,
      head: ["Artículo", "Un.", "Saldo inicial", "Ingresos", "Consumos", "Ajustes", "Traslados", "Saldo final", ...(P ? ["US$ consumido"] : [])],
      align: [null, null, "right", "right", "right", "right", "right", "right", ...(P ? ["right"] : [])],
      body: (() => {
        const out = [];
        let fam = null;
        resumenArt.forEach((e) => {
          if (e.familia !== fam) { fam = e.familia; out.push(filaGrupo(fam, P ? 9 : 8)); }
          out.push([sangria(e.art), e.un, fmtQ(e.inicial), fmtQ(e.ingresos), fmtQ(e.consumos), fmtQ(e.ajustes), fmtQ(e.traslados),
            { content: fmtQ(e.final), styles: { fontStyle: "bold", ...(e.final < -0.005 ? { textColor: [161, 70, 47] } : {}) } }, ...(P ? [fmtUSD(e.valorConsumo)] : [])]);
        });
        return out;
      })(),
    };
    const tKardex = opciones.kardex ? compDepositos.map((d) => ({
      titulo: `Movimientos · ${d.dep}`, nota: "Saldo = saldo acumulado del artículo en el depósito.",
      head: ["Fecha", "Tipo", "Comprobante", "Proveedor / Concepto", "Artículo", "Ingreso", "Egreso", "Saldo"],
      align: [null, null, null, null, null, "right", "right", "right"],
      body: kardex(filasHasta.filter((r) => r["Deposito"] === d.dep)).filter((r) => matchArt(r)).map((r) => [
        fmtFecha(r["Fecha"]), CLASES[r.clase].label, [r["Comp."], r["Numero"]].filter(Boolean).join(" "),
        r["Concepto"] || r["Persona"] || (r["Dep.Contra"] ? `${r.cant > 0 ? "desde" : "hacia"} ${r["Dep.Contra"]}` : ""),
        r["Articulo"], r.cant > 0 ? fmtCant(r.cant, r["Un."]) : "", r.cant < 0 ? fmtCant(-r.cant, r["Un."]) : "", fmtQ(r.saldoArt),
      ]),
    })) : [];
    const tAvisos = avisos.length ? [{
      titulo: "Control de datos", head: ["Aviso", "Detalle"], align: [null, null],
      body: avisos.map((a) => [a.titulo, [a.detalle, ...a.items.slice(0, 12)].filter(Boolean).join("\n")]),
    }] : [];
    await generarPDF({
      modo, titulo: `Stock de Insumos · ${vista === "existencias" ? "Existencias" : "Movimientos"}`, cliente: clienteNombre || slug,
      filtros: filtrosTxt(), root: pdfRootRef.current, archivo: "Stock", encabezado: meta?.encabezado,
      modoLabel: modo === "completo" ? `Completo${opciones.kardex ? " con movimientos" : ""}` : undefined,
      tablas: vista === "existencias" ? [tComparativo, tExistencias, tResumenArt, ...tKardex, ...tAvisos] : [tResumenArt, tComparativo, tExistencias, ...tKardex, ...tAvisos],
    });
  };

  const hayFiltros = tipo !== "Todos" || deposito !== "Todos" || familia !== "Todos" || buscar !== "" || desde !== "" || hasta !== "";
  const resetFiltros = () => { setTipo("Todos"); setDeposito("Todos"); setFamilia("Todos"); setBuscar(""); setDesde(""); setHasta(""); };

  // ---------- Sub-header ----------
  const subHeader = (
    <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 8, marginBottom: 16 }}>
      <div className="agri-sub">
        {meta ? (
          <>Datos de <strong>{meta.fileName}</strong> · {fmtNum(meta.rowCount)} movimientos{meta.updatedAt ? <> · actualizado {new Date(meta.updatedAt).toLocaleString("es-AR", { day: "2-digit", month: "2-digit", year: "numeric", hour: "2-digit", minute: "2-digit" })}</> : null}</>
        ) : isAdmin ? "Cargá los movimientos de stock para empezar" : "Todavía no hay datos de stock para este perfil."}
        {error && meta && <span style={{ color: "var(--rust)", marginLeft: 8 }}>· {error}</span>}
      </div>
      {cloudDb && (
        <div style={{ display: "inline-flex", alignItems: "center", gap: 5, fontSize: 11, fontWeight: 600, padding: "3px 9px", borderRadius: 999, background: syncStatus === "cloud" ? "rgba(75,107,58,0.12)" : syncStatus === "error" ? "rgba(161,70,47,0.12)" : "rgba(107,94,79,0.12)", color: syncStatus === "cloud" ? "var(--green)" : syncStatus === "error" ? "var(--rust)" : "var(--ink-soft)" }}>
          {syncStatus === "cloud" ? <><Cloud size={12} /> Sincronizado</> : syncStatus === "error" ? <><CloudOff size={12} /> Sin conexión</> : <><Cloud size={12} /> Conectando…</>}
        </div>
      )}
      <div style={{ display: "flex", gap: 8 }}>
        {meta && rows.length > 0 && <PdfMenu onExport={exportarPDF} modos={MODOS_PDF_STOCK} />}
        {isAdmin && (<>
          <input ref={fileInputRef} type="file" accept={ACCEPT_ARCHIVOS} style={{ display: "none" }}
            onChange={(e) => { handleFile(e.target.files?.[0]); e.target.value = ""; }} />
          {meta && (<>
            <button className="agri-btn" disabled={parsing} onClick={() => fileInputRef.current?.click()}>
              <RefreshCw size={14} /> {parsing ? "Procesando…" : "Actualizar datos"}
            </button>
            <button className="agri-btn agri-btn-outline" onClick={clearDataset}><Trash2 size={14} /></button>
          </>)}
          {onLogout && <button className="agri-btn agri-btn-outline" onClick={onLogout} title="Cerrar sesión"><LogOut size={14} /></button>}
        </>)}
      </div>
    </div>
  );

  // Selector de unidad de los gráficos (sólo sin precios)
  const selectorUnidad = !P && unidades.length > 1 ? (
    <span data-pdf-ignore style={{ display: "inline-flex", gap: 4 }}>
      {unidades.map((u) => (
        <button key={u} className="agri-chip" data-active={unidadGraf === u} style={{ padding: "2px 9px", fontSize: 11 }} onClick={() => setUnidadGraf(u)}>{u}</button>
      ))}
    </span>
  ) : null;
  const notaMedida = P ? "en US$" : `en ${unidadGraf}`;

  // Selector Existencias | Movimientos (igual que Siembra | Cosecha) y Con | Sin precios
  const selectorModo = (
    <div style={{ display: "flex", flexDirection: "column", alignItems: "flex-end", gap: 6 }}>
      <div style={{ display: "inline-flex", border: "1px solid var(--ink)", borderRadius: 6, overflow: "hidden" }}>
        {[["existencias", "Existencias"], ["movimientos", "Movimientos"]].map(([k, l]) => (
          <button key={k} onClick={() => setVista(k)}
            style={{ border: "none", padding: "6px 16px", fontSize: 13, fontWeight: 600, cursor: "pointer", font: "inherit", background: vista === k ? "var(--ink)" : "transparent", color: vista === k ? "var(--paper)" : "var(--ink)" }}>
            {l}
          </button>
        ))}
      </div>
      {hayPrecios && (
        <div style={{ display: "inline-flex", gap: 4, alignItems: "center" }} title="Con precios: valores en US$ según el último precio de cada artículo. Sin precios: sólo cantidades.">
          <span style={{ fontSize: 12, color: "var(--ink-soft)", marginRight: 2 }}>Precios:</span>
          <button className="agri-chip" data-active={conPrecios} style={{ padding: "2px 10px", fontSize: 12 }} onClick={() => setConPrecios(true)}>Con precios</button>
          <button className="agri-chip" data-active={!conPrecios} style={{ padding: "2px 10px", fontSize: 12 }} onClick={() => setConPrecios(false)}>Sin precios</button>
        </div>
      )}
    </div>
  );

  // Tarjeta de control de datos
  const tarjetaAvisos = avisos.length > 0 && (
    <div data-pdf="pantalla" className="agri-card" style={{ padding: 0, marginBottom: 18, borderColor: avisos.some((a) => a.grave) ? "var(--rust)" : undefined }}>
      <button onClick={() => setAvisosAbiertos((v) => !v)} style={{ width: "100%", border: "none", background: "transparent", padding: "12px 16px", display: "flex", justifyContent: "space-between", alignItems: "center", cursor: "pointer", font: "inherit", textAlign: "left" }}>
        <span style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 13, color: "var(--ink)" }}>
          <AlertCircle size={15} color={avisos.some((a) => a.grave) ? "var(--rust)" : "var(--gold)"} />
          <strong>Control de datos:</strong> {avisos.map((a) => a.titulo).join(" · ")}
        </span>
        {avisosAbiertos ? <ChevronUp size={14} /> : <ChevronDown size={14} />}
      </button>
      {avisosAbiertos && (
        <div style={{ padding: "0 16px 14px", display: "grid", gap: 12 }}>
          {avisos.map((a) => (
            <div key={a.key}>
              <div style={{ fontSize: 13, fontWeight: 600, color: a.grave ? "var(--rust)" : "var(--ink)" }}>{a.titulo}</div>
              <div style={{ fontSize: 12, color: "var(--ink-soft)", marginBottom: 4 }}>{a.detalle}</div>
              {a.items.length > 0 && (
                <ul style={{ margin: 0, paddingLeft: 18, fontSize: 12 }}>
                  {a.items.slice(0, 30).map((t, i) => <li key={i}>{t}</li>)}
                  {a.items.length > 30 && <li style={{ color: "var(--ink-soft)" }}>y {a.items.length - 30} más</li>}
                </ul>
              )}
            </div>
          ))}
        </div>
      )}
    </div>
  );

  const thS = { position: "sticky", top: 0, background: "var(--paper-raised)" };
  const tdR = { textAlign: "right", whiteSpace: "nowrap" };

  // =========================================================================
  // Modo Existencias
  // =========================================================================
  const vistaExistencias = (
    <>
      <div data-pdf="resumen" style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(150px,1fr))", gap: 12, marginBottom: 20 }}>
        <Kpi label="Depósitos con stock" valor={fmtNum(kpisExist.depositos)} />
        <Kpi label="Artículos con stock" valor={fmtNum(kpisExist.articulos)} />
        {kpisExist.porUnidad.map(([u, v]) => <Kpi key={u} label={`Stock en ${u}`} valor={fmtQ(v)} />)}
        {P && <Kpi label="Valor del stock" valor={fmtUSD(kpisExist.valor)} sub={kpisExist.sinPrecio ? `${kpisExist.sinPrecio} ${kpisExist.sinPrecio === 1 ? "artículo" : "artículos"} sin precio` : undefined} />}
        {kpisExist.negativos > 0 && <Kpi label="Saldos negativos" valor={fmtNum(kpisExist.negativos)} color="var(--rust)" sub="revisar en Control de datos" />}
        <Kpi label="Último movimiento" valor={kpisExist.ultimo ? fmtFecha(kpisExist.ultimo) : "—"} />
      </div>

      <div data-pdf="resumen" style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(340px,1fr))", gap: 14, marginBottom: 14 }}>
        <div className="agri-card" style={{ padding: 16 }}>
          <Titulo derecha={selectorUnidad}>Composición del stock por familia <span style={{ fontSize: 12, fontWeight: 400, color: "var(--ink-soft)" }}>{notaMedida}</span></Titulo>
          {composicionFamilia.length === 0 ? <div style={{ fontSize: 13, color: "var(--ink-soft)", padding: 20 }}>Sin stock {P ? "valorizado" : `en ${unidadGraf}`}.</div> : (
            <ResponsiveContainer width="100%" height={Math.max(160, composicionFamilia.length * 30 + 30)}>
              <BarChart data={composicionFamilia} layout="vertical" margin={{ left: 10, right: 20 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="#DCD2B8" horizontal={false} />
                <XAxis type="number" tick={{ fontSize: 11, fill: "#6B5E4F" }} tickFormatter={(v) => fmtNum(v)} axisLine={false} tickLine={false} />
                <YAxis type="category" dataKey="name" width={150} tick={{ fontSize: 11, fill: "#2B2118" }} axisLine={false} tickLine={false} />
                <Tooltip content={<ChartTooltip formato={fmtMedida} />} />
                <Bar dataKey="value" name={medidaLabel} radius={[0, 3, 3, 0]} maxBarSize={26}>
                  {composicionFamilia.map((e) => <Cell key={e.name} fill={colorFamilia(e.name)} />)}
                  <LabelList dataKey="value" content={<BarLabel formato={fmtMedida} />} />
                </Bar>
              </BarChart>
            </ResponsiveContainer>
          )}
        </div>
        <div className="agri-card" style={{ padding: 16 }}>
          <Titulo derecha={selectorUnidad}>Stock por depósito <span style={{ fontSize: 12, fontWeight: 400, color: "var(--ink-soft)" }}>{notaMedida}</span></Titulo>
          {stockPorDepositoChart.length === 0 ? <div style={{ fontSize: 13, color: "var(--ink-soft)", padding: 20 }}>Sin stock {P ? "valorizado" : `en ${unidadGraf}`}.</div> : (
            <ResponsiveContainer width="100%" height={Math.max(160, stockPorDepositoChart.length * 34 + 60)}>
              <BarChart data={stockPorDepositoChart} layout="vertical" margin={{ left: 10, right: 20 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="#DCD2B8" horizontal={false} />
                <XAxis type="number" tick={{ fontSize: 11, fill: "#6B5E4F" }} tickFormatter={(v) => fmtNum(v)} axisLine={false} tickLine={false} />
                <YAxis type="category" dataKey="name" width={140} tick={{ fontSize: 11, fill: "#2B2118" }} axisLine={false} tickLine={false} />
                <Tooltip content={<ChartTooltip formato={fmtMedida} />} />
                <Legend wrapperStyle={{ fontSize: 11 }} />
                {familiasEnStock.map((f) => <Bar key={f} dataKey={f} name={f} stackId="s" fill={colorFamilia(f)} maxBarSize={28} />)}
              </BarChart>
            </ResponsiveContainer>
          )}
        </div>
      </div>

      {/* Comparativo por depósito */}
      <div data-pdf="pantalla" className="agri-card" style={{ padding: 0, overflow: "hidden", marginBottom: 14 }}>
        <div style={{ padding: "12px 16px", borderBottom: "1px solid var(--line)", display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 8 }}>
          <div className="agri-serif" style={{ fontSize: 15, fontWeight: 600 }}>Comparativo por depósito</div>
          <div style={{ fontSize: 12, color: "var(--ink-soft)" }}>stock al {fmtFecha(fechaRef)} · tocá un depósito para ver su composición</div>
        </div>
        <div style={{ overflowX: "auto" }}>
          <table style={{ width: "100%", borderCollapse: "collapse", minWidth: 760 }}>
            <thead>
              <tr>
                {[["dep", "Depósito"], ["articulos", "Artículos"], ["medida", "Stock"], ...(P ? [["valor", "Valor"]] : []), [null, `Composición ${notaMedida}`], ["negativos", "Negativos"], ["ultimo", "Último mov."]].map(([k, l]) => (
                  <th key={l} className="agri-th" style={{ textAlign: ["articulos", "medida", "valor", "negativos"].includes(k) ? "right" : "left" }} onClick={k ? () => toggleDepSort(k) : undefined}>
                    <span style={{ display: "inline-flex", alignItems: "center", gap: 3 }}>{l} {depSort.key === k && <ArrowUpDown size={11} />}</span>
                  </th>
                ))}
                <th className="agri-th"></th>
              </tr>
            </thead>
            <tbody>
              {compDepositos.map((d) => {
                const sel = d.dep === selDep;
                return (
                  <tr key={d.dep} className="agri-tr" onClick={() => setSelDep(sel ? null : d.dep)} style={{ cursor: "pointer", background: sel ? "rgba(184,132,46,0.14)" : undefined }}>
                    <td className="agri-td" style={{ fontWeight: 600 }}>{d.dep}</td>
                    <td className="agri-td" style={tdR}>{fmtNum(d.articulos)}</td>
                    <td className="agri-td" style={{ ...tdR, fontSize: 12 }}>{fmtUnidades(d.porUnidad)}</td>
                    {P && <td className="agri-td" style={{ ...tdR, fontWeight: 600 }}>{fmtUSD(d.valor)}{d.sinPrecio > 0 && <span title={`${d.sinPrecio} artículos sin precio`} style={{ color: "var(--rust)", fontWeight: 700 }}> *</span>}</td>}
                    <td className="agri-td" style={{ minWidth: 160 }}><BarraComposicion partes={Array.from(d.porFamilia.entries()).sort((a, b) => b[1] - a[1])} color={colorFamilia} /></td>
                    <td className="agri-td" style={{ ...tdR, color: d.negativos ? "var(--rust)" : "var(--ink-soft)", fontWeight: d.negativos ? 700 : 400 }}>{d.negativos ? fmtNum(d.negativos) : "—"}</td>
                    <td className="agri-td" style={{ whiteSpace: "nowrap" }}>{d.ultimo ? fmtFecha(d.ultimo) : "—"}</td>
                    <td className="agri-td" style={{ textAlign: "center" }}><Eye size={15} color={sel ? "var(--gold)" : "var(--ink-soft)"} /></td>
                  </tr>
                );
              })}
              {compDepositos.length === 0 && <tr><td className="agri-td" colSpan={8} style={{ textAlign: "center", padding: 30, color: "var(--ink-soft)" }}>Ningún depósito con stock para los filtros aplicados.</td></tr>}
            </tbody>
          </table>
        </div>
        {familiasEnStock.length > 0 && (
          <div style={{ padding: "8px 16px", borderTop: "1px solid var(--line)", display: "flex", flexWrap: "wrap", gap: 12, fontSize: 11, color: "var(--ink-soft)" }}>
            {familiasEnStock.map((f) => <span key={f} style={{ display: "inline-flex", alignItems: "center", gap: 5 }}><span style={{ width: 9, height: 9, borderRadius: 2, background: colorFamilia(f) }} />{f}</span>)}
          </div>
        )}
      </div>

      {/* Detalle del depósito: composición, resumen por familia y movimientos */}
      {selInfo && (
        <div data-pdf="pantalla" className="agri-card" style={{ padding: 16, marginBottom: 14, borderColor: "var(--gold)" }}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", flexWrap: "wrap", gap: 10, marginBottom: 14 }}>
            <div>
              <div className="agri-serif" style={{ fontSize: 15, fontWeight: 700 }}>{selInfo.dep}</div>
              <div style={{ fontSize: 13, color: "var(--ink-soft)", marginTop: 2 }}>Stock al {fmtFecha(fechaRef)} · {fmtNum(selKardex.length)} movimientos</div>
            </div>
            <button data-pdf-ignore className="agri-btn agri-btn-outline" onClick={() => setSelDep(null)}><X size={13} /> Cerrar</button>
          </div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(130px, 1fr))", gap: 10, marginBottom: 16 }}>
            <div><div className="agri-kpi-label">Artículos con stock</div><div className="agri-kpi-value" style={{ fontSize: 15 }}>{fmtNum(selInfo.articulos)}</div></div>
            {Array.from(selInfo.porUnidad.entries()).map(([u, v]) => (
              <div key={u}><div className="agri-kpi-label">Stock en {u}</div><div className="agri-kpi-value" style={{ fontSize: 15 }}>{fmtQ(v)}</div></div>
            ))}
            {P && <div><div className="agri-kpi-label">Valor</div><div className="agri-kpi-value" style={{ fontSize: 15 }}>{fmtUSD(selInfo.valor)}</div></div>}
            {selInfo.negativos > 0 && <div><div className="agri-kpi-label">Saldos negativos</div><div className="agri-kpi-value" style={{ fontSize: 15, color: "var(--rust)" }}>{fmtNum(selInfo.negativos)}</div></div>}
          </div>
          <div className="agri-detail-grid" style={{ display: "grid", gridTemplateColumns: "minmax(200px, 0.8fr) minmax(340px, 1.8fr)", gap: 16 }}>
            <div>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: 6, marginBottom: 8 }}>
                <div style={{ fontSize: 13, fontWeight: 600 }}>Composición del stock <span style={{ fontWeight: 400, color: "var(--ink-soft)", fontSize: 12 }}>{notaMedida}</span></div>
                {selectorUnidad}
              </div>
              {selComposicion.length === 0 ? <div style={{ fontSize: 12, color: "var(--ink-soft)" }}>Sin stock {P ? "valorizado" : `en ${unidadGraf}`}.</div> : (
                <ResponsiveContainer width="100%" height={Math.max(160, selComposicion.length * 28 + 30)}>
                  <BarChart data={selComposicion} layout="vertical" margin={{ left: 10, right: 16 }}>
                    <CartesianGrid strokeDasharray="3 3" stroke="#DCD2B8" horizontal={false} />
                    <XAxis type="number" tick={{ fontSize: 10, fill: "#6B5E4F" }} tickFormatter={(v) => fmtNum(v)} axisLine={false} tickLine={false} />
                    <YAxis type="category" dataKey="name" width={110} tick={{ fontSize: 10, fill: "#2B2118" }} axisLine={false} tickLine={false} />
                    <Tooltip content={<ChartTooltip formato={fmtMedida} />} />
                    <Bar dataKey="value" name={medidaLabel} radius={[0, 3, 3, 0]} maxBarSize={22}>
                      {selComposicion.map((e) => <Cell key={e.name} fill={colorFamilia(e.name)} />)}
                      <LabelList dataKey="value" content={<BarLabel formato={fmtMedida} />} />
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              )}
            </div>
            <div>
              <div data-pdf-ignore style={{ display: "flex", alignItems: "center", gap: 6, marginBottom: 8, flexWrap: "wrap" }}>
                <button className="agri-chip" data-active={detTab === "resumen"} style={{ padding: "3px 10px", fontSize: 12 }} onClick={() => setDetTab("resumen")}>Resumen por familia</button>
                <button className="agri-chip" data-active={detTab === "movimientos"} style={{ padding: "3px 10px", fontSize: 12 }} onClick={() => setDetTab("movimientos")}>Movimientos</button>
                {detTab === "movimientos" && selArticulos.length > 1 && (
                  <select className="agri-select" style={{ marginLeft: "auto", fontSize: 12, padding: "3px 8px", maxWidth: 260 }} value={artKardex} onChange={(e) => setArtKardex(e.target.value)}>
                    <option value="Todos">Todos los artículos</option>
                    {selArticulos.map(([k, l]) => <option key={k} value={k}>{l}</option>)}
                  </select>
                )}
              </div>
              {detTab === "resumen" ? (
                <div style={{ overflowX: "auto", maxHeight: 360, overflowY: "auto", border: "1px solid var(--line)", borderRadius: 6 }}>
                  <table style={{ width: "100%", borderCollapse: "collapse", minWidth: P ? 680 : 540 }}>
                    <thead>
                      <tr>
                        {["Tipo / Familia / Artículo", "Saldo", "Últ. ingreso", "Últ. consumo", "Cobertura", ...(P ? ["Precio", "Valor", "%"] : [])].map((h, i) => (
                          <th key={h} className="agri-th" style={{ ...thS, fontSize: 9, padding: "5px 7px", textAlign: i === 0 ? "left" : "right" }}>{h}</th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {selResumen.map((g) => (
                        <React.Fragment key={g.tipo}>
                          <tr className="agri-tr" style={{ background: "rgba(75,107,58,0.16)" }}>
                            <td className="agri-td" style={{ padding: "5px 7px", fontSize: 11, fontWeight: 700, textTransform: "uppercase", letterSpacing: "0.02em" }}>{g.tipo}</td>
                            <td className="agri-td" style={{ padding: "5px 7px", fontSize: 11, fontWeight: 700, ...tdR }}>{fmtUnidades(g.porUnidad)}</td>
                            <td colSpan={3} className="agri-td" />
                            {P && <><td className="agri-td" /><td className="agri-td" style={{ padding: "5px 7px", fontSize: 11, fontWeight: 700, ...tdR }}>{fmtUSD(g.valor)}</td>
                              <td className="agri-td" style={{ padding: "5px 7px", fontSize: 11, ...tdR }}>{selInfo.valor > 0 ? `${fmtNum((g.valor / selInfo.valor) * 100, 1)} %` : "—"}</td></>}
                          </tr>
                          {g.familias.map((f) => (
                            <React.Fragment key={f.familia}>
                              <tr className="agri-tr" style={{ background: "rgba(75,107,58,0.07)" }}>
                                <td className="agri-td" style={{ padding: "4px 7px 4px 14px", fontSize: 11, fontWeight: 700 }}>
                                  <span style={{ display: "inline-flex", alignItems: "center", gap: 6 }}><span style={{ width: 8, height: 8, borderRadius: 2, background: colorFamilia(f.familia) }} />{f.familia}</span>
                                </td>
                                <td className="agri-td" style={{ padding: "4px 7px", fontSize: 11, fontWeight: 700, ...tdR }}>{fmtUnidades(f.porUnidad)}</td>
                                <td colSpan={3} className="agri-td" />
                                {P && <><td className="agri-td" /><td className="agri-td" style={{ padding: "4px 7px", fontSize: 11, fontWeight: 700, ...tdR }}>{fmtUSD(f.valor)}</td>
                                  <td className="agri-td" style={{ padding: "4px 7px", fontSize: 11, ...tdR }}>{selInfo.valor > 0 ? `${fmtNum((f.valor / selInfo.valor) * 100, 1)} %` : "—"}</td></>}
                              </tr>
                              {f.arts.map((e) => (
                                <tr key={e.key} className="agri-tr">
                                  <td className="agri-td" style={{ padding: "4px 7px 4px 26px", fontSize: 11 }}>{e.art}</td>
                                  <td className="agri-td" style={{ padding: "4px 7px", fontSize: 11, fontWeight: 600, ...tdR, color: colorCant(e.saldo) }}>{fmtCant(e.saldo, e.un)}</td>
                                  <td className="agri-td" style={{ padding: "4px 7px", fontSize: 10, ...tdR, color: "var(--ink-soft)" }}>{e.ultIngreso ? fmtFecha(e.ultIngreso) : "—"}</td>
                                  <td className="agri-td" style={{ padding: "4px 7px", fontSize: 10, ...tdR, color: "var(--ink-soft)" }}>{e.ultConsumo ? fmtFecha(e.ultConsumo) : "—"}</td>
                                  <td className="agri-td" style={{ padding: "4px 7px", fontSize: 10, ...tdR, color: e.cobertura !== null && e.cobertura < 15 ? "var(--rust)" : "var(--ink-soft)" }}
                                    title={e.cobertura !== null ? `Consumo de los últimos 30 días: ${fmtCant(e.consumo30, e.un)}` : "Sin consumos en los últimos 30 días"}>
                                    {e.cobertura !== null ? `${fmtNum(e.cobertura)} días` : "—"}
                                  </td>
                                  {P && <>
                                    <td className="agri-td" style={{ padding: "4px 7px", fontSize: 10, ...tdR }}>{e.precio !== null ? fmtUSD2(e.precio) : "—"}</td>
                                    <td className="agri-td" style={{ padding: "4px 7px", fontSize: 11, ...tdR }}>{e.valor !== null && e.saldo > 0 ? fmtUSD(e.valor) : "—"}</td>
                                    <td className="agri-td" style={{ padding: "4px 7px", fontSize: 10, ...tdR, color: "var(--ink-soft)" }}>{e.valor > 0 && selInfo.valor > 0 ? `${fmtNum((e.valor / selInfo.valor) * 100, 1)} %` : ""}</td>
                                  </>}
                                </tr>
                              ))}
                            </React.Fragment>
                          ))}
                        </React.Fragment>
                      ))}
                    </tbody>
                  </table>
                </div>
              ) : (
                <div style={{ overflowX: "auto", maxHeight: 360, overflowY: "auto", border: "1px solid var(--line)", borderRadius: 6 }}>
                  <table style={{ width: "100%", borderCollapse: "collapse", minWidth: 640 }}>
                    <thead>
                      <tr>
                        {["Fecha / Tipo", "Comprobante", "Proveedor / Concepto", "Artículo", "Ingreso", "Egreso", "Saldo"].map((h, i) => (
                          <th key={h} className="agri-th" style={{ ...thS, fontSize: 9, padding: "5px 7px", textAlign: i >= 4 ? "right" : "left" }}>{h}</th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {selKardex.filter((r) => artKardex === "Todos" || r.artKey === artKardex).map((r) => (
                        <tr key={r._i} className="agri-tr">
                          <td className="agri-td" style={{ padding: "4px 7px", fontSize: 11, whiteSpace: "nowrap" }}>
                            <div>{r["Fecha"] ? fmtFecha(r["Fecha"]) : "—"}</div>
                            <div style={{ fontSize: 9, color: r.clase === "ajuste" || r.clase === "traslado" ? "var(--gold)" : "var(--ink-soft)" }}>{CLASES[r.clase].label}</div>
                          </td>
                          <td className="agri-td" style={{ padding: "4px 7px", fontSize: 10, color: "var(--ink-soft)", whiteSpace: "nowrap" }}>{[r["Comp."], r["Numero"]].filter(Boolean).join(" ")}</td>
                          <td className="agri-td" style={{ padding: "4px 7px", fontSize: 10 }}>
                            {r["Dep.Contra"] ? `${r.cant > 0 ? "Desde" : "Hacia"} ${r["Dep.Contra"]}` : (r["Concepto"] || r["Persona"])}
                            {r["Concepto"] && r["Persona"] && <div style={{ fontSize: 9, color: "var(--ink-soft)" }}>{r["Persona"]}</div>}
                          </td>
                          <td className="agri-td" style={{ padding: "4px 7px", fontSize: 10 }}>{r["Articulo"]}</td>
                          <td className="agri-td" style={{ padding: "4px 7px", fontSize: 11, ...tdR, color: "var(--green)", fontWeight: 600 }}>{r.cant > 0 ? fmtCant(r.cant, r["Un."]) : ""}</td>
                          <td className="agri-td" style={{ padding: "4px 7px", fontSize: 11, ...tdR, color: "var(--rust)", fontWeight: 600 }}>{r.cant < 0 ? fmtCant(-r.cant, r["Un."]) : ""}</td>
                          <td className="agri-td" style={{ padding: "4px 7px", fontSize: 11, ...tdR, color: colorCant(r.saldoArt) }}>{fmtQ(r.saldoArt)}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              )}
            </div>
          </div>
        </div>
      )}

      {/* Matriz artículo × depósito */}
      {matriz.deps.length > 1 && (
        <div data-pdf="pantalla" className="agri-card" style={{ padding: 0, overflow: "hidden", marginBottom: 14 }}>
          <div style={{ padding: "12px 16px", borderBottom: "1px solid var(--line)" }}>
            <Titulo derecha="dónde está cada artículo">Artículos por depósito</Titulo>
          </div>
          <div style={{ overflowX: "auto", maxHeight: 420, overflowY: "auto" }}>
            <table style={{ width: "100%", borderCollapse: "collapse", minWidth: 420 + matriz.deps.length * 120 }}>
              <thead>
                <tr>
                  <th className="agri-th" style={thS}>Artículo</th>
                  {matriz.deps.map((d) => <th key={d} className="agri-th" style={{ ...thS, textAlign: "right" }}>{d}</th>)}
                  <th className="agri-th" style={{ ...thS, textAlign: "right" }}>Total</th>
                </tr>
              </thead>
              <tbody>
                {matriz.lista.map((a, i) => (
                  <React.Fragment key={a.artKey}>
                    {(i === 0 || matriz.lista[i - 1].familia !== a.familia) && (
                      <tr style={{ background: "rgba(75,107,58,0.07)" }}>
                        <td colSpan={matriz.deps.length + 2} className="agri-td" style={{ fontSize: 11, fontWeight: 700, padding: "5px 10px" }}>
                          <span style={{ display: "inline-flex", alignItems: "center", gap: 6 }}><span style={{ width: 8, height: 8, borderRadius: 2, background: colorFamilia(a.familia) }} />{a.familia}</span>
                        </td>
                      </tr>
                    )}
                    <tr className="agri-tr">
                      <td className="agri-td" style={{ paddingLeft: 24, fontSize: 12 }}>{a.art} <span style={{ color: "var(--ink-soft)", fontSize: 11 }}>{a.un}</span></td>
                      {matriz.deps.map((d) => {
                        const v = a.porDep.get(d);
                        return <td key={d} className="agri-td" style={{ ...tdR, fontSize: 12, color: v === undefined ? "var(--line)" : colorCant(v) }}>{v === undefined ? "·" : fmtQ(v)}</td>;
                      })}
                      <td className="agri-td" style={{ ...tdR, fontSize: 12, fontWeight: 700, color: colorCant(a.total) }}>{fmtQ(a.total)}</td>
                    </tr>
                  </React.Fragment>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </>
  );

  // =========================================================================
  // Modo Movimientos
  // =========================================================================
  const kpiMov = (c, label, color) => {
    const k = kpisMov[c];
    return <Kpi key={c} label={label} color={color} valor={P && (c === "ingreso" || c === "consumo") ? fmtUSD(k.valor) : fmtNum(k.n)}
      sub={`${P && (c === "ingreso" || c === "consumo") ? `${fmtNum(k.n)} mov. · ` : "movimientos · "}${fmtUnidades(k.porUnidad, "")}`} />;
  };
  const tablaGrupoMovs = (lista, titulo, nota, colNombre) => (
    <div data-pdf="pantalla" className="agri-card" style={{ padding: 0, overflow: "hidden" }}>
      <div style={{ padding: "12px 16px 0" }}><Titulo derecha={nota}>{titulo}</Titulo></div>
      <div style={{ overflowX: "auto", maxHeight: 340, overflowY: "auto" }}>
        <table style={{ width: "100%", borderCollapse: "collapse", minWidth: 480 }}>
          <thead>
            <tr>
              {[colNombre, "Comprob.", "Artículos", "Cantidad", ...(P ? ["US$"] : []), "Última"].map((h, i) => (
                <th key={h} className="agri-th" style={{ ...thS, textAlign: i === 0 || h === "Última" ? "left" : "right" }}>{h}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {lista.map((g) => (
              <tr key={g.nombre} className="agri-tr">
                <td className="agri-td" style={{ fontSize: 12, minWidth: 170 }}>{g.nombre}</td>
                <td className="agri-td" style={tdR}>{fmtNum(g.comps.size)}</td>
                <td className="agri-td" style={tdR}>{fmtNum(g.arts.size)}</td>
                <td className="agri-td" style={{ ...tdR, fontSize: 12 }}>{fmtUnidades(g.porUnidad)}</td>
                {P && <td className="agri-td" style={{ ...tdR, fontWeight: 600 }}>{fmtUSD(g.valor)}</td>}
                <td className="agri-td" style={{ whiteSpace: "nowrap", fontSize: 12 }}>{fmtFecha(g.ultima)}</td>
              </tr>
            ))}
            {lista.length === 0 && <tr><td colSpan={6} className="agri-td" style={{ textAlign: "center", padding: 24, color: "var(--ink-soft)" }}>Sin movimientos en el período.</td></tr>}
          </tbody>
        </table>
      </div>
    </div>
  );

  const vistaMovimientos = (
    <>
      <div data-pdf="resumen" style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(170px,1fr))", gap: 12, marginBottom: 20 }}>
        {kpiMov("ingreso", P ? "Ingresos (US$)" : "Ingresos", "var(--green)")}
        {kpiMov("consumo", P ? "Consumos (US$)" : "Consumos", "var(--rust)")}
        {kpiMov("ajuste", "Ajustes")}
        {kpisMov.traslado.n > 0 && kpiMov("traslado", "Traslados")}
        <Kpi label="Proveedores" valor={fmtNum(kpisMov.proveedores)} sub={`${fmtNum(kpisMov.comprobantes)} comprobantes de ingreso`} />
      </div>

      <div data-pdf="resumen" style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(340px,1fr))", gap: 14, marginBottom: 14 }}>
        <div className="agri-card" style={{ padding: 16 }}>
          <Titulo derecha={selectorUnidad}>Ingresos y consumos por {evolucion.porMes ? "mes" : "semana"} <span style={{ fontSize: 12, fontWeight: 400, color: "var(--ink-soft)" }}>{notaMedida}</span></Titulo>
          {evolucion.datos.length === 0 ? <div style={{ fontSize: 13, color: "var(--ink-soft)", padding: 20 }}>Sin ingresos ni consumos en el período.</div> : (
            <ResponsiveContainer width="100%" height={230}>
              <BarChart data={evolucion.datos} margin={{ left: -6, right: 6 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="#DCD2B8" vertical={false} />
                <XAxis dataKey="label" tick={{ fontSize: 11, fill: "#6B5E4F" }} axisLine={{ stroke: "#DCD2B8" }} tickLine={false} />
                <YAxis tick={{ fontSize: 11, fill: "#6B5E4F" }} tickFormatter={(v) => fmtNum(v)} axisLine={false} tickLine={false} />
                <Tooltip content={<ChartTooltip formato={fmtMedida} />} />
                <Legend wrapperStyle={{ fontSize: 11 }} />
                <Bar dataKey="Ingresos" fill="#4B6B3A" radius={[3, 3, 0, 0]} maxBarSize={28} />
                <Bar dataKey="Consumos" fill="#A1462F" radius={[3, 3, 0, 0]} maxBarSize={28} />
              </BarChart>
            </ResponsiveContainer>
          )}
          {!evolucion.porMes && evolucion.datos.length > 0 && <div style={{ fontSize: 11, color: "var(--ink-soft)", marginTop: 4 }}>Cada barra es la semana que empieza ese lunes.</div>}
        </div>
        <div className="agri-card" style={{ padding: 16 }}>
          <Titulo derecha={selectorUnidad}>Consumos por familia <span style={{ fontSize: 12, fontWeight: 400, color: "var(--ink-soft)" }}>{notaMedida}</span></Titulo>
          {consumosFamilia.length === 0 ? <div style={{ fontSize: 13, color: "var(--ink-soft)", padding: 20 }}>Sin consumos {P ? "valorizados" : `en ${unidadGraf}`} en el período.</div> : (
            <ResponsiveContainer width="100%" height={Math.max(160, consumosFamilia.length * 30 + 30)}>
              <BarChart data={consumosFamilia} layout="vertical" margin={{ left: 10, right: 20 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="#DCD2B8" horizontal={false} />
                <XAxis type="number" tick={{ fontSize: 11, fill: "#6B5E4F" }} tickFormatter={(v) => fmtNum(v)} axisLine={false} tickLine={false} />
                <YAxis type="category" dataKey="name" width={150} tick={{ fontSize: 11, fill: "#2B2118" }} axisLine={false} tickLine={false} />
                <Tooltip content={<ChartTooltip formato={fmtMedida} />} />
                <Bar dataKey="value" name="Consumido" radius={[0, 3, 3, 0]} maxBarSize={26}>
                  {consumosFamilia.map((e) => <Cell key={e.name} fill={colorFamilia(e.name)} />)}
                  <LabelList dataKey="value" content={<BarLabel formato={fmtMedida} />} />
                </Bar>
              </BarChart>
            </ResponsiveContainer>
          )}
        </div>
      </div>

      {/* Resumen por artículo */}
      <div data-pdf="pantalla" className="agri-card" style={{ padding: 0, overflow: "hidden", marginBottom: 14 }}>
        <div style={{ padding: "12px 16px", borderBottom: "1px solid var(--line)" }}>
          <Titulo derecha={`${fmtNum(resumenArt.length)} artículos · saldo inicial = filas de saldo inicial${desde ? ` y movimientos antes del ${fmtFecha(desde)}` : ""}`}>Movimientos por artículo</Titulo>
        </div>
        <div style={{ overflowX: "auto", maxHeight: 460, overflowY: "auto" }}>
          <table style={{ width: "100%", borderCollapse: "collapse", minWidth: 860 }}>
            <thead>
              <tr>
                {["Familia / Artículo", "Un.", "Saldo inicial", "Ingresos", "Consumos", "Ajustes", "Traslados", "Saldo final", ...(P ? ["US$ consumido"] : [])].map((h, i) => (
                  <th key={h} className="agri-th" style={{ ...thS, textAlign: i < 2 ? "left" : "right" }}>{h}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {resumenArt.map((e, i) => (
                <React.Fragment key={e.key}>
                  {(i === 0 || resumenArt[i - 1].familia !== e.familia) && (
                    <tr style={{ background: "rgba(75,107,58,0.07)" }}>
                      <td colSpan={P ? 9 : 8} className="agri-td" style={{ fontSize: 11, fontWeight: 700, padding: "5px 10px" }}>
                        <span style={{ display: "inline-flex", alignItems: "center", gap: 6 }}><span style={{ width: 8, height: 8, borderRadius: 2, background: colorFamilia(e.familia) }} />{e.familia}</span>
                      </td>
                    </tr>
                  )}
                  <tr className="agri-tr">
                    <td className="agri-td" style={{ paddingLeft: 24, fontSize: 12 }}>{e.art}</td>
                    <td className="agri-td" style={{ fontSize: 11, color: "var(--ink-soft)" }}>{e.un}</td>
                    <td className="agri-td" style={{ ...tdR, color: e.inicial ? colorCant(e.inicial) : "var(--ink-soft)" }}>{e.inicial ? fmtQ(e.inicial) : "—"}</td>
                    <td className="agri-td" style={{ ...tdR, color: e.ingresos ? "var(--green)" : "var(--ink-soft)" }}>{e.ingresos ? fmtQ(e.ingresos) : "—"}</td>
                    <td className="agri-td" style={{ ...tdR, color: e.consumos ? "var(--rust)" : "var(--ink-soft)" }}>{e.consumos ? fmtQ(e.consumos) : "—"}</td>
                    <td className="agri-td" style={{ ...tdR, color: e.ajustes ? "var(--gold)" : "var(--ink-soft)" }}>{e.ajustes ? `${e.ajustes > 0 ? "+" : ""}${fmtQ(e.ajustes)}` : "—"}</td>
                    <td className="agri-td" style={{ ...tdR, color: "var(--ink-soft)" }}>{Math.abs(e.traslados) > 0.005 ? `${e.traslados > 0 ? "+" : ""}${fmtQ(e.traslados)}` : "—"}</td>
                    <td className="agri-td" style={{ ...tdR, fontWeight: 700, color: colorCant(e.final) }}>{fmtQ(e.final)}</td>
                    {P && <td className="agri-td" style={tdR}>{e.valorConsumo ? fmtUSD(e.valorConsumo) : "—"}</td>}
                  </tr>
                </React.Fragment>
              ))}
              {resumenArt.length === 0 && <tr><td colSpan={9} className="agri-td" style={{ textAlign: "center", padding: 30, color: "var(--ink-soft)" }}>Ningún artículo coincide con los filtros.</td></tr>}
            </tbody>
          </table>
        </div>
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(420px,1fr))", gap: 14, marginBottom: 14 }}>
        {tablaGrupoMovs(consumosConcepto, hayConcepto ? "Consumos por concepto" : "Consumos por responsable", hayConcepto ? "lote, cultivo u OTA del consumo" : "todavía sin columna Concepto", hayConcepto ? "Concepto" : "Responsable")}
        {tablaGrupoMovs(comprasProveedor, "Ingresos por proveedor", "remitos de compra y otros ingresos", "Proveedor")}
      </div>

      {ajustes.length > 0 && (
        <div data-pdf="pantalla" className="agri-card" style={{ padding: 0, overflow: "hidden", marginBottom: 14 }}>
          <div style={{ padding: "12px 16px 0" }}><Titulo derecha={`${fmtNum(ajustes.length)} ajustes`}>Ajustes de stock</Titulo></div>
          <div style={{ overflowX: "auto", maxHeight: 300, overflowY: "auto" }}>
            <table style={{ width: "100%", borderCollapse: "collapse", minWidth: 600 }}>
              <thead><tr>{["Fecha", "Depósito", "Artículo", "Cantidad", "Responsable"].map((h) => <th key={h} className="agri-th" style={{ ...thS, textAlign: h === "Cantidad" ? "right" : "left" }}>{h}</th>)}</tr></thead>
              <tbody>
                {ajustes.map((r) => (
                  <tr key={r._i} className="agri-tr">
                    <td className="agri-td" style={{ whiteSpace: "nowrap" }}>{fmtFecha(r["Fecha"])}</td>
                    <td className="agri-td">{r["Deposito"]}</td>
                    <td className="agri-td" style={{ fontSize: 12 }}>{r["Articulo"]}</td>
                    <td className="agri-td" style={{ ...tdR, fontWeight: 600, color: r.cant < 0 ? "var(--rust)" : "var(--green)" }}>{r.cant > 0 ? "+" : ""}{fmtCant(r.cant, r["Un."])}</td>
                    <td className="agri-td" style={{ fontSize: 12 }}>{r["Persona"]}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </>
  );

  // Detalle de movimientos (en los dos modos)
  const tablaDetalle = (
    <div data-pdf="pantalla" className="agri-card" style={{ padding: 0, overflow: "hidden" }}>
      <div style={{ padding: "12px 16px", borderBottom: showDetalle ? "1px solid var(--line)" : "none", display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 8 }}>
        <div className="agri-serif" style={{ fontSize: 15, fontWeight: 600 }}>Detalle de movimientos</div>
        <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
          <span style={{ fontSize: 12, color: "var(--ink-soft)" }}>{fmtNum(sorted.length)} registros{vista === "existencias" && (desde || hasta) ? " del período" : ""}</span>
          <span data-pdf-ignore style={{ display: "contents" }}>
            <button className="agri-btn agri-btn-outline" onClick={exportToExcel}><Download size={13} /> Exportar</button>
            <button className="agri-btn agri-btn-outline" onClick={() => setShowDetalle((v) => !v)}>{showDetalle ? <ChevronUp size={14} /> : <ChevronDown size={14} />}</button>
          </span>
        </div>
      </div>
      {showDetalle && (<>
        <div style={{ overflowX: "auto" }}>
          <table style={{ width: "100%", borderCollapse: "collapse", minWidth: 1000 }}>
            <thead>
              <tr>
                {[["Fecha", "Fecha"], ["Tipo mov.", "Tipo mov."], ["Numero", "Comprob."], ["Persona", "Persona"], ["Concepto", "Concepto"], ["Articulo", "Artículo"], ["familia", "Familia"], ["Deposito", "Depósito"], ["cant", "Cantidad"], ...(P ? [["Precio", "Precio"]] : [])].map(([k, l]) => (
                  <th key={k} className="agri-th" onClick={() => toggleSort(k)} style={{ textAlign: k === "cant" || k === "Precio" ? "right" : "left" }}>
                    <span style={{ display: "inline-flex", alignItems: "center", gap: 3 }}>{l} {sort.key === k && <ArrowUpDown size={11} />}</span>
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {pageRows.map((r) => (
                <tr key={r._i} className="agri-tr">
                  <td className="agri-td" style={{ whiteSpace: "nowrap" }}>{fmtFecha(r["Fecha"])}</td>
                  <td className="agri-td" style={{ fontSize: 11 }}>{r["Tipo mov."]}</td>
                  <td className="agri-td" style={{ fontSize: 11, whiteSpace: "nowrap" }}>{[r["Comp."], r["Suc"], r["Numero"]].filter(Boolean).join(" ")}</td>
                  <td className="agri-td" style={{ fontSize: 11 }}>{r["Persona"]}</td>
                  <td className="agri-td" style={{ fontSize: 11 }}>{r["Concepto"] || (r["Dep.Contra"] ? `${r.cant > 0 ? "Desde" : "Hacia"} ${r["Dep.Contra"]}` : "")}</td>
                  <td className="agri-td" style={{ fontSize: 12 }}>{r["Articulo"]}</td>
                  <td className="agri-td" style={{ fontSize: 11, color: "var(--ink-soft)" }}>{r.familia}</td>
                  <td className="agri-td" style={{ fontSize: 11 }}>{r["Deposito"]}</td>
                  <td className="agri-td" style={{ ...tdR, fontWeight: 600, color: r.cant < 0 ? "var(--rust)" : "var(--green)" }}>{r.cant > 0 ? "+" : ""}{fmtCant(r.cant, r["Un."])}</td>
                  {P && <td className="agri-td" style={tdR}>{r["Precio"] > 0 ? fmtUSD2(r["Precio"]) : "—"}</td>}
                </tr>
              ))}
              {pageRows.length === 0 && <tr><td colSpan={10} className="agri-td" style={{ textAlign: "center", padding: 30, color: "var(--ink-soft)" }}>Ningún movimiento coincide con los filtros.</td></tr>}
            </tbody>
          </table>
        </div>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "10px 16px", borderTop: "1px solid var(--line)" }}>
          <span style={{ fontSize: 12, color: "var(--ink-soft)" }}>Página {page} de {totalPages}</span>
          <div style={{ display: "flex", gap: 6 }}>
            <button className="agri-btn agri-btn-outline" disabled={page <= 1} onClick={() => setPage((p) => p - 1)} style={{ opacity: page <= 1 ? 0.4 : 1 }}>‹</button>
            <button className="agri-btn agri-btn-outline" disabled={page >= totalPages} onClick={() => setPage((p) => p + 1)} style={{ opacity: page >= totalPages ? 0.4 : 1 }}>›</button>
          </div>
        </div>
      </>)}
    </div>
  );

  // =========================================================================
  // Vista para celular (resumen): usa los mismos valores de la vista completa
  // =========================================================================
  const modoMovil = useModoMovil();
  const pdfMovil = usePdfMovil(exportarPDF);
  const [filtrosMovil, setFiltrosMovil] = useState(false);
  const nFiltrosMovil = [deposito, familia].filter((v) => v !== "Todos").length + (buscar.trim() ? 1 : 0) + (desde ? 1 : 0) + (hasta ? 1 : 0);
  const vistaMovil = (
    <div className="mv">
      <MCabecera meta={meta} modosPdf={modosPdfMovil(MODOS_PDF_STOCK)} onPdf={pdfMovil.pedir}
        nota={vista === "existencias" ? `stock al ${fmtFecha(fechaRef)}` : undefined}
        filtrosActivos={nFiltrosMovil} filtrosAbiertos={filtrosMovil} onFiltros={() => setFiltrosMovil((v) => !v)} />
      <MPanelFiltros abierto={filtrosMovil} onCerrar={() => setFiltrosMovil(false)} hayFiltros={nFiltrosMovil > 0}
        onLimpiar={() => { setDeposito("Todos"); setFamilia("Todos"); setBuscar(""); setDesde(""); setHasta(""); }}>
        <MCampoFiltro label="Depósito">
          <select className="agri-select" value={deposito} onChange={(e) => setDeposito(e.target.value)}>
            <option value="Todos">Todos los depósitos</option>
            {depositos.map((d) => <option key={d} value={d}>{d}</option>)}
          </select>
        </MCampoFiltro>
        <MCampoFiltro label="Familia">
          <select className="agri-select" value={familia} onChange={(e) => setFamilia(e.target.value)}>
            <option value="Todos">Todas las familias</option>
            {familias.map((f) => <option key={f} value={f}>{f}</option>)}
          </select>
        </MCampoFiltro>
        {vista === "movimientos" && (
          <MCampoFiltro label="Desde"><input className="agri-input" type="date" value={desde} min={fechaMin} max={hasta || fechaMax} onChange={(e) => setDesde(e.target.value)} /></MCampoFiltro>
        )}
        <MCampoFiltro label={vista === "existencias" ? "Stock al" : "Hasta"}><input className="agri-input" type="date" value={hasta} min={desde || fechaMin} max={fechaMax} onChange={(e) => setHasta(e.target.value)} /></MCampoFiltro>
        <MCampoFiltro label="Buscar" ancho>
          <input className="agri-input" placeholder="Artículo, familia…" value={buscar} onChange={(e) => setBuscar(e.target.value)} />
        </MCampoFiltro>
      </MPanelFiltros>
      <MSegmento opciones={[["existencias", "Existencias"], ["movimientos", "Movimientos"]]} valor={vista} onChange={setVista} />
      {hayPrecios && <MSegmento chico opciones={[["con", "Con precios"], ["sin", "Sin precios"]]} valor={conPrecios ? "con" : "sin"} onChange={(v) => setConPrecios(v === "con")} />}
      {tipos.length > 1 && <MChips valor={tipo} onChange={setTipo} opciones={[["Todos", "Todos"], ...tipos.map((t) => [t, t])]} />}
      {!P && unidades.length > 1 && <MChips titulo="Gráficos en" valor={unidadGraf} onChange={setUnidadGraf} opciones={unidades.map((u) => [u, u])} />}
      {vista === "existencias" ? (<>
        <MKpis>
          <MKpi label="Artículos con stock" valor={fmtNum(kpisExist.articulos)} sub={`${fmtNum(kpisExist.depositos)} depósitos`} />
          {P ? <MKpi label="Valor del stock" valor={fmtUSD(kpisExist.valor)} /> : kpisExist.porUnidad.slice(0, 1).map(([u, v]) => <MKpi key={u} label={`Stock en ${u}`} valor={fmtQ(v)} />)}
          {kpisExist.negativos > 0 && <MKpi ancho label="Saldos negativos" valor={fmtNum(kpisExist.negativos)} sub="revisar en el tablero completo" />}
        </MKpis>
        <MTarjeta titulo="Composición por familia" sub={notaMedida}>
          <MBarras vacio="Sin stock" items={composicionFamilia.map((e) => ({ key: e.name, label: e.name, valor: e.value, texto: fmtMedida(e.value), color: colorFamilia(e.name) }))} />
        </MTarjeta>
        <MTarjeta titulo="Stock por depósito" sub="Tocá un depósito y después una familia para ver sus artículos.">
          <MLista vacio="Sin stock" items={compDepositos.map((d) => ({
            key: d.dep, titulo: d.dep, sub: `${fmtNum(d.articulos)} artículos${d.negativos ? ` · ${d.negativos} negativos` : ""}`,
            valor: P ? fmtUSD(d.valor) : fmtUnidades(d.porUnidad),
            contenido: () => (
              <MLista items={agruparExistencias(existencias.filter((e) => e.dep === d.dep)).flatMap((g) => g.familias).map((f) => ({
                key: f.familia, titulo: f.familia, color: colorFamilia(f.familia), sub: `${f.arts.length} artículos`,
                valor: P ? fmtUSD(f.valor) : fmtUnidades(f.porUnidad),
                contenido: () => <MFilas filas={f.arts.map((e) => [e.art, <span style={{ color: colorCant(e.saldo) }}>{fmtCant(e.saldo, e.un)}</span>, e.cobertura !== null ? `alcanza ${fmtNum(e.cobertura)} días` : undefined])} />,
              }))} />
            ),
          }))} />
        </MTarjeta>
      </>) : (<>
        <MKpis>
          <MKpi label="Ingresos" valor={P ? fmtUSD(kpisMov.ingreso.valor) : fmtNum(kpisMov.ingreso.n)} sub={fmtUnidades(kpisMov.ingreso.porUnidad, "")} />
          <MKpi label="Consumos" valor={P ? fmtUSD(kpisMov.consumo.valor) : fmtNum(kpisMov.consumo.n)} sub={fmtUnidades(kpisMov.consumo.porUnidad, "")} />
        </MKpis>
        <MTarjeta titulo="Consumos por familia" sub={notaMedida}>
          <MBarras vacio="Sin consumos" items={consumosFamilia.map((e) => ({ key: e.name, label: e.name, valor: e.value, texto: fmtMedida(e.value), color: colorFamilia(e.name) }))} />
        </MTarjeta>
        <MTarjeta titulo="Movimientos por artículo" sub="Saldo final; tocá un artículo para ver el detalle.">
          <MLista limite={15} textoMas="Ver todos los artículos" items={resumenArt.map((e) => ({
            key: e.key, titulo: e.art, color: colorFamilia(e.familia), sub: e.familia,
            valor: <span style={{ color: colorCant(e.final) }}>{fmtCant(e.final, e.un)}</span>,
            contenido: () => <MFilas filas={[["Saldo inicial", fmtQ(e.inicial)], ["Ingresos", fmtQ(e.ingresos)], ["Consumos", fmtQ(e.consumos)], ["Ajustes", fmtQ(e.ajustes)], ...(Math.abs(e.traslados) > 0.005 ? [["Traslados", fmtQ(e.traslados)]] : []), ...(P ? [["US$ consumido", fmtUSD(e.valorConsumo)]] : [])]} />,
          }))} />
        </MTarjeta>
      </>)}
      <MVerCompleto detalle="Detalle de cada depósito con sus movimientos, artículos por depósito, proveedores, ajustes y control de datos." />
    </div>
  );

  // =========================================================================
  // Vista completa
  // =========================================================================
  const vistaCompleta = (
    <div className="agri-shell" ref={pdfRootRef}>
      {!bootLoading && subHeader}
      {bootLoading ? (
        <div style={{ padding: 60, textAlign: "center", color: "var(--ink-soft)" }}>Cargando…</div>
      ) : !meta || rows.length === 0 ? (
        isAdmin ? (
          <div className="agri-dropzone" data-drag={dragOver}
            onDragOver={(e) => { e.preventDefault(); setDragOver(true); }}
            onDragLeave={() => setDragOver(false)}
            onDrop={(e) => { e.preventDefault(); setDragOver(false); handleFile(e.dataTransfer.files?.[0]); }}>
            <FileSpreadsheet size={40} color="var(--ink-soft)" />
            <div style={{ fontSize: 16, fontWeight: 700 }}>{parsing ? "Leyendo…" : "Arrastrá el Excel o JSON de Stock"}</div>
            <div style={{ fontSize: 13, color: "var(--ink-soft)", maxWidth: 420 }}>Movimientos de stock de Gorrión: una fila por artículo y depósito, con Ingreso, Egreso y Unidad.</div>
            <button className="agri-btn" disabled={parsing} onClick={() => fileInputRef.current?.click()}><Upload size={14} /> {parsing ? "Procesando…" : "Elegir archivo"}</button>
            {error && <div style={{ color: "var(--rust)", fontSize: 13 }}><AlertCircle size={13} style={{ display: "inline", marginRight: 4 }} />{error}</div>}
          </div>
        ) : (
          <div className="agri-card" style={{ padding: 56, textAlign: "center" }}>
            <FileSpreadsheet size={36} color="var(--ink-soft)" style={{ marginBottom: 10 }} />
            <div style={{ fontSize: 16, fontWeight: 700, marginBottom: 6 }}>Todavía no hay datos de stock</div>
            <div style={{ fontSize: 13, color: "var(--ink-soft)" }}>Contactá a tu administrador para que publique el stock.</div>
          </div>
        )
      ) : (
        <>
          {/* Filtros */}
          <div className="agri-card" style={{ padding: 14, marginBottom: 18 }}>
            <div style={{ display: "flex", justifyContent: "space-between", flexWrap: "wrap", gap: 10, marginBottom: 12 }}>
              <div style={{ display: "flex", flexWrap: "wrap", gap: 8, alignItems: "center" }}>
                <button className="agri-chip" data-active={tipo === "Todos"} onClick={() => setTipo("Todos")}>Todos los tipos</button>
                {tipos.map((t) => <button key={t} className="agri-chip" data-active={tipo === t} onClick={() => setTipo(t)}>{t}</button>)}
              </div>
              {selectorModo}
            </div>
            <div style={{ display: "flex", flexWrap: "wrap", gap: 8, alignItems: "center" }}>
              <div style={{ position: "relative", flex: "1 1 220px" }}>
                <Search size={14} style={{ position: "absolute", left: 9, top: 10, color: "var(--ink-soft)" }} />
                <input className="agri-input" style={{ width: "100%", paddingLeft: 30 }} value={buscar} onChange={(e) => setBuscar(e.target.value)}
                  placeholder={vista === "existencias" ? "Buscar artículo o familia…" : "Buscar artículo, proveedor, concepto, comprobante…"} />
              </div>
              <select className="agri-select" value={deposito} onChange={(e) => setDeposito(e.target.value)}>
                <option value="Todos">Todos los depósitos</option>
                {depositos.map((d) => <option key={d} value={d}>{d}</option>)}
              </select>
              <select className="agri-select" value={familia} onChange={(e) => setFamilia(e.target.value)}>
                <option value="Todos">Todas las familias</option>
                {familias.map((f) => <option key={f} value={f}>{f}</option>)}
              </select>
              {vista === "movimientos" && (
                <label style={{ display: "inline-flex", alignItems: "center", gap: 6, fontSize: 12, color: "var(--ink-soft)" }}>Desde
                  <input className="agri-input" type="date" value={desde} min={fechaMin} max={hasta || fechaMax} onChange={(e) => setDesde(e.target.value)} />
                </label>
              )}
              <label style={{ display: "inline-flex", alignItems: "center", gap: 6, fontSize: 12, color: "var(--ink-soft)" }}
                title={vista === "existencias" ? "Stock a esa fecha. Vacío = hasta el último movimiento." : "Último día del período"}>
                {vista === "existencias" ? "Stock al" : "Hasta"}
                <input className="agri-input" type="date" value={hasta} min={desde || fechaMin} max={fechaMax} onChange={(e) => setHasta(e.target.value)} />
              </label>
              {hayFiltros && <button className="agri-btn agri-btn-outline" onClick={resetFiltros}>✕ Limpiar</button>}
            </div>
          </div>

          {tarjetaAvisos}
          {vista === "existencias" ? vistaExistencias : vistaMovimientos}
          {tablaDetalle}
        </>
      )}
    </div>
  );

  if (modoMovil.resumen && !bootLoading && meta && rows.length > 0) {
    return (
      <>
        {vistaMovil}
        <LienzoPdf activo={pdfMovil.generando}>{vistaCompleta}</LienzoPdf>
      </>
    );
  }
  return vistaCompleta;
}
