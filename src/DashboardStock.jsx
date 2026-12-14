import React, { useState, useMemo, useCallback, useRef, useEffect } from "react";
import * as XLSX from "xlsx";
import {
  Upload, RefreshCw, FileSpreadsheet, AlertCircle, Trash2, ChevronDown, ChevronUp, ChevronRight, Download,
  Cloud, CloudOff, LogOut, Search, ArrowUpDown,
} from "lucide-react";
import { ref as dbRef, onValue, set as dbSet } from "firebase/database";
import { PdfMenu, generarPDF, filaGrupo, MODOS_PDF } from "./pdfExport.jsx";
import { leerFilasArchivo, validarColumnas, leerEncabezado, ACCEPT_ARCHIVOS } from "./lectorArchivo.js";
import { useModoMovil, usePdfMovil, LienzoPdf, modosPdfMovil, MCabecera, MSegmento, MChips, MKpis, MKpi, MTarjeta, MLista, MFilas, MPanelFiltros, MCampoFiltro, MVerCompleto } from "./movil.jsx";
import {
  NODO_STOCK, COLS_STOCK, REQUERIDAS_STOCK, alinearColumnas, prepararFilas, calcularExistencias, existenciasPorArticulo,
  resumenMovimientos, kardex, controlDatos, sumarPorUnidad, CLASES, CLASES_SALDO, etiquetaClase,
  fmtNum, fmtQ, fmtCant, fmtFecha, fmtUnidades,
} from "./stockCalculos.js";

// ---------------------------------------------------------------------------
// Stock de Insumos. Dos modos, con el mismo selector que Cultivos y Labores y Costos:
//   - Existencias: artículos por depósito a una fecha; cada artículo se despliega y muestra la
//     composición de su saldo en cada depósito (apertura, ingresos, traslados, consumos, gastos,
//     ajustes), sus movimientos y a dónde fueron sus consumos.
//   - Movimientos: qué entró, qué se consumió, gastos internos, ajustes y traslados en un período.
// Pedido del usuario (14/12/2026): sin indicadores de Lts/Kgs, sin gráficos y sin comparativo por
// depósito. El detalle de movimientos sigue. Los cálculos están en stockCalculos.js.
// ---------------------------------------------------------------------------
const STORAGE_KEY = "stock-gorrion-v2";
const MAX_COLS_DEPOSITO = 6;   // con más depósitos, la tabla no lleva una columna por depósito: el reparto va en el desplegable
const PAGE_SIZE = 30;

const MODOS_PDF_STOCK = [
  ...MODOS_PDF.filter((m) => m.key !== "completo").map((m) => (m.key === "resumen" ? { ...m, desc: "Filtros e indicadores" } : m)),
  { key: "completo", label: "Completo", desc: "Resumen + existencias de cada artículo y movimientos por artículo",
    opcion: { key: "depositos", label: "Incluir la composición de cada artículo por depósito" } },
];

const rowsFromPayload = (payload) => prepararFilas(payload.rows.map((arr) => {
  const o = {};
  payload.columns.forEach((c, i) => { o[c] = arr[i]; });
  return o;
}));

const Kpi = ({ label, valor, sub, color }) => (
  <div className="agri-card" style={{ padding: 14 }}>
    <div className="agri-kpi-label">{label}</div>
    <div className="agri-kpi-value" style={{ color }}>{valor}</div>
    {sub && <div style={{ fontSize: 11, color: "var(--ink-soft)", marginTop: 2 }}>{sub}</div>}
  </div>
);
const Titulo = ({ children, derecha }) => (
  <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline", flexWrap: "wrap", gap: 6 }}>
    <div className="agri-serif" style={{ fontSize: 15, fontWeight: 600 }}>{children}</div>
    {derecha && <div style={{ fontSize: 12, color: "var(--ink-soft)", display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap" }}>{derecha}</div>}
  </div>
);
const colorCant = (v) => (v < -0.005 ? "var(--rust)" : undefined);
const fmtSigno = (v) => (Math.abs(v || 0) < 0.005 ? "—" : `${v > 0 ? "+" : ""}${fmtQ(v)}`);
const thS = { position: "sticky", top: 0, background: "var(--paper-raised)" };
const tdR = { textAlign: "right", whiteSpace: "nowrap" };
const tdSm = { padding: "4px 7px", fontSize: 11 };

// ---------------------------------------------------------------------------
// Desplegable de un artículo: composición del saldo por depósito, movimientos y destinos
// ---------------------------------------------------------------------------
function DetalleArticulo({ art, filas, colSpan }) {
  const [tab, setTab] = useState("composicion");
  const [dep, setDep] = useState("Todos");
  const movs = useMemo(() => (tab === "movimientos" ? kardex(filas).reverse() : []), [filas, tab]);
  const destinos = useMemo(() => {
    if (tab !== "destinos") return [];
    const m = new Map();
    filas.filter((r) => r.clase === "consumo" || r.clase === "gasto").forEach((r) => {
      const k = r["Concepto"] || "(sin concepto)";
      if (!m.has(k)) m.set(k, { concepto: k, clase: r.clase, ota: r["Descrip. OTA"], cant: 0, movs: 0, ultima: "", deps: new Set() });
      const g = m.get(k);
      g.cant += -r.cant; g.movs += 1; g.deps.add(r["Deposito"]);
      if (r["Fecha"] > g.ultima) g.ultima = r["Fecha"];
    });
    return Array.from(m.values()).sort((a, b) => b.cant - a.cant);
  }, [filas, tab]);
  const depsMov = useMemo(() => Array.from(new Set(movs.map((r) => r["Deposito"]))).sort(), [movs]);
  const clases = CLASES_SALDO.filter((c) => art.deps.some((e) => Math.abs(e.comp[c] || 0) > 0.005));
  return (
    <tr>
      <td colSpan={colSpan} style={{ padding: 0, background: "var(--paper)" }}>
        <div style={{ margin: "0 0 4px 24px", padding: 12, background: "var(--paper-raised)", borderLeft: "3px solid var(--gold)", borderRadius: "0 0 8px 8px" }}>
          <div style={{ display: "flex", alignItems: "center", gap: 6, marginBottom: 8, flexWrap: "wrap" }}>
            {[["composicion", "Composición por depósito"], ["movimientos", "Movimientos"], ["destinos", "Consumos y gastos por concepto"]].map(([k, l]) => (
              <button key={k} className="agri-chip" data-active={tab === k} style={{ padding: "3px 10px", fontSize: 12 }} onClick={() => setTab(k)}>{l}</button>
            ))}
            {tab === "movimientos" && depsMov.length > 1 && (
              <select className="agri-select" style={{ marginLeft: "auto", fontSize: 12, padding: "3px 8px" }} value={dep} onChange={(e) => setDep(e.target.value)}>
                <option value="Todos">Todos los depósitos</option>
                {depsMov.map((d) => <option key={d} value={d}>{d}</option>)}
              </select>
            )}
          </div>
          {tab === "composicion" && (
            <div style={{ overflowX: "auto", border: "1px solid var(--line)", borderRadius: 6 }}>
              <table style={{ width: "100%", borderCollapse: "collapse", minWidth: 560 }}>
                <thead>
                  <tr>
                    {["Depósito", ...clases.map((c) => CLASES[c].label), "Saldo", "Últ. ingreso", "Últ. egreso", "Cobertura"].map((h, i) => (
                      <th key={h} className="agri-th" style={{ fontSize: 9, padding: "5px 7px", textAlign: i === 0 ? "left" : "right" }}>{h}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {art.deps.map((e) => (
                    <tr key={e.dep} className="agri-tr">
                      <td className="agri-td" style={{ ...tdSm, fontWeight: 600 }}>{e.dep}</td>
                      {clases.map((c) => <td key={c} className="agri-td" style={{ ...tdSm, ...tdR, color: Math.abs(e.comp[c] || 0) < 0.005 ? "var(--ink-soft)" : undefined }}>{fmtSigno(e.comp[c])}</td>)}
                      <td className="agri-td" style={{ ...tdSm, ...tdR, fontWeight: 700, color: colorCant(e.saldo) }}>{fmtCant(e.saldo, art.un)}</td>
                      <td className="agri-td" style={{ ...tdSm, ...tdR, fontSize: 10, color: "var(--ink-soft)" }}>{e.ultIngreso ? fmtFecha(e.ultIngreso) : "—"}</td>
                      <td className="agri-td" style={{ ...tdSm, ...tdR, fontSize: 10, color: "var(--ink-soft)" }}>{e.ultEgreso ? fmtFecha(e.ultEgreso) : "—"}</td>
                      <td className="agri-td" style={{ ...tdSm, ...tdR, fontSize: 10, color: e.cobertura !== null && e.cobertura < 15 ? "var(--rust)" : "var(--ink-soft)" }}>{e.cobertura !== null ? `${fmtNum(e.cobertura)} días` : "—"}</td>
                    </tr>
                  ))}
                  {art.deps.length > 1 && (
                    <tr style={{ background: "rgba(75,107,58,0.07)" }}>
                      <td className="agri-td" style={{ ...tdSm, fontWeight: 700 }}>Total</td>
                      {clases.map((c) => <td key={c} className="agri-td" style={{ ...tdSm, ...tdR, fontWeight: 700 }}>{fmtSigno(art.comp[c])}</td>)}
                      <td className="agri-td" style={{ ...tdSm, ...tdR, fontWeight: 700, color: colorCant(art.total) }}>{fmtCant(art.total, art.un)}</td>
                      <td className="agri-td" style={tdSm} /><td className="agri-td" style={tdSm} />
                      <td className="agri-td" style={{ ...tdSm, ...tdR, fontSize: 10 }}>{art.cobertura !== null ? `${fmtNum(art.cobertura)} días` : "—"}</td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          )}
          {tab === "movimientos" && (
            <div style={{ overflowX: "auto", maxHeight: 340, overflowY: "auto", border: "1px solid var(--line)", borderRadius: 6 }}>
              <table style={{ width: "100%", borderCollapse: "collapse", minWidth: 760 }}>
                <thead>
                  <tr>
                    {["Fecha / Tipo", "Comprobante", "Depósito", "Concepto / OTA", "Persona", "Ingreso", "Egreso", "Saldo dep."].map((h, i) => (
                      <th key={h} className="agri-th" style={{ ...thS, fontSize: 9, padding: "5px 7px", textAlign: i >= 5 ? "right" : "left" }}>{h}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {movs.filter((r) => dep === "Todos" || r["Deposito"] === dep).map((r) => (
                    <tr key={r._i} className="agri-tr" style={{ opacity: r.clase === "cierre" ? 0.6 : 1 }}>
                      <td className="agri-td" style={{ ...tdSm, whiteSpace: "nowrap" }}>
                        <div>{r["Fecha"] ? fmtFecha(r["Fecha"]) : "—"}</div>
                        <div style={{ fontSize: 9, color: r.clase === "traslado" || r.clase === "ajuste" ? "var(--gold)" : "var(--ink-soft)" }}>{etiquetaClase(r)}{r.clase === "cierre" ? " (no suma)" : ""}</div>
                      </td>
                      <td className="agri-td" style={{ ...tdSm, fontSize: 10, color: "var(--ink-soft)", whiteSpace: "nowrap" }}>{[r["Comp."], r["Numero"]].filter(Boolean).join(" ")}</td>
                      <td className="agri-td" style={{ ...tdSm, fontSize: 10 }}>
                        {r["Deposito"]}
                        {r["Dep.Contra"] && <div style={{ fontSize: 9, color: "var(--ink-soft)" }}>{r.cant > 0 ? "desde" : "hacia"} {r["Dep.Contra"]}</div>}
                      </td>
                      <td className="agri-td" style={{ ...tdSm, fontSize: 10 }}>
                        {r["Concepto"]}
                        {r["Descrip. OTA"] && <div style={{ fontSize: 9, color: "var(--gold)" }}>{r["Descrip. OTA"]}</div>}
                      </td>
                      <td className="agri-td" style={{ ...tdSm, fontSize: 10, color: "var(--ink-soft)" }}>{r["Persona"]}</td>
                      <td className="agri-td" style={{ ...tdSm, ...tdR, color: "var(--green)", fontWeight: 600 }}>{r.cant > 0 ? fmtQ(r.cant) : ""}</td>
                      <td className="agri-td" style={{ ...tdSm, ...tdR, color: "var(--rust)", fontWeight: 600 }}>{r.cant < 0 ? fmtQ(-r.cant) : ""}</td>
                      <td className="agri-td" style={{ ...tdSm, ...tdR, color: colorCant(r.saldoArt) }}>{fmtQ(r.saldoArt)}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
          {tab === "destinos" && (
            destinos.length === 0 ? <div style={{ fontSize: 12, color: "var(--ink-soft)", padding: 8 }}>Sin consumos ni gastos internos.</div> : (
              <div style={{ overflowX: "auto", maxHeight: 340, overflowY: "auto", border: "1px solid var(--line)", borderRadius: 6 }}>
                <table style={{ width: "100%", borderCollapse: "collapse", minWidth: 620 }}>
                  <thead>
                    <tr>
                      {["Concepto", "Tipo", "Depósitos", "Movs.", "Cantidad", "Última"].map((h, i) => (
                        <th key={h} className="agri-th" style={{ ...thS, fontSize: 9, padding: "5px 7px", textAlign: i === 3 || i === 4 ? "right" : "left" }}>{h}</th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {destinos.map((g) => (
                      <tr key={g.concepto} className="agri-tr">
                        <td className="agri-td" style={tdSm}>{g.concepto}{g.ota && <div style={{ fontSize: 9, color: "var(--gold)" }}>{g.ota}</div>}</td>
                        <td className="agri-td" style={{ ...tdSm, fontSize: 10, color: "var(--ink-soft)" }}>{g.clase === "gasto" ? "Gasto interno" : "Consumo en campo"}</td>
                        <td className="agri-td" style={{ ...tdSm, fontSize: 10 }}>{Array.from(g.deps).join(", ")}</td>
                        <td className="agri-td" style={{ ...tdSm, ...tdR }}>{fmtNum(g.movs)}</td>
                        <td className="agri-td" style={{ ...tdSm, ...tdR, fontWeight: 600 }}>{fmtCant(g.cant, art.un)}</td>
                        <td className="agri-td" style={{ ...tdSm, whiteSpace: "nowrap" }}>{fmtFecha(g.ultima)}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )
          )}
        </div>
      </td>
    </tr>
  );
}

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

  const [vista, setVista] = useState("existencias");
  // Filtros
  const [tipo, setTipo] = useState("Todos");
  const [admin, setAdmin] = useState("Todos");
  const [deposito, setDeposito] = useState("Todos");
  const [familia, setFamilia] = useState("Todos");
  const [campania, setCampania] = useState("Todos");
  const [buscar, setBuscar] = useState("");
  const [soloStock, setSoloStock] = useState(true);
  const [desde, setDesde] = useState("");
  const [hasta, setHasta] = useState("");
  const [abiertos, setAbiertos] = useState({});
  const [avisosAbiertos, setAvisosAbiertos] = useState(false);
  // Detalle de movimientos
  const [showDetalle, setShowDetalle] = useState(false);
  const [sort, setSort] = useState({ key: "Fecha", dir: "desc" });
  const [page, setPage] = useState(1);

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

  const resetFiltros = () => { setTipo("Todos"); setAdmin("Todos"); setDeposito("Todos"); setFamilia("Todos"); setCampania("Todos"); setBuscar(""); setDesde(""); setHasta(""); };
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
      resetFiltros(); setAbiertos({});
      try { await persist(preparadas, fileName, encabezado); }
      catch (e) { setError(`El archivo se leyó, pero no se pudo guardar en la nube (${e.code || e.message}). Sólo lo ves en este navegador.`); }
    } catch (e) {
      setError("No pude leer el archivo: " + e.message);
    } finally { setParsing(false); }
  }, [persist]); // eslint-disable-line react-hooks/exhaustive-deps

  const clearDataset = async () => {
    setRows([]); setMeta(null);
    try { localStorage.removeItem(storageKey); } catch (e) {}
    if (cloudDb) { try { await dbSet(dbRef(cloudDb, cloudPath), null); } catch (e) {} }
  };

  // ---------- Listas ----------
  const lista = (campo, base = rows) => Array.from(new Set(base.map((r) => r[campo]).filter(Boolean))).sort();
  const tipos = useMemo(() => lista("Tipo"), [rows]); // eslint-disable-line react-hooks/exhaustive-deps
  const admins = useMemo(() => lista("Admin"), [rows]); // eslint-disable-line react-hooks/exhaustive-deps
  const depositos = useMemo(() => lista("Deposito"), [rows]); // eslint-disable-line react-hooks/exhaustive-deps
  const campanias = useMemo(() => lista("Campaña"), [rows]); // eslint-disable-line react-hooks/exhaustive-deps
  const familias = useMemo(() => lista("familia", rows.filter((r) => tipo === "Todos" || r["Tipo"] === tipo)), [rows, tipo]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => { if (familia !== "Todos" && !familias.includes(familia)) setFamilia("Todos"); }, [familias]); // eslint-disable-line react-hooks/exhaustive-deps
  const fechaMax = useMemo(() => rows.reduce((mx, r) => (r["Fecha"] > mx ? r["Fecha"] : mx), ""), [rows]);
  const fechaMin = useMemo(() => rows.reduce((mn, r) => (r["Fecha"] && (!mn || r["Fecha"] < mn) ? r["Fecha"] : mn), ""), [rows]);

  // ---------- Filtrado ----------
  const buscarQ = buscar.trim().toLowerCase();
  const matchArt = (a) => !buscarQ || [a.art ?? a["Articulo"], a.familia].some((v) => String(v || "").toLowerCase().includes(buscarQ));
  const filasBase = useMemo(() => rows.filter((r) =>
    (tipo === "Todos" || r["Tipo"] === tipo) && (admin === "Todos" || r["Admin"] === admin)
    && (deposito === "Todos" || r["Deposito"] === deposito) && (familia === "Todos" || r.familia === familia)
  ), [rows, tipo, admin, deposito, familia]);
  const filasHasta = useMemo(() => filasBase.filter((r) => !hasta || !r["Fecha"] || r["Fecha"] <= hasta), [filasBase, hasta]);
  const fechaRef = hasta || fechaMax;

  // ---------- Existencias ----------
  const existencias = useMemo(() => calcularExistencias(filasHasta, fechaRef), [filasHasta, fechaRef]);
  const articulos = useMemo(() => existenciasPorArticulo(existencias.filter((e) => Math.abs(e.saldo) > 0.005 || !soloStock))
    .filter((a) => matchArt(a)), [existencias, soloStock, buscarQ]); // eslint-disable-line react-hooks/exhaustive-deps
  const filasPorArt = useMemo(() => {
    const m = new Map();
    filasHasta.forEach((r) => { if (!m.has(r.artKey)) m.set(r.artKey, []); m.get(r.artKey).push(r); });
    return m;
  }, [filasHasta]);
  const kpisExist = useMemo(() => {
    const pos = existencias.filter((e) => e.saldo > 0.005 && matchArt(e));
    return {
      depositos: new Set(pos.map((e) => e.dep)).size,
      articulos: new Set(pos.map((e) => e.artKey)).size,
      negativos: existencias.filter((e) => e.saldo < -0.005 && matchArt(e)).length,
      ultimo: filasHasta.reduce((mx, r) => (r.clase !== "cierre" && r["Fecha"] > mx ? r["Fecha"] : mx), ""),
    };
  }, [existencias, filasHasta, buscarQ]); // eslint-disable-line react-hooks/exhaustive-deps
  // Una columna por depósito sólo si son pocos; si no, el reparto va en el desplegable
  const depsConStock = useMemo(() => Array.from(new Set(articulos.flatMap((a) => a.deps.map((e) => e.dep)))).sort(), [articulos]);
  const conColumnas = depsConStock.length > 1 && depsConStock.length <= MAX_COLS_DEPOSITO;
  const nCols = 2 + (conColumnas ? depsConStock.length : 2) + 2;
  const toggleArt = (k) => setAbiertos((p) => ({ ...p, [k]: !p[k] }));

  // ---------- Movimientos ----------
  const filasPeriodo = useMemo(() => filasBase.filter((r) => r.clase !== "inicial" && r.clase !== "cierre"
    && (campania === "Todos" || r["Campaña"] === campania)
    && (!desde || !r["Fecha"] || r["Fecha"] >= desde) && (!hasta || !r["Fecha"] || r["Fecha"] <= hasta)
    && (!buscarQ || ["Articulo", "familia", "Persona", "Concepto", "Comp.", "Numero", "Tipo mov.", "Dep.Contra", "Descrip. OTA"].some((k) => String(r[k] || "").toLowerCase().includes(buscarQ)))
  ), [filasBase, campania, desde, hasta, buscarQ]);
  const kpisMov = useMemo(() => {
    const k = {};
    ["ingreso", "consumo", "gasto", "ajuste", "traslado"].forEach((c) => {
      const fs = filasPeriodo.filter((r) => r.clase === c);
      const porUnidad = new Map();
      // Traslados: sólo el lado del ingreso (el egreso del otro depósito es la misma mercadería)
      fs.forEach((r) => { if (c !== "traslado" || r.cant > 0) sumarPorUnidad(porUnidad, r["Un."], c === "consumo" || c === "gasto" ? -r.cant : r.cant); });
      k[c] = { n: fs.length, porUnidad, comps: new Set(fs.map((r) => [r["Comp."], r["Suc"], r["Numero"]].join("|"))).size };
    });
    k.proveedores = new Set(filasPeriodo.filter((r) => r.clase === "ingreso" && r["Persona"]).map((r) => r["Persona"])).size;
    return k;
  }, [filasPeriodo]);
  const resumenArt = useMemo(() => resumenMovimientos(
    filasBase.filter((r) => matchArt(r) && (campania === "Todos" || r.clase === "inicial" || r["Campaña"] === campania)), { desde, hasta })
    .filter((e) => Math.abs(e.inicial) > 0.005 || e.movs > 0 || Math.abs(e.final) > 0.005)
    .sort((a, b) => a.familia.localeCompare(b.familia) || a.art.localeCompare(b.art)), [filasBase, desde, hasta, campania, buscarQ]); // eslint-disable-line react-hooks/exhaustive-deps
  const agruparMovs = (fs, clave) => {
    const m = new Map();
    fs.forEach((r) => {
      const k = clave(r);
      if (!m.has(k)) m.set(k, { nombre: k, movs: 0, comps: new Set(), arts: new Set(), porUnidad: new Map(), ultima: "" });
      const g = m.get(k);
      g.movs += 1; g.comps.add([r["Comp."], r["Suc"], r["Numero"]].join("|")); g.arts.add(r.artKey);
      sumarPorUnidad(g.porUnidad, r["Un."], Math.abs(r.cant));
      if (r["Fecha"] > g.ultima) g.ultima = r["Fecha"];
    });
    return Array.from(m.values()).sort((a, b) => b.movs - a.movs || a.nombre.localeCompare(b.nombre));
  };
  const consumosConcepto = useMemo(() => agruparMovs(filasPeriodo.filter((r) => r.clase === "consumo" || r.clase === "gasto"), (r) => r["Concepto"] || "(sin concepto)"), [filasPeriodo]); // eslint-disable-line react-hooks/exhaustive-deps
  const comprasProveedor = useMemo(() => agruparMovs(filasPeriodo.filter((r) => r.clase === "ingreso"), (r) => r["Persona"] || "(sin proveedor)"), [filasPeriodo]); // eslint-disable-line react-hooks/exhaustive-deps
  const ajustes = useMemo(() => filasPeriodo.filter((r) => r.clase === "ajuste").sort((a, b) => (b["Fecha"] || "").localeCompare(a["Fecha"] || "")), [filasPeriodo]);

  // ---------- Detalle de movimientos (todas las filas filtradas, con apertura y cierre) ----------
  const filasDetalle = useMemo(() => filasBase.filter((r) =>
    (campania === "Todos" || r["Campaña"] === campania)
    && (!desde || !r["Fecha"] || r["Fecha"] >= desde) && (!hasta || !r["Fecha"] || r["Fecha"] <= hasta)
    && (!buscarQ || ["Articulo", "familia", "Persona", "Concepto", "Comp.", "Numero", "Tipo mov.", "Dep.Contra", "Descrip. OTA"].some((k) => String(r[k] || "").toLowerCase().includes(buscarQ)))
  ), [filasBase, campania, desde, hasta, buscarQ]);
  const sorted = useMemo(() => {
    const arr = [...filasDetalle];
    const { key, dir } = sort;
    arr.sort((a, b) => {
      let va = a[key], vb = b[key];
      if (typeof va === "string" || typeof vb === "string") { va = String(va || "").toLowerCase(); vb = String(vb || "").toLowerCase(); }
      if (va < vb) return dir === "asc" ? -1 : 1;
      if (va > vb) return dir === "asc" ? 1 : -1;
      return a._i - b._i;
    });
    return arr;
  }, [filasDetalle, sort]);
  useEffect(() => { setPage(1); }, [tipo, admin, deposito, familia, campania, buscarQ, desde, hasta]);
  const totalPages = Math.max(1, Math.ceil(sorted.length / PAGE_SIZE));
  const pageRows = sorted.slice((page - 1) * PAGE_SIZE, page * PAGE_SIZE);
  const toggleSort = (key) => setSort((s) => (s.key === key ? { key, dir: s.dir === "asc" ? "desc" : "asc" } : { key, dir: "asc" }));

  // ---------- Control de datos (sobre todos los datos, sin filtros) ----------
  const avisos = useMemo(() => controlDatos(rows, calcularExistencias(rows)), [rows]);

  // ---------- Exportar a Excel ----------
  const exportarExistencias = useCallback(() => {
    const data = [];
    articulos.forEach((a) => a.deps.forEach((e) => data.push({
      Tipo: a.tipo, Familia: a.familia, Articulo: a.art, "Un.": a.un, Deposito: e.dep,
      ...Object.fromEntries(CLASES_SALDO.map((c) => [CLASES[c].label, Math.round((e.comp[c] || 0) * 100) / 100])),
      Saldo: Math.round(e.saldo * 100) / 100, "Últ. ingreso": fmtFecha(e.ultIngreso), "Últ. egreso": fmtFecha(e.ultEgreso),
    })));
    const ws = XLSX.utils.json_to_sheet(data);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Existencias");
    XLSX.writeFile(wb, `stock_existencias_${fechaRef || new Date().toISOString().slice(0, 10)}.xlsx`);
  }, [articulos, fechaRef]);
  const exportarMovimientos = useCallback(() => {
    const data = sorted.map((r) => {
      const o = {};
      COLS_STOCK.forEach((c) => { o[c] = r[c] === null ? "" : c === "Fecha" ? fmtFecha(r[c]) : r[c]; });
      return o;
    });
    const ws = XLSX.utils.json_to_sheet(data, { header: COLS_STOCK });
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Movimientos");
    XLSX.writeFile(wb, `stock_movimientos_${new Date().toISOString().slice(0, 10)}.xlsx`);
  }, [sorted]);

  // ---------- PDF ----------
  const filtrosTxt = () => {
    const f = [["Modo", vista === "existencias" ? "Existencias" : "Movimientos"]];
    if (tipo !== "Todos") f.push(["Tipo", tipo]);
    if (admin !== "Todos") f.push(["Admin", admin]);
    if (deposito !== "Todos") f.push(["Depósito", deposito]);
    if (familia !== "Todos") f.push(["Familia", familia]);
    if (buscar.trim()) f.push(["Búsqueda", `"${buscar.trim()}"`]);
    if (vista === "existencias") { f.push(["Stock al", fmtFecha(fechaRef)]); if (!soloStock) f.push(["Artículos", "también con saldo cero"]); }
    else {
      if (campania !== "Todos") f.push(["Campaña", campania]);
      if (desde || hasta) f.push(["Período", `${desde ? fmtFecha(desde) : "inicio"} – ${hasta ? fmtFecha(hasta) : fmtFecha(fechaMax)}`]);
    }
    return f;
  };
  const exportarPDF = async (modo, opciones = {}) => {
    const sangria = (t, n = 6) => ({ content: t, styles: { cellPadding: { top: 1.4, bottom: 1.4, left: n, right: 1.4 } } });
    const rojo = (v) => (v < -0.005 ? { textColor: [161, 70, 47] } : {});
    const tExist = {
      titulo: "Existencias por artículo", nota: `Stock al ${fmtFecha(fechaRef)}. ${opciones.depositos ? "Debajo de cada artículo, su saldo en cada depósito y cómo se compone." : "Depósitos = depósitos con saldo distinto de cero."}`,
      head: ["Familia / Artículo", "Un.", "Depósitos / composición", "Saldo", "Últ. ingreso", "Últ. egreso", "Cobertura"],
      align: [null, null, null, "right", null, null, "right"],
      body: (() => {
        const out = [];
        let fam = null;
        articulos.forEach((a) => {
          if (a.familia !== fam) { fam = a.familia; out.push(filaGrupo(fam, 7)); }
          out.push([sangria(a.art), a.un, opciones.depositos ? "" : a.deps.map((e) => e.dep).join(", "),
            { content: fmtQ(a.total), styles: { fontStyle: "bold", ...rojo(a.total) } }, fmtFecha(a.ultIngreso) || "-", fmtFecha(a.ultEgreso) || "-",
            a.cobertura !== null ? `${fmtNum(a.cobertura)} días` : "-"]);
          if (opciones.depositos) a.deps.forEach((e) => out.push([
            sangria(e.dep, 12), "", CLASES_SALDO.filter((c) => Math.abs(e.comp[c] || 0) > 0.005).map((c) => `${CLASES[c].label} ${fmtSigno(e.comp[c])}`).join(" · "),
            { content: fmtQ(e.saldo), styles: rojo(e.saldo) }, fmtFecha(e.ultIngreso) || "-", fmtFecha(e.ultEgreso) || "-", e.cobertura !== null ? `${fmtNum(e.cobertura)} días` : "-",
          ]));
        });
        return out;
      })(),
    };
    const tResumenArt = {
      titulo: "Movimientos por artículo", nota: `${desde || hasta ? `Período ${desde ? fmtFecha(desde) : "inicio"} – ${hasta ? fmtFecha(hasta) : fmtFecha(fechaMax)}` : "Todo el período"}. Saldo inicial = apertura y movimientos anteriores al período. El cierre no suma.`,
      head: ["Artículo", "Un.", "Saldo inicial", "Ingresos", "Consumos", "Gastos int.", "Ajustes", "Traslados", "Saldo final"],
      align: [null, null, "right", "right", "right", "right", "right", "right", "right"],
      body: (() => {
        const out = [];
        let fam = null;
        resumenArt.forEach((e) => {
          if (e.familia !== fam) { fam = e.familia; out.push(filaGrupo(fam, 9)); }
          out.push([sangria(e.art), e.un, fmtQ(e.inicial), fmtQ(e.ingresos), fmtQ(e.consumos), fmtQ(e.gastos), fmtSigno(e.ajustes), fmtSigno(e.traslados),
            { content: fmtQ(e.final), styles: { fontStyle: "bold", ...rojo(e.final) } }]);
        });
        return out;
      })(),
    };
    const tAvisos = avisos.length ? [{
      titulo: "Control de datos", head: ["Aviso", "Detalle"], align: [null, null],
      body: avisos.map((a) => [a.titulo, [a.detalle, ...a.items.slice(0, 12), a.items.length > 12 ? `y ${a.items.length - 12} más` : ""].filter(Boolean).join("\n")]),
    }] : [];
    await generarPDF({
      modo, titulo: `Stock de Insumos · ${vista === "existencias" ? "Existencias" : "Movimientos"}`, cliente: clienteNombre || slug,
      filtros: filtrosTxt(), root: pdfRootRef.current, archivo: "Stock", encabezado: meta?.encabezado,
      modoLabel: modo === "completo" ? `Completo${opciones.depositos ? " con depósitos" : ""}` : undefined,
      tablas: vista === "existencias" ? [tExist, tResumenArt, ...tAvisos] : [tResumenArt, tExist, ...tAvisos],
    });
  };

  const hayFiltros = tipo !== "Todos" || admin !== "Todos" || deposito !== "Todos" || familia !== "Todos" || campania !== "Todos" || buscar !== "" || desde !== "" || hasta !== "";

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

  const selectorModo = (
    <div style={{ display: "inline-flex", border: "1px solid var(--ink)", borderRadius: 6, overflow: "hidden" }}>
      {[["existencias", "Existencias"], ["movimientos", "Movimientos"]].map(([k, l]) => (
        <button key={k} onClick={() => setVista(k)}
          style={{ border: "none", padding: "6px 16px", fontSize: 13, fontWeight: 600, cursor: "pointer", font: "inherit", background: vista === k ? "var(--ink)" : "transparent", color: vista === k ? "var(--paper)" : "var(--ink)" }}>
          {l}
        </button>
      ))}
    </div>
  );

  const tarjetaAvisos = avisos.length > 0 && (
    <div data-pdf="pantalla" className="agri-card" style={{ padding: 0, marginBottom: 18, borderColor: avisos.some((a) => a.grave) ? "var(--rust)" : undefined }}>
      <button onClick={() => setAvisosAbiertos((v) => !v)} style={{ width: "100%", border: "none", background: "transparent", padding: "12px 16px", display: "flex", justifyContent: "space-between", alignItems: "center", cursor: "pointer", font: "inherit", textAlign: "left" }}>
        <span style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 13, color: "var(--ink)" }}>
          <AlertCircle size={15} color={avisos.some((a) => a.grave) ? "var(--rust)" : "var(--gold)"} />
          <span><strong>Control de datos:</strong> {avisos.map((a) => a.titulo).join(" · ")}</span>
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
                <ul style={{ margin: 0, paddingLeft: 18, fontSize: 12, maxHeight: 220, overflowY: "auto" }}>
                  {a.items.slice(0, 200).map((t, i) => <li key={i}>{t}</li>)}
                  {a.items.length > 200 && <li style={{ color: "var(--ink-soft)" }}>y {a.items.length - 200} más</li>}
                </ul>
              )}
            </div>
          ))}
        </div>
      )}
    </div>
  );

  // =========================================================================
  // Modo Existencias
  // =========================================================================
  const vistaExistencias = (
    <>
      <div data-pdf="resumen" style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(160px,1fr))", gap: 12, marginBottom: 20 }}>
        <Kpi label="Depósitos con stock" valor={fmtNum(kpisExist.depositos)} />
        <Kpi label="Artículos con stock" valor={fmtNum(kpisExist.articulos)} />
        <Kpi label="Saldos negativos" valor={fmtNum(kpisExist.negativos)} color={kpisExist.negativos ? "var(--rust)" : undefined} sub={kpisExist.negativos ? "artículo y depósito; ver Control de datos" : undefined} />
        <Kpi label="Último movimiento" valor={kpisExist.ultimo ? fmtFecha(kpisExist.ultimo) : "—"} />
      </div>

      <div data-pdf="pantalla" className="agri-card" style={{ padding: 0, overflow: "hidden", marginBottom: 14 }}>
        <div style={{ padding: "12px 16px", borderBottom: "1px solid var(--line)" }}>
          <Titulo derecha={<>
            <span>{fmtNum(articulos.length)} artículos · stock al {fmtFecha(fechaRef)} · tocá un artículo para ver su composición</span>
            <span data-pdf-ignore style={{ display: "inline-flex", gap: 8, alignItems: "center" }}>
              <label style={{ display: "inline-flex", alignItems: "center", gap: 4, cursor: "pointer" }}>
                <input type="checkbox" checked={!soloStock} onChange={(e) => setSoloStock(!e.target.checked)} /> incluir saldo cero
              </label>
              <button className="agri-btn agri-btn-outline" onClick={exportarExistencias}><Download size={13} /> Exportar</button>
            </span>
          </>}>Artículos por depósito</Titulo>
        </div>
        <div style={{ overflowX: "auto", maxHeight: 640, overflowY: "auto" }}>
          <table style={{ width: "100%", borderCollapse: "collapse", minWidth: 640 + (conColumnas ? depsConStock.length * 110 : 0) }}>
            <thead>
              <tr>
                <th className="agri-th" style={{ ...thS, width: 22 }} />
                <th className="agri-th" style={thS}>Artículo</th>
                {conColumnas
                  ? depsConStock.map((d) => <th key={d} className="agri-th" style={{ ...thS, textAlign: "right" }}>{d}</th>)
                  : <><th className="agri-th" style={thS}>Depósitos</th><th className="agri-th" style={{ ...thS, textAlign: "right" }}>Últ. egreso</th></>}
                <th className="agri-th" style={{ ...thS, textAlign: "right" }}>Saldo</th>
                <th className="agri-th" style={{ ...thS, textAlign: "right" }}>Cobertura</th>
              </tr>
            </thead>
            <tbody>
              {articulos.map((a, i) => {
                const ab = !!abiertos[a.artKey];
                return (
                  <React.Fragment key={a.artKey}>
                    {(i === 0 || articulos[i - 1].familia !== a.familia) && (
                      <tr style={{ background: "rgba(75,107,58,0.10)" }}>
                        <td colSpan={nCols} className="agri-td" style={{ fontSize: 11, fontWeight: 700, padding: "6px 10px", textTransform: "uppercase", letterSpacing: "0.02em" }}>
                          {a.familia}
                          <span style={{ fontWeight: 400, color: "var(--ink-soft)", textTransform: "none", marginLeft: 6 }}>
                            {(() => { const n = articulos.filter((x) => x.familia === a.familia).length; return `${n} ${n === 1 ? "artículo" : "artículos"}`; })()}
                          </span>
                        </td>
                      </tr>
                    )}
                    <tr className="agri-tr" onClick={() => toggleArt(a.artKey)} style={{ cursor: "pointer", background: ab ? "rgba(184,132,46,0.12)" : undefined }}>
                      <td className="agri-td" style={{ color: "var(--ink-soft)", padding: "8px 4px 8px 10px" }}>{ab ? <ChevronDown size={14} /> : <ChevronRight size={14} />}</td>
                      <td className="agri-td" style={{ fontSize: 12 }}>{a.art} <span style={{ color: "var(--ink-soft)", fontSize: 11 }}>{a.un}</span></td>
                      {conColumnas ? depsConStock.map((d) => {
                        const e = a.deps.find((x) => x.dep === d);
                        return <td key={d} className="agri-td" style={{ ...tdR, fontSize: 12, color: !e ? "var(--line)" : colorCant(e.saldo) }}>{e ? fmtQ(e.saldo) : "·"}</td>;
                      }) : (<>
                        <td className="agri-td" style={{ fontSize: 11, color: "var(--ink-soft)", maxWidth: 380 }}>
                          {a.deps.slice(0, 3).map((e, j) => <span key={e.dep} style={{ color: colorCant(e.saldo) }}>{j > 0 ? " · " : ""}{e.dep} {fmtQ(e.saldo)}</span>)}
                          {a.deps.length > 3 && <span> · y {a.deps.length - 3} más</span>}
                        </td>
                        <td className="agri-td" style={{ ...tdR, fontSize: 11, color: "var(--ink-soft)" }}>{a.ultEgreso ? fmtFecha(a.ultEgreso) : "—"}</td>
                      </>)}
                      <td className="agri-td" style={{ ...tdR, fontWeight: 700, color: colorCant(a.total) }}>{fmtCant(a.total, a.un)}{a.negativos > 0 && a.total >= 0 && <span title={`${a.negativos} depósitos en negativo`} style={{ color: "var(--rust)" }}> *</span>}</td>
                      <td className="agri-td" style={{ ...tdR, fontSize: 11, color: a.cobertura !== null && a.cobertura < 15 ? "var(--rust)" : "var(--ink-soft)" }}>{a.cobertura !== null ? `${fmtNum(a.cobertura)} días` : "—"}</td>
                    </tr>
                    {ab && <DetalleArticulo art={a} filas={filasPorArt.get(a.artKey) || []} colSpan={nCols} />}
                  </React.Fragment>
                );
              })}
              {articulos.length === 0 && <tr><td colSpan={nCols} className="agri-td" style={{ textAlign: "center", padding: 30, color: "var(--ink-soft)" }}>Ningún artículo con stock para los filtros aplicados.</td></tr>}
            </tbody>
          </table>
        </div>
      </div>
    </>
  );

  // =========================================================================
  // Modo Movimientos
  // =========================================================================
  const kpiMov = (c, label, color) => (
    <Kpi label={label} color={color} valor={fmtNum(kpisMov[c].n)} sub={`movimientos${kpisMov[c].porUnidad.size ? ` · ${fmtUnidades(kpisMov[c].porUnidad, "")}` : ""}`} />
  );
  const tablaGrupoMovs = (lst, titulo, nota, colNombre) => (
    <div data-pdf="pantalla" className="agri-card" style={{ padding: 0, overflow: "hidden" }}>
      <div style={{ padding: "12px 16px 10px" }}><Titulo derecha={nota}>{titulo}</Titulo></div>
      <div style={{ overflowX: "auto", maxHeight: 360, overflowY: "auto" }}>
        <table style={{ width: "100%", borderCollapse: "collapse", minWidth: 520 }}>
          <thead>
            <tr>
              {[colNombre, "Comprob.", "Artículos", "Cantidad", "Última"].map((h, i) => (
                <th key={h} className="agri-th" style={{ ...thS, textAlign: i === 0 || h === "Última" ? "left" : "right" }}>{h}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {lst.map((g) => (
              <tr key={g.nombre} className="agri-tr">
                <td className="agri-td" style={{ fontSize: 12, minWidth: 190 }}>{g.nombre}</td>
                <td className="agri-td" style={tdR}>{fmtNum(g.comps.size)}</td>
                <td className="agri-td" style={tdR}>{fmtNum(g.arts.size)}</td>
                <td className="agri-td" style={{ ...tdR, fontSize: 12 }}>{fmtUnidades(g.porUnidad)}</td>
                <td className="agri-td" style={{ whiteSpace: "nowrap", fontSize: 12 }}>{fmtFecha(g.ultima)}</td>
              </tr>
            ))}
            {lst.length === 0 && <tr><td colSpan={5} className="agri-td" style={{ textAlign: "center", padding: 24, color: "var(--ink-soft)" }}>Sin movimientos en el período.</td></tr>}
          </tbody>
        </table>
      </div>
    </div>
  );

  const vistaMovimientos = (
    <>
      <div data-pdf="resumen" style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(170px,1fr))", gap: 12, marginBottom: 20 }}>
        {kpiMov("ingreso", "Ingresos", "var(--green)")}
        {kpiMov("consumo", "Consumos en campo", "var(--rust)")}
        {kpiMov("gasto", "Gastos internos", "var(--rust)")}
        {kpiMov("traslado", "Traslados")}
        {kpisMov.ajuste.n > 0 && kpiMov("ajuste", "Ajustes")}
        <Kpi label="Proveedores" valor={fmtNum(kpisMov.proveedores)} sub={`${fmtNum(kpisMov.ingreso.comps)} comprobantes de ingreso`} />
      </div>

      <div data-pdf="pantalla" className="agri-card" style={{ padding: 0, overflow: "hidden", marginBottom: 14 }}>
        <div style={{ padding: "12px 16px", borderBottom: "1px solid var(--line)" }}>
          <Titulo derecha={`${fmtNum(resumenArt.length)} artículos · saldo inicial = apertura${desde ? ` y movimientos antes del ${fmtFecha(desde)}` : ""} · el cierre no suma`}>Movimientos por artículo</Titulo>
        </div>
        <div style={{ overflowX: "auto", maxHeight: 560, overflowY: "auto" }}>
          <table style={{ width: "100%", borderCollapse: "collapse", minWidth: 900 }}>
            <thead>
              <tr>
                {["Familia / Artículo", "Un.", "Saldo inicial", "Ingresos", "Consumos", "Gastos int.", "Ajustes", "Traslados", "Saldo final"].map((h, i) => (
                  <th key={h} className="agri-th" style={{ ...thS, textAlign: i < 2 ? "left" : "right" }}>{h}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {resumenArt.map((e, i) => (
                <React.Fragment key={e.key}>
                  {(i === 0 || resumenArt[i - 1].familia !== e.familia) && (
                    <tr style={{ background: "rgba(75,107,58,0.10)" }}>
                      <td colSpan={9} className="agri-td" style={{ fontSize: 11, fontWeight: 700, padding: "6px 10px", textTransform: "uppercase" }}>{e.familia}</td>
                    </tr>
                  )}
                  <tr className="agri-tr">
                    <td className="agri-td" style={{ paddingLeft: 24, fontSize: 12 }}>{e.art}</td>
                    <td className="agri-td" style={{ fontSize: 11, color: "var(--ink-soft)" }}>{e.un}</td>
                    <td className="agri-td" style={{ ...tdR, color: e.inicial ? colorCant(e.inicial) : "var(--ink-soft)" }}>{e.inicial ? fmtQ(e.inicial) : "—"}</td>
                    <td className="agri-td" style={{ ...tdR, color: e.ingresos ? "var(--green)" : "var(--ink-soft)" }}>{e.ingresos ? fmtQ(e.ingresos) : "—"}</td>
                    <td className="agri-td" style={{ ...tdR, color: e.consumos ? "var(--rust)" : "var(--ink-soft)" }}>{e.consumos ? fmtQ(e.consumos) : "—"}</td>
                    <td className="agri-td" style={{ ...tdR, color: e.gastos ? "var(--rust)" : "var(--ink-soft)" }}>{e.gastos ? fmtQ(e.gastos) : "—"}</td>
                    <td className="agri-td" style={{ ...tdR, color: e.ajustes ? "var(--gold)" : "var(--ink-soft)" }}>{fmtSigno(e.ajustes)}</td>
                    <td className="agri-td" style={{ ...tdR, color: "var(--ink-soft)" }}>{fmtSigno(e.traslados)}</td>
                    <td className="agri-td" style={{ ...tdR, fontWeight: 700, color: colorCant(e.final) }}>{fmtQ(e.final)}</td>
                  </tr>
                </React.Fragment>
              ))}
              {resumenArt.length === 0 && <tr><td colSpan={9} className="agri-td" style={{ textAlign: "center", padding: 30, color: "var(--ink-soft)" }}>Ningún artículo coincide con los filtros.</td></tr>}
            </tbody>
          </table>
        </div>
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(460px,1fr))", gap: 14, marginBottom: 14 }}>
        {tablaGrupoMovs(consumosConcepto, "Consumos y gastos por concepto", "lote y labor, o máquina", "Concepto")}
        {tablaGrupoMovs(comprasProveedor, "Ingresos por proveedor", "compras y otros ingresos", "Proveedor")}
      </div>

      {ajustes.length > 0 && (
        <div data-pdf="pantalla" className="agri-card" style={{ padding: 0, overflow: "hidden", marginBottom: 14 }}>
          <div style={{ padding: "12px 16px 10px" }}><Titulo derecha={`${fmtNum(ajustes.length)} ajustes`}>Ajustes de stock</Titulo></div>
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

  // Detalle de movimientos (en los dos modos), colapsable y paginado
  const COLS_DETALLE = [["Fecha", "Fecha"], ["Tipo mov.", "Tipo mov."], ["Numero", "Comprob."], ["Campaña", "Campaña"], ["Articulo", "Artículo"], ["Deposito", "Depósito"], ["Concepto", "Concepto / OTA"], ["Persona", "Persona"], ["cant", "Cantidad"]];
  const tablaDetalle = (
    <div data-pdf="pantalla" className="agri-card" style={{ padding: 0, overflow: "hidden" }}>
      <div style={{ padding: "12px 16px", borderBottom: showDetalle ? "1px solid var(--line)" : "none", display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 8 }}>
        <div className="agri-serif" style={{ fontSize: 15, fontWeight: 600 }}>Detalle de movimientos</div>
        <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
          <span style={{ fontSize: 12, color: "var(--ink-soft)" }}>{fmtNum(sorted.length)} registros</span>
          <span data-pdf-ignore style={{ display: "contents" }}>
            <button className="agri-btn agri-btn-outline" onClick={exportarMovimientos}><Download size={13} /> Exportar</button>
            <button className="agri-btn agri-btn-outline" onClick={() => setShowDetalle((v) => !v)}>{showDetalle ? <ChevronUp size={14} /> : <ChevronDown size={14} />}</button>
          </span>
        </div>
      </div>
      {showDetalle && (<>
        <div style={{ overflowX: "auto" }}>
          <table style={{ width: "100%", borderCollapse: "collapse", minWidth: 1080 }}>
            <thead>
              <tr>
                {COLS_DETALLE.map(([k, l]) => (
                  <th key={k} className="agri-th" onClick={() => toggleSort(k)} style={{ textAlign: k === "cant" ? "right" : "left" }}>
                    <span style={{ display: "inline-flex", alignItems: "center", gap: 3 }}>{l} {sort.key === k && <ArrowUpDown size={11} />}</span>
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {pageRows.map((r) => (
                <tr key={r._i} className="agri-tr" style={{ opacity: r.clase === "cierre" ? 0.6 : 1 }}>
                  <td className="agri-td" style={{ whiteSpace: "nowrap" }}>{fmtFecha(r["Fecha"])}</td>
                  <td className="agri-td" style={{ fontSize: 11 }}>{r["Tipo mov."]}{r.clase === "cierre" && <span style={{ color: "var(--ink-soft)" }}> (no suma)</span>}</td>
                  <td className="agri-td" style={{ fontSize: 11, whiteSpace: "nowrap" }}>{[r["Comp."], r["Suc"], r["Numero"]].filter(Boolean).join(" ")}</td>
                  <td className="agri-td" style={{ fontSize: 11 }}>{r["Campaña"]}</td>
                  <td className="agri-td" style={{ fontSize: 12 }}>{r["Articulo"]}<div style={{ fontSize: 10, color: "var(--ink-soft)" }}>{r.familia}</div></td>
                  <td className="agri-td" style={{ fontSize: 11 }}>{r["Deposito"]}{r["Dep.Contra"] && <div style={{ fontSize: 10, color: "var(--ink-soft)" }}>{r.cant > 0 ? "desde" : "hacia"} {r["Dep.Contra"]}</div>}</td>
                  <td className="agri-td" style={{ fontSize: 11 }}>{r["Concepto"]}{r["Descrip. OTA"] && <div style={{ fontSize: 10, color: "var(--gold)" }}>{r["Descrip. OTA"]}</div>}</td>
                  <td className="agri-td" style={{ fontSize: 11 }}>{r["Persona"]}</td>
                  <td className="agri-td" style={{ ...tdR, fontWeight: 600, color: r.cant < 0 ? "var(--rust)" : "var(--green)" }}>{r.cant > 0 ? "+" : ""}{fmtCant(r.cant, r["Un."])}</td>
                </tr>
              ))}
              {pageRows.length === 0 && <tr><td colSpan={COLS_DETALLE.length} className="agri-td" style={{ textAlign: "center", padding: 30, color: "var(--ink-soft)" }}>Ningún movimiento coincide con los filtros.</td></tr>}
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
  const nFiltrosMovil = [deposito, familia, admin, campania].filter((v) => v !== "Todos").length + (buscar.trim() ? 1 : 0) + (desde ? 1 : 0) + (hasta ? 1 : 0);
  const familiasMovil = useMemo(() => {
    const m = new Map();
    articulos.forEach((a) => { if (!m.has(a.familia)) m.set(a.familia, []); m.get(a.familia).push(a); });
    return Array.from(m.entries());
  }, [articulos]);
  const vistaMovil = (
    <div className="mv">
      <MCabecera meta={meta} modosPdf={modosPdfMovil(MODOS_PDF_STOCK)} onPdf={pdfMovil.pedir}
        nota={vista === "existencias" ? `stock al ${fmtFecha(fechaRef)}` : undefined}
        filtrosActivos={nFiltrosMovil} filtrosAbiertos={filtrosMovil} onFiltros={() => setFiltrosMovil((v) => !v)} />
      <MPanelFiltros abierto={filtrosMovil} onCerrar={() => setFiltrosMovil(false)} hayFiltros={nFiltrosMovil > 0}
        onLimpiar={() => { setDeposito("Todos"); setFamilia("Todos"); setAdmin("Todos"); setCampania("Todos"); setBuscar(""); setDesde(""); setHasta(""); }}>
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
        {vista === "movimientos" && campanias.length > 1 && (
          <MCampoFiltro label="Campaña">
            <select className="agri-select" value={campania} onChange={(e) => setCampania(e.target.value)}>
              <option value="Todos">Todas las campañas</option>
              {campanias.map((c) => <option key={c} value={c}>{c}</option>)}
            </select>
          </MCampoFiltro>
        )}
        {vista === "movimientos" && (
          <MCampoFiltro label="Desde"><input className="agri-input" type="date" value={desde} min={fechaMin} max={hasta || fechaMax} onChange={(e) => setDesde(e.target.value)} /></MCampoFiltro>
        )}
        <MCampoFiltro label={vista === "existencias" ? "Stock al" : "Hasta"}><input className="agri-input" type="date" value={hasta} min={desde || fechaMin} max={fechaMax} onChange={(e) => setHasta(e.target.value)} /></MCampoFiltro>
        <MCampoFiltro label="Buscar" ancho>
          <input className="agri-input" placeholder="Artículo, familia…" value={buscar} onChange={(e) => setBuscar(e.target.value)} />
        </MCampoFiltro>
      </MPanelFiltros>
      <MSegmento opciones={[["existencias", "Existencias"], ["movimientos", "Movimientos"]]} valor={vista} onChange={setVista} />
      {tipos.length > 1 && <MChips valor={tipo} onChange={setTipo} opciones={[["Todos", "Todos"], ...tipos.map((t) => [t, t])]} />}
      {vista === "existencias" ? (<>
        <MKpis>
          <MKpi label="Artículos con stock" valor={fmtNum(kpisExist.articulos)} sub={`${fmtNum(kpisExist.depositos)} depósitos`} />
          <MKpi label="Saldos negativos" valor={fmtNum(kpisExist.negativos)} />
        </MKpis>
        <MTarjeta titulo="Artículos por depósito" sub="Tocá una familia, después un artículo para ver su stock en cada depósito.">
          <MLista vacio="Sin stock" items={familiasMovil.map(([f, arts]) => ({
            key: f, titulo: f, sub: `${arts.length} ${arts.length === 1 ? "artículo" : "artículos"}`, valor: "",
            contenido: () => (
              <MLista limite={15} textoMas="Ver todos los artículos" items={arts.map((a) => ({
                key: a.artKey, titulo: a.art, sub: `${a.deps.length} ${a.deps.length === 1 ? "depósito" : "depósitos"}`,
                valor: <span style={{ color: colorCant(a.total) }}>{fmtCant(a.total, a.un)}</span>,
                contenido: () => <MFilas filas={a.deps.map((e) => [e.dep, <span style={{ color: colorCant(e.saldo) }}>{fmtQ(e.saldo)}</span>,
                  CLASES_SALDO.filter((c) => Math.abs(e.comp[c] || 0) > 0.005).map((c) => `${CLASES[c].label} ${fmtSigno(e.comp[c])}`).join(" · ")])} />,
              }))} />
            ),
          }))} />
        </MTarjeta>
      </>) : (<>
        <MKpis>
          <MKpi label="Ingresos" valor={fmtNum(kpisMov.ingreso.n)} sub={fmtUnidades(kpisMov.ingreso.porUnidad, "")} />
          <MKpi label="Consumos en campo" valor={fmtNum(kpisMov.consumo.n)} sub={fmtUnidades(kpisMov.consumo.porUnidad, "")} />
        </MKpis>
        <MTarjeta titulo="Movimientos por artículo" sub="Saldo final; tocá un artículo para ver el detalle.">
          <MLista limite={20} textoMas="Ver todos los artículos" items={resumenArt.map((e) => ({
            key: e.key, titulo: e.art, sub: e.familia,
            valor: <span style={{ color: colorCant(e.final) }}>{fmtCant(e.final, e.un)}</span>,
            contenido: () => <MFilas filas={[["Saldo inicial", fmtQ(e.inicial)], ["Ingresos", fmtQ(e.ingresos)], ["Consumos en campo", fmtQ(e.consumos)], ["Gastos internos", fmtQ(e.gastos)], ["Ajustes", fmtSigno(e.ajustes)], ["Traslados", fmtSigno(e.traslados)]]} />,
          }))} />
        </MTarjeta>
      </>)}
      <MVerCompleto detalle="Composición de cada artículo por depósito, sus movimientos y destinos, proveedores, ajustes, detalle de movimientos y control de datos." />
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
            <div style={{ fontSize: 16, fontWeight: 700 }}>{parsing ? "Leyendo…" : "Arrastrá el JSON de Stock"}</div>
            <div style={{ fontSize: 13, color: "var(--ink-soft)", maxWidth: 420 }}>Movimientos de stock que genera Gorrión: una fila por artículo y depósito.</div>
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
                  placeholder={vista === "existencias" ? "Buscar artículo o familia…" : "Buscar artículo, proveedor, concepto, OTA…"} />
              </div>
              {admins.length > 1 && (
                <select className="agri-select" value={admin} onChange={(e) => setAdmin(e.target.value)}>
                  <option value="Todos">Todas las admins</option>
                  {admins.map((a) => <option key={a} value={a}>{a}</option>)}
                </select>
              )}
              <select className="agri-select" value={deposito} onChange={(e) => setDeposito(e.target.value)}>
                <option value="Todos">Todos los depósitos</option>
                {depositos.map((d) => <option key={d} value={d}>{d}</option>)}
              </select>
              <select className="agri-select" value={familia} onChange={(e) => setFamilia(e.target.value)}>
                <option value="Todos">Todas las familias</option>
                {familias.map((f) => <option key={f} value={f}>{f}</option>)}
              </select>
              {vista === "movimientos" && campanias.length > 1 && (
                <select className="agri-select" value={campania} onChange={(e) => setCampania(e.target.value)}>
                  <option value="Todos">Todas las campañas</option>
                  {campanias.map((c) => <option key={c} value={c}>{c}</option>)}
                </select>
              )}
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
