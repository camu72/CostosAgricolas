import React, { useState, useMemo, useCallback, useRef, useEffect } from "react";
import * as XLSX from "xlsx";
import {
  BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer, LabelList,
} from "recharts";
import {
  Upload, RefreshCw, FileSpreadsheet, AlertCircle, Trash2, ChevronDown, ChevronUp, ChevronRight,
  Download, Cloud, CloudOff, LogOut,
} from "lucide-react";
import { ref as dbRef, onValue, set as dbSet } from "firebase/database";
import { PdfMenu, generarPDF, filaGrupo, filaTotal, MODOS_PDF } from "./pdfExport.jsx";
import { leerFilasArchivo, validarColumnas, leerEncabezado, ACCEPT_ARCHIVOS } from "./lectorArchivo.js";
import { useModoMovil, usePdfMovil, LienzoPdf, modosPdfMovil, MCabecera, MChips, MKpis, MKpi, MTarjeta, MBarras, MLista, MFilas, MPanelFiltros, MCampoFiltro, MVerCompleto } from "./movil.jsx";

// ---------------------------------------------------------------------------
// Lluvias: registros de pluviómetros (prueba, 28/12/2026, con el Excel "Lluvias.xlsx" del usuario).
// Una fila por lectura: Fecha, Pluviometro, Ubicación, Milim. Una lectura con 0 mm = se leyó y no llovió.
// Se guarda en clientes/<slug>/lluvias, como los demás tableros (JSON o Excel, primera hoja).
// Cálculos:
//   - acumulado de un pluviómetro = suma de sus milímetros en el período elegido;
//   - lluvia de una ubicación = promedio de sus pluviómetros con lecturas (en el mes, o en el período);
//   - fecha de referencia = la última lectura de todos los datos: desde ahí se cuentan los días sin
//     lluvia y los días sin datos de cada pluviómetro.
// ---------------------------------------------------------------------------
export const NODO_LLUVIAS = "lluvias";
const STORAGE_KEY = "lluvias-gorrion-v1";
const COLS = ["Fecha", "Pluviometro", "Ubicación", "Milim."];
const REQUERIDAS = ["Fecha", "Pluviometro", "Milim."];
const AZUL = "#3F7F9E";
const DIAS_SIN_DATOS_AVISO = 15;

const normKey = (k) => String(k || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[\s.]/g, "").toLowerCase();
const ALIAS = new Map([...COLS.map((c) => [normKey(c), c]), ["pluviometro", "Pluviometro"], ["ubicacion", "Ubicación"], ["mm", "Milim."], ["milimetros", "Milim."], ["milim", "Milim."]]);
const alinear = (o) => { const r = {}; Object.keys(o).forEach((k) => { r[ALIAS.get(normKey(k)) || k] = o[k]; }); return r; };

const str = (v) => (v === null || v === undefined ? "" : String(v).trim());
const num = (v) => {
  if (typeof v === "number") return isNaN(v) ? 0 : v;
  const n = parseFloat(String(v ?? "").replace(/\./g, "").replace(",", "."));
  return isNaN(n) ? 0 : n;
};
const toISODate = (v) => {
  let y, m, d;
  if (v instanceof Date && !isNaN(v)) { y = v.getUTCFullYear(); m = v.getUTCMonth() + 1; d = v.getUTCDate(); }
  else if (typeof v === "number" && v > 20000 && v < 80000) { const dt = new Date(Math.round((v - 25569) * 86400000)); y = dt.getUTCFullYear(); m = dt.getUTCMonth() + 1; d = dt.getUTCDate(); }
  else if (typeof v === "string" && v.trim()) {
    const t = v.trim(); let mm;
    if ((mm = t.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))) { y = +mm[1]; m = +mm[2]; d = +mm[3]; }
    else if ((mm = t.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/))) { y = +mm[3]; m = +mm[2]; d = +mm[1]; }
    else return "";
  } else return "";
  if (!(y >= 1901)) return "";
  return `${y}-${String(m).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
};
const normalizar = (o) => {
  const r = alinear(o);
  return { "Fecha": toISODate(r["Fecha"]), "Pluviometro": str(r["Pluviometro"]).toUpperCase(), "Ubicación": str(r["Ubicación"]).toUpperCase(), "Milim.": num(r["Milim."]) };
};
const filasDesdePayload = (p) => p.rows.map((arr) => { const o = {}; p.columns.forEach((c, i) => { o[c] = arr[i]; }); return normalizar(o); })
  .filter((r) => r["Fecha"] && r["Pluviometro"]);

const fmtNum = (n, d = 0) => new Intl.NumberFormat("es-AR", { maximumFractionDigits: d, minimumFractionDigits: d }).format(n || 0);
const fmtMm = (n) => `${fmtNum(n)} mm`;
const fmtDate = (iso) => { if (!iso) return ""; const [y, m, d] = iso.split("-"); return `${d}/${m}/${y}`; };
const fmtDateCorta = (iso) => { if (!iso) return ""; const [, m, d] = iso.split("-"); return `${d}/${m}`; };
const MESES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"];
const mesLabel = (ym) => { const [y, m] = ym.split("-"); return `${MESES[+m - 1]} ${y.slice(2)}`; };
const dias = (a, b) => Math.round((Date.parse(b) - Date.parse(a)) / 86400000);   // b - a, en días
const sinUbic = (u) => u || "(sin ubicación)";
const prom = (arr) => (arr.length ? arr.reduce((s, v) => s + v, 0) / arr.length : 0);

const TooltipMm = ({ active, payload, label }) => {
  if (!active || !payload || !payload.length) return null;
  const d = payload[0].payload;
  return (
    <div style={{ background: "#FCFAF2", border: "1px solid #DCD2B8", borderRadius: 6, padding: "8px 10px", fontSize: 12 }}>
      <div style={{ fontWeight: 600, marginBottom: 3 }}>{d.titulo || label}</div>
      <div>{fmtMm(payload[0].value)}</div>
      {d.nota && <div style={{ color: "var(--ink-soft)" }}>{d.nota}</div>}
    </div>
  );
};
const EtiquetaArriba = ({ x, y, width, value }) => (value ? (
  <text x={x + width / 2} y={y - 4} textAnchor="middle" fill="#2B2118" fontSize={10} fontWeight={600}>{fmtNum(value)}</text>
) : null);
const EtiquetaDerecha = ({ x, y, width, height, value }) => (value ? (
  <text x={x + width + 4} y={y + height / 2} dominantBaseline="middle" fill="#2B2118" fontSize={10} fontWeight={600}>{fmtNum(value)}</text>
) : null);

export default function DashboardLluvias({ slug, isAdmin, cloudDb, onLogout, clienteNombre }) {
  const pdfRootRef = useRef(null);
  const storageKey = `${STORAGE_KEY}-${slug}`;
  const cloudPath = `clientes/${slug}/${NODO_LLUVIAS}`;

  const [rows, setRows] = useState([]);
  const [meta, setMeta] = useState(null);
  const [bootLoading, setBootLoading] = useState(true);
  const [parsing, setParsing] = useState(false);
  const [error, setError] = useState("");
  const [dragOver, setDragOver] = useState(false);
  const [syncStatus, setSyncStatus] = useState(cloudDb ? "connecting" : "local");
  const fileInputRef = useRef(null);

  const [ubicacion, setUbicacion] = useState("Todas");
  const [pluvio, setPluvio] = useState("Todos");
  const [desde, setDesde] = useState("");
  const [hasta, setHasta] = useState("");
  const [abiertos, setAbiertos] = useState({});        // ubicación -> abierta (tabla Pluviómetros)
  const [pluvAbierto, setPluvAbierto] = useState(null); // pluviómetro con sus lecturas abiertas
  const [verMovs, setVerMovs] = useState(false);

  // ---------- Carga ----------
  useEffect(() => {
    let unsub = null;
    const aplicar = (payload) => {
      const r = filasDesdePayload(payload);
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

  const persist = useCallback(async (normalized, fileName, encabezado) => {
    const payload = { columns: COLS, rows: normalized.map((r) => COLS.map((c) => r[c] ?? "")), fileName, updatedAt: new Date().toISOString(), ...(encabezado ? { encabezado } : {}) };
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
      const alineadas = filas.map(alinear);
      validarColumnas(alineadas, REQUERIDAS);
      const normalized = alineadas.map(normalizar).filter((r) => r["Fecha"] && r["Pluviometro"]);
      if (!normalized.length) throw new Error("no hay filas con fecha y pluviómetro");
      setRows(normalized);
      setMeta({ fileName, updatedAt: new Date().toISOString(), rowCount: normalized.length, encabezado });
      setUbicacion("Todas"); setPluvio("Todos"); setDesde(""); setHasta("");
      try { await persist(normalized, fileName, encabezado); }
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

  // ---------- Listas y filtros ----------
  const ubicaciones = useMemo(() => Array.from(new Set(rows.map((r) => sinUbic(r["Ubicación"])))).sort(), [rows]);
  const pluvios = useMemo(() => Array.from(new Set(rows.filter((r) => ubicacion === "Todas" || sinUbic(r["Ubicación"]) === ubicacion).map((r) => r["Pluviometro"]))).sort(), [rows, ubicacion]);
  useEffect(() => { if (pluvio !== "Todos" && !pluvios.includes(pluvio)) setPluvio("Todos"); }, [pluvios]); // eslint-disable-line react-hooks/exhaustive-deps
  // Fecha de referencia: la última lectura de todos los datos (no depende de los filtros)
  const fechaRef = useMemo(() => rows.reduce((m, r) => (r["Fecha"] > m ? r["Fecha"] : m), ""), [rows]);

  const filtered = useMemo(() => rows.filter((r) => {
    if (ubicacion !== "Todas" && sinUbic(r["Ubicación"]) !== ubicacion) return false;
    if (pluvio !== "Todos" && r["Pluviometro"] !== pluvio) return false;
    if (desde && r["Fecha"] < desde) return false;
    if (hasta && r["Fecha"] > hasta) return false;
    return true;
  }), [rows, ubicacion, pluvio, desde, hasta]);

  // ---------- Pluviómetros (agrupados por ubicación) ----------
  const porPluvio = useMemo(() => {
    const m = new Map();
    filtered.forEach((r) => {
      const k = r["Pluviometro"];
      if (!m.has(k)) m.set(k, { pluvio: k, ubic: sinUbic(r["Ubicación"]), lecturas: [], mm: 0, diasLluvia: 0, ultLectura: "", ultLluvia: "", mmUlt: 0, max: 0, fMax: "" });
      const p = m.get(k);
      const mm = r["Milim."];
      p.lecturas.push(r); p.mm += mm;
      if (r["Fecha"] > p.ultLectura) p.ultLectura = r["Fecha"];
      if (mm > 0) {
        p.diasLluvia += 1;
        if (r["Fecha"] > p.ultLluvia) { p.ultLluvia = r["Fecha"]; p.mmUlt = mm; }
        else if (r["Fecha"] === p.ultLluvia) p.mmUlt += mm;
        if (mm > p.max) { p.max = mm; p.fMax = r["Fecha"]; }
      }
    });
    return Array.from(m.values()).map((p) => ({
      ...p,
      lecturas: p.lecturas.sort((a, b) => b["Fecha"].localeCompare(a["Fecha"])),
      diasSinLluvia: p.ultLluvia ? dias(p.ultLluvia, fechaRef) : null,
      diasSinDatos: dias(p.ultLectura, fechaRef),
    })).sort((a, b) => a.ubic.localeCompare(b.ubic) || a.pluvio.localeCompare(b.pluvio));
  }, [filtered, fechaRef]);

  const porUbic = useMemo(() => {
    const m = new Map();
    porPluvio.forEach((p) => { if (!m.has(p.ubic)) m.set(p.ubic, []); m.get(p.ubic).push(p); });
    return Array.from(m.entries()).map(([ubic, ps]) => ({
      ubic, pluvios: ps, mm: prom(ps.map((p) => p.mm)),
      lecturas: ps.reduce((s, p) => s + p.lecturas.length, 0),
      ultLluvia: ps.reduce((u, p) => (p.ultLluvia > u ? p.ultLluvia : u), ""),
      ultLectura: ps.reduce((u, p) => (p.ultLectura > u ? p.ultLectura : u), ""),
    }));
  }, [porPluvio]);

  // ---------- Meses (columnas de la planilla y gráfico) ----------
  const meses = useMemo(() => {
    const s = Array.from(new Set(filtered.map((r) => r["Fecha"].slice(0, 7)))).sort();
    if (!s.length) return [];
    const out = []; let [y, mo] = s[0].split("-").map(Number);
    const fin = s[s.length - 1];
    for (let ym = s[0]; ym <= fin; ) { out.push(ym); mo += 1; if (mo > 12) { mo = 1; y += 1; } ym = `${y}-${String(mo).padStart(2, "0")}`; }
    return out;
  }, [filtered]);
  // mm por pluviómetro y mes (null = sin lecturas ese mes)
  const mesPluvio = useMemo(() => {
    const m = new Map();
    filtered.forEach((r) => {
      const k = `${r["Pluviometro"]}|${r["Fecha"].slice(0, 7)}`;
      m.set(k, (m.get(k) || 0) + r["Milim."]);
    });
    return m;
  }, [filtered]);
  const mmMes = (pl, ym) => (mesPluvio.has(`${pl}|${ym}`) ? mesPluvio.get(`${pl}|${ym}`) : null);
  // Lluvia del mes: promedio de los pluviómetros con lecturas ese mes
  const lluviaMensual = useMemo(() => meses.map((ym) => {
    const vals = porPluvio.map((p) => mmMes(p.pluvio, ym)).filter((v) => v !== null);
    return { ym, label: mesLabel(ym), mm: Math.round(prom(vals)), nota: vals.length ? `promedio de ${vals.length} ${vals.length === 1 ? "pluviómetro" : "pluviómetros"}` : "sin lecturas" };
  }), [meses, porPluvio, mesPluvio]); // eslint-disable-line react-hooks/exhaustive-deps

  // Lluvias por fecha: promedio de los pluviómetros que leyeron ese día
  const lluviaDiaria = useMemo(() => {
    const m = new Map();
    filtered.forEach((r) => { if (!m.has(r["Fecha"])) m.set(r["Fecha"], []); m.get(r["Fecha"]).push(r["Milim."]); });
    return Array.from(m.entries()).sort((a, b) => a[0].localeCompare(b[0]))
      .map(([f, v]) => ({ f, label: fmtDateCorta(f), titulo: fmtDate(f), mm: Math.round(prom(v)), max: Math.max(...v), n: v.length, nota: `promedio de ${v.length} ${v.length === 1 ? "lectura" : "lecturas"} · máx. ${fmtNum(Math.max(...v))} mm` }))
      .filter((d) => d.max > 0);
  }, [filtered]);

  // ---------- KPIs ----------
  const kpis = useMemo(() => {
    const conLluvia = filtered.filter((r) => r["Milim."] > 0);
    const ultFecha = conLluvia.reduce((m, r) => (r["Fecha"] > m ? r["Fecha"] : m), "");
    const delDia = conLluvia.filter((r) => r["Fecha"] === ultFecha);
    const mayor = conLluvia.reduce((m, r) => (!m || r["Milim."] > m["Milim."] ? r : m), null);
    const acum = [...porPluvio].sort((a, b) => b.mm - a.mm);
    return {
      ultFecha, ultProm: prom(delDia.map((r) => r["Milim."])), ultN: delDia.length,
      mayor, diasConLluvia: new Set(conLluvia.map((r) => r["Fecha"])).size,
      acumMax: acum[0], acumMin: acum[acum.length - 1],
      sinDatos: porPluvio.filter((p) => p.diasSinDatos > DIAS_SIN_DATOS_AVISO).length,
    };
  }, [filtered, porPluvio]);
  const acumuladoPorPluvio = useMemo(() => [...porPluvio].sort((a, b) => b.mm - a.mm)
    .map((p) => ({ name: p.pluvio, mm: p.mm, titulo: `${p.pluvio} · ${p.ubic}`, nota: `${p.lecturas.length} lecturas · última ${fmtDate(p.ultLectura)}` })), [porPluvio]);

  // ---------- Exportar y PDF ----------
  const exportar = () => {
    const wb = XLSX.utils.book_new();
    const det = [...filtered].sort((a, b) => a["Fecha"].localeCompare(b["Fecha"]) || a["Pluviometro"].localeCompare(b["Pluviometro"]))
      .map((r) => ({ Fecha: fmtDate(r["Fecha"]), Pluviometro: r["Pluviometro"], "Ubicación": r["Ubicación"], "Milim.": r["Milim."] }));
    const res = porPluvio.map((p) => ({
      "Ubicación": p.ubic, Pluviometro: p.pluvio, Lecturas: p.lecturas.length, "Días con lluvia": p.diasLluvia, "Acumulado (mm)": p.mm,
      "Última lluvia": fmtDate(p.ultLluvia), "Mm última lluvia": p.mmUlt || "", "Días sin lluvia": p.diasSinLluvia ?? "",
      "Última lectura": fmtDate(p.ultLectura), "Días sin datos": p.diasSinDatos,
    }));
    const mes = porPluvio.map((p) => {
      const o = { "Ubicación": p.ubic, Pluviometro: p.pluvio };
      meses.forEach((ym) => { const v = mmMes(p.pluvio, ym); o[mesLabel(ym)] = v === null ? "" : v; });
      o.Total = p.mm; return o;
    });
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(res), "Pluviómetros");
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(mes), "Por mes");
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(det), "Lecturas");
    XLSX.writeFile(wb, `lluvias_${new Date().toISOString().slice(0, 10)}.xlsx`);
  };

  const exportarPDF = async (modo) => {
    const filtros = [];
    if (ubicacion !== "Todas") filtros.push(["Ubicación", ubicacion]);
    if (pluvio !== "Todos") filtros.push(["Pluviómetro", pluvio]);
    if (desde) filtros.push(["Desde", fmtDate(desde)]);
    if (hasta) filtros.push(["Hasta", fmtDate(hasta)]);
    const sangria = (t) => ({ content: t, styles: { cellPadding: { top: 1.4, bottom: 1.4, left: 6, right: 1.4 } } });
    await generarPDF({
      modo, titulo: "Lluvias", cliente: clienteNombre || slug, filtros, root: pdfRootRef.current, archivo: "Lluvias", encabezado: meta?.encabezado,
      tablas: [
        {
          titulo: "Pluviómetros", nota: `Acumulado del período. Días sin lluvia y sin datos, contados hasta ${fmtDate(fechaRef)} (última lectura de todos los datos). Ubicación: promedio de sus pluviómetros.`,
          head: ["Ubicación / Pluviómetro", "Lecturas", "Días c/lluvia", "Acumulado", "Última lluvia", "Días s/lluvia", "Última lectura", "Días s/datos"],
          align: [null, "right", "right", "right", "right", "right", "right", "right"],
          body: porUbic.flatMap((u) => [
            filaGrupo(u.ubic, 3, [fmtMm(u.mm), fmtDate(u.ultLluvia), "", fmtDate(u.ultLectura), ""]),
            ...u.pluvios.map((p) => [sangria(p.pluvio), fmtNum(p.lecturas.length), fmtNum(p.diasLluvia), { content: fmtMm(p.mm), styles: { fontStyle: "bold" } },
              p.ultLluvia ? `${fmtDate(p.ultLluvia)} · ${fmtNum(p.mmUlt)} mm` : "-", p.diasSinLluvia ?? "-", fmtDate(p.ultLectura), fmtNum(p.diasSinDatos)]),
          ]),
        },
        {
          titulo: "Lluvia por mes (mm)", nota: "Vacío: el pluviómetro no tiene lecturas ese mes.",
          head: ["Pluviómetro", ...meses.map(mesLabel), "Total"], align: [null, ...meses.map(() => "right"), "right"],
          body: [
            ...porUbic.flatMap((u) => [
              filaGrupo(u.ubic, meses.length + 2, []),
              ...u.pluvios.map((p) => [sangria(p.pluvio), ...meses.map((ym) => { const v = mmMes(p.pluvio, ym); return v === null ? "" : fmtNum(v); }), { content: fmtNum(p.mm), styles: { fontStyle: "bold" } }]),
            ]),
            filaTotal(["Promedio", ...lluviaMensual.map((m) => fmtNum(m.mm)), fmtNum(lluviaMensual.reduce((s, m) => s + m.mm, 0))]),
          ],
        },
      ],
    });
  };

  const hayFiltros = ubicacion !== "Todas" || pluvio !== "Todos" || desde || hasta;
  const limpiar = () => { setUbicacion("Todas"); setPluvio("Todos"); setDesde(""); setHasta(""); };

  // ---------- Sub-encabezado ----------
  const subHeader = (
    <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 8, marginBottom: 16 }}>
      <div className="agri-sub">
        {meta ? (
          <>Datos de <strong>{meta.fileName}</strong> · {fmtNum(meta.rowCount)} lecturas · actualizado {new Date(meta.updatedAt).toLocaleString("es-AR", { day: "2-digit", month: "2-digit", year: "numeric", hour: "2-digit", minute: "2-digit" })}</>
        ) : isAdmin ? "Cargá la planilla de lluvias para empezar" : "Todavía no hay datos de lluvias para este perfil."}
        {error && meta && <span style={{ color: "var(--rust)", marginLeft: 8 }}>· {error}</span>}
      </div>
      {cloudDb && (
        <div style={{ display: "inline-flex", alignItems: "center", gap: 5, fontSize: 11, fontWeight: 600, padding: "3px 9px", borderRadius: 999, background: syncStatus === "cloud" ? "rgba(75,107,58,0.12)" : syncStatus === "error" ? "rgba(161,70,47,0.12)" : "rgba(107,94,79,0.12)", color: syncStatus === "cloud" ? "var(--green)" : syncStatus === "error" ? "var(--rust)" : "var(--ink-soft)" }}>
          {syncStatus === "cloud" ? <><Cloud size={12} /> Sincronizado</> : syncStatus === "error" ? <><CloudOff size={12} /> Sin conexión</> : <><Cloud size={12} /> Conectando…</>}
        </div>
      )}
      <div style={{ display: "flex", gap: 8 }}>
        {meta && rows.length > 0 && <PdfMenu onExport={exportarPDF} modos={MODOS_PDF} />}
        {isAdmin && (<>
          <input ref={fileInputRef} type="file" accept={ACCEPT_ARCHIVOS} style={{ display: "none" }} onChange={(e) => { handleFile(e.target.files?.[0]); e.target.value = ""; }} />
          {meta && (<>
            <button className="agri-btn" disabled={parsing} onClick={() => fileInputRef.current?.click()}><RefreshCw size={14} /> {parsing ? "Procesando…" : "Actualizar datos"}</button>
            <button className="agri-btn agri-btn-outline" onClick={clearDataset}><Trash2 size={14} /></button>
          </>)}
          {onLogout && <button className="agri-btn agri-btn-outline" onClick={onLogout} title="Cerrar sesión"><LogOut size={14} /></button>}
        </>)}
      </div>
    </div>
  );

  const celdaDias = (n, aviso) => (n === null || n === undefined ? <span style={{ color: "var(--ink-soft)" }}>—</span>
    : <span style={{ color: aviso && n > DIAS_SIN_DATOS_AVISO ? "var(--rust)" : undefined, fontWeight: aviso && n > DIAS_SIN_DATOS_AVISO ? 600 : undefined }}>{fmtNum(n)}</span>);

  // ---------- Vista celular ----------
  const modoMovil = useModoMovil();
  const pdfMovil = usePdfMovil(exportarPDF);
  const [filtrosMovil, setFiltrosMovil] = useState(false);
  const nFiltrosMovil = [pluvio !== "Todos", !!desde, !!hasta].filter(Boolean).length;
  const vistaMovil = (
    <div className="mv">
      <MCabecera meta={meta} nota={fechaRef ? `última lectura ${fmtDate(fechaRef)}` : undefined} modosPdf={modosPdfMovil(MODOS_PDF)} onPdf={pdfMovil.pedir}
        filtrosActivos={nFiltrosMovil} filtrosAbiertos={filtrosMovil} onFiltros={() => setFiltrosMovil((v) => !v)} />
      <MPanelFiltros abierto={filtrosMovil} onCerrar={() => setFiltrosMovil(false)} hayFiltros={nFiltrosMovil > 0} onLimpiar={() => { setPluvio("Todos"); setDesde(""); setHasta(""); }}>
        <MCampoFiltro label="Pluviómetro" ancho>
          <select className="agri-select" value={pluvio} onChange={(e) => setPluvio(e.target.value)}>
            <option value="Todos">Todos los pluviómetros</option>
            {pluvios.map((p) => <option key={p} value={p}>{p}</option>)}
          </select>
        </MCampoFiltro>
        <MCampoFiltro label="Desde"><input type="date" className="agri-select" value={desde} onChange={(e) => setDesde(e.target.value)} /></MCampoFiltro>
        <MCampoFiltro label="Hasta"><input type="date" className="agri-select" value={hasta} onChange={(e) => setHasta(e.target.value)} /></MCampoFiltro>
      </MPanelFiltros>
      <MChips valor={ubicacion} onChange={setUbicacion} opciones={[["Todas", "Todas"], ...ubicaciones.map((u) => [u, u])]} />
      {filtered.length === 0 ? <div className="agri-card mv-vacio">Ninguna lectura coincide con los filtros.</div> : (<>
        <MKpis>
          <MKpi label="Última lluvia" valor={kpis.ultFecha ? fmtDate(kpis.ultFecha) : "—"} sub={kpis.ultFecha ? `${fmtNum(kpis.ultProm)} mm promedio · ${kpis.ultN} ${kpis.ultN === 1 ? "pluviómetro" : "pluviómetros"}` : undefined} />
          <MKpi label="Mayor lluvia" valor={kpis.mayor ? fmtMm(kpis.mayor["Milim."]) : "—"} sub={kpis.mayor ? `${kpis.mayor["Pluviometro"]} · ${fmtDate(kpis.mayor["Fecha"])}` : undefined} />
          <MKpi label="Días con lluvia" valor={fmtNum(kpis.diasConLluvia)} />
          <MKpi label="Pluviómetros" valor={fmtNum(porPluvio.length)} sub={kpis.sinDatos ? `${kpis.sinDatos} sin datos hace +${DIAS_SIN_DATOS_AVISO} días` : `${porUbic.length} ubicaciones`} />
        </MKpis>
        <MTarjeta titulo="Lluvia por mes" sub="Promedio de los pluviómetros con lecturas en el mes">
          <MBarras items={lluviaMensual.map((m) => ({ key: m.ym, label: m.label, valor: m.mm, texto: fmtMm(m.mm), color: AZUL }))} />
        </MTarjeta>
        <MTarjeta titulo="Pluviómetros" sub="Acumulado del período. Tocá una ubicación y después un pluviómetro.">
          <MLista items={porUbic.map((u) => ({
            key: u.ubic, titulo: u.ubic, sub: `${u.pluvios.length} ${u.pluvios.length === 1 ? "pluviómetro" : "pluviómetros"} · última lluvia ${fmtDate(u.ultLluvia) || "—"}`, valor: fmtMm(u.mm), valorSub: u.pluvios.length > 1 ? "promedio" : undefined,
            contenido: () => (
              <MLista items={u.pluvios.map((p) => ({
                key: p.pluvio, titulo: p.pluvio, sub: `${p.lecturas.length} lecturas · ${p.diasLluvia} con lluvia`, valor: fmtMm(p.mm),
                contenido: () => (<>
                  <MFilas filas={[
                    ["Última lluvia", p.ultLluvia ? `${fmtDate(p.ultLluvia)} · ${fmtNum(p.mmUlt)} mm` : "—"],
                    ["Días sin lluvia", p.diasSinLluvia ?? "—"],
                    ["Última lectura", fmtDate(p.ultLectura)],
                    ["Días sin datos", <span style={{ color: p.diasSinDatos > DIAS_SIN_DATOS_AVISO ? "var(--rust)" : undefined }}>{fmtNum(p.diasSinDatos)}</span>],
                  ]} />
                  <div className="mv-item-sub" style={{ fontWeight: 600, margin: "8px 0 2px" }}>Últimas lecturas</div>
                  <MFilas filas={p.lecturas.slice(0, 12).map((r) => [fmtDate(r["Fecha"]), fmtMm(r["Milim."])])} />
                </>),
              }))} />
            ),
          }))} />
        </MTarjeta>
      </>)}
      <MVerCompleto detalle="Gráficos de lluvias por fecha y acumulado por pluviómetro, planilla por mes y todas las lecturas." />
    </div>
  );

  // ---------- Vista completa ----------
  const vistaCompleta = (
    <div className="agri-shell" ref={pdfRootRef}>
      {!bootLoading && subHeader}
      {bootLoading ? (
        <div style={{ padding: 60, textAlign: "center", color: "var(--ink-soft)" }}>Cargando…</div>
      ) : !meta || rows.length === 0 ? (
        isAdmin ? (
          <div className="agri-dropzone" data-drag={dragOver}
            onDragOver={(e) => { e.preventDefault(); setDragOver(true); }} onDragLeave={() => setDragOver(false)}
            onDrop={(e) => { e.preventDefault(); setDragOver(false); handleFile(e.dataTransfer.files?.[0]); }}>
            <FileSpreadsheet size={40} color="var(--ink-soft)" />
            <div style={{ fontSize: 16, fontWeight: 700 }}>{parsing ? "Leyendo…" : "Arrastrá el Excel o JSON de Lluvias"}</div>
            <div style={{ fontSize: 13, color: "var(--ink-soft)", maxWidth: 380 }}>Columnas: Fecha, Pluviometro, Ubicación y Milim. (una fila por lectura).</div>
            <button className="agri-btn" disabled={parsing} onClick={() => fileInputRef.current?.click()}><Upload size={14} /> {parsing ? "Procesando…" : "Elegir archivo"}</button>
            {error && <div style={{ color: "var(--rust)", fontSize: 13 }}><AlertCircle size={13} style={{ display: "inline", marginRight: 4 }} />{error}</div>}
          </div>
        ) : (
          <div className="agri-card" style={{ padding: 56, textAlign: "center" }}>
            <FileSpreadsheet size={36} color="var(--ink-soft)" style={{ marginBottom: 10 }} />
            <div style={{ fontSize: 16, fontWeight: 700, marginBottom: 6 }}>Todavía no hay datos de lluvias</div>
          </div>
        )
      ) : (<>
        {/* Filtros */}
        <div className="agri-card" style={{ padding: 14, marginBottom: 18 }}>
          <div style={{ display: "flex", flexWrap: "wrap", gap: 8, marginBottom: 10 }}>
            <button className="agri-chip" data-active={ubicacion === "Todas"} onClick={() => setUbicacion("Todas")}>Todas las ubicaciones</button>
            {ubicaciones.map((u) => <button key={u} className="agri-chip" data-active={ubicacion === u} onClick={() => setUbicacion(u)}>{u}</button>)}
          </div>
          <div style={{ display: "flex", flexWrap: "wrap", gap: 8, alignItems: "center" }}>
            <select className="agri-select" value={pluvio} onChange={(e) => setPluvio(e.target.value)}>
              <option value="Todos">Todos los pluviómetros</option>
              {pluvios.map((p) => <option key={p} value={p}>{p}</option>)}
            </select>
            <span style={{ fontSize: 12, color: "var(--ink-soft)" }}>Desde</span>
            <input type="date" className="agri-select" value={desde} onChange={(e) => setDesde(e.target.value)} />
            <span style={{ fontSize: 12, color: "var(--ink-soft)" }}>Hasta</span>
            <input type="date" className="agri-select" value={hasta} onChange={(e) => setHasta(e.target.value)} />
            {hayFiltros && <button className="agri-btn agri-btn-outline" onClick={limpiar}>✕ Limpiar</button>}
          </div>
        </div>

        {filtered.length === 0 ? (
          <div className="agri-card" style={{ padding: 40, textAlign: "center", color: "var(--ink-soft)" }}>Ninguna lectura coincide con los filtros.</div>
        ) : (<>
          {/* KPIs */}
          <div data-pdf="resumen" style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(200px,1fr))", gap: 12, marginBottom: 18 }}>
            <div className="agri-card" style={{ padding: 14 }}>
              <div className="agri-kpi-label">Última lluvia</div>
              <div className="agri-kpi-value">{kpis.ultFecha ? fmtDate(kpis.ultFecha) : "—"}</div>
              {kpis.ultFecha && <div style={{ fontSize: 11, color: "var(--ink-soft)", marginTop: 4 }}>{fmtNum(kpis.ultProm)} mm promedio · {kpis.ultN} {kpis.ultN === 1 ? "pluviómetro" : "pluviómetros"}</div>}
            </div>
            <div className="agri-card" style={{ padding: 14 }}>
              <div className="agri-kpi-label">Mayor lluvia</div>
              <div className="agri-kpi-value">{kpis.mayor ? fmtMm(kpis.mayor["Milim."]) : "—"}</div>
              {kpis.mayor && <div style={{ fontSize: 11, color: "var(--ink-soft)", marginTop: 4 }}>{kpis.mayor["Pluviometro"]} · {fmtDate(kpis.mayor["Fecha"])}</div>}
            </div>
            <div className="agri-card" style={{ padding: 14 }}>
              <div className="agri-kpi-label">Mayor acumulado</div>
              <div className="agri-kpi-value">{kpis.acumMax ? fmtMm(kpis.acumMax.mm) : "—"}</div>
              {kpis.acumMax && <div style={{ fontSize: 11, color: "var(--ink-soft)", marginTop: 4 }}>{kpis.acumMax.pluvio} · {kpis.acumMax.ubic}</div>}
            </div>
            <div className="agri-card" style={{ padding: 14 }}>
              <div className="agri-kpi-label">Días con lluvia</div>
              <div className="agri-kpi-value">{fmtNum(kpis.diasConLluvia)}</div>
              <div style={{ fontSize: 11, color: "var(--ink-soft)", marginTop: 4 }}>en algún pluviómetro</div>
            </div>
            <div className="agri-card" style={{ padding: 14 }}>
              <div className="agri-kpi-label">Pluviómetros</div>
              <div className="agri-kpi-value">{fmtNum(porPluvio.length)}</div>
              <div style={{ fontSize: 11, color: kpis.sinDatos ? "var(--rust)" : "var(--ink-soft)", marginTop: 4 }}>
                {kpis.sinDatos ? `${kpis.sinDatos} sin datos hace más de ${DIAS_SIN_DATOS_AVISO} días` : `${porUbic.length} ubicaciones`}
              </div>
            </div>
          </div>

          {/* Gráficos */}
          <div data-pdf="resumen" style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(340px,1fr))", gap: 14, marginBottom: 14 }}>
            <div className="agri-card" style={{ padding: 16 }}>
              <div className="agri-serif" style={{ fontSize: 15, fontWeight: 600 }}>Lluvia por mes (mm)</div>
              <div style={{ fontSize: 12, color: "var(--ink-soft)", marginBottom: 8 }}>Promedio de los pluviómetros con lecturas en el mes</div>
              <ResponsiveContainer width="100%" height={230}>
                <BarChart data={lluviaMensual} margin={{ left: -10, top: 16 }}>
                  <CartesianGrid strokeDasharray="3 3" stroke="#DCD2B8" vertical={false} />
                  <XAxis dataKey="label" tick={{ fontSize: 11, fill: "#6B5E4F" }} axisLine={{ stroke: "#DCD2B8" }} tickLine={false} />
                  <YAxis tick={{ fontSize: 11, fill: "#6B5E4F" }} axisLine={false} tickLine={false} />
                  <Tooltip content={<TooltipMm />} cursor={{ fill: "rgba(63,127,158,0.08)" }} />
                  <Bar dataKey="mm" fill={AZUL} radius={[3, 3, 0, 0]} maxBarSize={48}><LabelList dataKey="mm" content={<EtiquetaArriba />} /></Bar>
                </BarChart>
              </ResponsiveContainer>
            </div>
            <div className="agri-card" style={{ padding: 16 }}>
              <div className="agri-serif" style={{ fontSize: 15, fontWeight: 600 }}>Lluvias por fecha (mm)</div>
              <div style={{ fontSize: 12, color: "var(--ink-soft)", marginBottom: 8 }}>Cada lluvia: promedio de los pluviómetros que leyeron ese día</div>
              <ResponsiveContainer width="100%" height={230}>
                <BarChart data={lluviaDiaria} margin={{ left: -10, top: 16 }}>
                  <CartesianGrid strokeDasharray="3 3" stroke="#DCD2B8" vertical={false} />
                  <XAxis dataKey="label" tick={{ fontSize: 10, fill: "#6B5E4F" }} axisLine={{ stroke: "#DCD2B8" }} tickLine={false} interval="preserveStartEnd" minTickGap={14} />
                  <YAxis tick={{ fontSize: 11, fill: "#6B5E4F" }} axisLine={false} tickLine={false} />
                  <Tooltip content={<TooltipMm />} cursor={{ fill: "rgba(63,127,158,0.08)" }} />
                  <Bar dataKey="mm" fill={AZUL} radius={[2, 2, 0, 0]} maxBarSize={14} />
                </BarChart>
              </ResponsiveContainer>
            </div>
          </div>
          <div data-pdf="resumen" className="agri-card" style={{ padding: 16, marginBottom: 14 }}>
            <div className="agri-serif" style={{ fontSize: 15, fontWeight: 600 }}>Acumulado por pluviómetro (mm)</div>
            <div style={{ fontSize: 12, color: "var(--ink-soft)", marginBottom: 8 }}>Suma de las lecturas del período. Ojo: los pluviómetros con pocas lecturas acumulan menos.</div>
            <ResponsiveContainer width="100%" height={Math.max(160, acumuladoPorPluvio.length * 24 + 30)}>
              <BarChart data={acumuladoPorPluvio} layout="vertical" margin={{ left: 10, right: 40 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="#DCD2B8" horizontal={false} />
                <XAxis type="number" tick={{ fontSize: 11, fill: "#6B5E4F" }} axisLine={false} tickLine={false} />
                <YAxis type="category" dataKey="name" width={110} tick={{ fontSize: 11, fill: "#2B2118" }} axisLine={false} tickLine={false} />
                <Tooltip content={<TooltipMm />} cursor={{ fill: "rgba(63,127,158,0.08)" }} />
                <Bar dataKey="mm" fill={AZUL} radius={[0, 3, 3, 0]} maxBarSize={16}><LabelList dataKey="mm" content={<EtiquetaDerecha />} /></Bar>
              </BarChart>
            </ResponsiveContainer>
          </div>

          {/* Pluviómetros por ubicación */}
          <div data-pdf="pantalla" className="agri-card" style={{ padding: 16, marginBottom: 14 }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline", marginBottom: 10, flexWrap: "wrap", gap: 8 }}>
              <div className="agri-serif" style={{ fontSize: 15, fontWeight: 600 }}>Pluviómetros</div>
              <div style={{ display: "flex", gap: 10, alignItems: "center" }}>
                <span style={{ fontSize: 12, color: "var(--ink-soft)" }}>días contados hasta el {fmtDate(fechaRef)} · tocá una ubicación y después un pluviómetro</span>
                <button className="agri-btn agri-btn-outline" onClick={() => {
                  const todas = porUbic.every((u) => abiertos[u.ubic]);
                  setAbiertos(todas ? {} : Object.fromEntries(porUbic.map((u) => [u.ubic, true])));
                }}>{porUbic.every((u) => abiertos[u.ubic]) ? "Replegar todo" : "Expandir todo"}</button>
                <button className="agri-btn agri-btn-outline" onClick={exportar}><Download size={14} /> Exportar</button>
              </div>
            </div>
            <table style={{ width: "100%", borderCollapse: "collapse" }}>
              <thead><tr>
                {["Ubicación / Pluviómetro", "Lecturas", "Días con lluvia", "Acumulado", "Última lluvia", "Días sin lluvia", "Última lectura", "Días sin datos"].map((h, i) => (
                  <th key={h} className="agri-th" style={{ textAlign: i ? "right" : "left" }}>{h}</th>
                ))}
              </tr></thead>
              <tbody>
                {porUbic.map((u) => {
                  const ab = !!abiertos[u.ubic];
                  return (
                    <React.Fragment key={u.ubic}>
                      <tr style={{ cursor: "pointer", background: "var(--surface-alt, #F0EBE0)" }} onClick={() => setAbiertos((p) => ({ ...p, [u.ubic]: !p[u.ubic] }))}>
                        <td style={{ padding: "9px 12px", fontWeight: 700, fontSize: 13 }}>
                          <span style={{ color: "var(--ink-soft)", fontSize: 12, marginRight: 6 }}>{ab ? "▾" : "▸"}</span>{u.ubic}
                          <span style={{ fontWeight: 400, color: "var(--ink-soft)", fontSize: 12 }}> · {u.pluvios.length} {u.pluvios.length === 1 ? "pluviómetro" : "pluviómetros"}</span>
                        </td>
                        <td className="agri-td" style={{ textAlign: "right" }}>{fmtNum(u.lecturas)}</td>
                        <td className="agri-td" />
                        <td className="agri-td" style={{ textAlign: "right", fontWeight: 700 }} title={u.pluvios.length > 1 ? "Promedio de sus pluviómetros" : undefined}>
                          {fmtMm(u.mm)}{u.pluvios.length > 1 && <span style={{ fontWeight: 400, fontSize: 11, color: "var(--ink-soft)" }}> prom.</span>}
                        </td>
                        <td className="agri-td" style={{ textAlign: "right" }}>{fmtDate(u.ultLluvia) || "—"}</td>
                        <td className="agri-td" />
                        <td className="agri-td" style={{ textAlign: "right" }}>{fmtDate(u.ultLectura)}</td>
                        <td className="agri-td" />
                      </tr>
                      {ab && u.pluvios.map((p) => {
                        const pa = pluvAbierto === p.pluvio;
                        return (
                          <React.Fragment key={p.pluvio}>
                            <tr className="agri-tr" style={{ cursor: "pointer" }} onClick={() => setPluvAbierto(pa ? null : p.pluvio)}>
                              <td className="agri-td" style={{ paddingLeft: 30 }}>
                                {pa ? <ChevronDown size={13} style={{ verticalAlign: -2, marginRight: 4 }} /> : <ChevronRight size={13} style={{ verticalAlign: -2, marginRight: 4 }} />}{p.pluvio}
                              </td>
                              <td className="agri-td" style={{ textAlign: "right" }}>{fmtNum(p.lecturas.length)}</td>
                              <td className="agri-td" style={{ textAlign: "right" }}>{fmtNum(p.diasLluvia)}</td>
                              <td className="agri-td" style={{ textAlign: "right", fontWeight: 600 }}>{fmtMm(p.mm)}</td>
                              <td className="agri-td" style={{ textAlign: "right" }}>{p.ultLluvia ? <>{fmtDate(p.ultLluvia)} <span style={{ color: "var(--ink-soft)" }}>· {fmtNum(p.mmUlt)} mm</span></> : "—"}</td>
                              <td className="agri-td" style={{ textAlign: "right" }}>{celdaDias(p.diasSinLluvia)}</td>
                              <td className="agri-td" style={{ textAlign: "right" }}>{fmtDate(p.ultLectura)}</td>
                              <td className="agri-td" style={{ textAlign: "right" }}>{celdaDias(p.diasSinDatos, true)}</td>
                            </tr>
                            {pa && (
                              <tr><td colSpan={8} style={{ padding: "0 0 6px 30px" }}>
                                <div style={{ borderLeft: `3px solid ${AZUL}`, background: "var(--surface)", padding: "8px 12px", display: "flex", flexWrap: "wrap", gap: "4px 14px", fontSize: 12 }}>
                                  {p.lecturas.slice().reverse().map((r, i) => (
                                    <span key={i} style={{ whiteSpace: "nowrap", color: r["Milim."] > 0 ? "var(--ink)" : "var(--ink-soft)" }}>
                                      {fmtDate(r["Fecha"])}: <b style={{ fontWeight: r["Milim."] > 0 ? 700 : 400 }}>{fmtNum(r["Milim."])} mm</b>
                                    </span>
                                  ))}
                                </div>
                              </td></tr>
                            )}
                          </React.Fragment>
                        );
                      })}
                    </React.Fragment>
                  );
                })}
              </tbody>
            </table>
            <div style={{ fontSize: 11, color: "var(--ink-soft)", marginTop: 8 }}>
              Ubicación: promedio de sus pluviómetros. Días sin lluvia y sin datos: hasta la última lectura de todos los datos ({fmtDate(fechaRef)}). En rojo, más de {DIAS_SIN_DATOS_AVISO} días sin datos.
            </div>
          </div>

          {/* Planilla por mes */}
          <div data-pdf="pantalla" className="agri-card" style={{ padding: 16, marginBottom: 14, overflowX: "auto" }}>
            <div className="agri-serif" style={{ fontSize: 15, fontWeight: 600, marginBottom: 10 }}>Lluvia por mes (mm)</div>
            <table style={{ width: "100%", borderCollapse: "collapse" }}>
              <thead><tr>
                <th className="agri-th">Pluviómetro</th>
                {meses.map((ym) => <th key={ym} className="agri-th" style={{ textAlign: "right" }}>{mesLabel(ym)}</th>)}
                <th className="agri-th" style={{ textAlign: "right" }}>Total</th>
              </tr></thead>
              <tbody>
                {porUbic.map((u) => (
                  <React.Fragment key={u.ubic}>
                    <tr style={{ background: "var(--surface-alt, #F0EBE0)" }}><td colSpan={meses.length + 2} style={{ padding: "6px 12px", fontWeight: 700, fontSize: 12 }}>{u.ubic}</td></tr>
                    {u.pluvios.map((p) => (
                      <tr key={p.pluvio} className="agri-tr">
                        <td className="agri-td" style={{ paddingLeft: 24 }}>{p.pluvio}</td>
                        {meses.map((ym) => { const v = mmMes(p.pluvio, ym); return <td key={ym} className="agri-td" style={{ textAlign: "right", color: v === null ? "var(--ink-soft)" : undefined }}>{v === null ? "·" : fmtNum(v)}</td>; })}
                        <td className="agri-td" style={{ textAlign: "right", fontWeight: 700 }}>{fmtNum(p.mm)}</td>
                      </tr>
                    ))}
                  </React.Fragment>
                ))}
                <tr>
                  <td className="agri-td" style={{ fontWeight: 700, borderTop: "2px solid var(--line)" }}>Promedio</td>
                  {lluviaMensual.map((m) => <td key={m.ym} className="agri-td" style={{ textAlign: "right", fontWeight: 700, borderTop: "2px solid var(--line)" }}>{fmtNum(m.mm)}</td>)}
                  <td className="agri-td" style={{ textAlign: "right", fontWeight: 700, borderTop: "2px solid var(--line)" }}>{fmtNum(lluviaMensual.reduce((s, m) => s + m.mm, 0))}</td>
                </tr>
              </tbody>
            </table>
            <div style={{ fontSize: 11, color: "var(--ink-soft)", marginTop: 8 }}>“·”: sin lecturas ese mes. Promedio: de los pluviómetros con lecturas en el mes.</div>
          </div>

          {/* Lecturas */}
          <div className="agri-card" style={{ padding: 16 }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
              <div className="agri-serif" style={{ fontSize: 15, fontWeight: 600 }}>Detalle de lecturas</div>
              <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
                <span style={{ fontSize: 12, color: "var(--ink-soft)" }}>{fmtNum(filtered.length)} lecturas</span>
                <button className="agri-btn agri-btn-outline" onClick={exportar}><Download size={14} /> Exportar</button>
                <button className="agri-btn agri-btn-outline" onClick={() => setVerMovs((v) => !v)}>{verMovs ? <ChevronUp size={14} /> : <ChevronDown size={14} />}</button>
              </div>
            </div>
            {verMovs && (
              <table style={{ width: "100%", borderCollapse: "collapse", marginTop: 10 }}>
                <thead><tr>{["Fecha", "Ubicación", "Pluviómetro", "Milímetros"].map((h, i) => <th key={h} className="agri-th" style={{ textAlign: i === 3 ? "right" : "left" }}>{h}</th>)}</tr></thead>
                <tbody>
                  {[...filtered].sort((a, b) => b["Fecha"].localeCompare(a["Fecha"]) || a["Pluviometro"].localeCompare(b["Pluviometro"])).map((r, i) => (
                    <tr key={i} className="agri-tr">
                      <td className="agri-td">{fmtDate(r["Fecha"])}</td>
                      <td className="agri-td">{r["Ubicación"]}</td>
                      <td className="agri-td">{r["Pluviometro"]}</td>
                      <td className="agri-td" style={{ textAlign: "right", fontWeight: r["Milim."] > 0 ? 600 : 400, color: r["Milim."] > 0 ? undefined : "var(--ink-soft)" }}>{fmtNum(r["Milim."])}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </div>
        </>)}
      </>)}
    </div>
  );

  if (modoMovil.resumen && !bootLoading && meta && rows.length > 0) {
    return (<>{vistaMovil}<LienzoPdf activo={pdfMovil.generando}>{vistaCompleta}</LienzoPdf></>);
  }
  return vistaCompleta;
}
