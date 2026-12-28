import React, { useState, useMemo, useCallback, useRef, useEffect } from "react";
import * as XLSX from "xlsx";
import {
  BarChart, Bar, Line, ComposedChart, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer, LabelList, Legend,
} from "recharts";
import {
  Upload, RefreshCw, FileSpreadsheet, AlertCircle, Trash2, ChevronDown, ChevronUp,
  Download, Cloud, CloudOff, LogOut,
} from "lucide-react";
import { ref as dbRef, onValue, set as dbSet } from "firebase/database";
import { PdfMenu, generarPDF, filaGrupo, filaTotal, MODOS_PDF } from "./pdfExport.jsx";
import { leerFilasArchivo, validarColumnas, leerEncabezado, ACCEPT_ARCHIVOS } from "./lectorArchivo.js";
import { useModoMovil, usePdfMovil, LienzoPdf, modosPdfMovil, MCabecera, MSegmento, MKpis, MKpi, MTarjeta, MBarras, MLista, MFilas, MPanelFiltros, MCampoFiltro, MVerCompleto } from "./movil.jsx";

// ---------------------------------------------------------------------------
// Lluvias: registros de pluviómetros (prueba, 28/12/2026, con el Excel "Lluvias.xlsx" del usuario).
// Una fila por lectura: Fecha, Pluviometro, Ubicación, Milim. Una lectura con 0 mm = se leyó y no llovió.
// Se guarda en clientes/<slug>/lluvias, como los demás tableros (JSON o Excel, primera hoja).
// Presentación (28/12/2026, pedido del usuario: "los promedios entre pluviómetros no van"):
//   - cada pluviómetro se mira solo: nunca se promedian pluviómetros ni ubicaciones;
//   - campaña agrícola = 1 de julio a 30 de junio (2025/26 = jul-2025 a jun-2026);
//   - por pluviómetro: planilla diaria (días × meses), lluvia por mes y acumulado de la campaña,
//     comparada con la campaña anterior del mismo pluviómetro cuando hay datos;
//   - comparativo: una fila por pluviómetro, sus milímetros por mes y el total de la campaña.
// // ---------------------------------------------------------------------------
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
const MESES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"];
const mesLabel = (ym) => { const [y, m] = ym.split("-"); return `${MESES[+m - 1]} ${y.slice(2)}`; };
const dias = (a, b) => Math.round((Date.parse(b) - Date.parse(a)) / 86400000);   // b - a, en días
// Campaña agrícola (julio a junio) de una fecha yyyy-mm-dd: "2025/26"
const campanaDe = (f) => { const y = +f.slice(0, 4), m = +f.slice(5, 7); const i = m >= 7 ? y : y - 1; return `${i}/${String(i + 1).slice(2)}`; };
const mesesCampana = (c) => { const i = +c.slice(0, 4); return [7, 8, 9, 10, 11, 12, 1, 2, 3, 4, 5, 6].map((m) => `${m >= 7 ? i : i + 1}-${String(m).padStart(2, "0")}`); };
const campanaAnterior = (c) => { const i = +c.slice(0, 4) - 1; return `${i}/${String(i + 1).slice(2)}`; };
const sinUbic = (u) => u || "(sin ubicación)";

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

const TooltipSeries = ({ active, payload, label }) => {
  if (!active || !payload || !payload.length) return null;
  return (
    <div style={{ background: "#FCFAF2", border: "1px solid #DCD2B8", borderRadius: 6, padding: "8px 10px", fontSize: 12 }}>
      <div style={{ fontWeight: 600, marginBottom: 3 }}>{label}</div>
      {payload.filter((p) => p.value !== null && p.value !== undefined).map((p) => (
        <div key={p.dataKey} style={{ color: p.color }}>{p.name}: {fmtMm(p.value)}</div>
      ))}
    </div>
  );
};
const AZUL_CLARO = "#B9D3DF";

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

  const [vista, setVista] = useState("pluvio");        // "pluvio" | "comparar"
  const [campana, setCampana] = useState("");
  const [ubicacion, setUbicacion] = useState("Todas");
  const [pluvio, setPluvio] = useState("");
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
      setCampana(""); setUbicacion("Todas"); setPluvio("");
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

  // ---------- Campañas, ubicaciones y pluviómetros ----------
  const campanas = useMemo(() => Array.from(new Set(rows.map((r) => campanaDe(r["Fecha"])))).sort().reverse(), [rows]);
  const camp = campanas.includes(campana) ? campana : (campanas[0] || "");
  const meses = useMemo(() => (camp ? mesesCampana(camp) : []), [camp]);
  const deCamp = useMemo(() => rows.filter((r) => campanaDe(r["Fecha"]) === camp), [rows, camp]);
  const ubicaciones = useMemo(() => Array.from(new Set(deCamp.map((r) => sinUbic(r["Ubicación"])))).sort(), [deCamp]);
  // Pluviómetros de la campaña (con su ubicación y cantidad de lecturas), filtrados por ubicación
  const pluvios = useMemo(() => {
    const m = new Map();
    deCamp.forEach((r) => {
      if (!m.has(r["Pluviometro"])) m.set(r["Pluviometro"], { pluvio: r["Pluviometro"], ubic: sinUbic(r["Ubicación"]), n: 0 });
      m.get(r["Pluviometro"]).n += 1;
    });
    return Array.from(m.values()).filter((p) => ubicacion === "Todas" || p.ubic === ubicacion)
      .sort((a, b) => a.ubic.localeCompare(b.ubic) || a.pluvio.localeCompare(b.pluvio));
  }, [deCamp, ubicacion]);
  // Pluviómetro elegido: el que eligió el usuario o, si no está en la lista, el que más lecturas tiene
  const pl = pluvios.some((p) => p.pluvio === pluvio) ? pluvio
    : (pluvios.slice().sort((a, b) => b.n - a.n)[0]?.pluvio || "");
  const ubicDe = (p) => pluvios.find((x) => x.pluvio === p)?.ubic || "";
  // Última lectura de todos los datos: para marcar pluviómetros atrasados
  const fechaRef = useMemo(() => rows.reduce((m, r) => (r["Fecha"] > m ? r["Fecha"] : m), ""), [rows]);

  // ---------- Un pluviómetro ----------
  const resumenPluvio = useCallback((p, c) => {
    const lect = rows.filter((r) => r["Pluviometro"] === p && campanaDe(r["Fecha"]) === c).sort((a, b) => a["Fecha"].localeCompare(b["Fecha"]));
    const porDia = new Map();   // fecha -> mm (suma si hay dos lecturas el mismo día)
    lect.forEach((r) => porDia.set(r["Fecha"], (porDia.get(r["Fecha"]) || 0) + r["Milim."]));
    const porMes = new Map();
    lect.forEach((r) => porMes.set(r["Fecha"].slice(0, 7), (porMes.get(r["Fecha"].slice(0, 7)) || 0) + r["Milim."]));
    const lluvias = Array.from(porDia.entries()).filter(([, v]) => v > 0);
    const ult = lluvias[lluvias.length - 1];
    const mayor = lluvias.reduce((m, x) => (!m || x[1] > m[1] ? x : m), null);
    return {
      lect, porDia, porMes, total: lect.reduce((s, r) => s + r["Milim."], 0), diasLluvia: lluvias.length,
      ultLluvia: ult ? { f: ult[0], mm: ult[1] } : null, mayor: mayor ? { f: mayor[0], mm: mayor[1] } : null,
      primera: lect[0]?.["Fecha"] || "", ultLectura: lect[lect.length - 1]?.["Fecha"] || "",
    };
  }, [rows]);
  const res = useMemo(() => (pl ? resumenPluvio(pl, camp) : null), [pl, camp, resumenPluvio]);
  const campAnt = camp ? campanaAnterior(camp) : "";
  const resAnt = useMemo(() => (pl && campanas.includes(campAnt) ? resumenPluvio(pl, campAnt) : null), [pl, campAnt, campanas, resumenPluvio]);
  const hayAnt = !!resAnt && resAnt.lect.length > 0;

  // Mes hasta el que llegan los datos de la campaña (para no dibujar el acumulado en meses futuros)
  const ultimoMes = res?.ultLectura ? res.ultLectura.slice(0, 7) : "";
  const serieMensual = useMemo(() => {
    if (!res) return [];
    let acum = 0, acumAnt = 0;
    return meses.map((ym, i) => {
      const v = res.porMes.get(ym) ?? null;
      const ymAnt = resAnt ? mesesCampana(campAnt)[i] : null;
      const vAnt = resAnt ? (resAnt.porMes.get(ymAnt) ?? null) : null;
      acum += v || 0; acumAnt += vAnt || 0;
      const futuro = !ultimoMes || ym > ultimoMes || ym < res.primera.slice(0, 7);   // sin acumulado antes de la primera lectura ni después de la última
      return { ym, label: mesLabel(ym).split(" ")[0], mm: v, mmAnt: hayAnt ? vAnt : null, acum: futuro ? null : acum, acumAnt: hayAnt ? acumAnt : null };
    });
  }, [res, resAnt, meses, campAnt, ultimoMes, hayAnt]);

  // ---------- Comparativo entre pluviómetros (sin promedios) ----------
  const comparativo = useMemo(() => pluvios.map((p) => {
    const r = resumenPluvio(p.pluvio, camp);
    return { ...p, ...r, atraso: r.ultLectura ? dias(r.ultLectura, fechaRef) : null };
  }), [pluvios, camp, resumenPluvio, fechaRef]);
  const porUbicComp = useMemo(() => {
    const m = new Map();
    comparativo.forEach((p) => { if (!m.has(p.ubic)) m.set(p.ubic, []); m.get(p.ubic).push(p); });
    return Array.from(m.entries()).map(([ubic, ps]) => ({ ubic, pluvios: ps }));
  }, [comparativo]);
  const mesesConDatos = useMemo(() => meses.filter((ym) => comparativo.some((p) => p.porMes.has(ym))), [meses, comparativo]);

  // ---------- Exportar y PDF ----------
  const filaDiaria = (ms, porDia) => Array.from({ length: 31 }, (_, i) => i + 1).map((d) => ms.map((ym) => {
    const [y, m] = ym.split("-").map(Number);
    if (d > new Date(Date.UTC(y, m, 0)).getUTCDate()) return null;          // el mes no tiene ese día
    const v = porDia.get(`${ym}-${String(d).padStart(2, "0")}`);
    return v === undefined ? "" : v;
  }));
  const exportar = () => {
    const wb = XLSX.utils.book_new();
    if (res) {
      const dia = filaDiaria(meses, res.porDia).map((fila, i) => {
        const o = { "Día": i + 1 }; meses.forEach((ym, j) => { o[mesLabel(ym)] = fila[j] === null ? "" : fila[j]; }); return o;
      });
      const tot = { "Día": "Total" }; meses.forEach((ym) => { tot[mesLabel(ym)] = res.porMes.get(ym) ?? ""; });
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet([...dia, tot]), `Planilla ${pl}`.slice(0, 31));
    }
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(comparativo.map((p) => {
      const o = { "Ubicación": p.ubic, Pluviometro: p.pluvio };
      meses.forEach((ym) => { o[mesLabel(ym)] = p.porMes.get(ym) ?? ""; });
      o["Total campaña"] = p.total; o["Días con lluvia"] = p.diasLluvia; o["Lecturas"] = p.lect.length; o["Última lectura"] = fmtDate(p.ultLectura);
      return o;
    })), "Comparativo");
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet([...deCamp].sort((a, b) => a["Fecha"].localeCompare(b["Fecha"]) || a["Pluviometro"].localeCompare(b["Pluviometro"]))
      .map((r) => ({ Fecha: fmtDate(r["Fecha"]), Pluviometro: r["Pluviometro"], "Ubicación": r["Ubicación"], "Milim.": r["Milim."] }))), "Lecturas");
    XLSX.writeFile(wb, `lluvias_${camp.replace("/", "-")}_${new Date().toISOString().slice(0, 10)}.xlsx`);
  };

  const exportarPDF = async (modo) => {
    const filtros = [["Campaña", `${camp} (julio a junio)`]];
    if (vista === "pluvio" && pl) filtros.push(["Pluviómetro", `${pl} · ${ubicDe(pl)}`]);
    if (ubicacion !== "Todas") filtros.push(["Ubicación", ubicacion]);
    const sangria = (t) => ({ content: t, styles: { cellPadding: { top: 1.4, bottom: 1.4, left: 6, right: 1.4 } } });
    const mm0 = (v) => (v === null || v === undefined || v === "" ? "" : fmtNum(v));
    const tablas = [];
    if (res) tablas.push({
      titulo: `Planilla de lluvias · ${pl} (${ubicDe(pl)})`, nota: "Milímetros por día. Vacío: sin lectura.",
      head: ["Día", ...meses.map((ym) => mesLabel(ym))], align: [null, ...meses.map(() => "right")],
      body: [
        ...filaDiaria(meses, res.porDia).map((fila, i) => [String(i + 1), ...fila.map((v) => (v === null ? "-" : v === "" ? "" : fmtNum(v)))]),
        filaTotal(["Total", ...meses.map((ym) => mm0(res.porMes.get(ym)))]),
        filaTotal(["Acumulado", ...serieMensual.map((s) => mm0(s.acum))]),
      ],
    });
    tablas.push({
      titulo: `Comparativo entre pluviómetros · campaña ${camp}`, nota: "Milímetros de cada pluviómetro por mes y total de la campaña. Vacío: sin lecturas ese mes.",
      head: ["Pluviómetro", ...mesesConDatos.map(mesLabel), "Total", "Días c/lluvia", "Última lectura"],
      align: [null, ...mesesConDatos.map(() => "right"), "right", "right", "right"],
      body: porUbicComp.flatMap((u) => [
        filaGrupo(u.ubic, mesesConDatos.length + 4, []),
        ...u.pluvios.map((p) => [sangria(p.pluvio), ...mesesConDatos.map((ym) => mm0(p.porMes.get(ym))), { content: fmtNum(p.total), styles: { fontStyle: "bold" } }, fmtNum(p.diasLluvia), fmtDate(p.ultLectura)]),
      ]),
    });
    await generarPDF({ modo, titulo: "Lluvias", cliente: clienteNombre || slug, filtros, root: pdfRootRef.current, archivo: "Lluvias", encabezado: meta?.encabezado, tablas });
  };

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

  const kpi = (label, valor, sub, color) => (
    <div className="agri-card" style={{ padding: 14 }}>
      <div className="agri-kpi-label">{label}</div>
      <div className="agri-kpi-value" style={{ color }}>{valor}</div>
      {sub && <div style={{ fontSize: 11, color: "var(--ink-soft)", marginTop: 4 }}>{sub}</div>}
    </div>
  );
  const difAnt = hayAnt && res ? (() => {
    // Misma altura de la campaña anterior: hasta el mismo día y mes de la última lectura
    const tope = res.ultLectura ? `${+res.ultLectura.slice(0, 4) - 1}${res.ultLectura.slice(4)}` : "";
    return resAnt.lect.filter((r) => r["Fecha"] <= tope).reduce((s, r) => s + r["Milim."], 0);
  })() : null;

  // ---------- Selector de pluviómetro ----------
  const selectorPluvio = (
    <select className="agri-select" value={pl} onChange={(e) => setPluvio(e.target.value)} style={{ minWidth: 220 }}>
      {porUbicComp.map((u) => (
        <optgroup key={u.ubic} label={u.ubic}>
          {u.pluvios.map((p) => <option key={p.pluvio} value={p.pluvio}>{p.pluvio} · {fmtNum(p.lect.length)} lecturas</option>)}
        </optgroup>
      ))}
    </select>
  );

  // ---------- Vista celular ----------
  const modoMovil = useModoMovil();
  const pdfMovil = usePdfMovil(exportarPDF);
  const [filtrosMovil, setFiltrosMovil] = useState(false);
  const vistaMovil = (
    <div className="mv">
      <MCabecera meta={meta} nota={`campaña ${camp}`} modosPdf={modosPdfMovil(MODOS_PDF)} onPdf={pdfMovil.pedir}
        filtrosActivos={ubicacion !== "Todas" ? 1 : 0} filtrosAbiertos={filtrosMovil} onFiltros={() => setFiltrosMovil((v) => !v)} />
      <MPanelFiltros abierto={filtrosMovil} onCerrar={() => setFiltrosMovil(false)} hayFiltros={ubicacion !== "Todas"} onLimpiar={() => setUbicacion("Todas")}>
        {campanas.length > 1 && (
          <MCampoFiltro label="Campaña">
            <select className="agri-select" value={camp} onChange={(e) => setCampana(e.target.value)}>{campanas.map((c) => <option key={c} value={c}>{c}</option>)}</select>
          </MCampoFiltro>
        )}
        <MCampoFiltro label="Ubicación" ancho>
          <select className="agri-select" value={ubicacion} onChange={(e) => setUbicacion(e.target.value)}>
            <option value="Todas">Todas las ubicaciones</option>
            {ubicaciones.map((u) => <option key={u} value={u}>{u}</option>)}
          </select>
        </MCampoFiltro>
      </MPanelFiltros>
      <MSegmento opciones={[["pluvio", "Por pluviómetro"], ["comparar", "Comparar"]]} valor={vista} onChange={setVista} />
      {vista === "pluvio" ? (<>
        <div style={{ margin: "4px 0 10px" }}>{selectorPluvio}</div>
        {res && (<>
          <MKpis>
            <MKpi label="Acumulado campaña" valor={fmtMm(res.total)} sub={difAnt !== null ? `${campAnt} a la misma fecha: ${fmtMm(difAnt)}` : `desde ${fmtDate(res.primera)}`} />
            <MKpi label="Última lluvia" valor={res.ultLluvia ? fmtMm(res.ultLluvia.mm) : "—"} sub={res.ultLluvia ? fmtDate(res.ultLluvia.f) : undefined} />
            <MKpi label="Días con lluvia" valor={fmtNum(res.diasLluvia)} sub={`${fmtNum(res.lect.length)} lecturas`} />
            <MKpi label="Mayor lluvia" valor={res.mayor ? fmtMm(res.mayor.mm) : "—"} sub={res.mayor ? fmtDate(res.mayor.f) : undefined} />
          </MKpis>
          <MTarjeta titulo="Lluvia por mes" sub={`${pl} · campaña ${camp}. Debajo, el acumulado al cierre de cada mes.`}>
            <MBarras items={serieMensual.filter((s) => s.mm !== null).map((s) => ({ key: s.ym, label: mesLabel(s.ym), valor: s.mm, texto: fmtMm(s.mm), color: AZUL, detalle: `acumulado ${fmtMm(s.acum)}` }))} />
          </MTarjeta>
          <MTarjeta titulo="Lluvias" sub="Cada día con lluvia, de la más reciente a la más vieja">
            <MFilas filas={Array.from(res.porDia.entries()).filter(([, v]) => v > 0).reverse().map(([f, v]) => [fmtDate(f), fmtMm(v)])} />
          </MTarjeta>
        </>)}
      </>) : (
        <MTarjeta titulo="Comparar pluviómetros" sub={`Total de la campaña ${camp} de cada pluviómetro. Tocá uno para ver sus meses.`}>
          <MLista items={comparativo.slice().sort((a, b) => b.total - a.total).map((p) => ({
            key: p.pluvio, titulo: p.pluvio, sub: `${p.ubic} · ${fmtNum(p.lect.length)} lecturas · última ${fmtDate(p.ultLectura)}`, valor: fmtMm(p.total),
            contenido: () => <MFilas filas={meses.filter((ym) => p.porMes.has(ym)).map((ym) => [mesLabel(ym), fmtMm(p.porMes.get(ym))])} />,
          }))} />
        </MTarjeta>
      )}
      <MVerCompleto detalle="Planilla diaria de cada pluviómetro, gráfico mensual con acumulado y comparativo por mes." />
    </div>
  );

  // ---------- Vista completa ----------
  const thR = { textAlign: "right" };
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
        {/* Filtros y modo */}
        <div className="agri-card" style={{ padding: 14, marginBottom: 18 }}>
          <div style={{ display: "flex", flexWrap: "wrap", gap: 8, alignItems: "center", justifyContent: "space-between", marginBottom: 10 }}>
            <div style={{ display: "flex", flexWrap: "wrap", gap: 8 }}>
              <button className="agri-chip" data-active={ubicacion === "Todas"} onClick={() => setUbicacion("Todas")}>Todas las ubicaciones</button>
              {ubicaciones.map((u) => <button key={u} className="agri-chip" data-active={ubicacion === u} onClick={() => setUbicacion(u)}>{u}</button>)}
            </div>
            <div className="agri-seg" style={{ display: "inline-flex", border: "1px solid var(--ink)", borderRadius: 6, overflow: "hidden" }}>
              {[["pluvio", "Por pluviómetro"], ["comparar", "Comparar pluviómetros"]].map(([k, l]) => (
                <button key={k} onClick={() => setVista(k)} style={{ padding: "7px 14px", fontSize: 14, border: "none", cursor: "pointer", background: vista === k ? "var(--ink)" : "transparent", color: vista === k ? "var(--surface, #fff)" : "var(--ink)" }}>{l}</button>
              ))}
            </div>
          </div>
          <div style={{ display: "flex", flexWrap: "wrap", gap: 8, alignItems: "center" }}>
            <span style={{ fontSize: 12, color: "var(--ink-soft)" }}>Campaña</span>
            <select className="agri-select" value={camp} onChange={(e) => setCampana(e.target.value)}>
              {campanas.map((c) => <option key={c} value={c}>{c} (jul a jun)</option>)}
            </select>
            {vista === "pluvio" && (<><span style={{ fontSize: 12, color: "var(--ink-soft)", marginLeft: 6 }}>Pluviómetro</span>{selectorPluvio}</>)}
          </div>
        </div>

        {vista === "pluvio" && res && (<>
          <div data-pdf="resumen" style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(190px,1fr))", gap: 12, marginBottom: 18 }}>
            {kpi(`Acumulado campaña ${camp}`, fmtMm(res.total), difAnt !== null ? `${campAnt} a la misma fecha: ${fmtMm(difAnt)}` : `${pl} · desde ${fmtDate(res.primera)}`)}
            {kpi("Última lluvia", res.ultLluvia ? fmtMm(res.ultLluvia.mm) : "—", res.ultLluvia ? fmtDate(res.ultLluvia.f) : undefined)}
            {kpi("Días con lluvia", fmtNum(res.diasLluvia), `${fmtNum(res.lect.length)} lecturas cargadas`)}
            {kpi("Mayor lluvia", res.mayor ? fmtMm(res.mayor.mm) : "—", res.mayor ? fmtDate(res.mayor.f) : undefined)}
            {kpi("Última lectura", fmtDate(res.ultLectura), dias(res.ultLectura, fechaRef) > DIAS_SIN_DATOS_AVISO ? `${dias(res.ultLectura, fechaRef)} días antes que el resto` : undefined, dias(res.ultLectura, fechaRef) > DIAS_SIN_DATOS_AVISO ? "var(--rust)" : undefined)}
          </div>

          <div data-pdf="resumen" className="agri-card" style={{ padding: 16, marginBottom: 14 }}>
            <div className="agri-serif" style={{ fontSize: 15, fontWeight: 600 }}>Lluvia por mes y acumulado · {pl}</div>
            <div style={{ fontSize: 12, color: "var(--ink-soft)", marginBottom: 8 }}>
              Barras: milímetros de cada mes. Línea: acumulado de la campaña{hayAnt ? `, comparado con la campaña ${campAnt} del mismo pluviómetro` : ""}.
            </div>
            <ResponsiveContainer width="100%" height={280}>
              <ComposedChart data={serieMensual} margin={{ left: -5, right: 10, top: 18 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="#DCD2B8" vertical={false} />
                <XAxis dataKey="label" tick={{ fontSize: 12, fill: "#6B5E4F" }} axisLine={{ stroke: "#DCD2B8" }} tickLine={false} />
                <YAxis yAxisId="mes" tick={{ fontSize: 11, fill: "#6B5E4F" }} axisLine={false} tickLine={false} />
                <YAxis yAxisId="acum" orientation="right" tick={{ fontSize: 11, fill: "#6B5E4F" }} axisLine={false} tickLine={false} />
                <Tooltip content={<TooltipSeries />} cursor={{ fill: "rgba(63,127,158,0.08)" }} />
                <Legend wrapperStyle={{ fontSize: 12 }} />
                {hayAnt && <Bar yAxisId="mes" dataKey="mmAnt" name={`Mes ${campAnt}`} fill={AZUL_CLARO} radius={[3, 3, 0, 0]} maxBarSize={22} />}
                <Bar yAxisId="mes" dataKey="mm" name={`Mes ${camp}`} fill={AZUL} radius={[3, 3, 0, 0]} maxBarSize={hayAnt ? 22 : 44}><LabelList dataKey="mm" content={<EtiquetaArriba />} /></Bar>
                {hayAnt && <Line yAxisId="acum" dataKey="acumAnt" name={`Acumulado ${campAnt}`} stroke="#B8842E" strokeDasharray="5 4" strokeWidth={2} dot={false} />}
                <Line yAxisId="acum" dataKey="acum" name={`Acumulado ${camp}`} stroke="#4B6B3A" strokeWidth={2.5} dot={{ r: 3 }} connectNulls={false} />
              </ComposedChart>
            </ResponsiveContainer>
          </div>

          {/* Planilla diaria: la planilla de lluvias de campo (días × meses) */}
          <div data-pdf="pantalla" className="agri-card" style={{ padding: 16, marginBottom: 14, overflowX: "auto" }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline", marginBottom: 10, flexWrap: "wrap", gap: 8 }}>
              <div className="agri-serif" style={{ fontSize: 15, fontWeight: 600 }}>Planilla de lluvias · {pl} <span style={{ fontWeight: 400, fontSize: 13, color: "var(--ink-soft)" }}>{ubicDe(pl)} · campaña {camp}</span></div>
              <button className="agri-btn agri-btn-outline" onClick={exportar}><Download size={14} /> Exportar</button>
            </div>
            <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
              <thead><tr>
                <th className="agri-th" style={{ width: 44 }}>Día</th>
                {meses.map((ym) => <th key={ym} className="agri-th" style={thR}>{mesLabel(ym)}</th>)}
              </tr></thead>
              <tbody>
                {filaDiaria(meses, res.porDia).map((fila, i) => (
                  <tr key={i} style={{ borderBottom: "1px solid var(--line)" }}>
                    <td style={{ padding: "2px 8px", color: "var(--ink-soft)" }}>{i + 1}</td>
                    {fila.map((v, j) => (
                      <td key={j} style={{ padding: "2px 8px", textAlign: "right", background: v === null ? "rgba(107,94,79,0.08)" : v > 0 ? `rgba(63,127,158,${Math.min(0.55, 0.12 + v / 160)})` : undefined, fontWeight: v > 0 ? 600 : 400, color: v === 0 ? "var(--ink-soft)" : undefined }}>
                        {v === null || v === "" ? "" : fmtNum(v)}
                      </td>
                    ))}
                  </tr>
                ))}
                <tr style={{ borderTop: "2px solid var(--ink)" }}>
                  <td style={{ padding: "6px 8px", fontWeight: 700 }}>Total</td>
                  {meses.map((ym) => <td key={ym} style={{ padding: "6px 8px", textAlign: "right", fontWeight: 700 }}>{res.porMes.has(ym) ? fmtNum(res.porMes.get(ym)) : ""}</td>)}
                </tr>
                <tr>
                  <td style={{ padding: "4px 8px", color: "var(--ink-soft)" }}>Días</td>
                  {meses.map((ym) => { const n = Array.from(res.porDia.entries()).filter(([f, v]) => f.startsWith(ym) && v > 0).length; return <td key={ym} style={{ padding: "4px 8px", textAlign: "right", color: "var(--ink-soft)" }}>{res.porMes.has(ym) ? n : ""}</td>; })}
                </tr>
                <tr>
                  <td style={{ padding: "4px 8px", fontWeight: 600 }}>Acum.</td>
                  {serieMensual.map((s) => <td key={s.ym} style={{ padding: "4px 8px", textAlign: "right", fontWeight: 600, color: "var(--green)" }}>{s.acum === null ? "" : fmtNum(s.acum)}</td>)}
                </tr>
              </tbody>
            </table>
            <div style={{ fontSize: 11, color: "var(--ink-soft)", marginTop: 8 }}>Milímetros por día. Vacío: sin lectura. 0: se leyó y no llovió. Días: días con lluvia en el mes. Acum.: acumulado de la campaña al cierre del mes.</div>
          </div>
        </>)}

        {vista === "comparar" && (<>
          <div data-pdf="resumen" className="agri-card" style={{ padding: 16, marginBottom: 14 }}>
            <div className="agri-serif" style={{ fontSize: 15, fontWeight: 600 }}>Total de la campaña {camp} por pluviómetro (mm)</div>
            <div style={{ fontSize: 12, color: "var(--ink-soft)", marginBottom: 8 }}>Cada barra es un pluviómetro. Los que tienen pocas lecturas cargadas suman menos.</div>
            <ResponsiveContainer width="100%" height={Math.max(160, comparativo.length * 24 + 30)}>
              <BarChart data={comparativo.slice().sort((a, b) => b.total - a.total).map((p) => ({ name: p.pluvio, mm: p.total, titulo: `${p.pluvio} · ${p.ubic}`, nota: `${p.lect.length} lecturas · última ${fmtDate(p.ultLectura)}` }))} layout="vertical" margin={{ left: 10, right: 40 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="#DCD2B8" horizontal={false} />
                <XAxis type="number" tick={{ fontSize: 11, fill: "#6B5E4F" }} axisLine={false} tickLine={false} />
                <YAxis type="category" dataKey="name" width={110} tick={{ fontSize: 11, fill: "#2B2118" }} axisLine={false} tickLine={false} />
                <Tooltip content={<TooltipMm />} cursor={{ fill: "rgba(63,127,158,0.08)" }} />
                <Bar dataKey="mm" fill={AZUL} radius={[0, 3, 3, 0]} maxBarSize={16}><LabelList dataKey="mm" content={<EtiquetaDerecha />} /></Bar>
              </BarChart>
            </ResponsiveContainer>
          </div>
          <div data-pdf="pantalla" className="agri-card" style={{ padding: 16, marginBottom: 14, overflowX: "auto" }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline", marginBottom: 10, flexWrap: "wrap", gap: 8 }}>
              <div className="agri-serif" style={{ fontSize: 15, fontWeight: 600 }}>Comparativo por mes (mm)</div>
              <span style={{ fontSize: 12, color: "var(--ink-soft)" }}>tocá un pluviómetro para ver su planilla</span>
            </div>
            <table style={{ width: "100%", borderCollapse: "collapse" }}>
              <thead><tr>
                <th className="agri-th">Pluviómetro</th>
                {mesesConDatos.map((ym) => <th key={ym} className="agri-th" style={thR}>{mesLabel(ym)}</th>)}
                <th className="agri-th" style={thR}>Total</th>
                <th className="agri-th" style={thR}>Días c/lluvia</th>
                <th className="agri-th" style={thR}>Lecturas</th>
                <th className="agri-th" style={thR}>Última lectura</th>
              </tr></thead>
              <tbody>
                {porUbicComp.map((u) => (
                  <React.Fragment key={u.ubic}>
                    <tr style={{ background: "var(--surface-alt, #F0EBE0)" }}><td colSpan={mesesConDatos.length + 5} style={{ padding: "6px 12px", fontWeight: 700, fontSize: 12 }}>{u.ubic}</td></tr>
                    {u.pluvios.map((p) => (
                      <tr key={p.pluvio} className="agri-tr" style={{ cursor: "pointer" }} onClick={() => { setPluvio(p.pluvio); setVista("pluvio"); window.scrollTo({ top: 0, behavior: "smooth" }); }}>
                        <td className="agri-td" style={{ paddingLeft: 24 }}>{p.pluvio}</td>
                        {mesesConDatos.map((ym) => <td key={ym} className="agri-td" style={{ textAlign: "right", color: p.porMes.has(ym) ? undefined : "var(--ink-soft)" }}>{p.porMes.has(ym) ? fmtNum(p.porMes.get(ym)) : "·"}</td>)}
                        <td className="agri-td" style={{ textAlign: "right", fontWeight: 700 }}>{fmtNum(p.total)}</td>
                        <td className="agri-td" style={{ textAlign: "right" }}>{fmtNum(p.diasLluvia)}</td>
                        <td className="agri-td" style={{ textAlign: "right" }}>{fmtNum(p.lect.length)}</td>
                        <td className="agri-td" style={{ textAlign: "right", color: p.atraso > DIAS_SIN_DATOS_AVISO ? "var(--rust)" : undefined, fontWeight: p.atraso > DIAS_SIN_DATOS_AVISO ? 600 : 400 }}>{fmtDate(p.ultLectura)}</td>
                      </tr>
                    ))}
                  </React.Fragment>
                ))}
              </tbody>
            </table>
            <div style={{ fontSize: 11, color: "var(--ink-soft)", marginTop: 8 }}>“·”: sin lecturas ese mes. En rojo: última lectura más de {DIAS_SIN_DATOS_AVISO} días antes que la más reciente de todos ({fmtDate(fechaRef)}).</div>
          </div>
        </>)}

        {/* Lecturas */}
        <div className="agri-card" style={{ padding: 16 }}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
            <div className="agri-serif" style={{ fontSize: 15, fontWeight: 600 }}>Detalle de lecturas</div>
            <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
              <span style={{ fontSize: 12, color: "var(--ink-soft)" }}>{fmtNum(deCamp.length)} lecturas de la campaña {camp}</span>
              <button className="agri-btn agri-btn-outline" onClick={exportar}><Download size={14} /> Exportar</button>
              <button className="agri-btn agri-btn-outline" onClick={() => setVerMovs((v) => !v)}>{verMovs ? <ChevronUp size={14} /> : <ChevronDown size={14} />}</button>
            </div>
          </div>
          {verMovs && (
            <table style={{ width: "100%", borderCollapse: "collapse", marginTop: 10 }}>
              <thead><tr>{["Fecha", "Ubicación", "Pluviómetro", "Milímetros"].map((h, i) => <th key={h} className="agri-th" style={{ textAlign: i === 3 ? "right" : "left" }}>{h}</th>)}</tr></thead>
              <tbody>
                {deCamp.filter((r) => ubicacion === "Todas" || sinUbic(r["Ubicación"]) === ubicacion).sort((a, b) => b["Fecha"].localeCompare(a["Fecha"]) || a["Pluviometro"].localeCompare(b["Pluviometro"])).map((r, i) => (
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
    </div>
  );

  if (modoMovil.resumen && !bootLoading && meta && rows.length > 0) {
    return (<>{vistaMovil}<LienzoPdf activo={pdfMovil.generando}>{vistaCompleta}</LienzoPdf></>);
  }
  return vistaCompleta;
}
