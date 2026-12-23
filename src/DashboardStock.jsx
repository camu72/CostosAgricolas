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
  kardex, recepcionYUso, resumenPeriodo, aportesPorArticulo, esAporte, socioDe, controlDatos, CLASES, CLASES_SALDO, CLASES_PERIODO, etiquetaClase,
  fmtNum, fmtQ, fmtCant, fmtFecha,
} from "./stockCalculos.js";

// ---------------------------------------------------------------------------
// Stock de Insumos: existencias de cada artículo por depósito a una fecha. Cada artículo se
// despliega y muestra, por depósito, la composición de su saldo (apertura, ingresos, traslados,
// consumos, gastos, ajustes) y los movimientos que la forman.
// Pedidos del usuario (14/12/2026): sin indicadores de Lts/Kgs, sin gráficos, sin comparativo por
// depósito y sin modo Movimientos. El detalle de movimientos sigue. Cálculos en stockCalculos.js.
// ---------------------------------------------------------------------------
const STORAGE_KEY = "stock-gorrion-v2";
const MAX_COLS_DEPOSITO = 6;   // con más depósitos, la tabla no lleva una columna por depósito: el reparto va en el desplegable
const PAGE_SIZE = 30;
const VISTAS = [["existencias", "Existencias"], ["periodo", "Período"], ["aportes", "Aportes"], ["recepcion", "Recepción y uso"]];
const NOMBRE_VISTA = Object.fromEntries(VISTAS);

const MODOS_PDF_STOCK = [
  ...MODOS_PDF.filter((m) => m.key !== "completo").map((m) => (m.key === "resumen" ? { ...m, desc: "Filtros e indicadores" } : m)),
  { key: "completo", label: "Completo", desc: "Resumen + existencias de cada artículo con su composición por depósito",
    opcion: { key: "movimientos", label: "Incluir los movimientos de cada depósito" } },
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
// Desplegable de un artículo: cada depósito con su composición y, debajo, los movimientos que
// la forman (desplegados de entrada; cada depósito se puede replegar).
// ---------------------------------------------------------------------------
// Comprobante con el socio entre paréntesis, p. ej. "RT 4-34 (PJ)" (pedido del usuario, 23/12/2026)
const compTxt = (r) => {
  const c = [r["Comp."], [r["Suc"], r["Numero"]].filter(Boolean).join("-")].filter(Boolean).join(" ");
  return c && r["Socio"] ? `${c} (${r["Socio"]})` : c;
};
const COLS_DET = 7;

// Movimientos de un depósito agrupados por tipo de movimiento, en el orden de la composición
// (apertura, ingresos, traslados, consumos, gastos, ajustes; el cierre al final)
const ORDEN_CLASE = [...CLASES_SALDO, "cierre"];
const agruparPorTipo = (movs) => {
  const m = new Map();
  movs.forEach((r) => {
    const t = r["Tipo mov."] || etiquetaClase(r);
    if (!m.has(t)) m.set(t, { tipo: t, orden: ORDEN_CLASE.indexOf(r.clase), filas: [], ingreso: 0, egreso: 0 });
    const g = m.get(t);
    g.filas.push(r);
    g.orden = Math.min(g.orden, ORDEN_CLASE.indexOf(r.clase));
    if (r.cant > 0) g.ingreso += r.cant; else g.egreso += -r.cant;
  });
  return Array.from(m.values()).sort((a, b) => a.orden - b.orden || a.tipo.localeCompare(b.tipo));
};

function DetalleArticulo({ art, filas, colSpan, filtroMov, orden = "tipo", onOrden }) {
  const [cerrados, setCerrados] = useState({});
  // Kardex por depósito, en orden de fecha, con el saldo acumulado (el cierre se muestra pero no suma)
  const porDep = useMemo(() => {
    const m = new Map();
    kardex(filas).forEach((r) => { if (!m.has(r["Deposito"])) m.set(r["Deposito"], []); m.get(r["Deposito"]).push(r); });
    return m;
  }, [filas]);
  // Con un tipo de movimiento o una búsqueda activa, sólo se ven los depósitos y movimientos que coinciden
  // (los saldos y la composición siguen siendo los completos)
  const depsVisibles = filtroMov ? art.deps.filter((e) => (porDep.get(e.dep) || []).some(filtroMov)) : art.deps;
  const toggle = (d) => setCerrados((p) => ({ ...p, [d]: !p[d] }));
  const todosCerrados = art.deps.every((e) => cerrados[e.dep]);
  const composicion = (comp) => CLASES_SALDO.filter((c) => Math.abs(comp[c] || 0) > 0.005).map((c) => (
    <span key={c} style={{ whiteSpace: "nowrap", marginRight: 10 }}>{CLASES[c].label} <strong style={{ color: comp[c] < 0 ? "var(--rust)" : "var(--green)", fontWeight: 600 }}>{fmtSigno(comp[c])}</strong></span>
  ));
  return (
    <tr>
      <td colSpan={colSpan} style={{ padding: 0, background: "var(--paper)" }}>
        <div style={{ margin: "0 0 4px 24px", padding: 12, background: "var(--paper-raised)", borderLeft: "3px solid var(--gold)", borderRadius: "0 0 8px 8px" }}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 8, gap: 8, flexWrap: "wrap" }}>
            <span style={{ display: "inline-flex", alignItems: "center", gap: 10, flexWrap: "wrap" }}>
              <span style={{ fontSize: 12, fontWeight: 600 }}>Composición por depósito</span>
              <span style={{ display: "inline-flex", gap: 4 }}>
                {[["tipo", "Según tipo"], ["fecha", "Cronológico"]].map(([k, l]) => (
                  <button key={k} className="agri-chip" data-active={orden === k} style={{ padding: "3px 10px", fontSize: 12 }} onClick={() => onOrden && onOrden(k)}>{l}</button>
                ))}
              </span>
            </span>
            {art.deps.length > 1 && (
              <button className="agri-chip" style={{ padding: "3px 10px", fontSize: 12 }}
                onClick={() => setCerrados(todosCerrados ? {} : Object.fromEntries(art.deps.map((e) => [e.dep, true])))}>
                {todosCerrados ? "Desplegar todos" : "Replegar todos"}
              </button>
            )}
          </div>
          <div style={{ overflowX: "auto", maxHeight: 560, overflowY: "auto", border: "1px solid var(--line)", borderRadius: 6 }}>
            <table style={{ width: "100%", borderCollapse: "collapse", minWidth: 780 }}>
              <thead>
                <tr>
                  {(orden === "fecha" ? ["Fecha", "Tipo / Comprobante", "Concepto / OTA", "Persona", "Ingreso", "Egreso", "Saldo"] : ["Tipo de movimiento / Fecha", "Comprobante", "Concepto / OTA", "Persona", "Ingreso", "Egreso", "Saldo / Neto"]).map((h, i) => (
                    <th key={h} className="agri-th" style={{ ...thS, zIndex: 1, fontSize: 9, padding: "5px 7px", textAlign: i >= 4 ? "right" : "left" }}>{h}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {depsVisibles.map((e) => {
                  const ab = !cerrados[e.dep];
                  const todos = porDep.get(e.dep) || [];
                  const movs = filtroMov ? todos.filter(filtroMov) : todos;
                  return (
                    <React.Fragment key={e.dep}>
                      <tr onClick={() => toggle(e.dep)} style={{ cursor: "pointer", background: "rgba(75,107,58,0.08)" }}>
                        <td className="agri-td" colSpan={COLS_DET - 1} style={{ ...tdSm, fontSize: 12 }}>
                          <span style={{ display: "inline-flex", alignItems: "center", gap: 4, fontWeight: 700, marginRight: 12 }}>
                            {ab ? <ChevronDown size={13} /> : <ChevronRight size={13} />}{e.dep}
                          </span>
                          <span style={{ fontSize: 11, color: "var(--ink-soft)" }}>{composicion(e.comp)}</span>
                          <span style={{ fontSize: 10, color: "var(--ink-soft)" }}>
                            {filtroMov ? `${fmtNum(movs.length)} de ${fmtNum(todos.length)}` : fmtNum(movs.length)} {todos.length === 1 ? "movimiento" : "movimientos"}
                          </span>
                        </td>
                        <td className="agri-td" style={{ ...tdSm, ...tdR, fontSize: 12, fontWeight: 700, color: colorCant(e.saldo) }}>{fmtCant(e.saldo, art.un)}</td>
                      </tr>
                      {ab && orden === "fecha" && movs.map((r) => (
                        <tr key={r._i} className="agri-tr" style={{ opacity: r.clase === "cierre" ? 0.6 : 1 }}>
                          <td className="agri-td" style={{ ...tdSm, paddingLeft: 26, whiteSpace: "nowrap" }}>{r["Fecha"] ? fmtFecha(r["Fecha"]) : "—"}</td>
                          <td className="agri-td" style={{ ...tdSm, fontSize: 10 }}>
                            <div>{r["Tipo mov."] || etiquetaClase(r)}{r.clase === "cierre" ? " (no suma)" : ""}</div>
                            <div style={{ fontSize: 9, color: "var(--ink-soft)", whiteSpace: "nowrap" }}>
                              {compTxt(r)}
                              {r["Dep.Contra"] && <span style={{ color: "var(--gold)" }}> · {r.cant > 0 ? "desde" : "hacia"} {r["Dep.Contra"]}</span>}
                            </div>
                          </td>
                          <td className="agri-td" style={{ ...tdSm, fontSize: 10 }}>
                            {r["Concepto"]}
                            {r["Descrip. OTA"] && <div style={{ fontSize: 9, color: "var(--gold)" }}>{r["Descrip. OTA"]}</div>}
                          </td>
                          <td className="agri-td" style={{ ...tdSm, fontSize: 10, color: "var(--ink-soft)" }}>{r["Persona"]}</td>
                          <td className="agri-td" style={{ ...tdSm, ...tdR, color: "var(--green)" }}>{r.cant > 0 ? fmtQ(r.cant) : ""}</td>
                          <td className="agri-td" style={{ ...tdSm, ...tdR, color: "var(--rust)" }}>{r.cant < 0 ? fmtQ(-r.cant) : ""}</td>
                          <td className="agri-td" style={{ ...tdSm, ...tdR, color: filtroMov ? "var(--ink-soft)" : colorCant(r.saldoArt) }}>{fmtQ(r.saldoArt)}</td>
                        </tr>
                      ))}
                      {ab && orden === "tipo" && agruparPorTipo(movs).map((g) => {
                        const kg = `${e.dep}|${g.tipo}`;
                        const abG = !cerrados[kg];
                        const esCierre = g.filas[0].clase === "cierre";
                        return (
                          <React.Fragment key={kg}>
                            <tr onClick={() => toggle(kg)} style={{ cursor: "pointer", background: "rgba(184,132,46,0.07)", opacity: esCierre ? 0.6 : 1 }}>
                              <td className="agri-td" colSpan={4} style={{ ...tdSm, paddingLeft: 22, fontSize: 11 }}>
                                <span style={{ display: "inline-flex", alignItems: "center", gap: 4, fontWeight: 600 }}>
                                  {abG ? <ChevronDown size={12} /> : <ChevronRight size={12} />}{g.tipo}{esCierre ? " (no suma)" : ""}
                                </span>
                                <span style={{ fontSize: 10, color: "var(--ink-soft)", marginLeft: 8 }}>{fmtNum(g.filas.length)} {g.filas.length === 1 ? "movimiento" : "movimientos"}</span>
                              </td>
                              <td className="agri-td" style={{ ...tdSm, ...tdR, color: "var(--green)", fontWeight: 700 }}>{g.ingreso > 0.005 ? fmtQ(g.ingreso) : ""}</td>
                              <td className="agri-td" style={{ ...tdSm, ...tdR, color: "var(--rust)", fontWeight: 700 }}>{g.egreso > 0.005 ? fmtQ(g.egreso) : ""}</td>
                              <td className="agri-td" style={{ ...tdSm, ...tdR, fontWeight: 700, color: colorCant(g.ingreso - g.egreso) }}>{fmtSigno(g.ingreso - g.egreso)}</td>
                            </tr>
                            {abG && g.filas.map((r) => (
                              <tr key={r._i} className="agri-tr" style={{ opacity: esCierre ? 0.6 : 1 }}>
                                <td className="agri-td" style={{ ...tdSm, paddingLeft: 40, whiteSpace: "nowrap" }}>{r["Fecha"] ? fmtFecha(r["Fecha"]) : "—"}</td>
                                <td className="agri-td" style={{ ...tdSm, fontSize: 10, whiteSpace: "nowrap" }}>
                                  {compTxt(r)}
                                  {r["Dep.Contra"] && <div style={{ fontSize: 9, color: "var(--gold)" }}>{r.cant > 0 ? "desde" : "hacia"} {r["Dep.Contra"]}</div>}
                                </td>
                                <td className="agri-td" style={{ ...tdSm, fontSize: 10 }}>
                                  {r["Concepto"]}
                                  {r["Descrip. OTA"] && <div style={{ fontSize: 9, color: "var(--gold)" }}>{r["Descrip. OTA"]}</div>}
                                </td>
                                <td className="agri-td" style={{ ...tdSm, fontSize: 10, color: "var(--ink-soft)" }}>{r["Persona"]}</td>
                                <td className="agri-td" style={{ ...tdSm, ...tdR, color: "var(--green)" }}>{r.cant > 0 ? fmtQ(r.cant) : ""}</td>
                                <td className="agri-td" style={{ ...tdSm, ...tdR, color: "var(--rust)" }}>{r.cant < 0 ? fmtQ(-r.cant) : ""}</td>
                                <td className="agri-td" style={tdSm} />
                              </tr>
                            ))}
                          </React.Fragment>
                        );
                      })}
                    </React.Fragment>
                  );
                })}
                {art.deps.length > 1 && (
                  <tr style={{ background: "rgba(75,107,58,0.14)" }}>
                    <td className="agri-td" colSpan={COLS_DET - 1} style={{ ...tdSm, fontSize: 12 }}>
                      <strong style={{ marginRight: 12 }}>Total</strong>
                      <span style={{ fontSize: 11, color: "var(--ink-soft)" }}>{composicion(art.comp)}</span>
                    </td>
                    <td className="agri-td" style={{ ...tdSm, ...tdR, fontSize: 12, fontWeight: 700, color: colorCant(art.total) }}>{fmtCant(art.total, art.un)}</td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </div>
      </td>
    </tr>
  );
}

// ---------------------------------------------------------------------------
// Recepción y uso: desplegable de un artículo. Por depósito, cada recepción con los usos que se le
// asignaron (FIFO, ver recepcionYUso en stockCalculos.js).
// ---------------------------------------------------------------------------
const origenTxt = (r) => (r.clase === "traslado" ? `Traslado desde ${r["Dep.Contra"] || "otro depósito"}` : r.clase === "inicial" ? "Apertura" : r["Persona"] || "");
const destinoTxt = (r) => (r.clase === "traslado" ? `Traslado hacia ${r["Dep.Contra"] || "otro depósito"}` : r["Concepto"] || r["Persona"] || etiquetaClase(r));
const diasTxt = (d) => (d === null || d === undefined ? "" : d === 0 ? "mismo día" : d > 0 ? `a ${fmtNum(d)} ${d === 1 ? "día" : "días"}` : `${fmtNum(-d)} ${d === -1 ? "día" : "días"} antes`);

// Desplegable de un artículo en el celular: cada depósito con su saldo y sus movimientos,
// agrupados por tipo o en orden cronológico (mismo selector que en la vista completa).
function MovilDetalleArticulo({ art, filas, filtroMov, orden, onOrden }) {
  const todos = useMemo(() => kardex(filas), [filas]);
  const movs = filtroMov ? todos.filter(filtroMov) : todos;
  const gris = { color: "var(--ink-soft)", fontWeight: 400 };
  const linea = (r) => [compTxt(r), r["Dep.Contra"] && `${r.cant > 0 ? "desde" : "hacia"} ${r["Dep.Contra"]}`, r["Concepto"] || r["Persona"], r["Descrip. OTA"]].filter(Boolean).join(" · ");
  return (
    <div>
      <MSegmento chico opciones={[["tipo", "Según tipo"], ["fecha", "Cronológico"]]} valor={orden} onChange={onOrden} />
      {art.deps.map((e) => {
        const dm = movs.filter((r) => r["Deposito"] === e.dep);
        const filasM = orden === "fecha"
          ? dm.map((r) => [`${fmtFecha(r["Fecha"])} · ${r["Tipo mov."] || etiquetaClase(r)}${r.clase === "cierre" ? " (no suma)" : ""}`,
            <span style={{ color: r.cant < 0 ? "var(--rust)" : "var(--green)" }}>{fmtSigno(r.cant)}</span>,
            `${linea(r)}${linea(r) ? " · " : ""}saldo ${fmtQ(r.saldoArt)}`])
          : agruparPorTipo(dm).flatMap((g) => [
            [<strong>{g.tipo}{g.filas[0].clase === "cierre" ? " (no suma)" : ""} <span style={gris}>· {g.filas.length} mov.</span></strong>, fmtSigno(g.ingreso - g.egreso)],
            ...g.filas.map((r) => [<span style={{ paddingLeft: 10, display: "inline-block" }}>{fmtFecha(r["Fecha"])}</span>,
              <span style={{ ...gris, color: r.cant < 0 ? "var(--rust)" : "var(--green)" }}>{fmtSigno(r.cant)}</span>, linea(r)]),
          ]);
        return (
          <div key={e.dep} style={{ marginTop: 10 }}>
            <MFilas filas={[[<strong>{e.dep}</strong>, <span style={{ color: colorCant(e.saldo) }}>{fmtCant(e.saldo, art.un)}</span>,
              CLASES_SALDO.filter((c) => Math.abs(e.comp[c] || 0) > 0.005).map((c) => `${CLASES[c].label} ${fmtSigno(e.comp[c])}`).join(" · ")]]} />
            {filasM.length > 0 ? <MFilas filas={filasM} /> : <div className="mv-item-sub">Sin movimientos para los filtros</div>}
          </div>
        );
      })}
    </div>
  );
}

function DetalleRecepcion({ art, colSpan }) {
  const [cerrados, setCerrados] = useState({});
  const toggle = (k) => setCerrados((p) => ({ ...p, [k]: !p[k] }));
  return (
    <tr>
      <td colSpan={colSpan} style={{ padding: 0, background: "var(--paper)" }}>
        <div style={{ margin: "0 0 4px 24px", padding: 12, background: "var(--paper-raised)", borderLeft: "3px solid var(--gold)", borderRadius: "0 0 8px 8px" }}>
          <div style={{ overflowX: "auto", maxHeight: 560, overflowY: "auto", border: "1px solid var(--line)", borderRadius: 6 }}>
            <table style={{ width: "100%", borderCollapse: "collapse", minWidth: 820 }}>
              <thead>
                <tr>
                  {["Fecha", "Tipo / Comprobante", "Proveedor u origen / Dónde se usó", "Recibido", "Usado", "Queda"].map((h, i) => (
                    <th key={h} className="agri-th" style={{ ...thS, zIndex: 1, fontSize: 9, padding: "5px 7px", textAlign: i >= 3 ? "right" : "left" }}>{h}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {art.deps.map((d) => (
                  <React.Fragment key={d.dep}>
                    <tr style={{ background: "rgba(75,107,58,0.08)" }}>
                      <td className="agri-td" colSpan={3} style={{ ...tdSm, fontSize: 12, fontWeight: 700 }}>{d.dep}
                        <span style={{ fontWeight: 400, fontSize: 10, color: "var(--ink-soft)", marginLeft: 8 }}>{fmtNum(d.lotes.length)} {d.lotes.length === 1 ? "recepción" : "recepciones"}</span>
                      </td>
                      <td className="agri-td" style={{ ...tdSm, ...tdR, fontWeight: 700 }}>{fmtQ(d.recibido)}</td>
                      <td className="agri-td" style={{ ...tdSm, ...tdR, fontWeight: 700 }}>{fmtQ(d.usado)}
                        {d.sinCant > 0.005 && <div style={{ fontSize: 9, fontWeight: 400, color: "var(--rust)" }}>{fmtQ(d.sinCant)} sin recepción</div>}
                      </td>
                      <td className="agri-td" style={{ ...tdSm, ...tdR, fontWeight: 700, color: colorCant(d.recibido - d.usado) }}>{fmtQ(d.recibido - d.usado)}</td>
                    </tr>
                    {d.lotes.map((l) => {
                      const k = `${d.dep}|${l.fila._i}`;
                      const ab = !cerrados[k];
                      return (
                        <React.Fragment key={k}>
                          <tr className="agri-tr" onClick={() => l.usos.length && toggle(k)} style={{ cursor: l.usos.length ? "pointer" : "default" }}>
                            <td className="agri-td" style={{ ...tdSm, whiteSpace: "nowrap", fontWeight: 600 }}>
                              <span style={{ display: "inline-flex", alignItems: "center", gap: 3 }}>
                                {l.usos.length ? (ab ? <ChevronDown size={12} /> : <ChevronRight size={12} />) : <span style={{ width: 12 }} />}
                                {l.fecha ? fmtFecha(l.fecha) : "—"}
                              </span>
                            </td>
                            <td className="agri-td" style={{ ...tdSm, fontSize: 10 }}>
                              <div>{l.fila["Tipo mov."] || etiquetaClase(l.fila)}</div>
                              <div style={{ fontSize: 9, color: "var(--ink-soft)" }}>{compTxt(l.fila)}</div>
                            </td>
                            <td className="agri-td" style={{ ...tdSm, fontSize: 10 }}>
                              <div style={{ fontWeight: 600 }}>{origenTxt(l.fila)}</div>
                              {l.fila["Concepto"] && <div style={{ fontSize: 9, color: "var(--ink-soft)" }}>{l.fila["Concepto"]}</div>}
                            </td>
                            <td className="agri-td" style={{ ...tdSm, ...tdR, color: "var(--green)", fontWeight: 600 }}>{fmtQ(l.cant)}</td>
                            <td className="agri-td" style={{ ...tdSm, ...tdR, color: "var(--rust)", fontWeight: 600 }}>{l.usado > 0.005 ? fmtQ(l.usado) : "—"}</td>
                            <td className="agri-td" style={{ ...tdSm, ...tdR }}>{fmtQ(l.cant - l.usado)}</td>
                          </tr>
                          {ab && l.usos.map((u, j) => (
                            <tr key={j} className="agri-tr">
                              <td className="agri-td" style={{ ...tdSm, paddingLeft: 30, whiteSpace: "nowrap", color: "var(--ink-soft)" }}>
                                {u.fila["Fecha"] ? fmtFecha(u.fila["Fecha"]) : "—"}
                                <div style={{ fontSize: 9, color: u.dias < 0 ? "var(--gold)" : "var(--ink-soft)" }}>{diasTxt(u.dias)}</div>
                              </td>
                              <td className="agri-td" style={{ ...tdSm, fontSize: 10, color: "var(--ink-soft)" }}>
                                <div>{u.fila["Tipo mov."] || etiquetaClase(u.fila)}</div>
                                <div style={{ fontSize: 9 }}>{compTxt(u.fila)}</div>
                              </td>
                              <td className="agri-td" style={{ ...tdSm, fontSize: 10 }}>
                                {destinoTxt(u.fila)}
                                {u.fila["Descrip. OTA"] && <div style={{ fontSize: 9, color: "var(--gold)" }}>{u.fila["Descrip. OTA"]}</div>}
                              </td>
                              <td className="agri-td" style={tdSm} />
                              <td className="agri-td" style={{ ...tdSm, ...tdR, color: "var(--rust)" }}>{fmtQ(u.cant)}</td>
                              <td className="agri-td" style={tdSm} />
                            </tr>
                          ))}
                        </React.Fragment>
                      );
                    })}
                    {d.sinRecepcion.map((s, j) => (
                      <tr key={`s${j}`} className="agri-tr" style={{ background: "rgba(161,70,47,0.06)" }}>
                        <td className="agri-td" style={{ ...tdSm, paddingLeft: 30, whiteSpace: "nowrap" }}>{fmtFecha(s.fila["Fecha"])}</td>
                        <td className="agri-td" style={{ ...tdSm, fontSize: 10 }}>{s.fila["Tipo mov."]}<div style={{ fontSize: 9, color: "var(--ink-soft)" }}>{compTxt(s.fila)}</div></td>
                        <td className="agri-td" style={{ ...tdSm, fontSize: 10 }}>
                          <span style={{ color: "var(--rust)", fontWeight: 600 }}>Sin recepción que lo cubra · </span>{destinoTxt(s.fila)}
                          {s.fila["Descrip. OTA"] && <div style={{ fontSize: 9, color: "var(--gold)" }}>{s.fila["Descrip. OTA"]}</div>}
                        </td>
                        <td className="agri-td" style={tdSm} />
                        <td className="agri-td" style={{ ...tdSm, ...tdR, color: "var(--rust)" }}>{fmtQ(s.cant)}</td>
                        <td className="agri-td" style={tdSm} />
                      </tr>
                    ))}
                  </React.Fragment>
                ))}
              </tbody>
            </table>
          </div>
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

  // Filtros
  const [tipo, setTipo] = useState("Todos");
  const [admin, setAdmin] = useState("Todos");
  const [deposito, setDeposito] = useState("Todos");
  const [familia, setFamilia] = useState("Todos");
  const [buscar, setBuscar] = useState("");
  const [vista, setVista] = useState("existencias");   // existencias | periodo | recepcion
  const [tipoMov, setTipoMov] = useState("Todos");
  const [socio, setSocio] = useState("Todos");
  const [abiertosAp, setAbiertosAp] = useState({});
  const [desde, setDesde] = useState("");
  const [soloStock, setSoloStock] = useState(true);
  const [hasta, setHasta] = useState("");
  const [abiertos, setAbiertos] = useState({});
  const [abiertosRec, setAbiertosRec] = useState({});
  const [abiertosPer, setAbiertosPer] = useState({});
  const [abiertosPerDep, setAbiertosPerDep] = useState({});
  const [ordenDetalle, setOrdenDetalle] = useState("tipo");   // tipo | fecha (desplegable de cada artículo)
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

  const resetFiltros = () => { setTipo("Todos"); setAdmin("Todos"); setDeposito("Todos"); setFamilia("Todos"); setBuscar(""); setTipoMov("Todos"); setSocio("Todos"); setDesde(""); setHasta(""); };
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
  const tiposMov = useMemo(() => lista("Tipo mov.", rows.filter((r) => vista === "existencias" || r.cant > 0)), [rows, vista]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => { if (tipoMov !== "Todos" && !tiposMov.includes(tipoMov)) setTipoMov("Todos"); }, [tiposMov]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => { if (vista === "periodo" || vista === "aportes") setTipoMov("Todos"); }, [vista]);   // período y aportes no filtran por tipo de movimiento
  const familias = useMemo(() => lista("familia", rows.filter((r) => tipo === "Todos" || r["Tipo"] === tipo)), [rows, tipo]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => { if (familia !== "Todos" && !familias.includes(familia)) setFamilia("Todos"); }, [familias]); // eslint-disable-line react-hooks/exhaustive-deps
  const fechaMax = useMemo(() => rows.reduce((mx, r) => (r["Fecha"] > mx ? r["Fecha"] : mx), ""), [rows]);
  const fechaMin = useMemo(() => rows.reduce((mn, r) => (r["Fecha"] && (!mn || r["Fecha"] < mn) ? r["Fecha"] : mn), ""), [rows]);

  // ---------- Filtrado ----------
  const buscarQ = buscar.trim().toLowerCase();
  const matchArt = (a) => !buscarQ || [a.art ?? a["Articulo"], a.familia].some((v) => String(v || "").toLowerCase().includes(buscarQ));
  // La búsqueda también encuentra movimientos por comprobante, concepto, proveedor, OTA o tipo de movimiento
  const CAMPOS_BUSQUEDA = ["Articulo", "familia", "Persona", "Concepto", "Comp.", "Numero", "Tipo mov.", "Dep.Contra", "Descrip. OTA"];
  const matchTexto = (r) => !buscarQ || CAMPOS_BUSQUEDA.some((k) => String(r[k] ?? "").toLowerCase().includes(buscarQ)) || compTxt(r).toLowerCase().includes(buscarQ);
  const matchMov = (r) => (tipoMov === "Todos" || r["Tipo mov."] === tipoMov) && matchTexto(r);
  const filtroMovActivo = tipoMov !== "Todos" || !!buscarQ;
  const filasBase = useMemo(() => rows.filter((r) =>
    (tipo === "Todos" || r["Tipo"] === tipo) && (admin === "Todos" || r["Admin"] === admin)
    && (deposito === "Todos" || r["Deposito"] === deposito) && (familia === "Todos" || r.familia === familia)
  ), [rows, tipo, admin, deposito, familia]);
  const filasHasta = useMemo(() => filasBase.filter((r) => !hasta || !r["Fecha"] || r["Fecha"] <= hasta), [filasBase, hasta]);
  const fechaRef = hasta || fechaMax;

  const filasPorArt = useMemo(() => {
    const m = new Map();
    filasHasta.forEach((r) => { if (!m.has(r.artKey)) m.set(r.artKey, []); m.get(r.artKey).push(r); });
    return m;
  }, [filasHasta]);

  // ---------- Existencias ----------
  const existencias = useMemo(() => calcularExistencias(filasHasta, fechaRef), [filasHasta, fechaRef]);
  // Con "sólo con stock", se ocultan los artículos sin saldo en ningún depósito. Dentro de un artículo
  // listado se ven también los depósitos que quedaron en cero pero tienen movimientos, para poder
  // controlar su composición (pedido del usuario, 14/12/2026).
  const articulos = useMemo(() => existenciasPorArticulo(existencias.filter((e) => Math.abs(e.saldo) > 0.005 || e.movs > 0 || !soloStock))
    .filter((a) => (!soloStock || a.deps.some((e) => Math.abs(e.saldo) > 0.005))
      && (!filtroMovActivo || matchArt(a) && tipoMov === "Todos" || (filasPorArt.get(a.artKey) || []).some(matchMov))), [existencias, soloStock, buscarQ, tipoMov, filasPorArt]); // eslint-disable-line react-hooks/exhaustive-deps
  const kpisExist = useMemo(() => {
    const pos = existencias.filter((e) => e.saldo > 0.005 && matchArt(e));
    return {
      depositos: new Set(pos.map((e) => e.dep)).size,
      articulos: new Set(pos.map((e) => e.artKey)).size,
      negativos: existencias.filter((e) => e.saldo < -0.005 && matchArt(e)).length,
      ultimo: filasHasta.reduce((u, r) => (r.clase !== "cierre" && r["Fecha"] && (!u || r["Fecha"] > u["Fecha"] || (r["Fecha"] === u["Fecha"] && r._i > u._i)) ? r : u), null),
    };
  }, [existencias, filasHasta, buscarQ]); // eslint-disable-line react-hooks/exhaustive-deps
  // Una columna por depósito sólo si son pocos; si no, el reparto va en el desplegable
  const depsConStock = useMemo(() => Array.from(new Set(articulos.flatMap((a) => a.deps.map((e) => e.dep)))).sort(), [articulos]);
  const conColumnas = depsConStock.length > 1 && depsConStock.length <= MAX_COLS_DEPOSITO;
  const nCols = 2 + (conColumnas ? depsConStock.length : 2) + 1;
  const toggleArt = (k) => setAbiertos((p) => ({ ...p, [k]: !p[k] }));

  // ---------- Detalle de movimientos (todas las filas filtradas, con apertura y cierre) ----------
  const conDesde = vista === "recepcion" || vista === "periodo" || vista === "aportes";
  const filasDetalle = useMemo(() => filasHasta.filter((r) => (!conDesde || !desde || !r["Fecha"] || r["Fecha"] >= desde) && matchMov(r)), [filasHasta, buscarQ, tipoMov, desde, conDesde]); // eslint-disable-line react-hooks/exhaustive-deps

  // ---------- Resumen por período ----------
  // Por artículo y depósito: saldo al inicio del período, movimientos del período por clase y saldo final.
  const periodo = useMemo(() => {
    if (vista !== "periodo") return { articulos: [], clases: [], nMovs: 0, depositos: 0 };
    const desdeEf = desde && desde > (fechaMin || "") ? desde : "";
    const filasPer = (r) => (!desdeEf || (r["Fecha"] || "") >= desdeEf) && (!hasta || (r["Fecha"] || "") <= hasta) && r.clase !== "inicial" && r.clase !== "cierre";
    const m = new Map();
    resumenPeriodo(filasBase, { desde: desdeEf, hasta }).forEach((e) => {
      if (Math.abs(e.inicial) < 0.005 && Math.abs(e.final) < 0.005 && !e.movs) return;
      if (!m.has(e.artKey)) m.set(e.artKey, { artKey: e.artKey, art: e.art, un: e.un, tipo: e.tipo, familia: e.familia, inicial: 0, comp: {}, final: 0, movs: 0, deps: [] });
      const a = m.get(e.artKey);
      a.deps.push(e); a.inicial += e.inicial; a.final += e.final; a.movs += e.movs;
      Object.entries(e.comp).forEach(([c, v]) => { a.comp[c] = (a.comp[c] || 0) + v; });
    });
    const articulos = Array.from(m.values())
      .filter((a) => !buscarQ || matchArt(a) || (filasPorArt.get(a.artKey) || []).some((r) => filasPer(r) && matchTexto(r)))
      .map((a) => ({ ...a, deps: a.deps.sort((x, y) => x.dep.localeCompare(y.dep)) }))
      .sort((a, b) => a.familia.localeCompare(b.familia) || a.art.localeCompare(b.art));
    const clases = CLASES_PERIODO.filter((c) => articulos.some((a) => a.deps.some((e) => Math.abs(e.comp[c] || 0) > 0.005)));
    return {
      articulos, clases, desdeEf,
      nMovs: articulos.reduce((t, a) => t + a.movs, 0),
      depositos: new Set(articulos.flatMap((a) => a.deps.filter((e) => e.movs > 0).map((e) => e.dep))).size,
    };
  }, [vista, filasBase, filasPorArt, desde, hasta, fechaMin, buscarQ]); // eslint-disable-line react-hooks/exhaustive-deps

  // ---------- Aportes de los socios ----------
  // Admin = organización; Socio = quien aporta lo que entra. Admin = Socio → propio de la organización.
  const aportes = useMemo(() => {
    if (vista !== "aportes") return { articulos: [], socios: [], porSocio: [], nAportes: 0, nPropios: 0 };
    const enRango = (r) => (!desde || !r["Fecha"] || r["Fecha"] >= desde);
    const lista = aportesPorArticulo(filasHasta.filter(enRango)).map((a) => ({
      ...a,
      // el saldo es el de Existencias a la fecha "Hasta", aunque haya un "Desde"
      saldo: (filasPorArt.get(a.artKey) || []).reduce((t, r) => t + (r.clase === "cierre" ? 0 : r.cant), 0),
      aportes: a.aportes.sort((x, y) => (x["Fecha"] || "").localeCompare(y["Fecha"] || "") || x._i - y._i),
    }));
    const articulos = lista.filter((a) => a.aportes.length > 0
      && (socio === "Todos" || (socio === "" ? Math.abs(a.propio) > 0.005 : Math.abs(a.socios[socio] || 0) > 0.005))
      && (!buscarQ || matchArt(a) || a.aportes.some(matchTexto)));
    const ps = new Map();
    articulos.forEach((a) => a.aportes.forEach((r) => {
      const s = socioDe(r);
      if (!ps.has(s)) ps.set(s, { socio: s, n: 0, arts: new Set(), ultimo: "" });
      const x = ps.get(s);
      x.n += 1; x.arts.add(a.artKey); if ((r["Fecha"] || "") > x.ultimo) x.ultimo = r["Fecha"];
    }));
    const porSocio = Array.from(ps.values()).map((x) => ({ ...x, arts: x.arts.size }))
      .sort((a, b) => (a.socio === "") - (b.socio === "") || b.n - a.n || a.socio.localeCompare(b.socio));
    return {
      articulos, porSocio,
      socios: porSocio.filter((x) => x.socio).map((x) => x.socio),
      nAportes: porSocio.filter((x) => x.socio).reduce((t, x) => t + x.n, 0),
      nPropios: (porSocio.find((x) => !x.socio) || { n: 0 }).n,
    };
  }, [vista, filasHasta, filasPorArt, desde, socio, buscarQ]); // eslint-disable-line react-hooks/exhaustive-deps
  const sociosLista = useMemo(() => Array.from(new Set(rows.filter(esAporte).map(socioDe).filter(Boolean))).sort(), [rows]);
  const aportesTxt = `${desde ? fmtFecha(desde) : "inicio"} al ${fmtFecha(fechaRef)}`;
  const nombreSocio = (x) => x || "Propio (organización)";
  // Movimientos del período de un artículo en un depósito, en orden, con el saldo que arranca en el inicial
  const movsPeriodo = (artKey, e) => {
    let saldo = e.inicial;
    return kardex((filasPorArt.get(artKey) || []).filter((r) => r["Deposito"] === e.dep && r.clase !== "inicial" && r.clase !== "cierre"
      && (!periodo.desdeEf || (r["Fecha"] || "") >= periodo.desdeEf) && (!hasta || (r["Fecha"] || "") <= hasta)))
      .map((r) => { saldo += r.cant; return { ...r, saldoPer: saldo }; });
  };
  const periodoTxt = `${periodo.desdeEf ? fmtFecha(periodo.desdeEf) : "inicio"} al ${fmtFecha(fechaRef)}`;

  // ---------- Recepción y uso ----------
  // La asignación se hace con todos los movimientos hasta la fecha; los filtros eligen qué recepciones se ven.
  const recepciones = useMemo(() => {
    if (vista !== "recepcion") return [];
    const m = new Map();
    recepcionYUso(filasHasta).forEach((g) => {
      const artTxt = matchArt(g);
      const lotes = g.lotes.filter((l) => (!desde || (l.fecha || "") >= desde)
        && (tipoMov === "Todos" || l.fila["Tipo mov."] === tipoMov)
        && (artTxt || matchTexto(l.fila) || l.usos.some((u) => matchTexto(u.fila))));
      const sinRecepcion = tipoMov === "Todos" ? g.sinRecepcion.filter((s) => (!desde || (s.fila["Fecha"] || "") >= desde) && (artTxt || matchTexto(s.fila))) : [];
      if (!lotes.length && !sinRecepcion.length) return;
      if (!m.has(g.artKey)) m.set(g.artKey, { artKey: g.artKey, art: g.art, un: g.un, familia: g.familia, deps: [], recibido: 0, usado: 0, sinCant: 0, nLotes: 0, nSin: 0 });
      const a = m.get(g.artKey);
      // "Usado" incluye lo que salió sin una recepción que lo cubra, para que "Queda" sea el saldo
      // de Existencias (pedido del usuario, 22/12/2026)
      const sinCant = sinRecepcion.reduce((t, x) => t + x.cant, 0);
      const recibido = lotes.reduce((t, l) => t + l.cant, 0), usado = lotes.reduce((t, l) => t + l.usado, 0) + sinCant;
      a.deps.push({ dep: g.dep, lotes, sinRecepcion, recibido, usado, sinCant });
      a.recibido += recibido; a.usado += usado; a.sinCant += sinCant; a.nLotes += lotes.length; a.nSin += sinRecepcion.length;
    });
    return Array.from(m.values()).map((a) => ({ ...a, deps: a.deps.sort((x, y) => x.dep.localeCompare(y.dep)) }))
      .sort((a, b) => a.familia.localeCompare(b.familia) || a.art.localeCompare(b.art));
  }, [vista, filasHasta, desde, tipoMov, buscarQ]); // eslint-disable-line react-hooks/exhaustive-deps
  const kpisRecep = useMemo(() => {
    const lotes = recepciones.flatMap((a) => a.deps.flatMap((d) => d.lotes));
    return {
      recepciones: lotes.length,
      articulos: recepciones.length,
      proveedores: new Set(lotes.filter((l) => l.fila.clase === "ingreso" && l.fila["Persona"]).map((l) => l.fila["Persona"])).size,
      sinUsar: lotes.filter((l) => l.usado < 0.005).length,
      sinRecepcion: recepciones.reduce((t, a) => t + a.nSin, 0),
    };
  }, [recepciones]);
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
  useEffect(() => { setPage(1); }, [tipo, admin, deposito, familia, buscarQ, tipoMov, desde, hasta]);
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
  const r2 = (v) => Math.round((v || 0) * 100) / 100;
  const libro = (data, hoja, archivo) => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(data), hoja);
    XLSX.writeFile(wb, archivo);
  };
  const exportarPeriodo = () => {
    const data = [];
    periodo.articulos.forEach((a) => a.deps.forEach((e) => data.push({
      Tipo: a.tipo, Familia: a.familia, Articulo: a.art, "Un.": a.un, Deposito: e.dep,
      Inicial: r2(e.inicial), ...Object.fromEntries(CLASES_PERIODO.map((c) => [CLASES[c].label, r2(e.comp[c])])),
      Final: r2(e.final), Movimientos: e.movs,
    })));
    libro(data, "Período", `stock_periodo_${periodo.desdeEf || fechaMin}_${fechaRef}.xlsx`);
  };
  const exportarRecepcion = () => {
    const data = [];
    recepciones.forEach((a) => a.deps.forEach((d) => {
      const base = { Familia: a.familia, Articulo: a.art, "Un.": a.un, Deposito: d.dep };
      d.lotes.forEach((l) => {
        const rec = { ...base, "Fecha recepción": fmtFecha(l.fecha), "Tipo recepción": l.fila["Tipo mov."], "Comprobante recepción": compTxt(l.fila),
          "Proveedor u origen": origenTxt(l.fila), Recibido: r2(l.cant), "Usado total": r2(l.usado), Queda: r2(l.cant - l.usado) };
        const usos = l.usos.length ? l.usos : [null];
        usos.forEach((u) => data.push({ ...rec,
          "Fecha uso": u ? fmtFecha(u.fila["Fecha"]) : "", "Tipo uso": u ? u.fila["Tipo mov."] : "", "Comprobante uso": u ? compTxt(u.fila) : "",
          "Dónde se usó": u ? destinoTxt(u.fila) : "", OTA: u ? u.fila["Descrip. OTA"] : "", "Cantidad usada": u ? r2(u.cant) : "", Días: u ? u.dias : "" }));
      });
      d.sinRecepcion.forEach((x) => data.push({ ...base, "Fecha recepción": "", "Tipo recepción": "Sin recepción que lo cubra", "Comprobante recepción": "",
        "Proveedor u origen": "", Recibido: "", "Usado total": "", Queda: "",
        "Fecha uso": fmtFecha(x.fila["Fecha"]), "Tipo uso": x.fila["Tipo mov."], "Comprobante uso": compTxt(x.fila),
        "Dónde se usó": destinoTxt(x.fila), OTA: x.fila["Descrip. OTA"], "Cantidad usada": r2(x.cant), Días: "" }));
    }));
    libro(data, "Recepción y uso", `stock_recepcion_uso_${fechaRef}.xlsx`);
  };
  const exportarAportes = () => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(aportes.articulos.map((a) => ({
      Tipo: a.tipo, Familia: a.familia, Articulo: a.art, "Un.": a.un,
      ...Object.fromEntries(aportes.socios.map((x) => [x, r2(a.socios[x])])),
      "Propio (organización)": r2(a.propio), Ingresado: r2(a.ingresado), Usado: r2(a.usado), Saldo: r2(a.saldo),
    }))), "Por artículo");
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(aportes.articulos.flatMap((a) => a.aportes.map((r) => ({
      Fecha: fmtFecha(r["Fecha"]), Admin: r["Admin"], Socio: nombreSocio(socioDe(r)), Familia: a.familia, Articulo: a.art, "Un.": a.un,
      "Tipo mov.": r["Tipo mov."], Comprobante: compTxt(r), Deposito: r["Deposito"], Proveedor: r["Persona"], Concepto: r["Concepto"], Cantidad: r2(r.cant),
    })))), "Aportes");
    XLSX.writeFile(wb, `stock_aportes_${fechaRef}.xlsx`);
  };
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
    const f = [["Modo", NOMBRE_VISTA[vista]]];
    if (tipo !== "Todos") f.push(["Tipo", tipo]);
    if (tipoMov !== "Todos" && vista !== "periodo" && vista !== "aportes") f.push([vista === "recepcion" ? "Recepciones" : "Movimientos", tipoMov]);
    if (admin !== "Todos") f.push(["Admin", admin]);
    if (deposito !== "Todos") f.push(["Depósito", deposito]);
    if (familia !== "Todos") f.push(["Familia", familia]);
    if (buscar.trim()) f.push(["Búsqueda", `"${buscar.trim()}"`]);
    if (vista === "recepcion") f.push(["Período", `${desde ? fmtFecha(desde) : "inicio"} – ${fmtFecha(fechaRef)}`]);
    else if (vista === "periodo") f.push(["Período", periodoTxt.replace(" al ", " – ")]);
    else if (vista === "aportes") { f.push(["Período", aportesTxt.replace(" al ", " – ")]); if (socio !== "Todos") f.push(["Socio", nombreSocio(socio)]); }
    else { f.push(["Stock al", fmtFecha(fechaRef)]); if (!soloStock) f.push(["Artículos", "también con saldo cero"]); }
    return f;
  };
  const exportarPDF = async (modo, opciones = {}) => {
    const sangria = (t, n = 6) => ({ content: t, styles: { cellPadding: { top: 1.4, bottom: 1.4, left: n, right: 1.4 } } });
    const rojo = (v) => (v < -0.005 ? { textColor: [161, 70, 47] } : {});
    const tExist = {
      titulo: "Existencias por artículo", nota: `Stock al ${fmtFecha(fechaRef)}. Debajo de cada artículo, su saldo en cada depósito y cómo se compone${opciones.movimientos ? ", con los movimientos que lo forman (el cierre no suma)" : ""}.`,
      head: ["Familia / Artículo", "Un.", "Depósitos / composición", "Saldo", "Últ. ingreso", "Últ. egreso"],
      align: [null, null, null, "right", null, null],
      body: (() => {
        const out = [];
        let fam = null;
        articulos.forEach((a) => {
          if (a.familia !== fam) { fam = a.familia; out.push(filaGrupo(fam, 6)); }
          out.push([sangria(a.art), a.un, "",
            { content: fmtQ(a.total), styles: { fontStyle: "bold", ...rojo(a.total) } }, fmtFecha(a.ultIngreso) || "-", fmtFecha(a.ultEgreso) || "-"]);
          const movs = opciones.movimientos ? kardex(filasPorArt.get(a.artKey) || []) : [];
          a.deps.forEach((e) => {
            out.push([
              sangria(e.dep, 12), "", CLASES_SALDO.filter((c) => Math.abs(e.comp[c] || 0) > 0.005).map((c) => `${CLASES[c].label} ${fmtSigno(e.comp[c])}`).join(" · "),
              { content: fmtQ(e.saldo), styles: rojo(e.saldo) }, fmtFecha(e.ultIngreso) || "-", fmtFecha(e.ultEgreso) || "-",
            ]);
            if (ordenDetalle === "fecha") movs.filter((r) => r["Deposito"] === e.dep).forEach((r) => out.push([
              { ...sangria(`${fmtFecha(r["Fecha"])} ${r["Tipo mov."] || etiquetaClase(r)}${r.clase === "cierre" ? " (no suma)" : ""}`, 18), styles: { ...sangria("", 18).styles, fontSize: 6.5, textColor: [107, 94, 79] } },
              "", { content: [compTxt(r), r["Concepto"] || r["Persona"], r["Descrip. OTA"]].filter(Boolean).join(" · "), styles: { fontSize: 6.5, textColor: [107, 94, 79] } },
              { content: fmtSigno(r.cant), styles: { fontSize: 6.5 } }, "", { content: `saldo ${fmtQ(r.saldoArt)}`, styles: { fontSize: 6.5, textColor: [107, 94, 79] } },
            ]));
            else agruparPorTipo(movs.filter((r) => r["Deposito"] === e.dep)).forEach((g) => {
              out.push([{ ...sangria(`${g.tipo}${g.filas[0].clase === "cierre" ? " (no suma)" : ""} · ${g.filas.length} mov.`, 16), styles: { ...sangria("", 16).styles, fontSize: 7, fontStyle: "bold" } },
                "", "", { content: fmtSigno(g.ingreso - g.egreso), styles: { fontSize: 7, fontStyle: "bold" } }, "", ""]);
              g.filas.forEach((r) => out.push([
                { ...sangria(fmtFecha(r["Fecha"]), 22), styles: { ...sangria("", 22).styles, fontSize: 6.5, textColor: [107, 94, 79] } },
                "", { content: [compTxt(r), r["Concepto"] || r["Persona"], r["Descrip. OTA"]].filter(Boolean).join(" · "), styles: { fontSize: 6.5, textColor: [107, 94, 79] } },
                { content: fmtSigno(r.cant), styles: { fontSize: 6.5 } }, "", "",
              ]));
            });
          });
        });
        return out;
      })(),
    };
    const gris = { fontSize: 6.5, textColor: [107, 94, 79] };
    const tRecep = {
      titulo: "Recepción y uso", nota: "Cada recepción con los usos que se le asignaron en orden de llegada (primero entrado, primero usado). Días = desde la recepción hasta el uso. Usado incluye lo que salió sin una recepción que lo cubra, así Queda es igual al saldo de Existencias.",
      head: ["Artículo / Depósito / Recepción", "Comprobante", "Proveedor u origen / Dónde se usó", "Recibido", "Usado", "Queda"],
      align: [null, null, null, "right", "right", "right"],
      body: (() => {
        const out = [];
        let fam = null;
        recepciones.forEach((a) => {
          if (a.familia !== fam) { fam = a.familia; out.push(filaGrupo(fam, 6)); }
          out.push([{ ...sangria(`${a.art} (${a.un})`), styles: { ...sangria("").styles, fontStyle: "bold" } }, "", "", fmtQ(a.recibido), fmtQ(a.usado), fmtQ(a.recibido - a.usado)]);
          a.deps.forEach((d) => {
            out.push([sangria(d.dep, 10), "", "", fmtQ(d.recibido), fmtQ(d.usado), fmtQ(d.recibido - d.usado)]);
            d.lotes.forEach((l) => {
              out.push([sangria(`${fmtFecha(l.fecha)} ${l.fila["Tipo mov."] || ""}`, 14), compTxt(l.fila), origenTxt(l.fila), fmtQ(l.cant), fmtQ(l.usado), fmtQ(l.cant - l.usado)]);
              l.usos.forEach((u) => out.push([{ ...sangria(`${fmtFecha(u.fila["Fecha"])} ${diasTxt(u.dias)}`, 20), styles: { ...sangria("", 20).styles, ...gris } },
                { content: compTxt(u.fila), styles: gris }, { content: [destinoTxt(u.fila), u.fila["Descrip. OTA"]].filter(Boolean).join(" · "), styles: gris }, "", { content: fmtQ(u.cant), styles: gris }, ""]));
            });
            d.sinRecepcion.forEach((x) => out.push([{ ...sangria(fmtFecha(x.fila["Fecha"]), 20), styles: { ...sangria("", 20).styles, fontSize: 6.5, textColor: [161, 70, 47] } },
              { content: compTxt(x.fila), styles: gris }, { content: `Sin recepción que lo cubra · ${destinoTxt(x.fila)}`, styles: { fontSize: 6.5, textColor: [161, 70, 47] } }, "", { content: fmtQ(x.cant), styles: gris }, ""]));
          });
        });
        return out;
      })(),
    };
    const tPeriodo = {
      titulo: "Resumen por período", nota: `Del ${periodoTxt}. Inicial = apertura y movimientos anteriores al período. Consumos, gastos y traslados enviados van en negativo. El cierre no suma.`,
      head: ["Familia / Artículo / Depósito", "Un.", "Inicial", ...periodo.clases.map((c) => CLASES[c].label), "Final"],
      align: [null, null, "right", ...periodo.clases.map(() => "right"), "right"],
      body: (() => {
        const out = [];
        let fam = null;
        const nc = 4 + periodo.clases.length;
        periodo.articulos.forEach((a) => {
          if (a.familia !== fam) { fam = a.familia; out.push(filaGrupo(fam, nc)); }
          const fila = (x, txt, n, extra = {}) => [{ ...sangria(txt, n), styles: { ...sangria("", n).styles, ...extra } }, x === a ? a.un : "",
            { content: fmtQ(x.inicial), styles: { ...extra, ...rojo(x.inicial) } },
            ...periodo.clases.map((c) => ({ content: fmtSigno(x.comp[c]), styles: extra })),
            { content: fmtQ(x.final), styles: { fontStyle: "bold", ...rojo(x.final) } }];
          out.push(fila(a, a.art, 6, { fontStyle: "bold" }));
          const movsPdf = (e, n) => { if (opciones.movimientos) movsPeriodo(a.artKey, e).forEach((r) => out.push([
            { ...sangria(`${fmtFecha(r["Fecha"])} ${r["Tipo mov."] || etiquetaClase(r)} · ${[compTxt(r), r["Concepto"] || r["Persona"]].filter(Boolean).join(" · ")}`, n), styles: { ...sangria("", n).styles, fontSize: 6.5, textColor: [107, 94, 79] } },
            "", "", ...periodo.clases.map((c) => ({ content: r.clase === c ? fmtSigno(r.cant) : "", styles: { fontSize: 6.5 } })),
            { content: fmtQ(r.saldoPer), styles: { fontSize: 6.5, textColor: [107, 94, 79] } }])); };
          if (a.deps.length > 1) a.deps.forEach((e) => { out.push(fila(e, e.dep, 12, { fontSize: 7, textColor: [107, 94, 79] })); movsPdf(e, 18); });
          else { out[out.length - 1][0].content = `${a.art} · ${a.deps[0].dep}`; movsPdf(a.deps[0], 12); }
        });
        return out;
      })(),
    };
    const tAportes = {
      titulo: "Aportes de los socios", nota: `Del ${aportesTxt}. Comprobantes con Socio distinto de Admin = aportes (positivos) o devoluciones (negativos) de ese socio; los traslados no cuentan. Propio = Admin y Socio iguales: stock de la organización aportado antes o de períodos anteriores. Saldo al ${fmtFecha(fechaRef)}.`,
      head: ["Familia / Artículo", "Un.", ...aportes.socios, "Propio", "Ingresado", "Usado", "Saldo"],
      align: [null, null, ...aportes.socios.map(() => "right"), "right", "right", "right", "right"],
      body: (() => {
        const out = [];
        let fam = null;
        aportes.articulos.forEach((a) => {
          if (a.familia !== fam) { fam = a.familia; out.push(filaGrupo(fam, 6 + aportes.socios.length)); }
          out.push([sangria(a.art), a.un, ...aportes.socios.map((x) => (Math.abs(a.socios[x] || 0) > 0.005 ? fmtQ(a.socios[x]) : "—")), Math.abs(a.propio) > 0.005 ? fmtQ(a.propio) : "—",
            fmtQ(a.ingresado), fmtQ(a.usado), { content: fmtQ(a.saldo), styles: { fontStyle: "bold", ...rojo(a.saldo) } }]);
          if (opciones.movimientos) a.aportes.forEach((r) => out.push([
            { ...sangria(`${fmtFecha(r["Fecha"])} · ${nombreSocio(socioDe(r))}`, 14), styles: { ...sangria("", 14).styles, ...gris } }, "",
            { content: [r["Tipo mov."], compTxt(r), r["Deposito"], r["Persona"]].filter(Boolean).join(" · "), colSpan: aportes.socios.length + 1, styles: gris },
            { content: fmtQ(r.cant), styles: gris }, "", ""]));
        });
        return out;
      })(),
    };
    const tAvisos = avisos.length ? [{
      titulo: "Control de datos", head: ["Aviso", "Detalle"], align: [null, null],
      body: avisos.map((a) => [a.titulo, [a.detalle, ...a.items.slice(0, 12), a.items.length > 12 ? `y ${a.items.length - 12} más` : ""].filter(Boolean).join("\n")]),
    }] : [];
    await generarPDF({
      modo, titulo: vista === "existencias" ? "Stock de Insumos" : `Stock de Insumos · ${NOMBRE_VISTA[vista]}`, cliente: clienteNombre || slug,
      filtros: filtrosTxt(), root: pdfRootRef.current, archivo: "Stock", encabezado: meta?.encabezado,
      modoLabel: modo === "completo" ? `Completo${opciones.movimientos ? " con movimientos" : ""}` : undefined,
      tablas: [...(vista === "recepcion" ? [tRecep] : vista === "periodo" ? [tPeriodo] : vista === "aportes" ? [tAportes] : [tExist]), ...tAvisos],
    });
  };

  const hayFiltros = tipo !== "Todos" || admin !== "Todos" || deposito !== "Todos" || familia !== "Todos" || buscar !== "" || tipoMov !== "Todos" || desde !== "" || hasta !== "" || socio !== "Todos";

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
        <Kpi label="Último movimiento" valor={kpisExist.ultimo ? fmtFecha(kpisExist.ultimo["Fecha"]) : "—"}
          sub={kpisExist.ultimo && (<>
            <div>{[kpisExist.ultimo["Tipo mov."], compTxt(kpisExist.ultimo)].filter(Boolean).join(" · ")}</div>
            <div style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }} title={kpisExist.ultimo["Concepto"] || kpisExist.ultimo["Persona"] || ""}>
              {kpisExist.ultimo["Concepto"] || kpisExist.ultimo["Persona"] || kpisExist.ultimo["Articulo"]}
            </div>
          </>)} />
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
                    </tr>
                    {ab && <DetalleArticulo art={a} filas={filasPorArt.get(a.artKey) || []} colSpan={nCols} filtroMov={filtroMovActivo && !(tipoMov === "Todos" && matchArt(a)) ? matchMov : null} orden={ordenDetalle} onOrden={setOrdenDetalle} />}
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
  // Modo Recepción y uso
  // =========================================================================
  const toggleRec = (k) => setAbiertosRec((p) => ({ ...p, [k]: !p[k] }));
  const vistaRecepcion = (
    <>
      <div data-pdf="resumen" style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(160px,1fr))", gap: 12, marginBottom: 20 }}>
        <Kpi label="Recepciones" valor={fmtNum(kpisRecep.recepciones)} sub={`${fmtNum(kpisRecep.articulos)} artículos`} />
        <Kpi label="Proveedores" valor={fmtNum(kpisRecep.proveedores)} />
        <Kpi label="Recepciones sin usar" valor={fmtNum(kpisRecep.sinUsar)} sub="todavía en el depósito" />
        <Kpi label="Usos sin recepción" valor={fmtNum(kpisRecep.sinRecepcion)} color={kpisRecep.sinRecepcion ? "var(--rust)" : undefined}
          sub={kpisRecep.sinRecepcion ? "salidas sin una entrada que las cubra" : undefined} />
      </div>
      <div data-pdf="pantalla" className="agri-card" style={{ padding: 0, overflow: "hidden", marginBottom: 14 }}>
        <div style={{ padding: "12px 16px", borderBottom: "1px solid var(--line)" }}>
          <Titulo derecha={<>
            <span>{fmtNum(recepciones.length)} artículos · {desde ? `desde ${fmtFecha(desde)} ` : ""}hasta {fmtFecha(fechaRef)} · tocá un artículo para ver qué se recibió y dónde se usó</span>
            <span data-pdf-ignore><button className="agri-btn agri-btn-outline" onClick={exportarRecepcion}><Download size={13} /> Exportar</button></span>
          </>}>
            Recepción y uso
          </Titulo>
        </div>
        <div style={{ overflowX: "auto", maxHeight: 640, overflowY: "auto" }}>
          <table style={{ width: "100%", borderCollapse: "collapse", minWidth: 640 }}>
            <thead>
              <tr>
                <th className="agri-th" style={{ ...thS, width: 22 }} />
                {["Artículo", "Recepciones", "Recibido", "Usado", "Queda"].map((h, i) => (
                  <th key={h} className="agri-th" style={{ ...thS, textAlign: i === 0 ? "left" : "right" }}>{h}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {recepciones.map((a, i) => {
                const ab = !!abiertosRec[a.artKey];
                return (
                  <React.Fragment key={a.artKey}>
                    {(i === 0 || recepciones[i - 1].familia !== a.familia) && (
                      <tr style={{ background: "rgba(75,107,58,0.10)" }}>
                        <td colSpan={6} className="agri-td" style={{ fontSize: 11, fontWeight: 700, padding: "6px 10px", textTransform: "uppercase", letterSpacing: "0.02em" }}>{a.familia}</td>
                      </tr>
                    )}
                    <tr className="agri-tr" onClick={() => toggleRec(a.artKey)} style={{ cursor: "pointer", background: ab ? "rgba(184,132,46,0.12)" : undefined }}>
                      <td className="agri-td" style={{ color: "var(--ink-soft)", padding: "8px 4px 8px 10px" }}>{ab ? <ChevronDown size={14} /> : <ChevronRight size={14} />}</td>
                      <td className="agri-td" style={{ fontSize: 12 }}>{a.art} <span style={{ color: "var(--ink-soft)", fontSize: 11 }}>{a.un}</span>
                        {a.nSin > 0 && <span style={{ color: "var(--rust)", fontSize: 11 }}> · {a.nSin} {a.nSin === 1 ? "uso" : "usos"} sin recepción</span>}
                      </td>
                      <td className="agri-td" style={{ ...tdR, fontSize: 12 }}>{fmtNum(a.nLotes)}</td>
                      <td className="agri-td" style={{ ...tdR, fontSize: 12, color: "var(--green)" }}>{fmtQ(a.recibido)}</td>
                      <td className="agri-td" style={{ ...tdR, fontSize: 12, color: "var(--rust)" }}>{fmtQ(a.usado)}
                        {a.sinCant > 0.005 && <div style={{ fontSize: 10, color: "var(--rust)" }}>{fmtQ(a.sinCant)} sin recepción</div>}
                      </td>
                      <td className="agri-td" style={{ ...tdR, fontWeight: 700, color: colorCant(a.recibido - a.usado) }}>{fmtCant(a.recibido - a.usado, a.un)}</td>
                    </tr>
                    {ab && <DetalleRecepcion art={a} colSpan={6} />}
                  </React.Fragment>
                );
              })}
              {recepciones.length === 0 && <tr><td colSpan={6} className="agri-td" style={{ textAlign: "center", padding: 30, color: "var(--ink-soft)" }}>Ninguna recepción para los filtros aplicados.</td></tr>}
            </tbody>
          </table>
        </div>
      </div>
    </>
  );

  // =========================================================================
  // Modo Período: saldo inicial, movimientos del período y saldo final
  // =========================================================================
  const togglePer = (k) => setAbiertosPer((p) => ({ ...p, [k]: !p[k] }));
  const nColsPer = 4 + periodo.clases.length;
  const celdasPer = (x, peso) => (<>
    <td className="agri-td" style={{ ...tdR, fontSize: 12, color: colorCant(x.inicial) }}>{fmtQ(x.inicial)}</td>
    {periodo.clases.map((c) => {
      const v = x.comp[c] || 0;
      return <td key={c} className="agri-td" style={{ ...tdR, fontSize: 12, color: Math.abs(v) < 0.005 ? "var(--ink-soft)" : v < 0 ? "var(--rust)" : "var(--green)" }}>{fmtSigno(v)}</td>;
    })}
    <td className="agri-td" style={{ ...tdR, fontWeight: peso, color: colorCant(x.final) }}>{x.un ? fmtCant(x.final, x.un) : fmtQ(x.final)}</td>
  </>);
  const vistaPeriodo = (
    <>
      <div data-pdf="resumen" style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(160px,1fr))", gap: 12, marginBottom: 20 }}>
        <Kpi label="Período" valor={<span style={{ fontSize: "0.7em" }}>{periodoTxt}</span>} />
        <Kpi label="Artículos" valor={fmtNum(periodo.articulos.length)} sub="con stock o movimientos en el período" />
        <Kpi label="Movimientos" valor={fmtNum(periodo.nMovs)} sub="en el período, sin apertura ni cierre" />
        <Kpi label="Depósitos con movimientos" valor={fmtNum(periodo.depositos)} />
      </div>
      <div data-pdf="pantalla" className="agri-card" style={{ padding: 0, overflow: "hidden", marginBottom: 14 }}>
        <div style={{ padding: "12px 16px", borderBottom: "1px solid var(--line)" }}>
          <Titulo derecha={<>
            <span>{fmtNum(periodo.articulos.length)} artículos · del {periodoTxt} · tocá un artículo para verlo por depósito</span>
            <span data-pdf-ignore><button className="agri-btn agri-btn-outline" onClick={exportarPeriodo}><Download size={13} /> Exportar</button></span>
          </>}>Resumen por período</Titulo>
        </div>
        <div style={{ overflowX: "auto", maxHeight: 640, overflowY: "auto" }}>
          <table style={{ width: "100%", borderCollapse: "collapse", minWidth: 520 + periodo.clases.length * 100 }}>
            <thead>
              <tr>
                <th className="agri-th" style={{ ...thS, width: 22 }} />
                <th className="agri-th" style={thS}>Artículo</th>
                <th className="agri-th" style={{ ...thS, textAlign: "right" }} title="Apertura y movimientos anteriores al período">Inicial</th>
                {periodo.clases.map((c) => <th key={c} className="agri-th" style={{ ...thS, textAlign: "right" }}>{CLASES[c].label}</th>)}
                <th className="agri-th" style={{ ...thS, textAlign: "right" }}>Final</th>
              </tr>
            </thead>
            <tbody>
              {periodo.articulos.map((a, i) => {
                const ab = !!abiertosPer[a.artKey];
                return (
                  <React.Fragment key={a.artKey}>
                    {(i === 0 || periodo.articulos[i - 1].familia !== a.familia) && (
                      <tr style={{ background: "rgba(75,107,58,0.10)" }}>
                        <td colSpan={nColsPer} className="agri-td" style={{ fontSize: 11, fontWeight: 700, padding: "6px 10px", textTransform: "uppercase", letterSpacing: "0.02em" }}>{a.familia}</td>
                      </tr>
                    )}
                    <tr className="agri-tr" onClick={() => togglePer(a.artKey)} style={{ cursor: "pointer", background: ab ? "rgba(184,132,46,0.12)" : undefined }}>
                      <td className="agri-td" style={{ color: "var(--ink-soft)", padding: "8px 4px 8px 10px" }}>{ab ? <ChevronDown size={14} /> : <ChevronRight size={14} />}</td>
                      <td className="agri-td" style={{ fontSize: 12 }}>{a.art} <span style={{ color: "var(--ink-soft)", fontSize: 11 }}>{a.un}</span>
                        <div style={{ fontSize: 10, color: "var(--ink-soft)" }}>{a.deps.length === 1 ? a.deps[0].dep : `${a.deps.length} depósitos`} · {a.movs} mov.</div>
                      </td>
                      {celdasPer(a, 700)}
                    </tr>
                    {ab && a.deps.map((e) => {
                      const abD = !!abiertosPerDep[e.key];
                      return (
                        <React.Fragment key={e.key}>
                          <tr className="agri-tr" onClick={() => e.movs && setAbiertosPerDep((p) => ({ ...p, [e.key]: !p[e.key] }))}
                            style={{ background: abD ? "rgba(184,132,46,0.10)" : "rgba(184,132,46,0.05)", cursor: e.movs ? "pointer" : "default" }}>
                            <td className="agri-td" />
                            <td className="agri-td" style={{ fontSize: 11, paddingLeft: 14 }}>
                              <span style={{ display: "inline-flex", alignItems: "center", gap: 4 }}>
                                {e.movs ? (abD ? <ChevronDown size={12} /> : <ChevronRight size={12} />) : <span style={{ width: 12 }} />}
                                <strong>{e.dep}</strong> <span style={{ color: "var(--ink-soft)" }}>· {e.movs} mov.</span>
                              </span>
                            </td>
                            {celdasPer({ ...e, un: "" }, 600)}
                          </tr>
                          {abD && movsPeriodo(a.artKey, e).map((r) => (
                            <tr key={r._i} className="agri-tr" style={{ background: "var(--paper-raised)" }}>
                              <td className="agri-td" />
                              <td className="agri-td" style={{ ...tdSm, paddingLeft: 34 }}>
                                <span style={{ fontWeight: 600 }}>{fmtFecha(r["Fecha"]) || "—"}</span> · {r["Tipo mov."] || etiquetaClase(r)}
                                <div style={{ fontSize: 10, color: "var(--ink-soft)" }}>
                                  {[compTxt(r), r["Dep.Contra"] && `${r.cant > 0 ? "desde" : "hacia"} ${r["Dep.Contra"]}`, r["Concepto"] || r["Persona"]].filter(Boolean).join(" · ")}
                                  {r["Descrip. OTA"] && <span style={{ color: "var(--gold)" }}> · {r["Descrip. OTA"]}</span>}
                                </div>
                              </td>
                              <td className="agri-td" />
                              {periodo.clases.map((c) => (
                                <td key={c} className="agri-td" style={{ ...tdSm, ...tdR, color: r.cant < 0 ? "var(--rust)" : "var(--green)" }}>{r.clase === c ? fmtSigno(r.cant) : ""}</td>
                              ))}
                              <td className="agri-td" style={{ ...tdSm, ...tdR, color: colorCant(r.saldoPer) || "var(--ink-soft)" }}>{fmtQ(r.saldoPer)}</td>
                            </tr>
                          ))}
                        </React.Fragment>
                      );
                    })}
                  </React.Fragment>
                );
              })}
              {periodo.articulos.length === 0 && <tr><td colSpan={nColsPer} className="agri-td" style={{ textAlign: "center", padding: 30, color: "var(--ink-soft)" }}>Ningún artículo con stock o movimientos en el período.</td></tr>}
            </tbody>
          </table>
        </div>
      </div>
    </>
  );

  // =========================================================================
  // Modo Aportes: qué aportó cada socio a la organización
  // =========================================================================
  const toggleAp = (k) => setAbiertosAp((p) => ({ ...p, [k]: !p[k] }));
  const nColsAp = 6 + aportes.socios.length;
  const celdaQ = (v, color) => <td className="agri-td" style={{ ...tdR, fontSize: 12, color: Math.abs(v) < 0.005 ? "var(--ink-soft)" : v < 0 ? "var(--rust)" : color }}>{Math.abs(v) < 0.005 ? "—" : fmtQ(v)}</td>;
  const vistaAportes = (
    <>
      <div data-pdf="resumen" style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(160px,1fr))", gap: 12, marginBottom: 20 }}>
        <Kpi label="Socios que aportaron" valor={fmtNum(aportes.socios.length)} sub={aportes.socios.length ? aportes.socios.join(" · ") : "ningún aporte de socios"} />
        <Kpi label="Aportes de socios" valor={fmtNum(aportes.nAportes)} sub="aportes y devoluciones: Socio distinto de Admin" />
        <Kpi label="Ingresos propios" valor={fmtNum(aportes.nPropios)} sub="Admin = Socio: aportado antes o existencia anterior" />
        <Kpi label="Artículos" valor={fmtNum(aportes.articulos.length)} sub={`ingresados del ${aportesTxt}`} />
      </div>

      <div data-pdf="pantalla" className="agri-card" style={{ padding: 0, overflow: "hidden", marginBottom: 14 }}>
        <div style={{ padding: "12px 16px", borderBottom: "1px solid var(--line)" }}>
          <Titulo derecha={<>
            <span>{fmtNum(aportes.articulos.length)} artículos · del {aportesTxt} · tocá un artículo para ver cada aporte</span>
            <span data-pdf-ignore><button className="agri-btn agri-btn-outline" onClick={exportarAportes}><Download size={13} /> Exportar</button></span>
          </>}>Aportes por artículo</Titulo>
        </div>
        <div style={{ overflowX: "auto", maxHeight: 640, overflowY: "auto" }}>
          <table style={{ width: "100%", borderCollapse: "collapse", minWidth: 620 + aportes.socios.length * 110 }}>
            <thead>
              <tr>
                <th className="agri-th" style={{ ...thS, width: 22 }} />
                <th className="agri-th" style={thS}>Artículo</th>
                {aportes.socios.map((x) => <th key={x} className="agri-th" style={{ ...thS, textAlign: "right" }}>{x}</th>)}
                <th className="agri-th" style={{ ...thS, textAlign: "right" }} title="Admin = Socio: stock de la organización aportado antes o de períodos anteriores">Propio</th>
                <th className="agri-th" style={{ ...thS, textAlign: "right" }}>Ingresado</th>
                <th className="agri-th" style={{ ...thS, textAlign: "right" }} title="Consumos, gastos y ajustes negativos del período">Usado</th>
                <th className="agri-th" style={{ ...thS, textAlign: "right" }}>Saldo</th>
              </tr>
            </thead>
            <tbody>
              {aportes.articulos.map((a, i) => {
                const ab = !!abiertosAp[a.artKey];
                return (
                  <React.Fragment key={a.artKey}>
                    {(i === 0 || aportes.articulos[i - 1].familia !== a.familia) && (
                      <tr style={{ background: "rgba(75,107,58,0.10)" }}>
                        <td colSpan={nColsAp} className="agri-td" style={{ fontSize: 11, fontWeight: 700, padding: "6px 10px", textTransform: "uppercase", letterSpacing: "0.02em" }}>{a.familia}</td>
                      </tr>
                    )}
                    <tr className="agri-tr" onClick={() => toggleAp(a.artKey)} style={{ cursor: "pointer", background: ab ? "rgba(184,132,46,0.12)" : undefined }}>
                      <td className="agri-td" style={{ color: "var(--ink-soft)", padding: "8px 4px 8px 10px" }}>{ab ? <ChevronDown size={14} /> : <ChevronRight size={14} />}</td>
                      <td className="agri-td" style={{ fontSize: 12 }}>{a.art} <span style={{ color: "var(--ink-soft)", fontSize: 11 }}>{a.un}</span>
                        <div style={{ fontSize: 10, color: "var(--ink-soft)" }}>{a.aportes.length} {a.aportes.length === 1 ? "ingreso" : "ingresos"}</div>
                      </td>
                      {aportes.socios.map((x) => <React.Fragment key={x}>{celdaQ(a.socios[x] || 0, "var(--green)")}</React.Fragment>)}
                      {celdaQ(a.propio, "var(--ink)")}
                      <td className="agri-td" style={{ ...tdR, fontSize: 12, fontWeight: 600 }}>{fmtQ(a.ingresado)}</td>
                      {celdaQ(a.usado, "var(--rust)")}
                      <td className="agri-td" style={{ ...tdR, fontWeight: 700, color: colorCant(a.saldo) }}>{fmtCant(a.saldo, a.un)}</td>
                    </tr>
                    {ab && (
                      <tr>
                        <td colSpan={nColsAp} style={{ padding: 0, background: "var(--paper)" }}>
                          <div style={{ margin: "0 0 4px 24px", padding: 12, background: "var(--paper-raised)", borderLeft: "3px solid var(--gold)", borderRadius: "0 0 8px 8px" }}>
                            <table style={{ width: "100%", borderCollapse: "collapse", minWidth: 760, border: "1px solid var(--line)" }}>
                              <thead><tr>{["Fecha", "Socio", "Tipo / Comprobante", "Depósito", "Proveedor / Concepto", "Cantidad"].map((h, j) => (
                                <th key={h} className="agri-th" style={{ fontSize: 9, padding: "5px 7px", textAlign: j === 5 ? "right" : "left" }}>{h}</th>))}</tr></thead>
                              <tbody>
                                {a.aportes.map((r) => {
                                  const so = socioDe(r);
                                  return (
                                    <tr key={r._i} className="agri-tr">
                                      <td className="agri-td" style={{ ...tdSm, whiteSpace: "nowrap" }}>{fmtFecha(r["Fecha"]) || "—"}</td>
                                      <td className="agri-td" style={{ ...tdSm, fontWeight: so ? 600 : 400, color: so ? "var(--green)" : "var(--ink-soft)" }}>{nombreSocio(so)}</td>
                                      <td className="agri-td" style={{ ...tdSm, fontSize: 10 }}>{r["Tipo mov."] || etiquetaClase(r)}<div style={{ fontSize: 9, color: "var(--ink-soft)" }}>{compTxt(r)}</div></td>
                                      <td className="agri-td" style={{ ...tdSm, fontSize: 10 }}>{r["Deposito"]}</td>
                                      <td className="agri-td" style={{ ...tdSm, fontSize: 10 }}>{r["Persona"]}{r["Concepto"] && <div style={{ fontSize: 9, color: "var(--ink-soft)" }}>{r["Concepto"]}</div>}</td>
                                      <td className="agri-td" style={{ ...tdSm, ...tdR, fontWeight: 600, color: colorCant(r.cant) }}>{fmtQ(r.cant)}</td>
                                    </tr>
                                  );
                                })}
                              </tbody>
                            </table>
                          </div>
                        </td>
                      </tr>
                    )}
                  </React.Fragment>
                );
              })}
              {aportes.articulos.length === 0 && <tr><td colSpan={nColsAp} className="agri-td" style={{ textAlign: "center", padding: 30, color: "var(--ink-soft)" }}>Ningún ingreso para los filtros aplicados.</td></tr>}
            </tbody>
          </table>
        </div>
      </div>
    </>
  );

  // Detalle de movimientos, colapsable y paginado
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
                  <td className="agri-td" style={{ fontSize: 11, whiteSpace: "nowrap" }}>{compTxt(r)}</td>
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
  const nFiltrosMovil = [deposito, familia, admin, tipoMov].filter((v) => v !== "Todos").length + (buscar.trim() ? 1 : 0) + (desde && conDesde ? 1 : 0) + (hasta ? 1 : 0) + (socio !== "Todos" ? 1 : 0);
  const familiasMovil = useMemo(() => {
    const m = new Map();
    articulos.forEach((a) => { if (!m.has(a.familia)) m.set(a.familia, []); m.get(a.familia).push(a); });
    return Array.from(m.entries());
  }, [articulos]);
  const vistaMovil = (
    <div className="mv">
      <MCabecera meta={meta} modosPdf={modosPdfMovil(MODOS_PDF_STOCK)} onPdf={pdfMovil.pedir}
        nota={vista === "recepcion" ? `hasta ${fmtFecha(fechaRef)}` : vista === "periodo" ? `del ${periodoTxt}` : vista === "aportes" ? `del ${aportesTxt}` : `stock al ${fmtFecha(fechaRef)}`}
        filtrosActivos={nFiltrosMovil} filtrosAbiertos={filtrosMovil} onFiltros={() => setFiltrosMovil((v) => !v)} />
      <MPanelFiltros abierto={filtrosMovil} onCerrar={() => setFiltrosMovil(false)} hayFiltros={nFiltrosMovil > 0}
        onLimpiar={() => { setDeposito("Todos"); setFamilia("Todos"); setAdmin("Todos"); setBuscar(""); setTipoMov("Todos"); setSocio("Todos"); setDesde(""); setHasta(""); }}>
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
        {vista === "aportes" && <MCampoFiltro label="Socio">
          <select className="agri-select" value={socio} onChange={(e) => setSocio(e.target.value)}>
            <option value="Todos">Todos los socios</option>
            {sociosLista.map((x) => <option key={x} value={x}>{x}</option>)}
            <option value="">Propio (organización)</option>
          </select>
        </MCampoFiltro>}
        {vista !== "periodo" && vista !== "aportes" && <MCampoFiltro label={vista === "recepcion" ? "Recepción" : "Movimiento"}>
          <select className="agri-select" value={tipoMov} onChange={(e) => setTipoMov(e.target.value)}>
            <option value="Todos">{vista === "recepcion" ? "Todas las recepciones" : "Todos los movimientos"}</option>
            {tiposMov.map((t) => <option key={t} value={t}>{t}</option>)}
          </select>
        </MCampoFiltro>}
        {conDesde && <MCampoFiltro label="Desde"><input className="agri-input" type="date" value={desde} min={fechaMin} max={hasta || fechaMax} onChange={(e) => setDesde(e.target.value)} /></MCampoFiltro>}
        <MCampoFiltro label={conDesde ? "Hasta" : "Stock al"}><input className="agri-input" type="date" value={hasta} min={fechaMin} max={fechaMax} onChange={(e) => setHasta(e.target.value)} /></MCampoFiltro>
        <MCampoFiltro label="Buscar" ancho>
          <input className="agri-input" placeholder="Artículo, comprobante, concepto…" value={buscar} onChange={(e) => setBuscar(e.target.value)} />
        </MCampoFiltro>
      </MPanelFiltros>
      <MSegmento chico opciones={VISTAS.map(([k, l]) => [k, k === "recepcion" ? "Recepción" : l])} valor={vista} onChange={setVista} />
      {tipos.length > 1 && <MChips valor={tipo} onChange={setTipo} opciones={[["Todos", "Todos"], ...tipos.map((t) => [t, t])]} />}
      {vista === "aportes" ? (<>
        <MKpis>
          <MKpi label="Socios que aportaron" valor={fmtNum(aportes.socios.length)} sub={`${fmtNum(aportes.nAportes)} aportes`} />
          <MKpi label="Ingresos propios" valor={fmtNum(aportes.nPropios)} sub="Admin = Socio" />
        </MKpis>
        <MTarjeta titulo="Aportes por artículo" sub={`Del ${aportesTxt}. Tocá un artículo para ver cada aporte.`}>
          <MLista limite={20} textoMas="Ver todos los artículos" vacio="Sin ingresos" items={aportes.articulos.map((a) => ({
            key: a.artKey, titulo: a.art,
            sub: [...aportes.socios.filter((x) => Math.abs(a.socios[x] || 0) > 0.005).map((x) => `${x} ${fmtQ(a.socios[x])}`), Math.abs(a.propio) > 0.005 ? `propio ${fmtQ(a.propio)}` : ""].filter(Boolean).join(" · "),
            valor: fmtCant(a.ingresado, a.un), valorSub: <span style={{ color: colorCant(a.saldo) }}>saldo {fmtQ(a.saldo)}</span>,
            contenido: () => <MFilas filas={a.aportes.map((r) => [`${fmtFecha(r["Fecha"])} · ${nombreSocio(socioDe(r))}`, fmtQ(r.cant),
              [r["Tipo mov."], compTxt(r), r["Deposito"], r["Persona"]].filter(Boolean).join(" · ")])} />,
          }))} />
        </MTarjeta>
      </>) : vista === "periodo" ? (<>
        <MKpis>
          <MKpi label="Artículos" valor={fmtNum(periodo.articulos.length)} sub="con stock o movimientos" />
          <MKpi label="Movimientos" valor={fmtNum(periodo.nMovs)} sub={`${fmtNum(periodo.depositos)} depósitos`} />
        </MKpis>
        <MTarjeta titulo="Resumen por período" sub={`Del ${periodoTxt}. Tocá un artículo para ver inicial, movimientos y final.`}>
          <MLista limite={20} textoMas="Ver todos los artículos" vacio="Sin movimientos en el período" items={periodo.articulos.map((a) => ({
            key: a.artKey, titulo: a.art, sub: `inicial ${fmtQ(a.inicial)} · ${a.movs} mov.`,
            valor: <span style={{ color: colorCant(a.final) }}>{fmtCant(a.final, a.un)}</span>,
            contenido: () => <>{(a.deps.length > 1 ? [a, ...a.deps] : a.deps).map((x, j) => (
              <div key={j} style={{ marginTop: j ? 10 : 0 }}>
                <MFilas filas={[
                  [<strong>{x === a ? "Todos los depósitos" : x.dep}</strong>, ""],
                  ["Inicial", fmtQ(x.inicial)],
                  ...periodo.clases.filter((c) => Math.abs(x.comp[c] || 0) > 0.005).map((c) => [CLASES[c].label, <span style={{ color: x.comp[c] < 0 ? "var(--rust)" : "var(--green)" }}>{fmtSigno(x.comp[c])}</span>]),
                  ["Final", <span style={{ color: colorCant(x.final) }}>{fmtCant(x.final, a.un)}</span>],
                  ...(x === a ? [] : movsPeriodo(a.artKey, x).map((r) => [<span style={{ paddingLeft: 10, display: "inline-block", fontWeight: 400 }}>{fmtFecha(r["Fecha"])} · {r["Tipo mov."] || etiquetaClase(r)}</span>,
                    <span style={{ color: r.cant < 0 ? "var(--rust)" : "var(--green)" }}>{fmtSigno(r.cant)}</span>,
                    `${[compTxt(r), r["Concepto"] || r["Persona"]].filter(Boolean).join(" · ")} · saldo ${fmtQ(r.saldoPer)}`])),
                ]} />
              </div>
            ))}</>,
          }))} />
        </MTarjeta>
      </>) : vista === "recepcion" ? (<>
        <MKpis>
          <MKpi label="Recepciones" valor={fmtNum(kpisRecep.recepciones)} sub={`${fmtNum(kpisRecep.articulos)} artículos`} />
          <MKpi label="Usos sin recepción" valor={fmtNum(kpisRecep.sinRecepcion)} />
        </MKpis>
        <MTarjeta titulo="Recepción y uso" sub="Tocá un artículo para ver cada recepción y dónde se usó.">
          <MLista limite={20} textoMas="Ver todos los artículos" vacio="Sin recepciones" items={recepciones.map((a) => ({
            key: a.artKey, titulo: a.art, sub: `${a.nLotes} ${a.nLotes === 1 ? "recepción" : "recepciones"} · recibido ${fmtQ(a.recibido)} · usado ${fmtQ(a.usado)}${a.sinCant > 0.005 ? ` (${fmtQ(a.sinCant)} sin recepción)` : ""}`,
            valor: <span style={{ color: colorCant(a.recibido - a.usado) }}>{fmtCant(a.recibido - a.usado, a.un)}</span>,
            contenido: () => <MFilas filas={a.deps.flatMap((d) => d.lotes.map((l) => [
              `${fmtFecha(l.fecha)} · ${d.dep}`, `${fmtQ(l.usado)} / ${fmtQ(l.cant)}`,
              [compTxt(l.fila), origenTxt(l.fila)].filter(Boolean).join(" · ") + (l.usos.length ? ` → ${l.usos.map((u) => `${destinoTxt(u.fila)} ${fmtQ(u.cant)}`).join(" · ")}` : " → sin usar"),
            ]).concat(d.sinRecepcion.map((x) => [`${fmtFecha(x.fila["Fecha"])} · ${d.dep}`, <span style={{ color: "var(--rust)" }}>-{fmtQ(x.cant)}</span>,
              `Sin recepción que lo cubra · ${[compTxt(x.fila), destinoTxt(x.fila)].filter(Boolean).join(" · ")}`])))} />,
          }))} />
        </MTarjeta>
      </>) : (<>
      <MKpis>
        <MKpi label="Artículos con stock" valor={fmtNum(kpisExist.articulos)} sub={`${fmtNum(kpisExist.depositos)} depósitos`} />
        <MKpi label="Saldos negativos" valor={fmtNum(kpisExist.negativos)} />
        {kpisExist.ultimo && <MKpi ancho label="Último movimiento" valor={fmtFecha(kpisExist.ultimo["Fecha"])}>
          <div className="mv-item-sub">{[kpisExist.ultimo["Tipo mov."], compTxt(kpisExist.ultimo)].filter(Boolean).join(" · ")}</div>
          <div className="mv-item-sub">{kpisExist.ultimo["Concepto"] || kpisExist.ultimo["Persona"] || kpisExist.ultimo["Articulo"]}</div>
        </MKpi>}
      </MKpis>
      <MTarjeta titulo="Artículos por depósito" sub="Tocá una familia, después un artículo para ver su stock en cada depósito.">
        <MLista vacio="Sin stock" items={familiasMovil.map(([f, arts]) => ({
          key: f, titulo: f, sub: `${arts.length} ${arts.length === 1 ? "artículo" : "artículos"}`, valor: "",
          contenido: () => (
            <MLista limite={15} textoMas="Ver todos los artículos" items={arts.map((a) => ({
              key: a.artKey, titulo: a.art, sub: `${a.deps.length} ${a.deps.length === 1 ? "depósito" : "depósitos"}`,
              valor: <span style={{ color: colorCant(a.total) }}>{fmtCant(a.total, a.un)}</span>,
              contenido: () => <MovilDetalleArticulo art={a} filas={filasPorArt.get(a.artKey) || []} orden={ordenDetalle} onOrden={setOrdenDetalle}
                filtroMov={filtroMovActivo && !(tipoMov === "Todos" && matchArt(a)) ? matchMov : null} />,
            }))} />
          ),
        }))} />
      </MTarjeta>
      </>)}
      <MVerCompleto detalle="Movimientos que forman el stock de cada depósito, detalle de movimientos y control de datos." />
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
              <div style={{ display: "inline-flex", border: "1px solid var(--ink)", borderRadius: 6, overflow: "hidden" }}>
                {VISTAS.map(([k, l]) => (
                  <button key={k} onClick={() => setVista(k)}
                    style={{ border: "none", padding: "6px 16px", fontSize: 13, fontWeight: 600, cursor: "pointer", font: "inherit", background: vista === k ? "var(--ink)" : "transparent", color: vista === k ? "var(--paper)" : "var(--ink)" }}>
                    {l}
                  </button>
                ))}
              </div>
                          </div>
            <div style={{ display: "flex", flexWrap: "wrap", gap: 8, alignItems: "center" }}>
              <div style={{ position: "relative", flex: "1 1 220px" }}>
                <Search size={14} style={{ position: "absolute", left: 9, top: 10, color: "var(--ink-soft)" }} />
                <input className="agri-input" style={{ width: "100%", paddingLeft: 30 }} value={buscar} onChange={(e) => setBuscar(e.target.value)}
                  placeholder="Buscar artículo, comprobante, concepto, proveedor, OTA…" />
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
              {vista === "aportes" && (
                <select className="agri-select" value={socio} onChange={(e) => setSocio(e.target.value)} title="Socio que aportó (Propio = Admin y Socio iguales)">
                  <option value="Todos">Todos los socios</option>
                  {sociosLista.map((x) => <option key={x} value={x}>{x}</option>)}
                  <option value="">Propio (organización)</option>
                </select>
              )}
              {vista !== "periodo" && vista !== "aportes" && <select className="agri-select" value={tipoMov} onChange={(e) => setTipoMov(e.target.value)}
                title={vista === "recepcion" ? "Tipo de recepción" : "Muestra los artículos y movimientos de ese tipo; los saldos siguen completos"}>
                <option value="Todos">{vista === "recepcion" ? "Todas las recepciones" : "Todos los movimientos"}</option>
                {tiposMov.map((t) => <option key={t} value={t}>{t}</option>)}
              </select>}
              {conDesde && (
                <label style={{ display: "inline-flex", alignItems: "center", gap: 6, fontSize: 12, color: "var(--ink-soft)" }} title={vista === "recepcion" ? "Recepciones desde esa fecha" : "Inicio del período. Vacío = desde la apertura."}>Desde
                  <input className="agri-input" type="date" value={desde} min={fechaMin} max={hasta || fechaMax} onChange={(e) => setDesde(e.target.value)} />
                </label>
              )}
              <label style={{ display: "inline-flex", alignItems: "center", gap: 6, fontSize: 12, color: "var(--ink-soft)" }}
                title={vista === "recepcion" ? "Recepciones y usos hasta esa fecha" : vista === "periodo" ? "Fin del período. Vacío = hasta el último movimiento." : "Stock a esa fecha. Vacío = hasta el último movimiento."}>
                {conDesde ? "Hasta" : "Stock al"}
                <input className="agri-input" type="date" value={hasta} min={fechaMin} max={fechaMax} onChange={(e) => setHasta(e.target.value)} />
              </label>
              {hayFiltros && <button className="agri-btn agri-btn-outline" onClick={resetFiltros}>✕ Limpiar</button>}
            </div>
          </div>

          {tarjetaAvisos}
          {vista === "recepcion" ? vistaRecepcion : vista === "periodo" ? vistaPeriodo : vista === "aportes" ? vistaAportes : vistaExistencias}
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
