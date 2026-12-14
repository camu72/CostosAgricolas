import React, { useState, useEffect, useLayoutEffect, useRef, useCallback, useSyncExternalStore } from "react";
import { SlidersHorizontal, ChevronDown, ChevronUp, ChevronRight, Maximize2 } from "lucide-react";
import { PdfMenu } from "./pdfExport.jsx";

// ---------------------------------------------------------------------------
// Vista para celular (30/11/2026).
// Decisiones del usuario:
//   - se activa sola según el ancho de la pantalla (menos de ANCHO_MOVIL px);
//   - desde el celular se puede pasar al tablero completo (y volver al resumen);
//   - el PDF también se descarga desde el celular;
//   - el portal de perfiles no entra en esta etapa.
// La vista resumen NO calcula nada: cada dashboard le pasa los mismos valores que usa su
// vista completa (filtros, totales, listas), así los números son siempre los mismos.
// El PDF se arma con la vista completa, que se dibuja fuera de la pantalla mientras se genera,
// así el archivo sale igual que desde la computadora.
// ---------------------------------------------------------------------------
export const ANCHO_MOVIL = 768;
const CONSULTA = `(max-width: ${ANCHO_MOVIL - 1}px)`;
const CLAVE_COMPLETO = "gorrion-ver-completo";

// Estado compartido "ver el tablero completo": lo usan App.jsx (barra para volver al resumen)
// y los tres dashboards. Se guarda en sessionStorage, así se mantiene al cambiar de pestaña.
const oyentes = new Set();
let verCompletoActual = (() => { try { return sessionStorage.getItem(CLAVE_COMPLETO) === "1"; } catch (e) { return false; } })();
const avisar = () => oyentes.forEach((f) => f());
function setVerCompleto(v) {
  verCompletoActual = !!v;
  try { if (v) sessionStorage.setItem(CLAVE_COMPLETO, "1"); else sessionStorage.removeItem(CLAVE_COMPLETO); } catch (e) {}
  avisar();
  try { window.scrollTo(0, 0); } catch (e) {}
}
function suscribir(f) {
  oyentes.add(f);
  const mq = typeof window !== "undefined" && window.matchMedia ? window.matchMedia(CONSULTA) : null;
  if (mq) { if (mq.addEventListener) mq.addEventListener("change", f); else mq.addListener(f); }
  return () => {
    oyentes.delete(f);
    if (mq) { if (mq.removeEventListener) mq.removeEventListener("change", f); else mq.removeListener(f); }
  };
}
const esMovilAhora = () => typeof window !== "undefined" && !!window.matchMedia && window.matchMedia(CONSULTA).matches;

export function useModoMovil() {
  const esMovil = useSyncExternalStore(suscribir, esMovilAhora, () => false);
  const verCompleto = useSyncExternalStore(suscribir, () => verCompletoActual, () => false);
  return { esMovil, verCompleto, resumen: esMovil && !verCompleto, setVerCompleto };
}

// PDF desde el celular: pide dibujar la vista completa fuera de la pantalla, espera a que los
// gráficos tomen su tamaño y recién ahí llama al exportarPDF del dashboard (el de siempre).
export function usePdfMovil(exportar) {
  const [pedido, setPedido] = useState(null);
  const exportarRef = useRef(exportar);
  exportarRef.current = exportar;
  const pedir = useCallback((modo, opciones) => new Promise((resolve, reject) => setPedido({ modo, opciones, resolve, reject })), []);
  useEffect(() => {
    if (!pedido) return undefined;
    const t = setTimeout(async () => {
      try { await exportarRef.current(pedido.modo, pedido.opciones); pedido.resolve(); }
      catch (e) { pedido.reject(e); }
      finally { setPedido(null); }
    }, 900);
    return () => clearTimeout(t);
  }, [pedido]);
  return { pedir, generando: !!pedido };
}

// Contenedor de la vista completa mientras se genera el PDF: ancho de computadora, detrás de la página
export function LienzoPdf({ activo, children }) {
  if (!activo) return null;
  return (
    <>
      <div className="mv-lienzo" aria-hidden="true">{children}</div>
      <div className="mv-overlay"><div className="mv-overlay-caja">Generando el PDF…</div></div>
    </>
  );
}

// Los modos del PDF en el celular: todos menos "Lo que se ve en pantalla" (en el celular se ve otra cosa)
export const modosPdfMovil = (modos) => modos.filter((m) => m.key !== "pantalla");

// ---------------------------------------------------------------------------
// Piezas de la vista resumen
// ---------------------------------------------------------------------------
const fmtActualizado = (iso) => {
  const d = iso ? new Date(iso) : null;
  if (!d || isNaN(d)) return "";
  return d.toLocaleString("es-AR", { day: "2-digit", month: "2-digit", year: "numeric", hour: "2-digit", minute: "2-digit" });
};

// Línea de datos + botones Filtros y PDF
export function MCabecera({ meta, nota, modosPdf, onPdf, filtrosActivos, onFiltros, filtrosAbiertos = false }) {
  return (
    <div className="mv-cabecera">
      <div className="mv-cabecera-datos">
        {meta?.updatedAt ? <>Actualizado {fmtActualizado(meta.updatedAt)}</> : "Datos cargados"}
        {nota ? <> · {nota}</> : null}
      </div>
      <div className="mv-cabecera-botones">
        <button className="agri-btn agri-btn-outline mv-btn-filtros" onClick={onFiltros} data-activo={filtrosActivos > 0} data-abierto={filtrosAbiertos} aria-expanded={filtrosAbiertos}>
          <SlidersHorizontal size={14} /> Filtros{filtrosActivos > 0 ? ` (${filtrosActivos})` : ""}
          {filtrosAbiertos ? <ChevronUp size={14} /> : <ChevronDown size={14} />}
        </button>
        <PdfMenu onExport={onPdf} modos={modosPdf} />
      </div>
    </div>
  );
}

// Selector de dos o tres opciones a todo el ancho (Siembra | Cosecha, Labores | Costos, Neto O. | Neto D.)
export function MSegmento({ opciones, valor, onChange, chico = false }) {
  return (
    <div className="mv-segmento" data-chico={chico}>
      {opciones.map(([k, l]) => (
        <button key={k} data-activo={valor === k} onClick={() => onChange(k)}>{l}</button>
      ))}
    </div>
  );
}

// Chips de cultivo con desplazamiento lateral
// opciones: [clave, etiqueta, color?]. Si alguna trae color, los chips llevan el cuadrito de color.
export function MChips({ opciones, valor, onChange, titulo }) {
  const conColor = opciones.some((o) => o[2]);
  const chips = (
    <div className="mv-chips">
      {opciones.map(([k, l, color]) => (
        <button key={k} className={conColor ? "agri-chip agri-chip-color" : "agri-chip"} data-active={valor === k} onClick={() => onChange(k)}>
          {color && <span className="agri-chip-cuadro" style={{ background: color }} />}{l}
        </button>
      ))}
    </div>
  );
  return titulo ? <div><div className="mv-chips-titulo">{titulo}</div>{chips}</div> : chips;
}

export const MKpis = ({ children }) => <div className="mv-kpis">{children}</div>;

// Indicador: "ancho" ocupa las dos columnas; "barra" = porcentaje (0-100) con color opcional
// Valor de un indicador que achica su letra hasta entrar en la caja (1/12/2026: con la letra
// del teléfono agrandada, importes como "US$ 56.789" se salían de la caja).
//  1. baja de a 1 px hasta el 75 % del tamaño del CSS;
//  2. si no entra, el indicador pasa a ocupar el renglón entero y vuelve a probar, hasta el 60 %;
//  3. si ni así entra, deja pasar al renglón de abajo (nunca corta un número).
function ValorAjustado({ children }) {
  const ref = useRef(null);
  useLayoutEffect(() => {
    const el = ref.current;
    if (!el) return undefined;
    const caja = el.closest(".mv-kpi");
    const anchoOriginal = caja ? caja.dataset.ancho === "true" : true;
    const noEntra = () => el.scrollWidth > el.clientWidth + 0.5;
    const achicar = (minimo) => {
      el.style.fontSize = "";
      const base = parseFloat(getComputedStyle(el).fontSize) || 21;
      let t = base;
      while (noEntra() && t > base * minimo) { t -= 1; el.style.fontSize = `${t}px`; }
    };
    const ajustar = () => {
      el.style.whiteSpace = "nowrap";
      if (caja && !anchoOriginal) caja.style.gridColumn = "";
      achicar(0.75);
      if (noEntra() && caja && !anchoOriginal) { caja.style.gridColumn = "1 / -1"; achicar(0.6); }
      else if (noEntra()) achicar(0.6);
      if (noEntra()) el.style.whiteSpace = "normal";
    };
    ajustar();
    if (typeof ResizeObserver === "undefined" || !caja) return undefined;
    // Se vuelve a ajustar si cambia el ancho de la grilla (giro de pantalla, etc.)
    const grilla = caja.parentElement;
    let ancho = grilla.clientWidth;
    const ro = new ResizeObserver(() => { if (grilla.clientWidth !== ancho) { ancho = grilla.clientWidth; ajustar(); } });
    ro.observe(grilla);
    return () => ro.disconnect();
  }, [children]);
  return <div ref={ref} className="mv-kpi-valor">{children}</div>;
}

export function MKpi({ label, valor, sub, barra, colorBarra, ancho = false, children }) {
  return (
    <div className="agri-card mv-kpi" data-ancho={ancho}>
      <div className="agri-kpi-label">{label}</div>
      {valor !== undefined && <ValorAjustado>{valor}</ValorAjustado>}
      {barra !== undefined && (
        <div className="mv-barra-fondo" style={{ marginTop: 6 }}>
          <div style={{ width: `${Math.max(0, Math.min(100, barra))}%`, background: colorBarra || "var(--green)" }} />
        </div>
      )}
      {children}
      {sub && <div className="mv-kpi-sub">{sub}</div>}
    </div>
  );
}

export function MTarjeta({ titulo, sub, children, derecha }) {
  return (
    <div className="agri-card mv-tarjeta">
      {(titulo || derecha) && (
        <div className="mv-tarjeta-titulo">
          <span>{titulo}</span>
          {derecha}
        </div>
      )}
      {sub && <div className="mv-tarjeta-sub">{sub}</div>}
      {children}
    </div>
  );
}

// Barras horizontales livianas (sin gráfico): una fila por ítem, con el valor escrito. Sin pista de fondo:
// sólo se dibuja la parte llena (pedido del usuario, 14/12/2026).
// items: [{ key, label, valor, texto, detalle?, color? }]
export function MBarras({ items, vacio = "Sin datos", max }) {
  if (!items.length) return <div className="mv-vacio">{vacio}</div>;
  const tope = max || Math.max(...items.map((i) => Math.abs(i.valor) || 0), 0) || 1;
  return (
    <div className="mv-barras">
      {items.map((i) => (
        <div key={i.key || i.label} className="mv-barra-fila">
          <div className="mv-barra-encabezado">
            <span className="mv-barra-label">
              {i.color && <span className="mv-punto" style={{ background: i.color }} />}
              {i.label}
            </span>
            <span className="mv-barra-texto">{i.texto}</span>
          </div>
          <div className="mv-barra-fondo">
            <div style={{ width: `${Math.max(0, Math.min(100, ((Math.abs(i.valor) || 0) / tope) * 100))}%`, background: i.color || "var(--green)" }} />
          </div>
          {i.detalle && <div className="mv-barra-detalle">{i.detalle}</div>}
        </div>
      ))}
    </div>
  );
}

// Lista desplegable (Campo → lotes, depósitos, lotes de costos).
// items: [{ key, titulo, sub?, valor, valorSub?, pct?, colorPct?, contenido?: () => ReactNode }]
// abiertoInicial: clave del ítem que arranca desplegado (p. ej. "planta" en Stock por depósito)
export function MLista({ items, vacio = "Sin datos", limite = 0, textoMas = "Ver todos", abiertoInicial }) {
  // Con un solo ítem desplegable (p. ej. un perfil de un solo campo) se muestra abierto
  const [abierto, setAbierto] = useState(() => (abiertoInicial !== undefined && items.some((it) => it.key === abiertoInicial)
    ? abiertoInicial
    : items.length === 1 && typeof items[0].contenido === "function" ? items[0].key : null));
  const [todos, setTodos] = useState(false);
  if (!items.length) return <div className="mv-vacio">{vacio}</div>;
  const visibles = limite && !todos ? items.slice(0, limite) : items;
  return (
    <div className="mv-lista">
      {visibles.map((it) => {
        const ab = abierto === it.key;
        const desplegable = typeof it.contenido === "function";
        return (
          <div key={it.key} className="mv-item" data-abierto={ab}>
            <button className="mv-item-cabeza" onClick={() => desplegable && setAbierto(ab ? null : it.key)} style={{ cursor: desplegable ? "pointer" : "default" }}>
              {desplegable && <span className="mv-item-flecha">{ab ? <ChevronDown size={15} /> : <ChevronRight size={15} />}</span>}
              <span className="mv-item-texto">
                <span className="mv-item-titulo">
                  {/* color: un punto; colores: uno por cultivo (lote con dos cultivos) */}
                  {(it.colores || (it.color ? [it.color] : [])).map((c, i) => <span key={i} className="mv-punto" style={{ background: c, marginRight: i < (it.colores || []).length - 1 ? -3 : 0 }} />)}
                  {it.titulo}
                </span>
                {it.sub && <span className="mv-item-sub">{it.sub}</span>}
              </span>
              <span className="mv-item-valor">
                <span>{it.valor}</span>
                {it.valorSub && <span className="mv-item-sub" style={{ textAlign: "right" }}>{it.valorSub}</span>}
              </span>
            </button>
            {it.pct !== undefined && it.pct !== null && (
              <div className="mv-barra-fondo mv-item-barra" style={desplegable ? undefined : { marginLeft: 0 }}>
                <div style={{ width: `${Math.max(0, Math.min(100, it.pct))}%`, background: it.colorPct || (it.pct >= 99.5 ? "var(--green)" : "var(--gold)") }} />
              </div>
            )}
            {ab && <div className="mv-item-cuerpo">{it.contenido()}</div>}
          </div>
        );
      })}
      {limite > 0 && items.length > limite && (
        <button className="mv-mas" onClick={() => setTodos((v) => !v)}>
          {todos ? "Ver menos" : `${textoMas} (${items.length})`}
        </button>
      )}
    </div>
  );
}

// Filas simples "etiqueta … valor" dentro de un ítem desplegado
export function MFilas({ filas }) {
  return (
    <div className="mv-filas">
      {filas.filter(Boolean).map(([l, v, extra], i) => (
        <div key={i} className="mv-fila">
          <span>{l}{extra && <span className="mv-item-sub" style={{ display: "block" }}>{extra}</span>}</span>
          <span>{v}</span>
        </div>
      ))}
    </div>
  );
}

// Panel de filtros plegado debajo del botón "Filtros" (30/11/2026: antes subía desde abajo y
// en algunos celulares quedaba más ancho que la pantalla). Los filtros se aplican al elegirlos;
// "Aplicar" pliega el panel.
export function MPanelFiltros({ abierto, onCerrar, onLimpiar, hayFiltros, children }) {
  if (!abierto) return null;
  return (
    <div className="agri-card mv-filtros" role="region" aria-label="Filtros">
      <div className="mv-filtros-grilla">{children}</div>
      <div className="mv-filtros-pie">
        <button className="agri-btn agri-btn-outline" disabled={!hayFiltros} onClick={onLimpiar} style={{ opacity: hayFiltros ? 1 : 0.5 }}>Limpiar</button>
        <button className="agri-btn" onClick={onCerrar}>Aplicar</button>
      </div>
    </div>
  );
}

// Un filtro: media fila (dos por renglón) o, con "ancho", el renglón entero
export function MCampoFiltro({ label, ancho = false, children }) {
  return (
    <label className="mv-campo-filtro" data-ancho={ancho}>
      <span>{label}</span>
      {children}
    </label>
  );
}

// Botón al pie del resumen: pasa al tablero completo
export function MVerCompleto({ detalle }) {
  const { setVerCompleto } = useModoMovil();
  return (
    <div className="mv-completo">
      <button className="agri-btn agri-btn-outline" onClick={() => setVerCompleto(true)}>
        <Maximize2 size={14} /> Ver tablero completo
      </button>
      {detalle && <div className="mv-kpi-sub" style={{ textAlign: "center" }}>{detalle}</div>}
    </div>
  );
}

// Barra que se ve en el celular cuando se eligió el tablero completo (la muestra App.jsx)
export function MAvisoCompleto() {
  const { esMovil, verCompleto, setVerCompleto } = useModoMovil();
  if (!esMovil || !verCompleto) return null;
  return (
    <div className="mv-aviso-completo">
      <span>Estás viendo el tablero completo</span>
      <button className="agri-btn" onClick={() => setVerCompleto(false)}>Ver resumen</button>
    </div>
  );
}

// ---------------------------------------------------------------------------
// Estilos de la vista para celular (se suman a los de App.jsx)
// ---------------------------------------------------------------------------
export const ESTILOS_MOVIL = `
  .mv { display: flex; flex-direction: column; gap: 12px; padding-bottom: 8px; }
  .mv-cabecera { display: flex; flex-direction: column; gap: 8px; }
  .mv-cabecera-datos { font-size: 12px; color: var(--ink-soft); }
  .mv-cabecera-botones { display: flex; gap: 8px; }
  .mv-cabecera-botones > .agri-btn, .mv-cabecera-botones > div { flex: 1; }
  .mv-cabecera-botones > div > .agri-btn { width: 100%; justify-content: center; }
  .mv-btn-filtros { justify-content: center; }
  .mv-btn-filtros[data-activo="true"] { border-color: var(--green); color: var(--green); }
  .mv-segmento { display: flex; border: 1px solid var(--ink); border-radius: 7px; overflow: hidden; }
  .mv-segmento button { flex: 1; border: none; padding: 9px 6px; font: inherit; font-size: 14px; font-weight: 600; cursor: pointer; background: transparent; color: var(--ink); }
  .mv-segmento button[data-activo="true"] { background: var(--ink); color: var(--paper); }
  .mv-segmento[data-chico="true"] button { padding: 6px; font-size: 13px; }
  .mv-chips { display: flex; gap: 6px; overflow-x: auto; padding-bottom: 2px; margin: 0 -10px; padding-left: 10px; padding-right: 10px; scrollbar-width: none; }
  .mv-chips::-webkit-scrollbar { display: none; }
  .mv-chips .agri-chip { white-space: nowrap; flex: 0 0 auto; }
  .mv-chips-titulo { font-size: 11px; color: var(--ink-soft); font-weight: 600; margin: 0 0 4px; }
  .mv-kpis { display: grid; grid-template-columns: 1fr 1fr; gap: 8px; }
  .mv-kpi { padding: 11px 12px; min-width: 0; }
  .mv-kpi[data-ancho="true"] { grid-column: 1 / -1; }
  .mv-kpi-valor { font-size: 21px; font-weight: 700; margin-top: 2px; font-variant-numeric: tabular-nums; line-height: 1.15; white-space: nowrap; overflow: hidden; }
  .mv-kpi-sub { font-size: 11.5px; color: var(--ink-soft); margin-top: 4px; line-height: 1.35; }
  .mv-tarjeta { padding: 14px 12px; }
  .mv-tarjeta-titulo { display: flex; justify-content: space-between; align-items: baseline; gap: 8px; font-size: 15px; font-weight: 600; }
  .mv-tarjeta-sub { font-size: 11.5px; color: var(--ink-soft); margin-top: 2px; }
  .mv-tarjeta > .mv-barras, .mv-tarjeta > .mv-lista, .mv-tarjeta > .mv-vacio { margin-top: 10px; }
  .mv-barras { display: flex; flex-direction: column; gap: 10px; }
  .mv-barra-encabezado { display: flex; justify-content: space-between; gap: 8px; font-size: 13px; margin-bottom: 4px; }
  .mv-barra-label { display: inline-flex; align-items: center; gap: 6px; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .mv-barra-texto { font-weight: 700; white-space: nowrap; font-variant-numeric: tabular-nums; }
  .mv-barra-detalle { font-size: 11.5px; color: var(--ink-soft); margin-top: 3px; }
  .mv-barra-fondo { height: 7px; border-radius: 4px; overflow: hidden; display: flex; }
  .mv-barra-fondo > div { height: 100%; border-radius: 4px; min-width: 2px; }
  .mv-punto { width: 9px; height: 9px; border-radius: 2px; display: inline-block; flex: 0 0 auto; }
  .mv-lista { display: flex; flex-direction: column; }
  .mv-item { border-top: 1px solid var(--line); padding: 9px 0; }
  .mv-item:first-child { border-top: none; }
  .mv-item-cabeza { display: flex; align-items: flex-start; gap: 6px; width: 100%; background: none; border: none; padding: 0; font: inherit; color: var(--ink); text-align: left; }
  .mv-item-flecha { color: var(--ink-soft); padding-top: 1px; flex: 0 0 auto; }
  .mv-item-texto { flex: 1; min-width: 0; display: flex; flex-direction: column; }
  .mv-item-titulo { font-size: 14px; font-weight: 600; display: inline-flex; align-items: center; gap: 6px; overflow-wrap: anywhere; min-width: 0; }
  .mv-item-sub { font-size: 11.5px; color: var(--ink-soft); font-weight: 400; margin-top: 1px; overflow-wrap: anywhere; }
  .mv-item-valor { display: flex; flex-direction: column; align-items: flex-end; font-size: 14px; font-weight: 700; white-space: nowrap; font-variant-numeric: tabular-nums; }
  .mv-item-barra { margin: 6px 0 0 21px; height: 5px; }
  .mv-item-cuerpo { margin: 8px 0 2px 21px; padding: 8px 10px; background: var(--paper); border-radius: 6px; }
  .mv-item-cuerpo .mv-item { padding: 7px 0; }
  .mv-item-cuerpo .mv-item-titulo { font-size: 13px; }
  .mv-item-cuerpo .mv-item-valor { font-size: 13px; }
  .mv-filas { display: flex; flex-direction: column; }
  .mv-fila { display: flex; justify-content: space-between; gap: 10px; font-size: 13px; padding: 5px 0; border-top: 1px solid var(--line); }
  .mv-fila:first-child { border-top: none; }
  .mv-fila > span:last-child { font-weight: 600; text-align: right; font-variant-numeric: tabular-nums; white-space: nowrap; }
  .mv-lote { display: flex; flex-direction: column; gap: 8px; }
  .mv-lote-tabs { display: flex; gap: 6px; flex-wrap: wrap; }
  .mv-lote-tabs .agri-chip { padding: 4px 10px; font-size: 12px; }
  .mv-mov-grupo { background: var(--paper-raised); border: 1px solid var(--line); border-radius: 6px; padding: 8px 9px; }
  .mv-mov-cabeza { display: flex; justify-content: space-between; align-items: baseline; gap: 8px; font-size: 13px; font-weight: 700; }
  .mv-mov-ota { font-size: 11px; color: var(--gold); font-weight: 500; white-space: nowrap; }
  .mv-mov-labor { font-size: 11.5px; color: var(--ink-soft); margin-top: 1px; }
  .mv-mov-labor b { color: var(--ink); font-weight: 600; }
  .mv-mov-fila { display: flex; justify-content: space-between; gap: 10px; padding: 6px 0 0; margin-top: 6px; border-top: 1px dashed var(--line); font-size: 12.5px; }
  .mv-mov-concepto { display: flex; flex-direction: column; min-width: 0; }
  .mv-mov-rubro { font-size: 10.5px; color: var(--ink-soft); text-transform: uppercase; letter-spacing: 0.02em; margin-bottom: 1px; }
  .mv-mov-cant { display: flex; flex-direction: column; align-items: flex-end; font-weight: 700; white-space: nowrap; font-variant-numeric: tabular-nums; }
  .mv-mov-dosis { font-size: 11px; color: var(--ink-soft); font-weight: 500; }
  .mv-grupo-rubro { margin-top: 12px; }
  .mv-grupo-rubro + .mv-grupo-rubro { padding-top: 12px; border-top: 1px solid var(--line); }
  .mv-grupo-rubro-titulo { display: flex; justify-content: space-between; align-items: baseline; gap: 8px; font-size: 13px; font-weight: 700; text-transform: uppercase; letter-spacing: 0.03em; margin-bottom: 8px; flex-wrap: wrap; }
  .mv-grupo-rubro-titulo > span:first-child { display: inline-flex; align-items: center; gap: 6px; }
  .mv-grupo-rubro-ha { font-weight: 500; color: var(--ink-soft); text-transform: none; letter-spacing: 0; }
  .mv-mas { margin-top: 6px; background: none; border: none; color: var(--teal); font: inherit; font-size: 13px; font-weight: 600; padding: 6px 0; cursor: pointer; }
  .mv-vacio { font-size: 13px; color: var(--ink-soft); padding: 14px 0; text-align: center; }
  .mv-nota { font-size: 11.5px; color: var(--ink-soft); line-height: 1.4; }
  .mv-completo { display: flex; flex-direction: column; align-items: stretch; gap: 6px; margin-top: 6px; }
  .mv-completo .agri-btn { justify-content: center; padding: 11px 14px; }
  .mv-btn-filtros[data-abierto="true"] { background: var(--ink); color: var(--paper); border-color: var(--ink); }
  .mv-filtros { padding: 10px; min-width: 0; }
  .mv-filtros-grilla { display: grid; grid-template-columns: minmax(0, 1fr) minmax(0, 1fr); gap: 8px; }
  .mv-campo-filtro { display: flex; flex-direction: column; gap: 3px; font-size: 11px; color: var(--ink-soft); font-weight: 600; min-width: 0; }
  .mv-campo-filtro[data-ancho="true"] { grid-column: 1 / -1; }
  .mv-campo-filtro .agri-select, .mv-campo-filtro .agri-input { width: 100%; min-width: 0; max-width: 100%; box-sizing: border-box; font-size: 13px; padding: 6px 8px; height: 34px; text-overflow: ellipsis; }
  .mv-campo-filtro input[type="date"] { padding: 4px 6px; -webkit-appearance: none; appearance: none; }
  .mv-filtros-pie { display: flex; gap: 8px; margin-top: 10px; }
  .mv-filtros-pie .agri-btn { flex: 1; justify-content: center; padding: 8px 12px; }
  /* iPhone: con letra menor a 16px Safari agranda la página al tocar un filtro */
  @supports (-webkit-touch-callout: none) {
    .mv-campo-filtro .agri-select, .mv-campo-filtro .agri-input { font-size: 16px; }
  }
  .mv-aviso-completo { display: flex; align-items: center; justify-content: space-between; gap: 10px; background: var(--paper-raised); border: 1px solid var(--line); border-radius: 6px; padding: 8px 10px; margin-bottom: 12px; font-size: 12.5px; color: var(--ink-soft); }
  .mv-aviso-completo .agri-btn { padding: 6px 10px; white-space: nowrap; }
  .mv-lienzo { position: fixed; top: 0; left: 0; width: 1180px; z-index: -1; pointer-events: none; }
  .mv-lienzo .agri-kpi-value { font-size: 20px; }
  .mv-overlay { position: fixed; inset: 0; z-index: 70; background: rgba(246,241,226,0.92); display: flex; align-items: center; justify-content: center; }
  .mv-overlay-caja { background: var(--paper-raised); border: 1px solid var(--line); border-radius: 8px; padding: 16px 22px; font-size: 14px; font-weight: 600; box-shadow: 0 6px 18px rgba(43,33,24,0.14); }

  /* Portal (Mis perfiles / Panel de administrador) en el celular */
  .pm-tarjeta { padding: 12px; display: flex; flex-direction: column; gap: 10px; min-width: 0; }
  .pm-nombre { font-weight: 700; font-size: 17px; line-height: 1.2; }
  .pm-link { font-size: 11.5px; color: var(--ink-soft); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; margin-top: 2px; }
  .pm-dashes { display: flex; flex-direction: column; border: 1px solid var(--line); border-radius: 7px; overflow: hidden; }
  .pm-dash { display: flex; align-items: center; gap: 8px; width: 100%; background: var(--paper-raised); border: none; border-top: 1px solid var(--line); padding: 10px 10px; font: inherit; color: var(--ink); text-align: left; cursor: pointer; }
  .pm-dash:first-child { border-top: none; }
  .pm-dash:disabled { cursor: default; color: var(--ink-soft); background: transparent; }
  /* Nombre arriba y fecha abajo: con letra grande en el teléfono no se superponen (30/11/2026) */
  .pm-dash-texto { flex: 1; min-width: 0; display: flex; flex-direction: column; gap: 1px; }
  .pm-dash-nombre { font-size: 14px; font-weight: 600; overflow-wrap: anywhere; }
  .pm-dash:disabled .pm-dash-nombre { font-weight: 500; }
  .pm-dash-fecha { font-size: 12px; color: var(--ink-soft); font-variant-numeric: tabular-nums; overflow-wrap: anywhere; }
  .pm-dash-flecha { color: var(--ink-soft); flex: 0 0 auto; }
  .pm-acciones { display: flex; gap: 6px; flex-wrap: wrap; }
  .pm-acciones .agri-btn { flex: 1 1 auto; justify-content: center; }
  .pm-acciones .agri-btn[data-activo="true"] { background: var(--ink); color: var(--paper); border-color: var(--ink); }
  .pm-admin { display: flex; flex-direction: column; gap: 8px; padding: 10px; background: var(--paper); border-radius: 6px; }
  .pm-admin .agri-select { font-size: 14px; padding: 8px; }
  .pm-uid { display: block; font-size: 11px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  @media (max-width: ${ANCHO_MOVIL - 1}px) {
    .pm-pub-botones { width: 100%; }
    .pm-pub-botones .agri-btn { flex: 1; justify-content: center; }
  }

  /* Cabecera de la vista de un perfil en pantallas angostas */
  @media (max-width: ${ANCHO_MOVIL - 1}px) {
    .agri-root { padding: 12px 10px 40px; overflow-x: hidden; }
    .agri-masthead { flex-direction: column; flex-wrap: nowrap; align-items: stretch; gap: 8px; padding-bottom: 10px; margin-bottom: 14px; }
    .agri-masthead > div { min-width: 0; }
    .agri-encabezado { text-align: left !important; margin-left: 0 !important; max-width: none !important; }
    .agri-encabezado-titulo { font-size: 16px !important; }
    .agri-tabs { overflow-x: auto; flex-wrap: nowrap !important; margin-left: -10px; margin-right: -10px; padding: 0 10px 2px; scrollbar-width: none; }
    .agri-tabs::-webkit-scrollbar { display: none; }
    .agri-tabs .agri-chip { white-space: nowrap; flex: 0 0 auto; }
  }
`;
