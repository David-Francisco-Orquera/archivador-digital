"use strict";
/* Matriz PP — página local. Sin internet ni librerías externas. Los datos vienen del programa (127.0.0.1). */

const CLAVE = (location.hash.match(/clave=([\w-]+)/) || [])[1] || sessionStorage.getItem("clave") || "";
const IR = (location.hash.match(/[&?]ir=([\w/%-]+)/) || [])[1] || "";
if (CLAVE) sessionStorage.setItem("clave", CLAVE);

const GRUPOS = {
  ejecutado: "Ejecutado", en_marcha: "En marcha", pendiente: "Pendiente",
  alerta: "Alerta", convenio: "Convenio", gasto: "Gasto corriente"
};
const ORDEN_GRUPOS = ["ejecutado", "en_marcha", "pendiente", "alerta", "convenio", "gasto"];
const S = { datos: null, version: -1, hojas: {}, desde: null, hasta: null, grupo: "todos", buscar: "", par: "", fila: null,
  ayudas: new Set(JSON.parse(localStorage.getItem("ayudas") || "[]")), buscarTodo: "" };
/* años elegidos: todos (desde = null), uno (desde = hasta) o un período (desde < hasta) */
const todos = () => S.desde === null;
const unAnio = () => S.desde !== null && S.desde === S.hasta;
const enRango = (y) => todos() || (Number(y) >= S.desde && Number(y) <= S.hasta);
const textoRango = () => (todos() ? "" : unAnio() ? String(S.desde) : `${S.desde}–${S.hasta}`);

/* ------------------------------------------------------------------ utilidades */
const $ = (s, r = document) => r.querySelector(s);
const esc = (t) => String(t ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const fmt = new Intl.NumberFormat("de-DE", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const dinero = (v) => (v === null || v === undefined || v === "" ? "—" : "$ " + fmt.format(Number(v)));
const corto = (v) => {
  v = Number(v) || 0;
  if (Math.abs(v) >= 1e6) return "$ " + fmt.format(Math.round(v / 1e4) / 100).replace(/,00$/, "") + " M";
  if (Math.abs(v) >= 1e3) return "$ " + new Intl.NumberFormat("de-DE", { maximumFractionDigits: 1 }).format(v / 1e3) + " mil";
  return dinero(v);
};
const pct = (a, b) => (b ? Math.round((a / b) * 100) : 0);
const sinTildes = (t) => String(t || "").normalize("NFD").replace(/[̀-ͯ]/g, "").toUpperCase();
function contraste(hex) {
  if (!hex) return "#000";
  const r = parseInt(hex.slice(0, 2), 16), g = parseInt(hex.slice(2, 4), 16), b = parseInt(hex.slice(4, 6), 16);
  return 0.299 * r + 0.587 * g + 0.114 * b >= 140 ? "#000" : "#fff";
}
function aviso(t, ms = 3500) {
  const a = $("#aviso"); a.textContent = t; a.classList.add("ver");
  clearTimeout(aviso.t); aviso.t = setTimeout(() => a.classList.remove("ver"), ms);
}
async function api(ruta, opciones = {}) {
  const r = await fetch(ruta, { ...opciones, headers: { "X-Clave": CLAVE, "Content-Type": "application/json" } });
  const j = await r.json();
  if (!r.ok) throw new Error(j.error || "Error");
  return j;
}

/* números que suben solos (0 → valor) */
function animarNumeros(raiz = document) {
  const reducir = matchMedia("(prefers-reduced-motion: reduce)").matches;
  raiz.querySelectorAll("[data-num]").forEach((el) => {
    const fin = Number(el.dataset.num) || 0;
    if (reducir || !fin) { el.textContent = String(fin); return; }
    const t0 = performance.now(), dur = 700;
    const paso = (t) => {
      const k = Math.min(1, (t - t0) / dur), e = 1 - Math.pow(1 - k, 3);
      el.textContent = String(Math.round(fin * e));
      if (k < 1) requestAnimationFrame(paso);
    };
    requestAnimationFrame(paso);
  });
}

/* ------------------------------------------------------------------ tema (el mismo de la ventana del programa) */
function ponerTema(t, avisarAlPrograma) {
  document.documentElement.dataset.tema = t;
  localStorage.setItem("tema", t);            // solo para pintar rápido al abrir; el que manda es el programa
  $("#b-tema").textContent = t === "oscuro" ? "☀ Tema claro" : "☾ Tema oscuro";
  $("#b-tema").title = "Cambia a tema " + (t === "oscuro" ? "claro" : "oscuro") + " (también en la ventana del programa)";
  if (avisarAlPrograma) S.cambioLocal = Date.now();
  if (avisarAlPrograma) api("/api/preferencias", { method: "POST", body: JSON.stringify({ tema: t }) }).catch(() => {});
}
ponerTema(localStorage.getItem("tema") || (matchMedia("(prefers-color-scheme: dark)").matches ? "oscuro" : "claro"));
function tomarPreferencias(pr) {
  if (!pr || Date.now() - (S.cambioLocal || 0) < 4000) return false;   // recién cambiado aquí: el programa aún no lo sabe
  if (pr.tema && pr.tema !== document.documentElement.dataset.tema) ponerTema(pr.tema, false);
  const antes = [...S.ayudas].sort().join("|");
  S.ayudas = new Set(pr.ayudas || []);
  localStorage.setItem("ayudas", JSON.stringify([...S.ayudas]));
  return antes !== [...S.ayudas].sort().join("|");
}
$("#b-ayuda").onclick = async () => {
  try { tomarPreferencias(await api("/api/preferencias", { method: "POST", body: JSON.stringify({ ayudas_otra_vez: true }) })); } catch (e) { S.ayudas.clear(); }
  mostrar(); aviso("Las ayudas se muestran otra vez en cada pantalla.");
};
$("#b-tema").onclick = () => ponerTema(document.documentElement.dataset.tema === "oscuro" ? "claro" : "oscuro", true);

/* ------------------------------------------------------------------ ayudas de una línea (se pueden cerrar) */
const AYUDAS = {
  tablero: "Cada tarjeta es una <b>parroquia</b>. El número grande es el <b>% ejecutado</b> que reporta su matriz; la barra de colores muestra en qué estado está el dinero. Arriba puede elegir un año o un <b>período</b> (por ejemplo 2020 a 2023). El botón <b>← Volver</b> lo regresa a donde estaba. <b>Haga clic en una parroquia</b> para ver sus obras.",
  parroquia: "Cada fila es una <b>obra priorizada</b>. Los cuadritos de colores son los <b>años</b> con su dinero (verde = terminado, azul = en marcha, gris = pendiente). <b>Haga clic en una obra</b> para ver su ficha completa.",
  comparar: "A la <b>izquierda</b> están sus obras; a la <b>derecha</b>, la hoja de Excel tal como está en su archivo. <b>Haga clic en una obra</b> y se marca su fila en el Excel; también al revés. Puede arrastrar la raya del medio.",
  alertas: "Aquí está lo que el programa encontró para revisar: <b>errores en las fórmulas</b>, diferencias entre el <b>FI y la matriz</b>, y procesos del <b>portal</b> que no están en ninguna matriz. Nada de esto cambia sus archivos.",
  hoja: "Esta es una hoja de su Excel que <b>no es de una parroquia</b> (por ejemplo la de pueblos y nacionalidades). Se muestra con los <b>mismos datos</b>, pero con el formato del tablero: dinero y porcentajes legibles, secciones marcadas y el <b>estado</b> de cada observación en color.",
  fi: "Aquí están las obras de cada <b>formato de inversión (FI)</b> repartidas por <b>área y responsable</b> (vialidad, infraestructura, EMAPA…). Se decide por lo que <b>dice la obra</b>, su sección y su contrato en la matriz, no por la columna que trae el FI. En <b>azul</b> las que el FI tenía en otra área; en <b>ámbar</b> las que conviene revisar. Si alguna está mal, <b>cámbiela en la lista</b>: el programa lo aprende para la próxima.",
  pagos: "Aquí ve <b>cuánto se ha pagado de verdad</b> según SmartGob. El círculo dice, de cada $ 100 comprometidos, cuántos ya se pagaron. Verde = <b>pagado</b>, ámbar = <b>planilla presentada que falta pagar</b>, gris = <b>todavía sin planillar</b>. Se ve <b>un año a la vez</b> (arriba a la derecha). Toque una parroquia para ver sus contratos.",
  sercop: "Aquí están las obras de su matriz que tienen valor pero <b>no tienen el código del proceso</b> escrito. El programa las buscó en la lista del SERCOP <b>por sector, parroquia, barrio y palabras parecidas</b> (en el SERCOP a veces el nombre cambia). Cada candidato tiene un <b>puntaje de 0 a 100</b> y dice por qué se parece. <b>Nada se une solo</b>: diga «Sí, es esa» o «No es» y el programa lo recuerda. Esto no cambia su Excel.",
  reparar: "El programa revisa las fórmulas y los totales de sus Excel. Lo seguro lo arregla solo; lo demás le pregunta. Al final crea una <b>copia reparada</b> y la usa. <b>Sus archivos originales nunca se tocan.</b>"
};
function ayuda(clave) {
  if (S.ayudas.has(clave)) return "";
  return `<div class="ayuda" data-ayuda="${clave}"><span class="ayuda-i" aria-hidden="true">i</span><div>${AYUDAS[clave]}</div>
    <button class="boton chico" data-cerrar-ayuda="${clave}">Entendido</button></div>`;
}
document.addEventListener("click", (e) => {
  const b = e.target.closest("[data-cerrar-ayuda]");
  if (!b) return;
  S.ayudas.add(b.dataset.cerrarAyuda); S.cambioLocal = Date.now();
  api("/api/preferencias", { method: "POST", body: JSON.stringify({ ayuda_cerrada: b.dataset.cerrarAyuda }) }).catch(() => {});
  const caja = b.closest(".ayuda"); caja.classList.add("cerrando"); setTimeout(() => caja.remove(), 250);
});

/* ------------------------------------------------------------------ cálculos con filtros */
function aniosDe(o) { return todos() ? o.anios : o.anios.filter((a) => enRango(a.anio)); }
function sumaGrupos(obras) {
  const g = {}; let total = 0;
  for (const o of obras) for (const a of aniosDe(o)) { g[a.grupo] = (g[a.grupo] || 0) + (a.valor || 0); total += a.valor || 0; }
  return { g, total };
}
function grupoDeObra(o) {
  const as = aniosDe(o).filter((a) => a.valor) ;
  const ult = (as.length ? as : aniosDe(o)).slice(-1)[0];
  return ult ? ult.grupo : o.grupo;
}
function pasaFiltros(o) {
  if (!aniosDe(o).length) return false;
  if (!todos() && !aniosDe(o).some((a) => a.valor || a.observacion)) return false;
  if (S.grupo === "revisar" && !aniosDe(o).some((a) => a.revisar)) return false;
  if (S.grupo !== "todos" && S.grupo !== "revisar" && grupoDeObra(o) !== S.grupo) return false;
  if (S.buscar) {
    const t = sinTildes([o.barrio, o.obra, o.sector, ...o.anios.map((a) => a.contrato + " " + a.proceso + " " + a.observacion)].join(" "));
    if (!sinTildes(S.buscar).split(/\s+/).every((w) => t.includes(w))) return false;
  }
  return true;
}
function ejecutadoMatriz(p) {
  /* Lo que reporta la Dirección: hoja RESUMEN (todos los años), el cuadro EJECUTADO de un año, o en un período
     el promedio de esos cuadros pesado por la inversión de cada año. Devuelve {v, faltan:[años sin dato]} o null. */
  if (todos()) return p.resumen === null || p.resumen === undefined ? null : { v: p.resumen, faltan: [] };
  const av = p.avance_anios || {};
  if (unAnio()) return av[String(S.desde)] === undefined ? null : { v: av[String(S.desde)], faltan: [] };
  const obras = S.datos.obras.filter((o) => o.parroquia === p.nombre);
  let peso = 0, suma = 0; const faltan = [];
  for (const y of S.datos.anios.filter(enRango)) {
    const inv = obras.reduce((t, o) => t + o.anios.filter((a) => a.anio === y).reduce((u, a) => u + (a.valor || 0), 0), 0);
    if (!inv) continue;
    if (av[String(y)] === undefined) { faltan.push(y); continue; }
    suma += av[String(y)] * inv; peso += inv;
  }
  return peso ? { v: suma / peso, faltan } : null;
}
function textoEjecutado(p, s) {
  const m = ejecutadoMatriz(p), r = textoRango();
  if (m === null) return { num: pct(s.g.ejecutado || 0, s.total), lbl: "terminado", nota: "La matriz no trae este porcentaje: se calcula con las observaciones" };
  const origen = todos() ? "Dato de su hoja RESUMEN" : unAnio() ? `Dato del cuadro EJECUTADO ${r} de la hoja`
    : `Promedio de los cuadros EJECUTADO ${r}, según la inversión de cada año${m.faltan.length ? ` (sin dato: ${m.faltan.join(", ")})` : ""}`;
  return { num: Math.round(m.v * 100), lbl: todos() ? "ejecutado" : "ejecutado " + r,
    nota: `${origen} · por observaciones: ${pct(s.g.ejecutado || 0, s.total)} % terminado` };
}
function barra(g, total) {
  return '<div class="barra-apilada" role="img" aria-label="Distribución por estado">' +
    ORDEN_GRUPOS.filter((k) => g[k]).map((k, i) =>
      `<i class="c-${k}" style="width:${(g[k] / total) * 100}%;--i:${i}" title="${GRUPOS[k]}: ${dinero(g[k])}"></i>`).join("") + "</div>";
}
function leyenda() {
  return '<div class="leyenda">' + ORDEN_GRUPOS.map((k) => `<span><i class="punto c-${k}"></i>${GRUPOS[k]}</span>`).join("") +
    '<span title="Se deduce de las palabras en la observación de la matriz">· estado según la observación de la matriz</span></div>';
}
function chipsAnio() {
  const anios = S.datos.anios;
  const d = todos() ? anios[0] : S.desde, h = todos() ? anios[anios.length - 1] : S.hasta;
  const opciones = (sel) => anios.map((y) => `<option value="${y}" ${y === sel ? "selected" : ""}>${y}</option>`).join("");
  return '<div class="chips" role="group" aria-label="Años">' +
    `<button class="chip ${todos() ? "activo" : ""}" data-anio="todos">Todos los años</button>` +
    anios.map((y) => `<button class="chip ${unAnio() && S.desde === y ? "activo" : !todos() && !unAnio() && enRango(y) ? "en-rango" : ""}" data-anio="${y}" title="Ver solo ${y}">${y}</button>`).join("") +
    `<span class="periodo" title="Elija un período de varios años">Período: <select data-desde aria-label="Desde el año">${opciones(d)}</select>
     a <select data-hasta aria-label="Hasta el año">${opciones(h)}</select></span></div>`;
}
function chipsGrupo() {
  const op = [["todos", "Todo"], ["ejecutado", "Ejecutado"], ["en_marcha", "En marcha"], ["pendiente", "Pendiente"],
    ["alerta", "Alerta"], ["convenio", "Convenio"], ["revisar", "A revisar"]];
  return '<div class="chips" role="group" aria-label="Estado">' + op.map(([k, t]) =>
    `<button class="chip ${S.grupo === k ? "activo" : ""}" data-grupo="${k}">${t}</button>`).join("") + "</div>";
}
function enganchar(raiz, alCambiar) {
  raiz.querySelectorAll("[data-anio]").forEach((b) => (b.onclick = () => {
    const y = b.dataset.anio; S.desde = S.hasta = y === "todos" ? null : Number(y); alCambiar();
  }));
  const sd = raiz.querySelector("[data-desde]"), sh = raiz.querySelector("[data-hasta]");
  if (sd && sh) {
    const periodo = () => {
      let d = Number(sd.value), h = Number(sh.value);
      if (d > h) [d, h] = [h, d];
      const a = S.datos.anios;
      if (d === a[0] && h === a[a.length - 1]) { S.desde = S.hasta = null; } else { S.desde = d; S.hasta = h; }
      alCambiar();
    };
    sd.onchange = periodo; sh.onchange = periodo;
  }
  raiz.querySelectorAll("[data-grupo]").forEach((b) => (b.onclick = () => { S.grupo = b.dataset.grupo; alCambiar(); }));
  const q = raiz.querySelector(".buscar");
  if (q) q.oninput = () => { S.buscar = q.value; clearTimeout(enganchar.t); enganchar.t = setTimeout(() => alCambiar(true), 180); };
}

function cajaOtras() {
  const o = S.datos.otras_hojas || [];
  if (!o.length) return "";
  return `<h2 class="titulo-seccion">Otras hojas de su Excel</h2><div class="parroquias">${o.map((t, i) => {
    const datos = t.filas.filter((f) => f.tipo === "dato").length;
    return `<button class="parroquia anima" style="--i:${i}" data-hoja="${esc(t.hoja)}"><div class="nombre">${esc(t.hoja)}</div>
      <div class="sub" style="margin:4px 0 0">${datos} filas · ${t.columnas.length} columnas${t.titulo ? " · " + esc(t.titulo) : ""}</div></button>`;
  }).join("")}</div>`;
}

function vistaHoja(nombre) {
  const t = (S.datos.otras_hojas || []).find((x) => x.hoja === nombre), v = $("#vista");
  if (!t) { v.innerHTML = `<div class="vacio"><p>Esa hoja ya no está en el Excel.</p></div>`; return; }
  const conEstado = [...new Set(t.filas.flatMap((f) => Object.keys(f.e || {})))].map(Number).sort((a, b) => a - b);
  const celda = (c, x) => {
    if (x === "" || x === null || x === undefined) return "";
    if (typeof x !== "number") return esc(x);
    if (c.tipo === "dinero") return dinero(x);
    if (c.tipo === "pct") return `<span class="barra-pct"><i style="width:${Math.max(0, Math.min(100, x * 100))}%"></i></span> ${Math.round(x * 100)} %`;
    return fmt.format(x);
  };
  const totales = t.columnas.map((c, j) => c.tipo === "dinero" ? t.filas.filter((f) => f.tipo === "dato" && typeof f.c[j] === "number").reduce((a, f) => a + f.c[j], 0) : null);
  const dineroCols = t.columnas.map((c, j) => (c.tipo === "dinero" ? j : -1)).filter((j) => j >= 0);
  v.innerHTML = `${ayuda("hoja")}
    <div class="encabezado"><div><h1>${esc(t.hoja)}</h1><p class="sub">${t.titulo ? esc(t.titulo) + " · " : ""}la misma información de esa hoja de ${esc(S.datos.archivo)}, con el formato del tablero. Sale igual en el Excel exportado (hoja «TABLERO ${esc(t.hoja)}»).</p></div></div>
    ${dineroCols.length ? `<div class="kpis">${dineroCols.slice(0, 4).map((j, i) => `<div class="kpi anima" style="--i:${i}"><small>${esc(t.columnas[j].titulo)} (suma de filas)</small><b>${corto(totales[j])}</b><span>${dinero(totales[j])}</span></div>`).join("")}</div>` : ""}
    <div class="filtros"><input class="buscar" id="buscar-hoja" placeholder="Buscar en esta hoja" aria-label="Buscar en esta hoja"><span class="sub" id="n-hoja" style="margin:0"></span></div>
    <div class="tarjeta"><div class="tabla-alta"><table class="tabla tabla-hoja"><thead><tr><th class="franja-th"></th>${t.columnas.map((c) => `<th class="${c.tipo === "texto" ? "" : "num"}">${esc(c.titulo)}</th>`).join("")}
      ${conEstado.map(() => "<th>Estado</th>").join("")}</tr></thead><tbody>
      ${t.filas.map((f) => {
        if (f.tipo === "seccion") return `<tr class="fila-seccion"><td colspan="${t.columnas.length + 1 + conEstado.length}">${esc(f.c.find((x) => x !== "") || "")}</td></tr>`;
        const e = conEstado.map((k) => (f.e || {})[k]).find(Boolean);
        return `<tr class="${f.tipo === "total" ? "fila-total" : ""}"><td class="franja-td ${e ? "c-" + e[1] : ""}"></td>
          ${t.columnas.map((c, j) => `<td class="${c.tipo === "texto" ? "" : "num"}">${celda(c, f.c[j])}</td>`).join("")}
          ${conEstado.map((k) => { const x = (f.e || {})[k]; return `<td>${x ? `<span class="etiqueta e-${x[1]}">${esc(x[0].toLowerCase())}</span>` : ""}</td>`; }).join("")}</tr>`;
      }).join("")}</tbody></table></div></div>`;
  const q = $("#buscar-hoja"), filas = [...v.querySelectorAll(".tabla-hoja tbody tr")];
  const contar = () => { $("#n-hoja").textContent = `${filas.filter((r) => !r.hidden && !r.classList.contains("fila-seccion")).length} filas`; };
  q.oninput = () => {
    const w = sinTildes(q.value.trim()).split(/\s+/).filter(Boolean);
    filas.forEach((r) => { r.hidden = w.length > 0 && !r.classList.contains("fila-total") && !w.every((x) => sinTildes(r.textContent).includes(x)); });
    contar();
  };
  contar();
}

function cajaFuentes() {
  const f = S.datos.fuentes || [];
  if (!f.length) return "";
  return `<div class="tarjeta fuentes"><h2>De dónde salen los datos</h2><ul>${f.map((x) =>
    `<li class="${x.listo ? "si" : "no"}"><span class="marca-f" aria-hidden="true">${x.listo ? "✓" : "·"}</span><div><b>${esc(x.que)}</b> <span class="sub">— ${esc(x.aporta)}</span>
      <div class="sub">${esc(x.detalle)}</div></div></li>`).join("")}</ul>
    <p class="sub">Si cambia uno de estos Excel en su PC, el programa lo vuelve a leer solo y esta página se actualiza.</p></div>`;
}

/* ------------------------------------------------------------------ vistas */
function vistaTablero() {
  const d = S.datos, todas = d.obras;
  const { g, total } = sumaGrupos(todas);
  const revisar = todas.reduce((s, o) => s + aniosDe(o).filter((a) => a.revisar).length, 0);
  let pesoM = 0, totalM = 0;
  for (const p of d.parroquias) {
    const m = ejecutadoMatriz(p), t = sumaGrupos(todas.filter((o) => o.parroquia === p.nombre)).total;
    if (m !== null && t) { pesoM += m.v * t; totalM += t; }
  }
  const ejecM = totalM ? Math.round((pesoM / totalM) * 100) : null;
  const v = $("#vista");
  v.innerHTML = `${ayuda("tablero")}
    <div class="encabezado"><div><h1>Tablero del Presupuesto Participativo</h1>
      <p class="sub">${d.parroquias.length} parroquias · ${todas.length} obras priorizadas · ${esc(d.archivo)}</p></div>${chipsAnio()}</div>
    <div class="kpis">
      <div class="kpi anima" style="--i:0"><small>Inversión priorizada</small><b>${corto(total)}</b><span>${dinero(total)}</span></div>
      <div class="kpi anima" style="--i:1"><small><i class="punto c-ejecutado"></i>Ejecutado según la matriz${todos() ? "" : " " + textoRango()}</small><b>${ejecM === null ? "—" : `<span data-num="${ejecM}">0</span> %`}</b><span>promedio de las parroquias, según su inversión</span></div>
      <div class="kpi anima" style="--i:2"><small><i class="punto c-ejecutado"></i>Obra terminada (observaciones)</small><b><span data-num="${pct(g.ejecutado || 0, total)}">0</span> %</b><span>${corto(g.ejecutado || 0)}</span></div>
      <div class="kpi anima" style="--i:3"><small><i class="punto c-en_marcha"></i>En marcha</small><b><span data-num="${pct(g.en_marcha || 0, total)}">0</span> %</b><span>${corto(g.en_marcha || 0)}</span></div>
      <div class="kpi anima" style="--i:4"><small><i class="punto c-pendiente"></i>Pendiente</small><b><span data-num="${pct(g.pendiente || 0, total)}">0</span> %</b><span>${corto(g.pendiente || 0)}</span></div>
      <div class="kpi anima" style="--i:5"><small><i class="punto" style="background:var(--revisar)"></i>Para revisar</small><b data-num="${revisar}">0</b><span>obra-año con algo raro</span></div>
    </div>
    <div id="pg-tablero"></div>
    <div class="filtros buscar-todo"><input class="buscar" id="buscar-todo" placeholder="Buscar una obra, barrio, contrato o proceso en todas las parroquias" value="${esc(S.buscarTodo)}" aria-label="Buscar en todas las parroquias">
      <span class="sub" id="n-todo" style="margin:0"></span></div>
    <div id="resultados-todo" class="obras"></div>
    <div id="caja-parroquias">${leyenda()}
    <div class="parroquias">${d.parroquias.map((p, i) => {
      const obras = todas.filter((o) => o.parroquia === p.nombre);
      const s = sumaGrupos(obras), rv = obras.reduce((n, o) => n + aniosDe(o).filter((a) => a.revisar).length, 0);
      return `<button class="parroquia anima" style="--i:${i + 4}" data-par="${esc(p.nombre)}">
        ${(() => { const t = textoEjecutado(p, s); return `<div class="fila1"><h3>${esc(p.nombre)}</h3><span class="pct"><span data-num="${t.num}">0</span><span class="pc">%</span><small>${t.lbl}</small></span></div>
        <div class="monto">${dinero(s.total)}</div>${s.total ? barra(s.g, s.total) : '<div class="barra-apilada"></div>'}
        <div class="suya">${esc(t.nota)}</div>`; })()}
        <div class="datos"><span>${obras.length} obras</span><span>${p.con_sercop} con proceso SERCOP</span>
        ${rv ? `<span class="etiqueta e-revisar">${rv} a revisar</span>` : ""}</div></button>`;
    }).join("")}</div></div>
    ${cajaOtras()}
    ${cajaFuentes()}`;
  enganchar(v, vistaTablero);
  const q = $("#buscar-todo");
  const buscarTodo = () => {
    S.buscarTodo = q.value.trim();
    const hay = S.buscarTodo.length >= 2;
    $("#caja-parroquias").hidden = hay;
    if (!hay) { $("#resultados-todo").innerHTML = ""; $("#n-todo").textContent = ""; return; }
    const palabras = sinTildes(S.buscarTodo).split(/\s+/);
    const hallados = todas.filter((o) => aniosDe(o).length && palabras.every((w) => sinTildes([o.parroquia, o.barrio, o.obra, o.sector,
      ...o.anios.map((a) => a.contrato + " " + a.proceso + " " + a.observacion)].join(" ")).includes(w)));
    $("#n-todo").textContent = `${hallados.length} obras encontradas${hallados.length > 80 ? " (se muestran 80)" : ""}`;
    $("#resultados-todo").innerHTML = hallados.slice(0, 80).map((o, i) => tarjetaObra(o, i, true)).join("") ||
      '<div class="vacio"><p>No se encontró ninguna obra con esas palabras.</p></div>';
    $("#resultados-todo").querySelectorAll(".obra").forEach((b) => (b.onclick = () =>
      (location.hash = "#/p/" + encodeURIComponent(b.dataset.par) + "?ficha=" + encodeURIComponent(b.dataset.id))));
  };
  q.oninput = () => { clearTimeout(buscarTodo.t); buscarTodo.t = setTimeout(buscarTodo, 160); };
  if (S.buscarTodo) buscarTodo();
  animarNumeros(v);
  v.querySelectorAll("[data-par]").forEach((b) => (b.onclick = () => (location.hash = "#/p/" + encodeURIComponent(b.dataset.par))));
  v.querySelectorAll("[data-hoja]").forEach((b) => (b.onclick = () => (location.hash = "#/hoja/" + encodeURIComponent(b.dataset.hoja))));
  pintarPagosChicos();
}

function tarjetaObra(o, i = 0, conParroquia = false) {
  const as = aniosDe(o);
  const g = grupoDeObra(o), total = as.reduce((s, a) => s + (a.valor || 0), 0);
  const paso = (as.filter((a) => a.valor).slice(-1)[0] || o).paso;
  const rv = as.filter((a) => a.revisar).length;
  return `<button class="obra anima" style="--i:${Math.min(i, 25)}" data-id="${esc(o.id)}" data-par="${esc(o.parroquia)}">
    <span class="franja c-${g}"></span>
    <span><div class="nombre">${esc(o.obra)}</div><div class="barrio">${conParroquia ? `<b>${esc(o.parroquia)}</b> · ` : ""}${esc(o.barrio)} · ${esc(o.sector)} · fila ${o.fila}</div>
      ${rv ? `<div class="aviso-revisar">▲ ${rv} cosa(s) para revisar</div>` : ""}</span>
    <span class="anios">${as.filter((a) => a.valor || a.observacion).map((a) =>
      `<span class="anio e-${a.grupo}" title="${esc(a.estado)}"><b>${a.anio}</b>${a.valor ? corto(a.valor) : "—"}</span>`).join("")}</span>
    <span class="derecha"><b>${dinero(total)}</b><span class="etiqueta e-${g}">${esc(GRUPOS[g])}</span>
      ${paso !== null && paso !== undefined ? `<div class="pasitos" title="${esc(S.datos.etapas[paso] || "")}">${S.datos.etapas.map((_, i) => `<i class="${i <= paso ? "si" : ""}"></i>`).join("")}</div>` : ""}</span>
  </button>`;
}

function vistaParroquia(par, soloLista) {
  const d = S.datos, todas = d.obras.filter((o) => o.parroquia === par);
  const obras = todas.filter(pasaFiltros);
  const { g, total } = sumaGrupos(todas);   // respeta el año elegido (aniosDe)
  const v = $("#vista");
  const lista = () => {
    let html = "", barrio = null;
    const orden = [...obras].sort((a, b) => a.fila - b.fila);
    orden.forEach((o, i) => {
      if (o.seccion !== barrio) { barrio = o.seccion; html += `<div class="grupo-barrio">${esc(barrio || "Obras")}</div>`; }
      html += tarjetaObra(o, i);
    });
    return html || '<div class="vacio"><p>No hay obras con esos filtros.</p></div>';
  };
  if (soloLista && $("#lista-obras")) {
    $("#lista-obras").innerHTML = lista(); $("#n-obras").textContent = obras.length + " obras";
  } else {
    v.innerHTML = `${ayuda("parroquia")}
      <a class="volver" href="#/">← Todas las parroquias</a>
      <div class="encabezado"><div><h1>${esc(par)}</h1><p class="sub">${(() => { const r = d.parroquias.find((x) => x.nombre === par), t = textoEjecutado(r, { g, total }); return `${todas.length} obras · ${dinero(total)} · <b>${t.num} % ${esc(t.lbl)}</b> · ${esc(t.nota)}`; })()}</p></div>
        <a class="boton" href="#/comparar/${encodeURIComponent(par)}">Ver junto al Excel →</a></div>
      <div class="tarjeta" style="margin-bottom:16px">${total ? barra(g, total) : ""}<div style="margin-top:10px">${leyenda()}</div></div>
      <div id="pg-par" data-par="${esc(par)}"></div>
      <div class="filtros">${chipsAnio()}</div>
      <div class="filtros">${chipsGrupo()}<input class="buscar" placeholder="Buscar barrio, obra, contrato o proceso" value="${esc(S.buscar)}" aria-label="Buscar">
        <span id="n-obras" class="sub" style="margin:0">${obras.length} obras</span></div>
      <div class="obras" id="lista-obras">${lista()}</div>`;
  }
  enganchar(v, (suave) => vistaParroquia(par, suave === true));
  if (!soloLista) pintarPagosChicos();
  v.querySelectorAll(".obra").forEach((b) => (b.onclick = () => {
    location.hash = "#/p/" + encodeURIComponent(par) + "?ficha=" + encodeURIComponent(b.dataset.id);
  }));
}

/* ------------------------------------------------------------------ ficha de obra */
function abrirFicha(id) {
  const o = S.datos.obras.find((x) => x.id === id);
  if (!o) return;
  const con = o.anios.filter((a) => a.valor || a.observacion);
  const ult = (con.filter((a) => a.valor).slice(-1)[0]) || con.slice(-1)[0] || o;
  const total = o.anios.reduce((s, a) => s + (a.valor || 0), 0);
  const conSercop = con.find((a) => a.sercop_desc), conContrato = con.find((a) => a.contrato || a.proceso || a.convenio);
  const revisar = con.filter((a) => a.revisar);
  const pasos = ult.paso === null || ult.paso === undefined ? "" : `<div class="ruta-pasos">${S.datos.etapas.map((e, i) =>
    `<div class="paso ${i <= ult.paso ? "si" : ""} ${i === ult.paso ? "actual" : ""}"><div class="bola">${i < ult.paso ? "✓" : i + 1}</div>${esc(e)}</div>`).join("")}</div>`;
  $("#ficha-cuerpo").innerHTML = `
    <div class="sub">${esc(o.parroquia)} · ${esc(o.barrio)} · fila ${o.fila} de la hoja «${esc(o.hoja)}»</div>
    <h2 id="ficha-titulo">${esc(o.obra)}</h2>
    <span class="etiqueta e-${ult.grupo}">${esc(ult.estado)}</span> <span class="etiqueta e-pendiente">${esc(o.sector)}</span>
    ${pasos || `<div class="caja" style="margin-top:16px">Este rubro no sigue el camino de una obra (${esc(GRUPOS[ult.grupo] || "")}).</div>`}
    ${revisar.length ? `<div class="caja revisar"><h4>Para revisar</h4>${revisar.map((a) => `<div><b>${a.anio}:</b> ${esc(a.revisar)}</div>`).join("")}</div>` : ""}
    <div class="caja"><h4>Dinero por año · total ${dinero(total)}</h4>
      <table class="tabla"><thead><tr><th>Año</th><th class="num">Valor</th><th>Estado</th><th>Observación en la matriz</th></tr></thead><tbody>
      ${con.map((a) => `<tr><td>${a.anio}</td><td class="num">${dinero(a.valor)}</td><td><span class="etiqueta e-${a.grupo}">${esc(a.estado)}</span></td><td>${esc(a.observacion) || "—"}</td></tr>`).join("")}
      </tbody></table></div>
    ${conContrato ? `<div class="caja"><h4>Contrato</h4><dl class="dato">
      <dt>Contrato</dt><dd>${esc(conContrato.contrato) || "—"}</dd><dt>Proceso SERCOP</dt><dd>${esc(conContrato.proceso) || "—"}</dd>
      ${conContrato.convenio ? `<dt>Convenio</dt><dd>${esc(conContrato.convenio)}</dd>` : ""}
      ${conContrato.detalle_obra ? `<dt>En la hoja ${esc(conContrato.detalle_hoja)}</dt><dd>${esc(conContrato.detalle_obra)} (priorizado ${dinero(conContrato.priorizado_contrato)})</dd>` : ""}
      <dt>Cómo se cruzó</dt><dd>${esc(conContrato.metodo) || "—"}</dd></dl></div>` : ""}
    ${conSercop ? `<div class="caja"><h4>Portal de Compras Públicas (SERCOP)</h4><dl class="dato">
      <dt>Descripción</dt><dd>${esc(conSercop.sercop_desc)}</dd><dt>Monto</dt><dd>${dinero(conSercop.sercop_monto)}</dd>
      <dt>Fecha</dt><dd>${esc(conSercop.sercop_fecha)}</dd><dt>Tipo</dt><dd>${esc(conSercop.sercop_tipo)}</dd></dl></div>` : ""}
    ${cajaConveniosObra(o.id)}
    ${cajaQuipuxObra(o.id)}
    ${cajaPagosObra(o.id)}
    <div class="fila-botones"><a class="boton primario" href="#/comparar/${encodeURIComponent(o.parroquia)}?fila=${o.fila}">Ver en el Excel</a>
      <button class="boton" data-cerrar>← Volver a la lista</button></div>`;
  const f = $("#ficha"); f.classList.add("abierta"); f.setAttribute("aria-hidden", "false");
  f.querySelectorAll("[data-cerrar]").forEach((b) => (b.onclick = salirFicha));
  engancharDudosas(f);
}
function cerrarFicha() { const f = $("#ficha"); f.classList.remove("abierta"); f.setAttribute("aria-hidden", "true"); }
function salirFicha() {
  /* La ficha abierta desde la lista es un paso del historial: cerrarla = volver un paso. */
  if (!/[?&]ficha=/.test(location.hash)) { cerrarFicha(); return; }
  const base = location.hash.split("?")[0];
  if (PILA.length > 1 && PILA[PILA.length - 2] === base) history.back();
  else { history.replaceState(null, "", base); PILA[PILA.length - 1] = base; cerrarFicha(); actualizarVolver(); }
}
document.addEventListener("keydown", (e) => { if (e.key === "Escape") salirFicha(); });

/* ------------------------------------------------------------------ programa y Excel lado a lado */
async function vistaComparar(par, fila) {
  const d = S.datos;
  par = par || S.par || (d.parroquias[0] || {}).nombre;
  if (!par) return;
  S.par = par;
  const hojaNombre = (d.parroquias.find((p) => p.nombre === par) || {}).hoja || par;
  const v = $("#vista");
  v.innerHTML = `<div class="comparar">${ayuda("comparar")}
    <div class="filtros"><select id="c-par" aria-label="Parroquia">${d.parroquias.map((p) =>
      `<option ${p.nombre === par ? "selected" : ""}>${esc(p.nombre)}</option>`).join("")}</select>
      ${chipsAnio()}<input class="buscar" placeholder="Buscar barrio u obra" value="${esc(S.buscar)}" aria-label="Buscar"></div>
    <div class="dividido" id="dividido">
      <section class="panel lista-c" aria-label="Obras del programa"><div class="panel-titulo">Programa <small id="c-n"></small></div><div id="c-lista"></div></section>
      <div class="asa" id="asa" title="Arrastre para cambiar el ancho" role="separator" aria-orientation="vertical"></div>
      <section class="panel excel-caja" aria-label="Hoja de Excel"><div class="panel-titulo" style="background:var(--tarjeta)">Excel · hoja «${esc(hojaNombre)}» <small>así está en su archivo (solo lectura)</small></div>
        <div id="c-excel"><div class="vacio"><div class="girando"></div><p>Dibujando la hoja...</p></div></div></section>
    </div></div>`;
  $("#c-par").onchange = (e) => { location.hash = "#/comparar/" + encodeURIComponent(e.target.value); };
  const pintarLista = () => {
    const obras = d.obras.filter((o) => o.parroquia === par).filter(pasaFiltros).sort((a, b) => a.fila - b.fila);
    $("#c-n").textContent = obras.length + " obras";
    $("#c-lista").innerHTML = obras.map((o) => {
      const g = grupoDeObra(o), t = aniosDe(o).reduce((s, a) => s + (a.valor || 0), 0);
      return `<div class="item ${S.fila === o.fila ? "sel" : ""}" data-fila="${o.fila}" data-id="${esc(o.id)}" tabindex="0">
        <span class="franja c-${g}"></span><div><div class="t1">${esc(o.obra)}</div><div class="t2">${esc(o.barrio)} · ${dinero(t)}</div></div>
        <div class="fila-n">fila ${o.fila}<br><span class="etiqueta e-${g}">${esc(GRUPOS[g])}</span></div></div>`;
    }).join("") || '<div class="vacio"><p>Sin obras con esos filtros.</p></div>';
    $("#c-lista").querySelectorAll(".item").forEach((it) => {
      it.onclick = () => marcar(Number(it.dataset.fila), true);
      it.ondblclick = () => abrirFicha(it.dataset.id);
      it.onkeydown = (e) => { if (e.key === "Enter") abrirFicha(it.dataset.id); };
    });
  };
  enganchar(v, () => { pintarLista(); });
  pintarLista();
  // asa para cambiar el ancho
  const asa = $("#asa"), div = $("#dividido");
  asa.onpointerdown = (e) => {
    asa.setPointerCapture(e.pointerId);
    const mover = (ev) => { const r = div.getBoundingClientRect(); const p = Math.min(70, Math.max(20, ((ev.clientX - r.left) / r.width) * 100)); div.style.setProperty("--izq", p + "%"); };
    asa.onpointermove = mover; asa.onpointerup = () => { asa.onpointermove = null; };
  };
  try {
    const h = S.hojas[hojaNombre] || (S.hojas[hojaNombre] = await api("/api/hoja?nombre=" + encodeURIComponent(hojaNombre)));
    if (S.par !== par) return;
    dibujarExcel(h, par);
    if (fila) marcar(fila, true);
  } catch (e) {
    $("#c-excel").innerHTML = `<div class="vacio"><p>No se pudo dibujar la hoja: ${esc(e.message)}</p></div>`;
  }
}

function letraCol(n) { let s = ""; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }

function dibujarExcel(h, par) {
  const celdas = new Map(), tapadas = new Set(), span = new Map();
  for (const c of h.celdas) celdas.set(c[0] + ":" + c[1], c);
  for (const [f, c, alto, ancho] of h.combinadas) {
    span.set(f + ":" + c, [alto, ancho]);
    for (let i = 0; i < alto; i++) for (let j = 0; j < ancho; j++) if (i || j) tapadas.add((f + i) + ":" + (c + j));
  }
  const filasObra = new Set(S.datos.obras.filter((o) => o.parroquia === par).map((o) => o.fila));
  const ancho = (c) => Math.round(Math.min(60, h.anchos[c] || 9) * 7.2 + 10);
  let totalAncho = 40;
  for (let c = 1; c <= h.columnas; c++) totalAncho += ancho(c);
  let html = `<table class="excel" style="width:${totalAncho}px"><colgroup><col style="width:40px">`;
  for (let c = 1; c <= h.columnas; c++) html += `<col style="width:${ancho(c)}px">`;
  html += '</colgroup><thead><tr><th class="esquina"></th>';
  for (let c = 1; c <= h.columnas; c++) html += `<th>${letraCol(c)}</th>`;
  html += "</tr></thead><tbody>";
  for (let f = 1; f <= h.filas; f++) {
    const alto = Math.min(66, Math.max(20, (h.altos[f] || 15) * 1.33));
    html += `<tr data-f="${f}" class="${filasObra.has(f) ? "obra-fila" : ""}" style="height:${alto}px"><td class="nf">${f}</td>`;
    for (let c = 1; c <= h.columnas; c++) {
      const k = f + ":" + c;
      if (tapadas.has(k)) continue;
      const x = celdas.get(k), sp = span.get(k);
      const at = sp ? `${sp[0] > 1 ? ` rowspan="${sp[0]}"` : ""}${sp[1] > 1 ? ` colspan="${sp[1]}"` : ""}` : "";
      if (!x) { html += `<td data-c="${c}"${at}></td>`; continue; }
      const [, , texto, fondo, letra, neg, der] = x;
      const colorTexto = letra && contraste(letra) !== contraste(fondo || "FFFFFF") ? "#" + letra : contraste(fondo || "FFFFFF");
      html += `<td data-c="${c}"${at} class="${neg ? "neg" : ""} ${der ? "der" : ""}" style="${fondo ? `background:#${fondo};` : ""}color:${colorTexto}" title="${esc(texto)}"><span class="tx">${esc(texto)}</span></td>`;
    }
    html += "</tr>";
  }
  html += "</tbody></table>";
  const caja = $("#c-excel");
  caja.innerHTML = html;
  caja.querySelectorAll("tr.obra-fila").forEach((tr) => (tr.onclick = () => marcar(Number(tr.dataset.f), false)));
}

function marcar(fila, desdeLista) {
  S.fila = fila;
  document.querySelectorAll("#c-lista .item").forEach((it) => it.classList.toggle("sel", Number(it.dataset.fila) === fila));
  document.querySelectorAll("table.excel tr.marcada").forEach((tr) => tr.classList.remove("marcada"));
  document.querySelectorAll("table.excel td.celda-marcada").forEach((td) => td.classList.remove("celda-marcada"));
  const tr = document.querySelector(`table.excel tr[data-f="${fila}"]`);
  const o = S.datos.obras.find((x) => x.parroquia === S.par && x.fila === fila);
  if (tr) {
    void tr.offsetWidth;
    tr.classList.add("marcada");
    if (o && unAnio() && o.col_valor[String(S.desde)]) {
      const td = tr.querySelector(`td[data-c="${o.col_valor[String(S.desde)]}"]`); if (td) td.classList.add("celda-marcada");
    }
    if (desdeLista) tr.scrollIntoView({ block: "center", behavior: "smooth" });
  }
  if (!desdeLista) {
    const it = document.querySelector(`#c-lista .item[data-fila="${fila}"]`);
    if (it) it.scrollIntoView({ block: "center", behavior: "smooth" });
  }
}

/* ------------------------------------------------------------------ alertas */
function vistaAlertas() {
  const d = S.datos, v = $("#vista");
  const conPista = d.no_en_matriz.filter((x) => x.pista).length, conConv = d.no_en_matriz.filter((x) => x.convenio).length;
  const pp = d.no_en_matriz.filter((x) => x.pista).sort((a, b) => (b.convenio ? 1 : 0) - (a.convenio ? 1 : 0));
  const sinPista = d.no_en_matriz.filter((x) => !x.pista);
  const tablaProcesos = (lista) => `<div class="tabla-alta"><table class="tabla"><thead><tr><th>Proceso</th><th>Fecha</th><th>Descripción</th><th class="num">Monto</th><th>Pista</th></tr></thead><tbody>
      ${lista.map((x) => `<tr><td style="white-space:nowrap">${esc(x.proceso)}</td><td style="white-space:nowrap">${esc(x.fecha)}</td><td style="min-width:340px">${esc(x.descripcion)}</td>
        <td class="num">${dinero(x.monto)}</td><td>${x.pista ? `<div class="${x.convenio ? "etiqueta e-ejecutado" : "nota-revisar"}" style="white-space:normal">${esc(x.pista)}</div>` : ""}</td></tr>`).join("")}
      </tbody></table></div>`;
  v.innerHTML = `${ayuda("alertas")}
    <div class="encabezado"><div><h1>Alertas</h1><p class="sub">Lo que el programa encontró para revisar. Nada se cambió en sus archivos.</p></div>
      <a class="boton primario" href="#/reparar">Reparar Excel →</a></div>
    <div>
      <div class="tarjeta" style="margin-bottom:16px"><h2>Posibles errores en las matrices (${d.hallazgos.length})</h2>
        ${d.hallazgos.length ? `<ul class="lista-alertas">${d.hallazgos.map((h) => `<li>${esc(h)}</li>`).join("")}</ul>` : '<p class="sub">No se encontraron problemas en fórmulas ni totales.</p>'}</div>
      <div class="tarjeta"><h2>Formato de inversión (FI) vs matriz</h2>
        ${d.fi.length ? `<p class="sub" style="margin:-6px 0 10px">${d.fi.filter((f) => f.revisar).length} de ${d.fi.length} filas para revisar (van primero).</p>
        <div class="tabla-alta"><table class="tabla tabla-fi"><thead><tr><th style="width:26%">En el FI</th><th style="width:26%">En la matriz</th><th class="num" style="width:11%">Valor FI</th><th class="num" style="width:11%">Valor matriz</th><th>Revisar</th></tr></thead><tbody>
        ${[...d.fi].sort((a, b) => (b.revisar ? 1 : 0) - (a.revisar ? 1 : 0)).map((f) => `<tr class="${f.revisar ? "fi-revisar" : ""}">
          <td><b>${esc(f.barrio_fi) || "—"}</b><div class="sub" style="font-size:12.5px">${esc(f.obra_fi)}</div>${f.fila_fi ? `<div class="sub" style="font-size:11.5px">fila ${f.fila_fi} del FI</div>` : ""}</td>
          <td><b>${esc(f.barrio_matriz) || "—"}</b><div class="sub" style="font-size:12.5px">${esc(f.obra_matriz)}</div>${f.fila_matriz ? `<div class="sub" style="font-size:11.5px">fila ${f.fila_matriz} de la matriz</div>` : ""}</td>
          <td class="num">${dinero(f.valor_fi)}</td><td class="num">${dinero(f.valor_matriz)}</td>
          <td>${f.revisar ? `<div class="nota-revisar">${esc(f.revisar)}</div>` : '<span class="etiqueta e-ejecutado">coincide</span>'}</td></tr>`).join("")}
        </tbody></table></div>` : '<p class="sub">No se cargó ningún FI.</p>'}</div>
    </div>
    <div class="tarjeta" style="margin-top:16px"><h2>Procesos de obra en el SERCOP que no aparecen en ninguna matriz (${d.no_en_matriz.length})</h2>
      <p class="sub" style="margin:-6px 0 12px">${conConv ? `<b>${conConv}</b> son de una obra con convenio del PP en la página del Municipio. ` : ""}${conPista - conConv} mencionan una parroquia, un barrio o el presupuesto participativo: pueden ser obras del PP sin registrar.
        ${sinPista.length ? `Los otros ${sinPista.length} no se parecen a nada del PP y quedan aparte.` : ""}</p>
      ${pp.length ? tablaProcesos(pp) : `<p class="sub">${d.con_sercop ? "Todos los procesos de obra aparecen en las matrices." : "No se cargó la lista del SERCOP."}</p>`}
      ${sinPista.length ? `<details style="margin-top:12px"><summary class="sub" style="cursor:pointer">Ver los ${sinPista.length} que no parecen del Presupuesto Participativo</summary>${tablaProcesos(sinPista)}</details>` : ""}</div>`;
}

/* ------------------------------------------------------------------ obras del FI por área y responsable */
function vistaFI() {
  const d = S.datos, v = $("#vista"), lista = d.fi_clasificado || [];
  if (!lista.length) {
    v.innerHTML = `${ayuda("fi")}<div class="encabezado"><div><h1>Obras del FI por área</h1></div></div>
      <div class="vacio"><h2>No hay ningún formato de inversión</h2><p>En la ventana de Matriz PP, en el recuadro de los <b>formatos de inversión (FI)</b>, elija uno o varios y pulse «Ver mi tablero».</p></div>`;
    return;
  }
  const opciones = (actual) => d.areas.map(([c, r]) => `<option value="${esc(c)}"${c === actual ? " selected" : ""}>${esc(c)} · ${esc(r)}</option>`).join("");
  const bloques = lista.map((r) => {
    const resp = Object.entries(r.por_responsable).sort((a, b) => b[1] - a[1]);
    const grupos = {};
    for (const f of r.filas) (grupos[f.responsable + "|" + f.categoria] ||= []).push(f);
    const otros = r.filas.filter((f) => f.distinto).length, dudas = r.filas.filter((f) => f.confianza === "baja").length;
    const filas = Object.keys(grupos).sort().map((k) => {
      const [rs, cat] = k.split("|"), fs = grupos[k], suma = fs.reduce((s, f) => s + (f.valor || 0), 0);
      return `<tr class="fila-seccion"><td colspan="4"><b>${esc(cat)}</b> · ${esc(rs)} <span class="sub">(${fs.length} ${fs.length === 1 ? "obra" : "obras"})</span></td><td class="num"><b>${dinero(suma)}</b></td></tr>` +
        fs.map((f) => `<tr class="${f.confianza === "baja" ? "fi-revisar" : f.distinto ? "fi-otro" : ""}">
          <td style="width:18%"><b>${esc(f.barrio) || "—"}</b><div class="sub" style="font-size:11.5px">fila ${f.fila}${f.seccion ? " · " + esc(f.seccion.slice(0, 30)) : ""}</div></td>
          <td>${esc(f.obra)}<div class="sub" style="font-size:12px">${esc(f.motivo)}${f.distinto ? ` · <span class="fi-decia">el FI decía ${esc(f.fi_dice)}</span>` : ""}</div></td>
          <td style="width:24%"><select class="sel-area" data-obra="${esc(f.obra)}" aria-label="Área de la obra">${opciones(f.categoria)}</select></td>
          <td style="width:8%"><span class="etiqueta ${f.confianza === "baja" ? "e-alerta" : f.confianza === "media" ? "e-pendiente" : "e-ejecutado"}">${esc(f.confianza)}</span></td>
          <td class="num" style="width:12%">${dinero(f.valor)}</td></tr>`).join("");
    }).join("");
    return `<div class="tarjeta" style="margin-bottom:16px">
      <h2>${esc(r.parroquia || r.fi)} ${r.anio ? "· " + r.anio : ""} <span class="sub" style="font-weight:400">· ${esc(r.fi)}</span></h2>
      <p class="sub" style="margin:-6px 0 10px">${r.filas.length} obras por ${dinero(r.filas.reduce((s, f) => s + (f.valor || 0), 0))}${r.total ? ` (el FI dice ${dinero(r.total)})` : ""} · ${otros} en otra área de la que decía el FI · ${dudas} para revisar${r.catalogo_del_fi ? " · responsables tomados de la tabla del mismo FI" : ""}.</p>
      <div class="chips-resp">${resp.map(([n, x]) => `<span class="chip-resp"><b>${esc(n)}</b> ${dinero(x)}</span>`).join("")}</div>
      <div class="tabla-alta"><table class="tabla tabla-fi"><thead><tr><th>Barrio</th><th>Obra o proyecto</th><th>Área · responsable</th><th>Seguridad</th><th class="num">Valor</th></tr></thead>
      <tbody>${filas}</tbody></table></div></div>`;
  }).join("");
  v.innerHTML = `${ayuda("fi")}
    <div class="encabezado"><div><h1>Obras del FI por área</h1><p class="sub">Cada obra en el área que le toca y con su responsable. «Exportar Excel» agrega la hoja «FI CLASIFICADO».</p></div></div>
    ${bloques}`;
  v.querySelectorAll(".sel-area").forEach((s) => (s.onchange = async () => {
    s.disabled = true;
    try {
      await api("/api/clasificacion", { method: "POST", body: JSON.stringify({ obra: s.dataset.obra, categoria: s.value }) });
      aviso("Listo: la obra quedó en " + s.value + " y el programa lo recordará.", 4000);
      await cargar();
    } catch (e) { aviso("No se pudo cambiar: " + e.message, 6000); s.disabled = false; }
  }));
}

/* ------------------------------------------------------------------ reparar Excel */
const OPCION = { dejar: "Dejar como está", sugerencia: "Usar la sugerencia", cero: "Poner 0" };
async function vistaReparar(resultado) {
  const v = $("#vista");
  v.innerHTML = '<div class="vacio"><div class="girando"></div><p>Revisando fórmulas y totales...</p></div>';
  let arreglos = [];
  try { arreglos = (await api("/api/reparaciones")).arreglos; }
  catch (e) { v.innerHTML = `<div class="vacio"><p>No se pudo revisar: ${esc(e.message)}</p></div>`; return; }
  const auto = arreglos.filter((a) => a.tipo === "auto"), decidir = arreglos.filter((a) => a.tipo === "decidir");
  const porArchivo = (lista) => [...new Set(lista.map((a) => a.archivo))];
  const celda = (a) => `<span class="celda-ref">${esc(a.hoja)} › ${esc(a.celda)}</span>`;
  const antesDespues = (a, despues) => `<div class="cambio"><code class="antes">${esc(a.antes) || "(vacía)"}</code><span class="flecha">→</span><code class="despues">${esc(despues) || "(vacía)"}</code></div>`;
  v.innerHTML = `
    ${resultado ? `<div class="tarjeta listo" style="margin-bottom:16px"><h2>✓ Copia reparada creada y en uso</h2>
      <p class="sub" style="margin:0 0 8px">El tablero ya muestra los valores de la copia. Sus archivos originales no se tocaron.
      ${resultado.recalculado ? "Excel recalculó los totales." : "No se encontró Excel para recalcular: abra la copia y guárdela una vez para que los totales se actualicen."}</p>
      ${resultado.rutas.map((r) => `<div class="ruta">${esc(r)}</div>`).join("")}
      <p class="sub" style="margin:8px 0 0">${resultado.cambios.filter((c) => c.tipo === "CORREGIDO").length} celdas corregidas · ${resultado.cambios.filter((c) => c.tipo !== "CORREGIDO").length} quedaron como estaban (con nota). Cada cambio está en la hoja «CAMBIOS MATRIZ PP» de la copia.</p></div>` : ""}
    ${ayuda("reparar")}
    <div class="encabezado"><div><h1>Reparar Excel</h1>
      <p class="sub">Se crea una <b>copia reparada</b> en Documentos\\Matriz PP\\Reparados y el programa pasa a usarla. Sus archivos originales nunca se tocan.</p></div></div>
    <div class="kpis">
      <div class="kpi"><small><i class="punto c-ejecutado"></i>Se arreglan solos</small><b>${auto.length}</b><span>seguros: no cambian dinero</span></div>
      <div class="kpi"><small><i class="punto" style="background:var(--revisar)"></i>Necesitan su decisión</small><b>${decidir.length}</b><span>elija qué hacer en cada uno</span></div>
    </div>
    ${!arreglos.length ? '<div class="tarjeta"><h2>Todo en orden</h2><p class="sub">No se encontraron fórmulas rotas ni totales incompletos.</p></div>' : ""}
    ${decidir.length ? `<div class="tarjeta" style="margin-bottom:16px"><h2>Necesitan su decisión</h2>
      ${porArchivo(decidir).map((arch) => `<div class="grupo-barrio">${esc(arch)}</div>` + decidir.filter((a) => a.archivo === arch).map((a) => `
        <div class="arreglo decidir">
          <div class="arreglo-cab">${celda(a)}</div>
          <p>${esc(a.motivo)}</p>
          ${antesDespues(a, a.despues || "?")}
          <div class="opciones" role="radiogroup" aria-label="Qué hacer con ${esc(a.hoja)} ${esc(a.celda)}">
            ${a.opciones.map((o, i) => `<label class="opcion"><input type="radio" name="${a.id}" value="${o}" ${i === 0 ? "checked" : ""}>
              ${OPCION[o]}${o === "sugerencia" ? ` <code>${esc(a.despues)}</code>` : ""}</label>`).join("")}
          </div>
        </div>`).join("")).join("")}</div>` : ""}
    ${auto.length ? `<div class="tarjeta" style="margin-bottom:16px"><h2>Se arreglan solos</h2>
      ${porArchivo(auto).map((arch) => `<div class="grupo-barrio">${esc(arch)}</div>` + auto.filter((a) => a.archivo === arch).map((a) => `
        <div class="arreglo"><div class="arreglo-cab"><span class="etiqueta e-ejecutado">✓</span> ${celda(a)}</div>
          <p>${esc(a.motivo)}</p>${antesDespues(a, a.despues)}</div>`).join("")).join("")}</div>` : ""}
    ${arreglos.length ? `<div class="barra-reparar"><button class="boton primario" id="b-reparar">Crear copia reparada y usarla</button>
      <span class="sub">Los de «su decisión» se aplican según lo que eligió arriba.</span></div>` : ""}`;
  const b = $("#b-reparar");
  if (b) b.onclick = async () => {
    const decisiones = {};
    decidir.forEach((a) => { const r = document.querySelector(`input[name="${a.id}"]:checked`); decisiones[a.id] = r ? r.value : "dejar"; });
    b.disabled = true; b.textContent = "Reparando y recalculando...";
    try {
      const r = await api("/api/reparar", { method: "POST", body: JSON.stringify({ decisiones }) });
      await cargar();
      vistaReparar(r);
      aviso("Copia reparada creada; el tablero ya usa los valores nuevos.", 6000);
    } catch (e) { aviso("No se pudo reparar: " + e.message, 7000); b.disabled = false; b.textContent = "Crear copia reparada y usarla"; }
  };
}

/* ------------------------------------------------------------------ pagos (SmartGob) */
/* Se lee aparte y solo al pedirlo: SmartGob son muchos Excel. Solo trae lo que cuadra con sus matrices.
   Todo va POR AÑO: sumar años contaría dos veces lo que no se pagó y se volvió a comprometer. */
async function cargarPagos() {
  if (S.pagos && S.pagosVersion === S.version) return S.pagos;
  if (!cargarPagos.en) cargarPagos.en = api("/api/pagos").then((d) => { S.pagos = d; S.pagosVersion = S.version; return d; })
    .finally(() => { cargarPagos.en = null; });
  return cargarPagos.en;
}
const anioPagos = () => {
  const a = (S.pagos && S.pagos.anios) || [];
  return a.includes(S.pagosAnio) ? S.pagosAnio : a[a.length - 1];
};
function sumaPagos(items) {
  const s = { comprometido: 0, pagado: 0, en_tramite: 0, falta_planillar: 0, por_pagar: 0, viene: 0, n: 0 };
  for (const x of items) {
    if (x.solo_certificado) continue;
    s.comprometido += x.comprometido; s.pagado += x.pagado; s.en_tramite += x.en_tramite;
    s.falta_planillar += x.falta_planillar; s.por_pagar += x.por_pagar; s.n += 1;
    if (x.viene_de) s.viene += x.pagado;
  }
  return s;
}
function estadoPago(x) {
  if (x.solo_certificado) return ["Solo certificado", "pendiente"];
  if (x.comprometido > 0.05 && x.pagado >= x.comprometido - 0.05) return ["Pagado", "ejecutado"];
  if (x.en_tramite > 0.05) return ["Planilla por pagar", "revisar"];
  if (x.pagado > 0.05) return ["Pagando", "en_marcha"];
  if (x.comprometido <= 0.05) return ["Liberado", "pendiente"];
  return ["Sin planillas aún", "pendiente"];
}
function barraPago(s, alto = "") {
  const t = s.comprometido || 1, w = (v) => Math.max(0, (v / t) * 100);
  return `<div class="pg-barra ${alto}" role="img" aria-label="Pagado ${pct(s.pagado, s.comprometido)} %">
    <i class="pg-pagado" style="width:${w(s.pagado)}%" title="Pagado: ${dinero(s.pagado)}"></i>
    <i class="pg-tramite" style="width:${w(s.en_tramite)}%" title="Planillas presentadas sin pagar: ${dinero(s.en_tramite)}"></i></div>`;
}
function dona(p, t) {
  const r = 52, c = 2 * Math.PI * r, a = Math.min(1, p) * c, b = Math.min(1 - Math.min(1, p), t) * c;
  return `<svg class="pg-dona" viewBox="0 0 128 128" aria-hidden="true">
    <circle cx="64" cy="64" r="${r}" class="pg-dona-fondo"/>
    <circle cx="64" cy="64" r="${r}" class="pg-dona-tramite" stroke-dasharray="${a + b} ${c}"/>
    <circle cx="64" cy="64" r="${r}" class="pg-dona-pagado" stroke-dasharray="${a} ${c}"/></svg>`;
}
function textoAnio(y) {
  const h = (S.pagos.hasta || {})[String(y)], ult = S.pagos.anios[S.pagos.anios.length - 1];
  return y === ult && h ? `${y} (al ${h})` : String(y);
}

async function vistaPagos(parAbrir) {
  const v = $("#vista");
  if (!S.pagos || S.pagosVersion !== S.version) {
    v.innerHTML = '<div class="vacio"><div class="girando"></div><p>Leyendo los pagos de SmartGob...</p></div>';
    try { await cargarPagos(); } catch (e) { v.innerHTML = `<div class="vacio"><h2>No se pudieron leer los pagos</h2><p>${esc(e.message)}</p></div>`; return; }
    if (rutaActual().vista !== "pagos") return;
  }
  const P = S.pagos;
  if (!P.hay) {
    const msg = { sin_archivos: "Todavía no hay pagos. En la ventana de Matriz PP, recuadro 5, pulse «Actualizar SmartGob». Cuando termine, esta página se llena sola.",
      sin_matriz: "Primero elija la matriz de parroquias (recuadro 1).",
      nada_cuadra: "Lo que trae SmartGob no cuadra con su matriz de parroquias ni con contratos y convenios (ni el contrato, ni la parroquia, ni el nombre de la obra)." }[P.motivo] || "";
    v.innerHTML = `<div class="vacio"><h2>Pagos según SmartGob</h2><p>${esc(msg)}</p></div>`;
    return;
  }
  if (parAbrir) S.pagosAbierta = parAbrir;
  const y = anioPagos(), ult = P.anios[P.anios.length - 1];
  const delAnio = P.items.filter((x) => x.anio === y);
  const s = sumaPagos(delAnio);
  const p = s.comprometido ? s.pagado / s.comprometido : 0, t = s.comprometido ? s.en_tramite / s.comprometido : 0;
  const pars = [...new Set(P.items.map((x) => x.parroquia))].map((nombre) => ({ nombre, s: sumaPagos(delAnio.filter((x) => x.parroquia === nombre)) }))
    .filter((r) => r.s.n).sort((a, b) => b.s.por_pagar - a.s.por_pagar);
  const cierre = y === ult ? `si no se paga antes del 31 de diciembre, pasa a ${y + 1}` : `pasó a ${y + 1} (arrastre)`;
  v.innerHTML = `${ayuda("pagos")}
    <div class="encabezado"><div><h1>Pagos según SmartGob</h1>
      <p class="sub">Solo lo que cuadra con su matriz de parroquias y con contratos y convenios.</p></div>
      <div class="chips" role="group" aria-label="Año">${P.anios.map((a) => `<button class="chip ${a === y ? "activo" : ""}" data-panio="${a}">${a}</button>`).join("")}</div></div>
    <div class="tarjeta pg-hero anima" style="--i:0">
      <div class="pg-dona-caja">${dona(p, t)}<div class="pg-dona-num"><b><span data-num="${Math.round(p * 100)}">0</span> %</b><small>pagado</small></div></div>
      <div class="pg-hero-texto">
        <h2>De cada $ 100 comprometidos en ${esc(textoAnio(y))}, ya se pagaron $ ${Math.round(p * 100)}.</h2>
        <div class="pg-tres">
          <div><i class="punto pg-pagado"></i><small>Ya pagado</small><b>${corto(s.pagado)}</b></div>
          <div><i class="punto pg-tramite"></i><small>Planillas por pagar</small><b>${corto(s.en_tramite)}</b></div>
          <div><i class="punto pg-falta"></i><small>Falta planillar</small><b>${corto(s.falta_planillar)}</b></div>
        </div>
        ${barraPago(s, "grande")}
        <p class="sub">Comprometido en total: <b>${dinero(s.comprometido)}</b> en ${s.n} contratos y convenios.</p>
      </div></div>
    <div class="pg-dos">
      <div class="tarjeta anima" style="--i:1"><small class="sub">Queda por pagar</small><b class="pg-grande">${corto(s.por_pagar)}</b>
        <p class="sub">${esc(cierre)}.</p></div>
      <div class="tarjeta anima" style="--i:2"><small class="sub">Pagado de contratos de años anteriores</small><b class="pg-grande">${corto(s.viene)}</b>
        <p class="sub">Parte de lo pagado en ${y} que venía pendiente de antes.</p></div>
    </div>
    <h2 class="titulo-seccion">Por parroquia <span class="sub">· primero las que tienen más por pagar · toque una para ver sus contratos</span></h2>
    <div class="pg-lista">${pars.map((r, i) => `
      <div class="pg-par anima ${S.pagosAbierta === r.nombre ? "abierta" : ""}" style="--i:${Math.min(i + 3, 20)}" data-ppar="${esc(r.nombre)}">
        <button class="pg-fila" aria-expanded="${S.pagosAbierta === r.nombre}">
          <span class="pg-nombre">${esc(r.nombre)}</span>
          ${barraPago(r.s)}
          <span class="pg-pct"><b>${pct(r.s.pagado, r.s.comprometido)} %</b> pagado</span>
          <span class="pg-falta-txt">falta <b>${corto(r.s.por_pagar)}</b></span>
          <span class="pg-flecha" aria-hidden="true">›</span>
        </button>
        <div class="pg-detalle">${S.pagosAbierta === r.nombre ? detallePagos(r.nombre, y) : ""}</div>
      </div>`).join("")}</div>
    <div class="leyenda" style="margin-top:14px"><span><i class="punto pg-pagado"></i>Pagado</span><span><i class="punto pg-tramite"></i>Planilla presentada, sin pagar</span>
      <span><i class="punto pg-falta"></i>Comprometido, falta planillar</span></div>
    ${P.no_cuadra.n ? `<p class="sub pg-nota">${P.no_cuadra.n} registros de SmartGob no cuadran con sus matrices y <b>no se cuentan</b> aquí. Están con su motivo en la hoja «NO CUADRA» del Excel de pagos.</p>` : ""}
    ${(P.incompletos || []).length ? `<p class="sub pg-nota">Llegaron cortados de SmartGob: ${esc(P.incompletos.join(", "))}. Pulse «Actualizar SmartGob» para pedirlos otra vez.</p>` : ""}
    ${cajaDudosas(P.items.filter((x) => x.union === "por_confirmar"))}`;
  engancharDudosas(v);
  animarNumeros(v);
  v.querySelectorAll("[data-panio]").forEach((b) => (b.onclick = () => { S.pagosAnio = Number(b.dataset.panio); vistaPagos(); }));
  v.querySelectorAll(".pg-par").forEach((caja) => (caja.querySelector(".pg-fila").onclick = () => {
    const n = caja.dataset.ppar, abrir = S.pagosAbierta !== n;
    v.querySelectorAll(".pg-par.abierta").forEach((o) => { o.classList.remove("abierta"); o.querySelector(".pg-fila").setAttribute("aria-expanded", "false"); });
    S.pagosAbierta = abrir ? n : "";
    if (abrir) { caja.querySelector(".pg-detalle").innerHTML = detallePagos(n, y); caja.classList.add("abierta");
      caja.querySelector(".pg-fila").setAttribute("aria-expanded", "true"); engancharDetalle(caja); }
  }));
  v.querySelectorAll(".pg-par.abierta").forEach(engancharDetalle);
  if (parAbrir) { const c = v.querySelector(".pg-par.abierta"); if (c) c.scrollIntoView({ block: "center" }); }
}

/* ---- uniones dudosas: David confirma una vez y el programa lo recuerda (22/12) */
function cajaDudosas(lista, titulo = "Uniones por confirmar") {
  if (!lista.length) return "";
  return `<div class="tarjeta" style="margin-top:16px"><h2>${esc(titulo)} (${lista.length})</h2>
    <p class="sub">Se unieron solo por el nombre (o por un código casi igual). Mientras no las confirme, se muestran pero <b>nunca quitan una obra</b> del Excel 3.</p>
    <ul class="pg-dudosas">${lista.slice(0, 80).map((x) => `<li class="pg-item"><div class="pg-item-txt">
      <b>${esc(x.parroquia)} · ${x.anio}</b> · SmartGob: ${esc((x.obra_sg || "").slice(0, 140))}
      <small>¿Es la obra de su matriz «${esc(x.obra)}»? · ${esc(x.union_motivo || "")} · pagado ${dinero(x.pagado)} de ${dinero(x.comprometido)}</small></div>
      <span class="fila-botones"><button class="boton chico primario" data-union="${esc(x.clave)}" data-resp="si" data-que="${esc(x.obra)}">Sí, es esa</button>
      <button class="boton chico" data-union="${esc(x.clave)}" data-resp="no" data-que="${esc(x.obra)}">No es</button></span></li>`).join("")}</ul>
    ${lista.length > 80 ? `<p class="sub">Y ${lista.length - 80} más.</p>` : ""}</div>`;
}
function engancharDudosas(raiz) {
  raiz.querySelectorAll("[data-union]").forEach((b) => (b.onclick = async () => {
    b.disabled = true;
    try {
      await api("/api/union", { method: "POST", body: JSON.stringify({ clave: b.dataset.union, respuesta: b.dataset.resp, texto: b.dataset.que }) });
      aviso(b.dataset.resp === "si" ? "Listo: queda confirmada (el programa lo recuerda)." : b.dataset.resp === "no" ? "Listo: no se volverá a proponer." : "Listo: se deshizo.");
    } catch (e) { aviso("No se pudo guardar: " + e.message, 6000); b.disabled = false; }
  }));
}

/* ---- SERCOP: obras sin proceso y sus candidatos (3.50, David 23/12) */
const ESTADOS_SERCOP = { "Confirmada por usted": "ejecutado", "Candidato fuerte": "en_marcha", "Candidato posible": "revisar", "Sin candidato": "alerta" };
async function vistaSercop(r) {
  const v = $("#vista");
  if (!S.sercop || S.sercopVersion !== S.version) {
    v.innerHTML = '<div class="vacio"><div class="girando"></div><p>Buscando en el SERCOP las obras sin proceso...</p></div>';
    try { S.sercop = await api("/api/sercop"); S.sercopVersion = S.version; }
    catch (e) { v.innerHTML = `<div class="vacio"><h2>No se pudo buscar en el SERCOP</h2><p>${esc(e.message)}</p></div>`; return; }
    if (rutaActual().vista !== "sercop") return;
  }
  const D = S.sercop;
  if (!D.hay) {
    const msg = D.motivo === "sin_sercop" ? "Todavía no hay lista del SERCOP. En la ventana de Matriz PP, recuadro 4, pulse «Bajar del portal...». Cuando termine, esta página se llena sola."
      : "Primero elija la matriz de parroquias (recuadro 1).";
    v.innerHTML = `<div class="vacio"><h2>Obras sin proceso en el SERCOP</h2><p>${esc(msg)}</p></div>`;
    return;
  }
  const par = r.par || "", est = r.estado || "", q = sinTildes(S.buscarSercop || "");
  const pars = [...new Set(D.obras.map((x) => x.parroquia))].sort();
  const lista = D.obras.filter((x) => (!par || x.parroquia === par) && (!est || x.estado === est)
    && (!q || q.split(/\s+/).every((w) => sinTildes(`${x.barrio} ${x.obra} ${x.candidatos.map((c) => c.proceso + " " + c.descripcion).join(" ")}`).includes(w))));
  const ir = (cambios) => { const u = new URLSearchParams({ par, estado: est, ...cambios }); [...u.keys()].forEach((k) => !u.get(k) && u.delete(k)); location.hash = "#/sercop" + (u.toString() ? "?" + u : ""); };
  const n = D.resumen || {};
  v.innerHTML = `${ayuda("sercop")}
    <div class="encabezado"><div><h1>Obras sin proceso: ¿cuál es en el SERCOP?</h1>
      <p class="sub">${D.obras.length} obras con valor y sin código de proceso, buscadas entre ${D.n_procesos} procesos del Municipio. ${D.n_procesos < 300 ? "<b>Su lista del SERCOP tiene pocos procesos</b>: en la ventana, recuadro 4, pulse «Bajar otra vez...» para completarla." : ""}</p></div></div>
    <div class="chips" role="group" aria-label="Estado">
      <button class="chip ${!est ? "activo" : ""}" data-sest="">Todas (${D.obras.length})</button>
      ${Object.keys(ESTADOS_SERCOP).map((k) => `<button class="chip ${est === k ? "activo" : ""}" data-sest="${esc(k)}">${esc(k)} (${n[k] || 0})</button>`).join("")}</div>
    <div class="chips" role="group" aria-label="Parroquia" style="margin-top:8px">
      <button class="chip ${!par ? "activo" : ""}" data-spar="">Todas las parroquias</button>
      ${pars.map((p) => `<button class="chip ${par === p ? "activo" : ""}" data-spar="${esc(p)}">${esc(p)}</button>`).join("")}</div>
    <input class="buscar" type="search" placeholder="Buscar barrio, obra o código..." value="${esc(S.buscarSercop || "")}" style="margin:10px 0">
    <div class="tarjeta"><ul class="pg-dudosas">${lista.slice(0, 150).map((x) => `<li class="sc-obra">
      <div><b>${esc(x.parroquia)} · ${esc(x.barrio)}</b> · ${esc(x.obra)}
        <small class="sub">Fila ${x.fila} · ${esc(x.anios)} · ${dinero(x.valor)}${x.sector ? " · " + esc(x.sector.toLowerCase()) : ""}</small>
        <span class="etiqueta e-${ESTADOS_SERCOP[x.estado]}">${esc(x.estado)}</span></div>
      ${x.candidatos.length ? `<ul class="sc-cands">${x.candidatos.map((c) => `<li class="pg-item"><div class="pg-item-txt">
        <b>${esc(c.proceso)}</b> · ${c.puntaje} puntos${c.monto ? " · " + dinero(c.monto) : ""}${c.fecha ? " · " + esc(c.fecha) : ""}
        <small>${esc(c.descripcion.slice(0, 1200))}</small><small>Por qué: ${esc(c.por_que || "—")}</small></div>
        ${c.respuesta === "si" ? `<span class="fila-botones"><span class="etiqueta e-ejecutado">Usted dijo que sí</span><button class="boton chico" data-union="${esc(c.clave)}" data-resp="" data-que="${esc(x.obra)}">Deshacer</button></span>`
          : `<span class="fila-botones"><button class="boton chico primario" data-union="${esc(c.clave)}" data-resp="si" data-que="${esc(x.obra)}">Sí, es esa</button>
        <button class="boton chico" data-union="${esc(c.clave)}" data-resp="no" data-que="${esc(x.obra)}">No es</button></span>`}</li>`).join("")}</ul>`
        : `<p class="sub">Ningún proceso de la lista se le parece. Puede que esté en un año que la lista no trae, o que se haya hecho por convenio.</p>`}</li>`).join("")}</ul>
      ${lista.length > 150 ? `<p class="sub">Y ${lista.length - 150} más: elija una parroquia o un estado.</p>` : ""}
      ${!lista.length ? '<p class="sub">No hay obras con ese filtro.</p>' : ""}</div>
    <p class="sub" style="margin-top:12px">Lo que diga se guarda en su PC y también sale en «Revisar mi matriz» (hoja SERCOP CANDIDATOS). Su matriz no se cambia.</p>`;
  v.querySelectorAll("[data-sest]").forEach((b) => (b.onclick = () => ir({ estado: b.dataset.sest })));
  v.querySelectorAll("[data-spar]").forEach((b) => (b.onclick = () => ir({ par: b.dataset.spar })));
  const caja = v.querySelector(".buscar");
  caja.oninput = () => { S.buscarSercop = caja.value; clearTimeout(vistaSercop.t); vistaSercop.t = setTimeout(() => { vistaSercop(rutaActual()).then(() => { const c = $("#vista .buscar"); if (c) { c.focus(); c.setSelectionRange(c.value.length, c.value.length); } }); }, 300); };
  engancharDudosas(v);
}

/* ---- Obras: filtrar por parroquia, año y estado; abrir una obra para ver todo (22/12) */
const ESTADOS_OBRA = { pagada: "Todo pagado", falta: "Falta pagar", dudosa: "Unión por confirmar", sin_pago: "No aparece en SmartGob", no_revisada: "No se revisó" };
function estadoObraPago(o) {
  const P = S.pagos;
  if (!P || !P.hay) return ["no_revisada", "Todavía no se trajo SmartGob"];
  const mias = P.items.filter((x) => (x.obras || []).includes(o.id) && !x.solo_certificado);
  if (!mias.length) {
    const rev = (P.revisadas || {})[o.parroquia] || [];
    return rev.length ? ["sin_pago", `No aparece en lo bajado de SmartGob (${rev.join(", ")})`] : ["no_revisada", "No se revisó: su parroquia no está en lo bajado de SmartGob"];
  }
  if (mias.some((x) => x.union === "por_confirmar")) return ["dudosa", "Unida solo por nombre: confírmela"];
  const ult = Math.max(...mias.map((x) => x.anio)), del = mias.filter((x) => x.anio === ult);
  const s = sumaPagos(del);
  return s.por_pagar > 0.05 ? ["falta", `Falta ${dinero(s.por_pagar)} en ${ult}`] : ["pagada", `Pagado ${dinero(s.pagado)} en ${ult}`];
}
async function vistaObras(r) {
  const v = $("#vista");
  if (!S.pagos || S.pagosVersion !== S.version) {
    v.innerHTML = '<div class="vacio"><div class="girando"></div><p>Leyendo los pagos de SmartGob...</p></div>';
    try { await cargarPagos(); } catch (e) { /* sin pagos igual se muestran las obras */ }
    if (rutaActual().vista !== "obras") return;
  }
  const D = S.datos, pars = D.parroquias.map((p) => p.nombre), anios = D.anios || [];
  const filtro = { par: r.par || "", anio: r.anio || "", estado: r.estado || "" };
  const lista = D.obras.map((o) => ({ o, e: estadoObraPago(o) })).filter(({ o, e }) =>
    (!filtro.par || o.parroquia === filtro.par) && (!filtro.anio || o.anios.some((a) => String(a.anio) === filtro.anio && a.valor)) &&
    (!filtro.estado || e[0] === filtro.estado));
  const cuenta = {}; D.obras.forEach((o) => { if (!filtro.par || o.parroquia === filtro.par) { const k = estadoObraPago(o)[0]; cuenta[k] = (cuenta[k] || 0) + 1; } });
  const sel = (id, ops, val, todos) => `<select id="${id}"><option value="">${todos}</option>${ops.map((x) => `<option value="${esc(String(x[0]))}" ${String(x[0]) === val ? "selected" : ""}>${esc(x[1])}</option>`).join("")}</select>`;
  v.innerHTML = `<div class="encabezado"><div><h1>Obras</h1><p class="sub">Elija parroquia, año y estado. Toque una obra para ver todo lo que se encontró de ella.</p></div></div>
    <div class="tarjeta filtros-obras"><label>Parroquia ${sel("f-par", pars.map((p) => [p, p]), filtro.par, "Todas")}</label>
      <label>Año ${sel("f-anio", anios.map((a) => [a, a]), filtro.anio, "Todos")}</label>
      <label>Estado de pago ${sel("f-estado", Object.entries(ESTADOS_OBRA).map(([k, t]) => [k, `${t} (${cuenta[k] || 0})`]), filtro.estado, "Todos")}</label></div>
    <p class="sub">${lista.length} obras.</p>
    <ul class="pg-dudosas">${lista.slice(0, 400).map(({ o, e }) => `<li class="pg-item"><div class="pg-item-txt">
      <a href="#/p/${encodeURIComponent(o.parroquia)}?ficha=${encodeURIComponent(o.id)}" class="pg-obra">${esc(o.obra)}</a>
      <small>${esc(o.parroquia)} · ${esc(o.barrio || "—")} · su matriz: ${dinero(o.total)}</small></div>
      <span class="etiqueta e-${{ pagada: "ejecutado", falta: "revisar", dudosa: "revisar", sin_pago: "pendiente", no_revisada: "pendiente" }[e[0]]}" style="white-space:normal">${esc(e[1])}</span></li>`).join("")}</ul>
    ${lista.length > 400 ? `<p class="sub">Se muestran 400 de ${lista.length}: use los filtros.</p>` : ""}
    ${S.pagos && S.pagos.hay ? cajaDudosas(S.pagos.items.filter((x) => x.union === "por_confirmar" && (!filtro.par || x.parroquia === filtro.par))) : ""}`;
  const ir = () => { const q = new URLSearchParams(); [["par", "f-par"], ["anio", "f-anio"], ["estado", "f-estado"]].forEach(([k, id]) => { const x = $("#" + id).value; if (x) q.set(k, x); });
    location.hash = "#/obras" + (q.toString() ? "?" + q.toString() : ""); };
  ["f-par", "f-anio", "f-estado"].forEach((id) => ($("#" + id).onchange = ir));
  engancharDudosas(v);
}

function detallePagos(par, y) {
  const P = S.pagos, mias = P.items.filter((x) => x.parroquia === par);
  const porAnio = P.anios.map((a) => ({ a, v: sumaPagos(mias.filter((x) => x.anio === a)).por_pagar }));
  const max = Math.max(1, ...porAnio.map((r) => r.v));
  const lista = mias.filter((x) => x.anio === y && !x.solo_certificado).sort((a, b) => b.por_pagar - a.por_pagar || b.comprometido - a.comprometido);
  const fila = (x) => {
    const [e, g] = estadoPago(x), id = (x.obras || [])[0];
    return `<li class="pg-item"><div class="pg-item-txt">
        ${id ? `<a href="#/p/${encodeURIComponent(par)}?ficha=${encodeURIComponent(id)}" class="pg-obra">${esc(x.obra)}</a>` : `<span class="pg-obra">${esc(x.obra)}</span>`}
        <small>${esc(x.beneficiario || "—")}${x.contrato ? " · " + esc(x.contrato) : ""}${x.viene_de ? ` · <span class="etiqueta e-convenio">viene de ${esc(x.viene_de)}</span>` : ""}</small></div>
      <div class="pg-item-num">${barraPago(x)}<small>${corto(x.pagado)} de ${corto(x.comprometido)}${x.planillas ? ` · ${x.planillas} planilla(s)` : ""}</small></div>
      <span class="etiqueta e-${g}">${e}</span></li>`;
  };
  return `<div class="pg-det-caja">
    <div class="pg-historia"><small class="sub">Lo que quedó por pagar al cierre de cada año</small>
      <div class="pg-columnas">${porAnio.map((r) => `<div class="pg-col ${r.a === y ? "actual" : ""}" title="${r.a}: ${dinero(r.v)}">
        <span class="pg-col-v">${r.v ? corto(r.v).replace("$ ", "") : "—"}</span><i style="height:${Math.max(3, (r.v / max) * 70)}px"></i><span>${r.a}</span></div>`).join("")}</div>
      <small class="sub">Si la columna baja de un año a otro, se fue pagando lo pendiente.</small></div>
    <div class="pg-contratos"><small class="sub">Contratos y convenios de ${y}${lista.length > 5 ? ` (los 5 con más por pagar de ${lista.length})` : ""}</small>
      <ul>${lista.slice(0, 5).map(fila).join("")}</ul>
      ${lista.length > 5 ? `<button class="boton chico" data-ver-todos>Ver los ${lista.length}</button><ul class="pg-resto" hidden>${lista.slice(5).map(fila).join("")}</ul>` : ""}
      ${lista.length ? "" : '<p class="sub">Sin compromisos este año.</p>'}</div></div>`;
}
function engancharDetalle(caja) {
  const b = caja.querySelector("[data-ver-todos]");
  if (b) b.onclick = () => { caja.querySelector(".pg-resto").hidden = false; b.remove(); };
}
/* lo mismo, chiquito, dentro del tablero, de la parroquia y de la ficha de una obra */
function resumenPagoParroquia(par) {
  if (!S.pagos || !S.pagos.hay || S.pagosVersion !== S.version) return "";
  const y = anioPagos(), s = sumaPagos(S.pagos.items.filter((x) => (par === null || x.parroquia === par) && x.anio === y));
  if (!s.n) return "";
  return `<a class="tarjeta pg-mini" href="#/pagos${par === null ? "" : "?par=" + encodeURIComponent(par)}"><div><small class="sub">Pagos ${esc(textoAnio(y))} según SmartGob${par === null ? " · todas las parroquias" : ""}</small>
    <b>${pct(s.pagado, s.comprometido)} % pagado</b> <span class="sub">· falta ${corto(s.por_pagar)} de ${corto(s.comprometido)}</span></div>
    ${barraPago(s)}<span class="pg-ver">Ver pagos →</span></a>`;
}
function pintarPagosChicos() {
  const t = $("#pg-tablero"), pp = $("#pg-par");
  if (t) t.innerHTML = resumenPagoParroquia(null);
  if (pp) pp.innerHTML = resumenPagoParroquia(pp.dataset.par);
}
function cajaConveniosObra(id) {
  const cs = (S.datos.convenios_web || []).filter((c) => (c.ids || []).includes(id));
  if (!cs.length) return "";
  const fecha = (f) => (f ? f.split("-").reverse().join("/") : "—");
  return `<div class="caja"><h4>Convenio en la página del Municipio</h4>${cs.map((c) => `<dl class="dato">
    <dt>Convenio</dt><dd><b>${esc(c.codigo || "sin código")}</b> · firmado el ${esc(fecha(c.fecha))}</dd>
    ${c.monto != null ? `<dt>Monto</dt><dd><b>${dinero(c.monto)}</b>${c.cuadra ? ` · <span class="etiqueta e-${c.cuadra === "Coincide" ? "ejecutado" : "revisar"}" style="white-space:normal">${esc(c.cuadra)}</span>` : ""}</dd>` : ""}
    ${c.plazo_dias ? `<dt>Plazo</dt><dd>${c.plazo_dias} días${c.desde ? ` · del ${esc(fecha(c.desde))} al ${esc(fecha(c.hasta))}` : ""}</dd>` : ""}
    ${c.para_que ? `<dt>Para qué es</dt><dd>${esc(c.para_que)}</dd>` : ""}
    ${/^https?:\/\//.test(c.link || "") ? `<dt>PDF</dt><dd><a href="${esc(c.link)}" target="_blank" rel="noopener">Abrir el PDF en la página del Municipio</a></dd>` : ""}
    <dt>Cómo se cruzó</dt><dd>${esc(c.relacion)}</dd><dt>Título</dt><dd>${esc(c.titulo)}</dd></dl>`).join("")}</div>`;
}
function cajaQuipuxObra(id) {
  const qs = (S.datos.quipux || []).filter((q) => (q.ids || []).includes(id));
  if (!qs.length) return "";
  const fecha = (f) => (f ? f.split("-").reverse().join("/") : "—");
  return `<div class="caja"><h4>Historial en Quipux</h4><table class="tabla"><thead><tr><th>Fecha</th><th>Quipux</th><th>Qué es</th><th>Asunto</th></tr></thead><tbody>
    ${qs.map((q) => `<tr><td>${esc(fecha(q.fecha))}</td><td>${/^https?:\/\//.test(q.link || "") ? `<a href="${esc(q.link)}" target="_blank" rel="noopener">${esc(q.numero)}</a>` : esc(q.numero)}</td>
      <td>${q.tipo === "Cambio de priorización" ? `<span class="etiqueta e-revisar" style="white-space:normal">${esc(q.tipo)}</span>` : esc(q.tipo)}</td>
      <td>${esc(q.asunto)}<div class="sub">${esc(q.de || "")}${q.para ? " → " + esc(q.para) : ""}</div></td></tr>`).join("")}
    </tbody></table><p class="sub">El link abre en Quipux si su sesión está abierta.</p></div>`;
}
function cajaPagosObra(id) {
  if (!S.pagos || !S.pagos.hay) return "";
  const o = (S.datos.obras || []).find((x) => x.id === id);
  const mias = S.pagos.items.filter((x) => (x.obras || []).includes(id) && !x.solo_certificado);
  if (!mias.length) {
    const e = o ? estadoObraPago(o) : null;
    return e ? `<div class="caja"><h4>Pagos en SmartGob</h4><p class="sub">${esc(e[1])}.</p></div>` : "";
  }
  const seg = { codigo: "ejecutado", confirmada: "ejecutado", por_confirmar: "revisar" };
  return `<div class="caja"><h4>Pagos en SmartGob</h4><table class="tabla"><thead><tr><th>Año</th><th>Contrato</th><th class="num">Certificado</th><th class="num">Comprometido</th><th class="num">Pagado</th><th class="num">Saldo</th><th>Estado</th></tr></thead><tbody>
    ${mias.map((x) => { const [e, g] = estadoPago(x); return `<tr><td>${x.anio}</td><td>${esc(x.contrato || "—")}</td><td class="num">${dinero(x.certificado)}</td><td class="num">${dinero(x.comprometido)}</td><td class="num">${dinero(x.pagado)}</td><td class="num">${dinero(x.por_pagar)}</td><td><span class="etiqueta e-${g}">${e}</span></td></tr>
      <tr><td></td><td colspan="6" class="sub"><span class="etiqueta e-${seg[x.union] || "pendiente"}" style="white-space:normal">${esc(x.union_texto || "")}</span> ${esc(x.union_motivo || "")}
        · Dato de SmartGob: partida ${esc(x.partida)}, certificación ${esc(x.certificacion || "—")}, compromiso ${esc(x.compromiso || "—")}${x.archivo ? `, archivo «${esc(x.archivo)}»` : ""}${x.retencion_supuesta ? ` · faltan ${dinero(x.retencion_supuesta)} que pueden ser retenciones al SRI` : ""}
        ${x.union === "por_confirmar" ? `<span class="fila-botones"><button class="boton chico primario" data-union="${esc(x.clave)}" data-resp="si" data-que="${esc(x.obra)}">Sí, es esta obra</button><button class="boton chico" data-union="${esc(x.clave)}" data-resp="no" data-que="${esc(x.obra)}">No es</button></span>` : ""}</td></tr>`; }).join("")}
    </tbody></table>${mias.some((x) => (x.obras || []).length > 1) ? '<p class="sub">Un mismo contrato puede cubrir varias obras: los montos son del contrato en esta parroquia (SmartGob no los separa por obra).</p>' : ""}</div>`;
}

/* ------------------------------------------------------------------ rutas y carga */
function rutaActual() {
  const h = location.hash.replace(/^#/, "");
  if (h.startsWith("clave=")) return { vista: "tablero" };
  const [camino, consulta] = h.split("?");
  const partes = camino.split("/").filter(Boolean).map(decodeURIComponent);
  const q = new URLSearchParams(consulta || "");
  if (partes[0] === "p") return { vista: "parroquia", par: partes[1], ficha: q.get("ficha") };
  if (partes[0] === "comparar") return { vista: "comparar", par: partes[1], fila: Number(q.get("fila")) || null };
  if (partes[0] === "alertas") return { vista: "alertas" };
  if (partes[0] === "pagos") return { vista: "pagos", par: q.get("par") };
  if (partes[0] === "sercop") return { vista: "sercop", par: q.get("par") || "", estado: q.get("estado") || "" };
  if (partes[0] === "obras") return { vista: "obras", par: q.get("par") || "", anio: q.get("anio") || "", estado: q.get("estado") || "" };
  if (partes[0] === "fi") return { vista: "fi" };
  if (partes[0] === "reparar") return { vista: "reparar" };
  if (partes[0] === "hoja") return { vista: "hoja", hoja: partes[1] };
  return { vista: "tablero" };
}
function mostrar() {
  if (!S.datos) return;
  const r = rutaActual();
  S.base = location.hash.split("?")[0];
  document.querySelectorAll(".menu a").forEach((a) => a.classList.toggle("activo",
    a.dataset.ruta === (r.vista === "parroquia" || r.vista === "hoja" ? "tablero" : r.vista)));
  if (r.vista === "parroquia") vistaParroquia(r.par);
  else if (r.vista === "comparar") vistaComparar(r.par, r.fila);
  else if (r.vista === "alertas") vistaAlertas();
  else if (r.vista === "pagos") vistaPagos(r.par);
  else if (r.vista === "sercop") vistaSercop(r);
  else if (r.vista === "obras") vistaObras(r);
  else if (r.vista === "fi") vistaFI();
  else if (r.vista === "reparar") vistaReparar();
  else if (r.vista === "hoja") vistaHoja(r.hoja);
  else vistaTablero();
  const v = $("#vista");
  v.classList.remove("vista-entra"); void v.offsetWidth; v.classList.add("vista-entra");
  v.scrollTop = 0;
  if (r.ficha) abrirFicha(r.ficha);
  actualizarVolver();
}

/* ------------------------------------------------------------------ volver (historial propio de la página) */
const PILA = JSON.parse(sessionStorage.getItem("pila") || "[]");
function guardarPila() { sessionStorage.setItem("pila", JSON.stringify(PILA.slice(-60))); }
function actualizarVolver() {
  const b = $("#b-volver"), r = rutaActual();
  const enInicio = r.vista === "tablero" && !r.ficha;
  b.hidden = enInicio && PILA.length <= 1;
  const ant = PILA.length > 1 ? PILA[PILA.length - 2] : "#/";
  b.title = "Volver a: " + nombreRuta(ant);
}
function nombreRuta(h) {
  const [c, q] = h.replace(/^#/, "").split("?"), p = c.split("/").filter(Boolean).map(decodeURIComponent);
  if (p[0] === "p") return (q && q.includes("ficha=") ? "la ficha de la obra (" : "la parroquia ") + (p[1] || "") + (q && q.includes("ficha=") ? ")" : "");
  if (p[0] === "comparar") return "Programa y Excel" + (p[1] ? " · " + p[1] : "");
  if (p[0] === "alertas") return "Alertas";
  if (p[0] === "pagos") return "Pagos";
  if (p[0] === "sercop") return "SERCOP";
  if (p[0] === "obras") return "Obras";
  if (p[0] === "fi") return "Obras del FI";
  if (p[0] === "reparar") return "Reparar Excel";
  if (p[0] === "hoja") return "la hoja " + (p[1] || "");
  return "el tablero";
}
$("#b-volver").onclick = () => {
  if (PILA.length > 1) history.back();
  else { location.hash = "#/"; }
};
window.addEventListener("hashchange", () => {
  const h = location.hash || "#/";
  if (PILA.length >= 2 && PILA[PILA.length - 2] === h) PILA.pop();
  else if (PILA[PILA.length - 1] !== h) PILA.push(h);
  guardarPila();
  const r = rutaActual(), base = h.split("?")[0];
  if (r.vista === "parroquia" && base === S.base && S.datos) {   // solo se abrió o cerró la ficha: no se redibuja
    if (r.ficha) abrirFicha(r.ficha); else cerrarFicha();
    actualizarVolver();
    return;
  }
  cerrarFicha(); mostrar();
});

async function cargar() {
  try {
    const e = await api("/api/estado");
    const cambiaronAyudas = tomarPreferencias(e.preferencias);
    if (cambiaronAyudas && S.datos && e.version === S.version) mostrar();
    if (!e.cargado) {
      $("#vista").innerHTML = '<div class="vacio"><h2>Todavía no hay datos</h2><p>En la ventana de Matriz PP elija la matriz de parroquias (recuadro 1) y pulse «Ver mi tablero».<br>Esta página se actualiza sola.</p></div>';
    } else if (e.version !== S.version) {
      S.datos = await api("/api/datos"); S.version = e.version; S.hojas = {};
      $("#archivo").textContent = S.datos.archivo;
      const n = S.datos.hallazgos.length + S.datos.no_en_matriz.filter((x) => x.pista).length;
      $("#n-alertas").textContent = n ? String(n) : "";
      mostrar();
    }
    if (e.cargado && e.pagos !== S.pagosFirma) {
      const primera = S.pagosFirma === undefined;
      S.pagosFirma = e.pagos; S.pagos = null;
      cargarPagos().then(() => { if (rutaActual().vista === "pagos" && !primera) mostrar(); else pintarPagosChicos(); }).catch(() => {});
    }
  } catch (err) {
    if (!S.datos) $("#vista").innerHTML = `<div class="vacio"><h2>No hay conexión con el programa</h2><p>Abra Matriz PP y pulse «Ver mi tablero»: esta página se abre sola.<br>Si cerró el programa, esta página ya no se actualiza.</p></div>`;
    else aviso("Se perdió la conexión con el programa: ¿lo cerró? Vuelva a abrirlo y pulse «Abrir mi tablero».", 6000);
  }
}
$("#b-exportar").onclick = async () => {
  const b = $("#b-exportar"); b.disabled = true; b.textContent = "Exportando...";
  try { const r = await api("/api/exportar", { method: "POST" }); aviso(`Listo: ${r.rutas.length} Excel guardados en «Exportados» (se abrió la carpeta).`, 6000); }
  catch (e) { aviso("No se pudo exportar: " + e.message, 6000); }
  finally { b.disabled = false; b.textContent = "Exportar Excel"; }
};
if (location.hash.startsWith("#clave=")) history.replaceState(null, "", "#" + (IR ? decodeURIComponent(IR) : "/"));
if (PILA[PILA.length - 1] !== (location.hash || "#/")) { PILA.push(location.hash || "#/"); guardarPila(); }
cargar();
setInterval(cargar, 3000);
