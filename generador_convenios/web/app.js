"use strict";
// Pantalla de revisión: DTC a la izquierda, convenio editable a la derecha.
// Todo se guarda solo (borrador en la carpeta datos) cada vez que se cambia algo.

const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => Array.from(r.querySelectorAll(s));
const esc = (t) => String(t ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));

let D = null;          // datos del convenio que se está revisando
let ORIG = null;       // lo que se leyó del DTC (para marcar lo corregido)
let T = {};            // textos calculados por el programa
let INFORMES = [];
let actual = "";
let aceptadas = new Set();
let pedido = 0;
let espera = null;

// ------------------------------------------------------------------ servidor
async function api(ruta, datos, cuerpoCrudo) {
  const op = datos === undefined && !cuerpoCrudo ? { method: "GET" } : {
    method: "POST",
    headers: cuerpoCrudo ? { "Content-Type": "application/octet-stream" } : { "Content-Type": "application/json" },
    body: cuerpoCrudo || JSON.stringify(datos),
  };
  const r = await fetch("/api/" + ruta, op);
  const j = await r.json().catch(() => ({ error: "Respuesta inválida del programa." }));
  if (r.status === 423) { mostrarBloqueo(); throw new Error("bloqueado"); }
  if (!r.ok || j.error) throw new Error(j.error || "Error " + r.status);
  return j;
}

function aviso(texto, error = false) {
  const a = $("#aviso");
  a.textContent = texto;
  a.className = "aviso" + (error ? " error" : "");
  a.hidden = false;
  clearTimeout(aviso.t);
  aviso.t = setTimeout(() => (a.hidden = true), error ? 7000 : 3500);
}

function velo(html) {
  $("#caja").innerHTML = html;
  $("#velo").hidden = false;
}
function cerrarVelo() { $("#velo").hidden = true; }

// ------------------------------------------------------------------ rutas dentro de D ("representante.nombre")
function leer(obj, ruta) {
  return ruta.split(".").reduce((o, k) => (o == null ? undefined : o[k]), obj);
}
function escribir(obj, ruta, valor) {
  const p = ruta.split(".");
  let o = obj;
  for (let i = 0; i < p.length - 1; i++) o = o[p[i]];
  o[p[p.length - 1]] = valor;
}

function num(t) {
  let s = String(t ?? "").replace(/[^\d,.\-]/g, "");
  if (!s) return null;
  if (s.includes(",") && s.includes(".")) {
    s = s.lastIndexOf(",") > s.lastIndexOf(".") ? s.replace(/\./g, "").replace(",", ".") : s.replace(/,/g, "");
  } else if (s.includes(",")) {
    s = (s.match(/,/g).length > 1) ? s.replace(/,/g, "") : s.replace(",", ".");
  } else if ((s.match(/\./g) || []).length > 1 || /^-?[1-9]\d{0,2}(\.\d{3})+$/.test(s)) {
    s = s.replace(/\./g, "");
  }
  const v = Number(s);
  return Number.isFinite(v) ? v : null;
}
function fmt(v, dec = 2) {
  if (v == null) return "";
  return v.toLocaleString("es-EC", { minimumFractionDigits: dec, maximumFractionDigits: dec }).replace(/ /g, ".");
}
function normal(t) {
  return String(t || "").normalize("NFD").replace(/[̀-ͯ]/g, "").toUpperCase().replace(/[^A-Z0-9]+/g, " ").trim();
}

// ------------------------------------------------------------------ lote
async function cargarLote() {
  const l = await api("lote");
  const m = $("#estadoMatriz");
  m.className = "matriz " + (l.matriz.cargada ? "ok" : "falta");
  m.textContent = l.matriz.cargada ? `Matriz de actas cargada (${l.matriz.filas} calles)`
    : "Falta la MATRIZ DE ACTAS COMPROMISO (.xlsx): cárguela para traer representante y parroquia.";
  const ul = $("#listaLote");
  ul.innerHTML = l.dtcs.map((d) => `<li data-a="${esc(d.archivo)}" class="${d.archivo === actual ? "activo" : ""}">
      ${esc(d.archivo.replace(/\.docx$/i, ""))}<br>
      <span class="chip ${d.estado === "generado" ? "generado" : d.estado === "nuevo" ? "nuevo" : "revision"}">${esc(d.estado)}${d.version ? " (v" + esc(d.version) + ")" : ""}</span>
      ${d.estado === "generado" && !d.al_dia ? `<button class="rehacer" title="Vuelve a generar este convenio con las mejoras de la versión ${esc(l.version)}, con lo que ya se revisó y corrigió. El archivo anterior queda guardado en 'versiones anteriores'.">↻ Pasar a v${esc(l.version)}</button>` : ""}
      <button class="quitar" title="Quitar de la lista">✕</button></li>`).join("")
    || `<li class="tenue">Todavía no hay DTC cargados.</li>`;
  const viejos = l.dtcs.filter((d) => d.estado === "generado" && !d.al_dia).length;
  const bt = $("#btnRehacerTodos");
  bt.hidden = viejos < 2;
  bt.textContent = `↻ Pasar los ${viejos} convenios a la v${l.version}`;
  $("#dondeGuardo").textContent = l.carpeta;
  const w = l.words;
  CARPETA_WORDS = w.carpeta;
  const n = w.por_ordenar.length;
  if (w.repetidos && w.repetidos.length) {
    aviso(`Había convenios repetidos: quedó solo el más reciente de cada uno. Los otros (${w.repetidos.length}) pasaron a "versiones anteriores".`);
  }
  $("#wordsEstado").innerHTML = (w.total ? `${w.total} en la carpeta. ` : "") + (n
    ? `<b>${n} por ordenar</b> con esta versión.`
    : w.total ? "Todos ordenados con esta versión." : "")
    + ` Si tiene convenios Word hechos antes, cópielos en la carpeta de convenios: se ordenan sus hojas y, al abrir su DTC, se trae lo que ya estaba llenado.`;
  const bo = $("#btnOrdenarCarpeta");
  bo.hidden = !n;
  bo.textContent = n === 1 ? "Ordenar las hojas del Word" : `Ordenar las hojas de los ${n} Word`;
  INFORMES = l.informes;
  return l;
}

$("#listaLote").addEventListener("click", async (e) => {
  const li = e.target.closest("li[data-a]");
  if (!li) return;
  if (e.target.classList.contains("rehacer")) {
    velo(`<h2>Generando de nuevo…</h2><p>${esc(li.dataset.a)}</p><p class="tenue">Con lo que ya se revisó, con las mejoras de esta versión.</p>`);
    try {
      const r = await api("rehacer", { archivo: li.dataset.a });
      velo(`<h2>Convenio actualizado</h2><p>${esc(r.nombre)}</p>${textoPaginas(r.paginas)}
        ${r.anterior ? `<p class="tenue">El de antes quedó guardado en la carpeta "versiones anteriores".</p>` : ""}
        <div class="pie"><button class="boton claro" id="vAbrir">Abrir el convenio</button><button class="boton" id="vListo">Listo</button></div>`);
      $("#vAbrir").onclick = () => { api("abrir_archivo", { ruta: r.ruta }).catch((x) => aviso(x.message, true)); cerrarVelo(); };
      $("#vListo").onclick = cerrarVelo;
    } catch (err) { cerrarVelo(); aviso(err.message, true); }
    cargarLote();
    return;
  }
  if (e.target.classList.contains("quitar")) {
    if (confirm("¿Quitar " + li.dataset.a + " de la lista? (no borra convenios ya generados)")) {
      await api("quitar", { archivo: li.dataset.a });
      if (actual === li.dataset.a) location.reload();
      cargarLote();
    }
    return;
  }
  abrirDtc(li.dataset.a);
});

$("#btnRehacerTodos").addEventListener("click", async () => {
  velo(`<h2>Generando de nuevo todos los convenios…</h2><p class="tenue">Con lo que ya se revisó en cada uno, con las mejoras de esta versión. Puede tardar un poco (se acomodan las hojas de cada uno).</p>`);
  try {
    const r = await api("rehacer_todos", {});
    velo(`<h2>Listo</h2><p>${r.hechos.length} convenios actualizados.</p>
      ${r.problemas.length ? `<p><b>Para revisar a mano:</b></p><ul>${r.problemas.map((x) => `<li>${esc(x)}</li>`).join("")}</ul>` : ""}
      <p class="tenue">Los de antes quedaron en la carpeta "versiones anteriores".</p>
      <div class="pie"><button class="boton" id="vListo">Listo</button></div>`);
    $("#vListo").onclick = cerrarVelo;
  } catch (err) { cerrarVelo(); aviso(err.message, true); }
  cargarLote();
});

let CARPETA_WORDS = "";
$("#btnAbrirCarpeta").addEventListener("click", () => api("abrir_archivo", { ruta: CARPETA_WORDS }).catch((x) => aviso(x.message, true)));
$("#btnOrdenarCarpeta").addEventListener("click", async () => {
  velo(`<h2>Ordenando las hojas de los convenios…</h2><p class="tenue">Sin cambiar el texto: firmas en hoja propia, bloques y tablas sin partirse y final en página impar (con Word). Puede tardar un poco con cada uno.</p>`);
  try {
    const r = await api("ordenar_carpeta", {});
    mostrarOrdenados(r.hechos, r.problemas, r.carpeta, "Los de antes quedaron en la carpeta \"versiones anteriores\".");
  } catch (err) { cerrarVelo(); if (err.message !== "bloqueado") aviso(err.message, true); }
  cargarLote();
});

function mostrarOrdenados(hechos, problemas, carpeta, nota) {
  velo(`<h2>Listo</h2>
    ${hechos.map((r) => `<p><b>${esc(r.nombre)}</b></p>${textoPaginas(r.paginas)}`).join("")}
    ${problemas.length ? `<p><b>No se pudieron ordenar:</b></p><ul>${problemas.map((x) => `<li>${esc(x)}</li>`).join("")}</ul>` : ""}
    ${hechos.length ? `<p class="tenue">Quedaron en: ${esc(carpeta)}. ${esc(nota)}</p>` : ""}
    <div class="pie">${hechos.length ? `<button class="boton claro" id="vCarpeta">Abrir la carpeta</button>` : ""}
    <button class="boton" id="vListo">Listo</button></div>`);
  if (hechos.length) $("#vCarpeta").onclick = () => api("abrir_archivo", { ruta: carpeta }).catch((x) => aviso(x.message, true));
  $("#vListo").onclick = cerrarVelo;
}

$("#wordsHechos").addEventListener("change", async (e) => {
  const archivos = Array.from(e.target.files);
  e.target.value = "";
  if (!archivos.length) return;
  const hechos = [], problemas = [];
  let carpeta = "";
  for (const [i, f] of archivos.entries()) {
    velo(`<h2>Ordenando las hojas… (${i + 1} de ${archivos.length})</h2><p>${esc(f.name)}</p>
      <p class="tenue">Sin cambiar el texto: firmas en hoja propia, bloques y tablas sin partirse y final en página impar (con Word).</p>`);
    try {
      const r = await api("ordenar?nombre=" + encodeURIComponent(f.name), undefined, await f.arrayBuffer());
      hechos.push(r);
      carpeta = r.carpeta;
    } catch (err) {
      if (err.message === "bloqueado") return;
      problemas.push(err.message);
    }
  }
  mostrarOrdenados(hechos, problemas, carpeta, "Los Word que eligió no se tocaron.");
  cargarLote();
});

async function subir(archivos) {
  for (const f of archivos) {
    try {
      aviso("Cargando " + f.name + "…");
      await api("subir?nombre=" + encodeURIComponent(f.name), undefined, await f.arrayBuffer());
    } catch (e) { aviso(e.message, true); }
  }
  await cargarLote();
  aviso("Archivos cargados.");
}
$("#archivos").addEventListener("change", (e) => { subir(Array.from(e.target.files)); e.target.value = ""; });
window.addEventListener("dragover", (e) => { e.preventDefault(); document.body.classList.add("arrastrando"); });
window.addEventListener("dragleave", (e) => { if (!e.relatedTarget) document.body.classList.remove("arrastrando"); });
window.addEventListener("drop", (e) => {
  e.preventDefault();
  document.body.classList.remove("arrastrando");
  if (e.dataTransfer.files.length) subir(Array.from(e.dataTransfer.files));
});

// ------------------------------------------------------------------ abrir un DTC
async function abrirDtc(nombre, rehacer = false) {
  velo(`<div class="cargando"><div class="giro"></div><div><b>Leyendo ${esc(nombre)}…</b><br>
    <span class="tenue">Si la tabla de frentistas es una imagen, leerla toma hasta un minuto.</span></div></div>`);
  try {
    const r = await api("abrir", { archivo: nombre, rehacer });
    actual = nombre;
    D = r.datos; T = r.textos; INFORMES = r.informes;
    ORIG = D._original || JSON.parse(JSON.stringify(D));
    aceptadas = new Set(D._aceptadas || []);
    $("#dtc").innerHTML = r.dtc_html;
    $("#nombreDtc").textContent = nombre;
    $("#bienvenida").hidden = true;
    for (const id of ["#panelDtc", "#separador", "#panelConv", "#revision"]) $(id).hidden = false;
    $("#trabajo").classList.remove("vacio");
    $("#leiTodo").checked = false;
    pintarTodo();
    cargarLote();
    cerrarVelo();
    $("#conv").scrollTop = 0; $("#dtc").scrollTop = 0;
  } catch (e) {
    cerrarVelo();
    if (e.message !== "bloqueado") aviso(e.message, true);
  }
}

// ------------------------------------------------------------------ campos
function campo(ruta, op = {}) {
  const v = leer(D, ruta) ?? "";
  const attrs = `data-k="${ruta}" data-c="${op.c || ruta}"${op.fuente ? ` data-fuente="${esc(op.fuente)}"` : ""}`;
  if (op.area) return `<textarea class="f" ${attrs} rows="${op.filas || 3}">${esc(v)}</textarea>`;
  if (op.opciones) {
    return `<select class="f" ${attrs}>${op.opciones.map(([val, t]) =>
      `<option value="${esc(val)}"${val === v ? " selected" : ""}>${esc(t)}</option>`).join("")}</select>`;
  }
  return `<input class="f" ${attrs} type="${op.tipo || "text"}" value="${esc(v)}"${op.tam ? ` size="${op.tam}"` : ""}${op.lista ? ` list="${op.lista}"` : ""}>`;
}
function etiqueta(texto, html, ancho) {
  return `<label${ancho ? ' class="ancho"' : ""}>${texto}${html}</label>`;
}
function fijo(texto) { return `<div class="fijo">${texto}</div>`; }
function calc(id, etq) { return `<div class="calc"><span class="etq">${etq}</span><span id="${id}"></span></div>`; }

function pintarTodo() {
  const fr = D.frentistas || {};
  const cand = (D.candidatos_matriz || []);
  const parroquias = [...new Set(cand.map((c) => c.parroquia).filter(Boolean).concat(["LA DOLOROSA DEL PRIORATO", "SAGRARIO", "SAN FRANCISCO", "CARANQUI", "GUAYAQUIL DE ALPACHACA", "ALPACHACA", "SAN ANTONIO"]))];
  const n = (D.antecedentes || []).length;
  let h = "";
  h += `<datalist id="lsParroquias">${parroquias.map((p) => `<option value="${esc(p)}">`).join("")}</datalist>`;
  h += `<p class="centro"><b>CONVENIO NRO.</b> ${campo("numero", { tam: 5 })} <b>-DPCYG-</b> ${campo("anio", { tam: 4 })}</p>`;
  h += calc("tTitulo", "Título (se arma solo con la vía, los barrios y la parroquia)");
  h += `<div class="linea">${etiqueta("Vía (como en el DTC)", campo("via"), true)}
        ${etiqueta("Artículo", campo("articulo_via", { opciones: [["DE LA", "DE LA"], ["DEL", "DEL"]] }))}</div>`;
  h += `<div class="linea">${etiqueta("Barrios (separe con comas e “Y” antes del último)", campo("barrios"), true)}
        ${etiqueta("Parroquia", campo("parroquia", { lista: "lsParroquias" }), true)}</div>`;
  h += `<div class="linea">${etiqueta("Vía en minúsculas (para la comparecencia)", campo("via_titulo"), true)}</div>`;

  h += `<h3>COMPARECIENTES</h3>`;
  h += `<div class="linea">${etiqueta("Fecha de suscripción", campo("fecha", { tipo: "date" }))}
        ${etiqueta("Trato", campo("representante.tratamiento", { opciones: [["señor", "el señor"], ["señora", "la señora"]] }))}
        ${etiqueta("Representante (de la matriz de actas)", campo("representante.nombre"), true)}</div>`;
  if (cand.length) {
    h += `<div class="linea"><label class="ancho">Otras filas parecidas de la matriz
      <select class="f" id="selCand"><option value="">— elegir para cambiar el representante y la parroquia —</option>
      ${cand.map((c, i) => `<option value="${i}">${esc(c.calle)} → ${esc(c.representante)} (${esc(c.parroquia)})${c.numero ? " · fila " + esc(c.numero) : ""}</option>`).join("")}
      </select></label></div>`;
  } else {
    h += `<p class="nota rojo">Sin matriz de actas: escriba el representante a mano o cargue la matriz.</p>`;
  }
  h += calc("tComp", "Párrafo de comparecencia");

  h += `<h3>PRIMERA.- ANTECEDENTES</h3>`;
  h += fijo("1.1. (texto fijo del modelo: base legal)");
  (D.antecedentes || []).forEach((a, i) => {
    h += `<div class="ant"><b>1.${i + 2}.</b>${campo("antecedentes." + i, { area: true, filas: 3, c: "antecedentes", fuente: (ORIG.antecedentes || [])[i] || a })}
      <span class="mini-acc"><button class="boton claro chico" data-acc="antMas" data-i="${i}" title="Agregar un antecedente debajo">＋</button>
      <button class="boton claro chico" data-acc="antMenos" data-i="${i}" title="Quitar este antecedente">✕</button></span></div>`;
  });
  if (!n) h += `<button class="boton claro chico" data-acc="antMas" data-i="-1">＋ Agregar antecedente</button>`;
  h += `<p class="nota">Tabla de frentistas que va en el convenio${fr.n_frentistas ? ` (el DTC dice Nº FRENTISTAS = ${esc(fr.n_frentistas)})` : ""}.
    ${fr.origen === "ocr" ? "Se leyó de una imagen: compare cada fila con su recorte (arriba de la fila)." : fr.origen === "emf" ? "Se leyó exacta de la tabla de Excel pegada en el DTC." : ""}</p>`;
  (fr.titulo || []).forEach((t, i) => {
    h += `<div class="linea">${etiqueta(i ? "" : "Títulos de la tabla de frentistas (revise la ortografía si vinieron de imagen)", campo("frentistas.titulo." + i, { c: "frentistas" }), true)}</div>`;
  });
  h += `<div class="linea">${etiqueta("Nº FRENTISTAS", campo("frentistas.n_frentistas", { c: "frentistas", tam: 5 }))}</div>`;
  h += tablaFrentistas();
  h += `<div class="linea">${etiqueta("TOTAL ADOQUINES", campo("totales.adoquines", { c: "cantidades.adoquines", tam: 10 }))}
        ${etiqueta("TOTAL BORDILLOS", campo("totales.bordillos", { c: "cantidades.bordillos", tam: 10 }))}</div>`;
  h += `<p><b>1.${n + 2}.</b> … mediante Memorando Nro. ${campo("memorando_viabilidad", { tam: 26 })} … Informe Técnico de Viabilidad …</p>`;
  h += `<div class="linea"><label class="ancho">Informe de viabilidad usado
      <select class="f" id="selInforme"><option value="">(ninguno: objetivo armado por el programa)</option>
      ${INFORMES.map((i) => `<option${i === D.archivo_informe ? " selected" : ""}>${esc(i)}</option>`).join("")}</select></label></div>`;
  h += `<p class="nota">Objetivo general (se cita del informe de viabilidad):</p>${campo("objetivo_general", { area: true, filas: 3 })}`;
  h += `<p><b>1.${n + 3}.</b></p>${campo("contraparte", { area: true, filas: 3, fuente: ORIG.contraparte })}`;
  h += calc("tContra", "Así queda en el convenio");

  h += `<h3>SEGUNDA.- OBJETO</h3>${campo("objeto", { area: true, filas: 4, fuente: ORIG.objeto })}`;
  h += calc("tObjeto", "Así queda en el convenio");
  h += `<h3>TERCERA.- VALOR</h3>` + calc("tValor", "Se calcula con las dos tablas de presupuesto");

  h += `<h3>CUARTA.- COMPROMISOS · 4.1 Del GAD Municipal</h3>` + calc("tGad", "Párrafo");
  h += tablaPresupuesto("gad");
  h += vinetas("gad");
  h += `<h3>4.2 De los beneficiarios</h3>` + calc("tBen", "Párrafo");
  h += tablaPresupuesto("beneficiarios");
  h += vinetas("beneficiarios");

  h += `<h3>PLAZO</h3>${campo("plazo", { area: true, filas: 3, fuente: ORIG.plazo })}`;
  h += `<h3>ADMINISTRADOR DEL CONVENIO</h3>${campo("administrador", { area: true, filas: 3, fuente: ORIG.administrador })}`;
  h += fijo("Cláusulas de terminación, controversias, etc.: texto fijo del modelo.");
  h += `<h3>DOMICILIO Y FIRMAS (datos del representante)</h3>`;
  h += `<div class="linea">${etiqueta("Cédula", campo("representante.cedula", { tam: 12 }))}
        ${etiqueta("Teléfono", campo("representante.telefono", { tam: 12 }))}
        ${etiqueta("Correo", campo("representante.correo"), true)}</div>`;
  h += `<div class="linea">${etiqueta("Calle (domicilio)", campo("representante.calle"), true)}</div>`;
  h += `<p class="nota">Elaborado, revisado y aprobado: se toman de Configuración.</p>`;
  $("#conv").innerHTML = h;
  marcar();
}

// ------------------------------------------------------------------ tabla de frentistas
function tablaFrentistas() {
  const fr = D.frentistas || {};
  const enc = fr.encabezados || [];
  if (!enc.length) {
    return `<p class="nota rojo">No se pudo leer la tabla de frentistas. Escriba los encabezados y filas a mano o
      vuelva a leer el DTC.</p><button class="boton claro chico" data-acc="frEnc">Crear tabla con columnas estándar</button>`;
  }
  const ncol = enc.length + 1;
  let h = `<div class="marco-fr" data-c="frentistas"><table class="ed fr"><thead><tr>${enc.map((e) => `<th>${esc(e)}</th>`).join("")}<th></th></tr></thead><tbody>`;
  (fr.filas || []).forEach((f, i) => {
    if (f.recorte) h += `<tr class="recorte"><td colspan="${ncol}"><img src="data:image/png;base64,${f.recorte}" alt="fila ${i + 1} en el DTC"></td></tr>`;
    if (f.tipo === "seccion") {
      h += `<tr class="seccion" data-i="${i}"><td colspan="${enc.length}"><input data-fr="${i}" data-j="0" value="${esc(f.celdas[0])}"></td>
        <td class="acc"><button data-acc="frMas" data-i="${i}" title="Agregar fila debajo">＋</button><button data-acc="frMenos" data-i="${i}" title="Quitar fila">✕</button></td></tr>`;
    } else {
      h += `<tr data-i="${i}">${enc.map((e, j) => `<td class="${(f.dudosas || []).includes(j) ? "dudosa" : ""} ${/FRENTE|AREA|BORD|ADOQ/.test(e) ? "num" : ""}">
        <input data-fr="${i}" data-j="${j}" size="${Math.max(4, String(f.celdas[j] ?? "").length + 1)}" value="${esc(f.celdas[j] ?? "")}"></td>`).join("")}
        <td class="acc"><button data-acc="frMas" data-i="${i}" title="Agregar fila debajo">＋</button><button data-acc="frMenos" data-i="${i}" title="Quitar fila">✕</button></td></tr>`;
    }
  });
  h += `</tbody><tfoot><tr><td colspan="${ncol}" id="sumasFr"></td></tr></tfoot></table></div>`;
  h += `<button class="boton claro chico" data-acc="frSeccion">＋ Agregar fila de sector (título)</button>`;
  return h;
}
function sumasFr() {
  const fr = D.frentistas || {};
  const enc = fr.encabezados || [];
  const ib = enc.indexOf("BORDILLOS"), ia = enc.indexOf("ADOQUINES");
  let n = 0, sb = 0, sa = 0;
  for (const f of fr.filas || []) {
    if (f.tipo !== "predio") continue;
    n++;
    if (ib >= 0) sb += num(f.celdas[ib]) || 0;
    if (ia >= 0) sa += num(f.celdas[ia]) || 0;
  }
  const el = $("#sumasFr");
  if (el) el.innerHTML = `<span class="sumas">${n} predios · suma bordillos ${fmt(sb, 0)} · suma adoquines ${fmt(sa, 0)}
    ${fr.totales_imagen && Object.keys(fr.totales_imagen).length ? ` · total al pie del DTC: bordillos ${esc(fr.totales_imagen.bordillos || "—")}, adoquines ${esc(fr.totales_imagen.adoquines || "—")}` : ""}</span>`;
}

// ------------------------------------------------------------------ presupuesto
const COLS = [["item", "Ítem", 5], ["descripcion", "Descripción", 0], ["unidad", "Unidad", 5], ["cantidad", "Cantidad", 9], ["p_unitario", "P. unitario", 9], ["p_total", "P. total", 10]];
function tablaPresupuesto(parte) {
  const p = D[parte];
  let h = `<p class="nota">${esc(p.titulo || "Presupuesto")} (copiada del DTC; puede corregir valores)</p>
    <table class="ed presu" data-parte="${parte}" data-tabla-dtc="${p.tabla_indice_dtc ?? ""}"><thead><tr>${COLS.map((c) => `<th>${c[1]}</th>`).join("")}<th></th></tr></thead><tbody>`;
  (p.rubros || []).forEach((r, i) => {
    h += `<tr data-c="${parte}.rubro.${esc(r.item)}">${COLS.map(([k]) => `<td class="${["cantidad", "p_unitario", "p_total"].includes(k) ? "num" : ""}" data-col="${k}">
      <input data-presu="${parte}" data-i="${i}" data-col="${k}" value="${esc(r[k])}"></td>`).join("")}
      <td class="acc"><button data-acc="ruMas" data-parte="${parte}" data-i="${i}" title="Agregar rubro debajo">＋</button><button data-acc="ruMenos" data-parte="${parte}" data-i="${i}" title="Quitar rubro">✕</button></td></tr>`;
  });
  h += `</tbody><tfoot><tr><td colspan="5" style="text-align:right">SUBTOTAL</td><td class="num" id="sub_${parte}" data-c="${parte}.subtotal"></td><td></td></tr></tfoot></table>`;
  return h;
}
function vinetas(parte) {
  const v = D[parte].vinetas || [];
  let h = `<p class="nota">Viñetas debajo de la tabla:</p>`;
  v.forEach((t, i) => {
    h += `<div class="ant"><b>•</b>${campo(parte + ".vinetas." + i, { area: true, filas: 2, fuente: ((ORIG[parte] || {}).vinetas || [])[i] || t })}
      <span class="mini-acc"><button class="boton claro chico" data-acc="viMenos" data-parte="${parte}" data-i="${i}" title="Quitar viñeta">✕</button></span></div>`;
  });
  h += `<button class="boton claro chico" data-acc="viMas" data-parte="${parte}">＋ Agregar viñeta</button>`;
  return h;
}

// ------------------------------------------------------------------ colores, textos y lista de observaciones
function obsDe(c) {
  return (D.observaciones || []).filter((o) => o.campo === c);
}
function marcar() {
  for (const el of $$("#conv [data-k]")) {
    const ruta = el.dataset.k;
    const v = leer(D, ruta) ?? "", o = leer(ORIG, ruta);
    const obs = obsDe(el.dataset.c).concat(el.dataset.c !== ruta ? obsDe(ruta) : []);
    el.classList.remove("editado", "amarillo", "rojo", "vacio");
    if (obs.some((x) => x.nivel === "rojo" && !aceptadas.has(x.mensaje))) el.classList.add("rojo");
    else if (obs.some((x) => x.nivel === "amarillo")) el.classList.add("amarillo");
    else if (o !== undefined && String(v) !== String(o ?? "")) el.classList.add("editado");
    else if (String(v).trim() === "") el.classList.add("vacio");
  }
  for (const tr of $$("#conv table.presu tbody tr")) {
    const o = obsDe(tr.dataset.c);
    const td = $('td[data-col="p_total"]', tr);
    td.classList.toggle("calcmal", o.some((x) => x.nivel === "rojo"));
    td.classList.toggle("leve", o.some((x) => x.nivel === "amarillo"));
  }
  const m = T.montos || {};
  for (const parte of ["gad", "beneficiarios"]) {
    const s = $("#sub_" + parte);
    if (s) s.textContent = m[parte] || "";
  }
  const put = (id, t) => { const e = $("#" + id); if (e) e.textContent = t || ""; };
  put("tTitulo", T.titulo); put("tComp", T.comparecencia); put("tContra", T.contraparte); put("tObjeto", T.objeto);
  put("tValor", T.valor); put("tGad", T.gad); put("tBen", T.beneficiarios);
  sumasFr();
  for (const tr of $$("#conv table.fr tbody tr[data-i]")) {
    const f = D.frentistas.filas[+tr.dataset.i];
    $$("td", tr).forEach((td, j) => td.classList.toggle("dudosa", !!f && (f.dudosas || []).includes(j)));
  }
  listaObservaciones();
}

const ACEPTABLE = /^(gad|beneficiarios|cantidades|frentistas|lectura)/;
function listaObservaciones() {
  const obs = D.observaciones || [];
  const rojas = obs.filter((o) => o.nivel === "rojo");
  const pend = rojas.filter((o) => !aceptadas.has(o.mensaje));
  $("#cuenta").innerHTML = pend.length ? `<b style="color:var(--rojo)">${pend.length} por resolver</b> · ${obs.length - rojas.length} para mirar`
    : `<b style="color:var(--auto)">Nada en rojo</b> · ${obs.length - rojas.length} para mirar`;
  const orden = obs.map((o, i) => [o, i]).sort((a, b) => (a[0].nivel === b[0].nivel ? a[1] - b[1] : a[0].nivel === "rojo" ? -1 : 1));
  $("#observaciones").innerHTML = orden.map(([o, i]) => `<li class="${o.nivel}${aceptadas.has(o.mensaje) ? " aceptada" : ""}" data-i="${i}">
      ${esc(o.mensaje)}
      ${o.sugerido && /rubro/.test(o.campo) ? `<div><button class="boton claro chico usar" data-i="${i}">Usar ${esc(o.sugerido)}</button></div>` : ""}
      ${o.nivel === "rojo" && ACEPTABLE.test(o.campo) ? `<label><input type="checkbox" data-acepta="${i}"${aceptadas.has(o.mensaje) ? " checked" : ""}> Lo revisé: se deja como está</label>` : ""}
    </li>`).join("") || `<li class="tenue">Sin observaciones.</li>`;
  puerta();
}

function puerta() {
  const pend = (D.observaciones || []).filter((o) => o.nivel === "rojo" && !aceptadas.has(o.mensaje));
  const nombre = $("#revisor").value.trim();
  let motivo = "";
  if (pend.length) motivo = `Resuelva lo que está en rojo (${pend.length}).`;
  else if (!$("#leiTodo").checked) motivo = "Marque que leyó el convenio completo.";
  else if (!nombre) motivo = "Escriba su nombre.";
  $("#btnGenerar").disabled = !!motivo;
  $("#motivo").textContent = motivo;
}
$("#leiTodo").addEventListener("change", puerta);
$("#revisor").addEventListener("input", () => { try { localStorage.setItem("revisor", $("#revisor").value); } catch (e) { /* sin almacenamiento */ } puerta(); });
try { $("#revisor").value = localStorage.getItem("revisor") || ""; } catch (e) { /* sin almacenamiento */ }

$("#observaciones").addEventListener("click", (e) => {
  const li = e.target.closest("li[data-i]");
  if (!li) return;
  const o = D.observaciones[+li.dataset.i];
  if (e.target.dataset.acepta !== undefined) {
    e.target.checked ? aceptadas.add(o.mensaje) : aceptadas.delete(o.mensaje);
    D._aceptadas = [...aceptadas];
    marcar();
    programarRevision();
    return;
  }
  if (e.target.classList.contains("usar")) {
    const k = o.campo.indexOf(".rubro.");
    const parte = o.campo.slice(0, k), item = o.campo.slice(k + 7);
    const r = (D[parte]?.rubros || []).find((x) => x.item === item);
    if (r) { r.p_total = o.sugerido; pintarTodo(); programarRevision(); }
    return;
  }
  if (e.target.tagName === "LABEL" || e.target.tagName === "INPUT") return;
  irACampo(o.campo);
});

function irACampo(c) {
  let el = $(`#conv [data-c="${CSS.escape(c)}"]`) || $(`#conv [data-k="${CSS.escape(c)}"]`);
  if (!el && /^(frentistas|lectura)/.test(c)) el = $("#conv .marco-fr") || $("#conv [data-acc=frEnc]");
  if (!el) el = $(`#conv [data-c^="${CSS.escape(c.split(".")[0])}"]`);
  if (!el) return;
  el.scrollIntoView({ behavior: "smooth", block: "center" });
  const foco = el.matches("input,textarea,select") ? el : $("input,textarea", el);
  if (foco) setTimeout(() => foco.focus({ preventScroll: true }), 350);
  irADtc(el);
}

// ------------------------------------------------------------------ enlazar con el DTC
function resaltar(el) {
  $$("#dtc .resaltado").forEach((x) => x.classList.remove("resaltado"));
  if (!el) return;
  el.classList.add("resaltado");
  el.scrollIntoView({ behavior: "smooth", block: "center" });
}
// Dónde suele estar en el DTC cada dato que hay que completar
const PISTAS = {
  numero: { nota: "El número de convenio no viene en el DTC: es el que asigna la Dirección." },
  anio: { nota: "El año va con el número de convenio (normalmente el de la fecha de suscripción)." },
  fecha: { re: [/^\d{1,2}\/\d{1,2}\/\d{4}$/], nota: "La fecha de suscripción la pone usted. En el DTC se marca su fecha: el convenio no puede ser anterior." },
  memorando_viabilidad: { re: [/viabilidad/i, /memorando/i], nota: "Suele estar en el Informe Técnico de Viabilidad o en el memorando con que llegó. Se marca en el DTC la mención más parecida." },
  barrios: { re: [/\bbarrios?\s+(?!correspondientes)[A-Za-zÁÉÍÓÚÑáéíóúñ]/i, /\bsector\b/i, /\bbarrio\b/i], nota: "Los barrios suelen nombrarse en el primer antecedente (el oficio del barrio)." },
  parroquia: { re: [/parroquia/i], nota: "La parroquia está en el título PROYECTO del DTC y en la matriz de actas." },
  "representante.nombre": { re: [/president[ae]/i, /representante/i, /\b(Sr|Sra|Ing|Lcdo|Lcda|Dr|Dra)\.\s/, /señor|señora/i, /coordinador|moradora?/i], nota: "El representante suele nombrarse en el primer antecedente (quien firma el oficio). También está en la matriz de actas." },
  "representante.cedula": { re: [/\bC\.?\s?C\.?\s?\d/, /c[ée]dula/i], nota: "La cédula del representante normalmente no viene en el DTC: está en el acta compromiso, o en la tabla de frentistas si también es frentista." },
  "representante.telefono": { re: [/tel[ée]fono|celular/i, /\b09\d{8}\b/], nota: "El teléfono normalmente no viene en el DTC: está en el oficio o en el acta compromiso." },
  "representante.correo": { re: [/@/, /correo/i], nota: "El correo normalmente no viene en el DTC: está en el oficio o en el acta compromiso." },
  "representante.calle": { re: [/^PROYECTO/i], nota: "La calle del representante: por defecto, la vía del proyecto." },
  objetivo_general: { nota: "El objetivo general se cita del Informe Técnico de Viabilidad (elíjalo en la lista de informes)." },
};

function marcarPalabras(el, re) {
  const g = new RegExp(re.source, re.flags.includes("g") ? re.flags : re.flags + "g");
  const nodos = [];
  const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
  while (w.nextNode()) nodos.push(w.currentNode);
  for (const n of nodos) {
    const t = n.nodeValue;
    g.lastIndex = 0;
    if (!g.test(t)) continue;
    g.lastIndex = 0;
    const frag = document.createDocumentFragment();
    let i = 0, m;
    while ((m = g.exec(t)) && m[0]) {
      frag.append(t.slice(i, m.index));
      const mk = document.createElement("mark");
      mk.className = "pista";
      mk.textContent = m[0];
      frag.append(mk);
      i = m.index + m[0].length;
    }
    frag.append(t.slice(i));
    n.replaceWith(frag);
  }
}
function quitarPistas() {
  for (const mk of $$("#dtc mark.pista")) mk.replaceWith(document.createTextNode(mk.textContent));
  $("#dtc").normalize();
}
function pista(c) {
  const p = PISTAS[c];
  const nota = $("#pistaDtc");
  quitarPistas();
  let hallado = null, re = null;
  for (const r of p.re || []) {
    hallado = $$("#dtc .dtc-p, #dtc .dtc-tabla").find((x) => r.test(x.textContent));
    if (hallado) { re = r; break; }
  }
  if (hallado) {
    resaltar(hallado);
    marcarPalabras(hallado, re);
  } else {
    resaltar(null);
  }
  nota.innerHTML = `<b>Dónde buscar:</b> ${esc(p.nota || "")}${p.re && !hallado ? " <i>(no aparece en este DTC)</i>" : ""}`;
  nota.hidden = false;
}

function irADtc(el) {
  if (!el) return;
  const cl = el.dataset.c || el.dataset.k;
  if (PISTAS[el.dataset.k] || PISTAS[cl]) return pista(PISTAS[el.dataset.k] ? el.dataset.k : cl);
  $("#pistaDtc").hidden = true;
  quitarPistas();
  if (el.closest(".marco-fr") || el.closest("table.fr")) {
    const img = $$("#dtc .dtc-img")[0] || $$("#dtc table").find((t) => /CLAVE CATASTRAL/i.test(t.textContent));
    return resaltar(img);
  }
  const tabla = el.closest("table.presu");
  if (tabla) return resaltar($(`#dtc table[data-tabla="${tabla.dataset.tablaDtc}"]`));
  const k = el.dataset.k || "";
  if (/^totales|^cantidades/.test(el.dataset.c || "")) {
    return resaltar($$("#dtc table").find((t) => /TOTAL ADOQUIN/i.test(normal(t.textContent))));
  }
  const fuente = el.dataset.fuente;
  if (!fuente) return;
  const objetivo = normal(fuente).slice(0, 80);
  let mejor = null, puntos = 0;
  const palabras = new Set(normal(fuente).split(" ").filter((w) => w.length > 3));
  for (const p of $$("#dtc .dtc-p")) {
    const t = normal(p.textContent);
    if (objetivo && t.includes(objetivo.slice(0, 50))) { mejor = p; break; }
    let s = 0;
    for (const w of t.split(" ")) if (palabras.has(w)) s++;
    if (s > puntos) { puntos = s; mejor = p; }
  }
  if (k) resaltar(mejor);
}
$("#conv").addEventListener("focusin", (e) => irADtc(e.target));

// ------------------------------------------------------------------ edición
$("#conv").addEventListener("input", (e) => {
  const t = e.target;
  if (t.dataset.k) escribir(D, t.dataset.k, t.value);
  else if (t.dataset.fr !== undefined) D.frentistas.filas[+t.dataset.fr].celdas[+t.dataset.j] = t.value;
  else if (t.dataset.presu) D[t.dataset.presu].rubros[+t.dataset.i][t.dataset.col] = t.value;
  else return;
  if (t.dataset.k) {
    const o = leer(ORIG, t.dataset.k);
    t.classList.toggle("editado", o !== undefined && t.value !== String(o ?? ""));
  }
  if (t.dataset.fr !== undefined) sumasFr();
  programarRevision();
});
$("#conv").addEventListener("change", async (e) => {
  if (e.target.id === "selInforme") return revisarAhora({ informe: e.target.value }, true);
  if (e.target.id === "selCand" && e.target.value !== "") {
    const c = D.candidatos_matriz[+e.target.value];
    D.representante.nombre = (c.representante || "").toUpperCase();
    if (c.parroquia) D.parroquia = c.parroquia.toUpperCase();
    pintarTodo();
    programarRevision();
  }
  if (e.target.tagName === "SELECT" && e.target.dataset.k) programarRevision();
});
$("#conv").addEventListener("click", (e) => {
  const b = e.target.closest("button[data-acc]");
  if (!b) return;
  const i = +b.dataset.i, parte = b.dataset.parte, fr = D.frentistas;
  const enc = (fr && fr.encabezados) || [];
  switch (b.dataset.acc) {
    case "antMas": D.antecedentes.splice(i + 1, 0, ""); break;
    case "antMenos": if (confirm("¿Quitar el antecedente 1." + (i + 2) + "?")) D.antecedentes.splice(i, 1); else return; break;
    case "frMas": fr.filas.splice(i + 1, 0, { tipo: "predio", celdas: enc.map(() => ""), dudosas: [], recorte: null }); break;
    case "frMenos": if (confirm("¿Quitar esta fila de la tabla de frentistas?")) fr.filas.splice(i, 1); else return; break;
    case "frSeccion": fr.filas.push({ tipo: "seccion", celdas: ["NOMBRE DEL SECTOR"].concat(enc.slice(1).map(() => "")), dudosas: [], recorte: null }); break;
    case "frEnc":
      fr.encabezados = ["CLAVE CATASTRAL", "CEDULA", "APELLIDOS", "NOMBRES", "CALLE PRINCIPAL", "PLACA DOM.", "FRENTE", "AREA", "BORDILLOS", "ADOQUINES"];
      fr.filas = [{ tipo: "predio", celdas: fr.encabezados.map(() => ""), dudosas: [], recorte: null }];
      fr.origen = fr.origen || "manual";
      break;
    case "ruMas": D[parte].rubros.splice(i + 1, 0, { item: "", descripcion: "", unidad: "", cantidad: "", p_unitario: "", p_total: "" }); break;
    case "ruMenos": if (confirm("¿Quitar este rubro?")) D[parte].rubros.splice(i, 1); else return; break;
    case "viMas": D[parte].vinetas.push(""); break;
    case "viMenos": D[parte].vinetas.splice(i, 1); break;
    default: return;
  }
  const y = $("#conv").scrollTop;
  pintarTodo();
  $("#conv").scrollTop = y;
  programarRevision();
});

function programarRevision() {
  clearTimeout(espera);
  espera = setTimeout(() => revisarAhora(), 600);
}
async function revisarAhora(extra = {}, repintar = false) {
  const n = ++pedido;
  try {
    D._aceptadas = [...aceptadas];
    const r = await api("revisar", Object.assign({ datos: D }, extra));
    if (n !== pedido) return;
    T = r.textos;
    if (repintar) { D = r.datos; pintarTodo(); return; }
    D.observaciones = r.datos.observaciones;
    (r.datos.frentistas.filas || []).forEach((f, i) => { if (D.frentistas.filas[i]) D.frentistas.filas[i].dudosas = f.dudosas; });
    marcar();
  } catch (e) { if (e.message !== "bloqueado") aviso(e.message, true); }
}

// ------------------------------------------------------------------ generar
$("#btnGenerar").addEventListener("click", async () => {
  $("#btnGenerar").disabled = true;
  velo(`<div class="cargando"><div class="giro"></div><div><b>Generando el convenio…</b><br>
    <span class="tenue">Se acomodan las hojas para que la de firmas quede en página impar y la anterior bien llena. Con Word puede tardar hasta un minuto.</span></div></div>`);
  try {
    const r = await api("generar", { datos: D, revisor: $("#revisor").value, aceptadas: [...aceptadas] });
    const lote = await cargarLote();
    const sig = (lote.dtcs.find((d) => d.archivo !== actual && d.estado !== "generado") || {}).archivo;
    velo(`<h2>Convenio generado</h2><p>${esc(r.nombre)}</p><p class="tenue">Carpeta: ${esc(r.carpeta)}</p>
      ${textoPaginas(r.paginas)}
      ${r.anterior ? `<p class="tenue">El que había antes con ese nombre quedó guardado en la carpeta "versiones anteriores".</p>` : ""}
      <p class="tenue">Ábralo en Word y dele una última lectura antes de imprimir.</p>
      <div class="pie"><button class="boton claro" id="vCerrar">Cerrar</button>
      ${sig ? `<button class="boton claro" id="vSig">Siguiente DTC</button>` : ""}
      <button class="boton" id="vAbrir">Abrir en Word</button></div>`);
    $("#vCerrar").onclick = cerrarVelo;
    $("#vAbrir").onclick = () => { api("abrir_archivo", { ruta: r.ruta }).catch((e) => aviso(e.message, true)); cerrarVelo(); };
    if (sig) $("#vSig").onclick = () => abrirDtc(sig);
  } catch (e) {
    if (e.message !== "bloqueado") { cerrarVelo(); aviso(e.message, true); }
  }
  puerta();
});

function textoPaginas(p) {
  if (!p) return "";
  if (p.aviso) return `<p class="nota rojo">${esc(p.aviso)}</p>`;
  const lleno = p.llenado ? ` La hoja antes de las firmas queda ${Math.round(p.llenado * 100)} % llena.` : "";
  const como = p.metodo === "Word" ? " (medido con Word)" : "";
  return `<p>${p.paginas} páginas${p.impar ? ", las firmas en página impar" : ""}${como}.${lleno}${p.ajuste ? " " + esc(p.ajuste) : ""}</p>`;
}

// ------------------------------------------------------------------ previsualización
$("#btnVista").addEventListener("click", async () => {
  velo(`<div class="cargando"><div class="giro"></div><div><b>Armando la vista previa…</b><br>
    <span class="tenue">Se arma el convenio igual que al generarlo (con Word, si está instalado), sin guardarlo como generado.</span></div></div>`);
  try {
    const r = await api("previsualizar", { datos: D });
    const pend = (D.observaciones || []).filter((o) => o.nivel === "rojo" && !aceptadas.has(o.mensaje)).length;
    $("#caja").classList.add("grande");
    $("#caja").innerHTML = `<div class="vista-cab"><h2>Vista previa</h2>
        ${textoPaginas(r.paginas)}
        ${pend ? `<span class="nota rojo">Todavía hay ${pend} cosas en rojo: lo que falta sale con rayas.</span>` : ""}
        <button class="boton" id="vListo">Cerrar vista previa</button></div>
      ${r.tipo === "pdf" ? `<iframe class="vista-pdf" src="${r.url}#view=FitH"></iframe>`
        : `<p class="nota">Vista aproximada (esta computadora no tiene Word: no se ven los saltos de página ni el número de páginas).</p><div class="vista-html hoja">${r.html}</div>`}`;
    $("#vListo").onclick = () => { $("#caja").classList.remove("grande"); cerrarVelo(); };
  } catch (e) {
    cerrarVelo();
    if (e.message !== "bloqueado") aviso(e.message, true);
  }
});

// ------------------------------------------------------------------ configuración
const NOMBRES_CFG = {
  sufijo_numero: "Sigla del número de convenio", alcalde_comparecencia: "Alcalde (en la comparecencia)",
  alcalde_firma: "Alcalde (en la firma)", director_obras: "Director de Obras Públicas (administrador)",
  correo_gad: "Correo del GAD (domicilio)", elaborado_por: "Elaborado por", revisado_por: "Revisado por",
  aprobado_por: "Aprobado por", carpeta_salida: "Carpeta donde se guardan los convenios (vacío = Documentos\\Generador de convenios\\Convenios generados)",
};
$("#btnConfig").addEventListener("click", async () => {
  try {
    const r = await api("config");
    velo(`<h2>Configuración</h2><p class="tenue">Cambia pocas veces (por ejemplo si cambia el alcalde).</p>
      ${Object.keys(r.por_defecto).map((k) => `<div class="linea"><label>${esc(NOMBRES_CFG[k] || k)}
        <input class="f" data-cfg="${k}" value="${esc(r.config[k])}"></label></div>`).join("")}
      <p class="tenue">Ahora se guardan en: ${esc(r.carpeta_salida_actual)}</p>
      <div class="pie"><button class="boton claro" id="cCancelar">Cancelar</button><button class="boton" id="cGuardar">Guardar</button></div>`);
    $("#cCancelar").onclick = cerrarVelo;
    $("#cGuardar").onclick = async () => {
      const datos = {};
      $$("[data-cfg]").forEach((i) => (datos[i.dataset.cfg] = i.value.trim()));
      await api("config", datos);
      cerrarVelo();
      aviso("Configuración guardada.");
      if (D) revisarAhora();
    };
  } catch (e) { if (e.message !== "bloqueado") aviso(e.message, true); }
});

// ------------------------------------------------------------------ separador
(() => {
  const sep = $("#separador");
  let x0 = 0, w0 = 0;
  sep.addEventListener("mousedown", (e) => {
    x0 = e.clientX; w0 = $("#panelDtc").getBoundingClientRect().width;
    const mover = (ev) => { $("#panelDtc").style.flex = `0 0 ${Math.max(220, w0 + ev.clientX - x0)}px`; };
    const soltar = () => { window.removeEventListener("mousemove", mover); window.removeEventListener("mouseup", soltar); };
    window.addEventListener("mousemove", mover);
    window.addEventListener("mouseup", soltar);
  });
})();

// ------------------------------------------------------------------ periodo de uso
function mostrarBloqueo() {
  if (!$("#velo").hidden && $("#clave")) return;
  velo(`<h2>Programa vencido</h2><p>El periodo de uso terminó. Ingrese la clave para seguir usándolo.</p>
    <div class="linea"><label>Clave<input class="f" id="clave" type="password" autocomplete="off"></label></div>
    <p id="claveMal" class="nota rojo"></p>
    <div class="pie"><button class="boton" id="claveOk">Continuar</button></div>`);
  const ok = async () => {
    const r = await fetch("/api/clave", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ clave: $("#clave").value }) }).then((x) => x.json());
    if (r.ok) { cerrarVelo(); location.reload(); } else { $("#claveMal").textContent = "Clave incorrecta."; $("#clave").select(); }
  };
  $("#claveOk").onclick = ok;
  $("#clave").addEventListener("keydown", (e) => { if (e.key === "Enter") ok(); });
  setTimeout(() => $("#clave").focus(), 50);
}

// ------------------------------------------------------------------ inicio
(async () => {
  setInterval(() => fetch("/api/latido").catch(() => {}), 15000);
  try {
    const e = await api("estado");
    $("#version").textContent = "v" + e.version;
    if (!e.activo) return mostrarBloqueo();
    await cargarLote();
  } catch (e) { if (e.message !== "bloqueado") aviso(e.message, true); }
})();

// ------------------------------------------------------------------ memorando: buscar los DTC de las calles resaltadas
let MEMO = null;   // {numero, filas:[{calle, parroquia, resaltada}], carpeta}

$("#memorando").addEventListener("change", async (e) => {
  const f = e.target.files[0];
  e.target.value = "";
  if (!f) return;
  velo(`<div class="cargando"><div class="giro"></div><div><b>Leyendo el memorando…</b><br>
    <span class="tenue">Se lee la tabla y se miran las filas pintadas con marcador. Toma hasta un minuto.</span></div></div>`);
  try {
    MEMO = await api("memorando?nombre=" + encodeURIComponent(f.name), undefined, await f.arrayBuffer());
    MEMO.filas.forEach((x) => (x.elegida = x.resaltada));
    pantallaMemorando();
  } catch (err) {
    if (err.message === "bloqueado") return;
    velo(`<h2>No se pudo leer el memorando</h2><p>${esc(err.message)}</p>
      <div class="pie"><button class="boton" id="vListo">Cerrar</button></div>`);
    $("#vListo").onclick = cerrarVelo;
  }
});

function pantallaMemorando() {
  const filas = MEMO.filas;
  let parroquia = null;
  const html = filas.map((x, i) => {
    let cab = "";
    if (x.parroquia !== parroquia) {
      parroquia = x.parroquia;
      cab = `<tr class="seccion"><td colspan="2">PARROQUIA ${esc(parroquia || "(sin nombre)")}</td></tr>`;
    }
    return cab + `<tr class="${x.resaltada ? "marcada" : ""}"><td class="chk"><input type="checkbox" data-i="${i}" ${x.elegida ? "checked" : ""}></td>
      <td><input data-c="${i}" value="${esc(x.calle)}"></td></tr>`;
  }).join("");
  const n = filas.filter((x) => x.resaltada).length;
  $("#caja").classList.add("ancha");
  velo(`<h2>Memorando ${esc(MEMO.numero || "")}</h2>
    <p class="tenue">${n ? `Vienen marcadas las ${n} filas pintadas con marcador (fondo amarillo).` : "No encontré filas pintadas: marque las suyas."}
      Revise las marcas y corrija el nombre de la calle si se leyó mal (lo escrito a mano no se lee).</p>
    <table class="ed memo"><tbody>${html}</tbody></table>
    <button class="boton claro" id="mFila">+ Agregar una calle</button>
    <h3>Carpeta donde están todos los DTC</h3>
    <div class="linea-carpeta"><input id="mCarpeta" placeholder="Ej.: D:\\convenios\\bloque 2" value="${esc(MEMO.carpeta || "")}">
      <button class="boton claro" id="mElegir">Elegir carpeta…</button></div>
    <p class="tenue">Se busca también en las subcarpetas. No se mueve ni se cambia nada de esa carpeta.</p>
    <div class="pie"><button class="boton claro" id="vCerrar">Cancelar</button>
      <button class="boton" id="mBuscar">Buscar los DTC</button></div>`);
  $$("#caja input[data-i]").forEach((c) => (c.onchange = () => (filas[c.dataset.i].elegida = c.checked)));
  $$("#caja input[data-c]").forEach((c) => (c.oninput = () => (filas[c.dataset.c].calle = c.value)));
  $("#mCarpeta").oninput = () => (MEMO.carpeta = $("#mCarpeta").value);
  $("#mFila").onclick = () => {
    const ult = filas[filas.length - 1];
    filas.push({ calle: "", parroquia: ult ? ult.parroquia : "", resaltada: false, elegida: true });
    pantallaMemorando();
    const ins = $$("#caja input[data-c]");
    ins[ins.length - 1].focus();
  };
  $("#mElegir").onclick = async () => {
    try {
      const r = await api("elegir_carpeta", {});
      if (r.carpeta) { $("#mCarpeta").value = r.carpeta; MEMO.carpeta = r.carpeta; }
    } catch (err) { aviso(err.message, true); }
  };
  $("#vCerrar").onclick = () => { $("#caja").classList.remove("ancha"); cerrarVelo(); };
  $("#mBuscar").onclick = buscarDtcs;
}

async function buscarDtcs() {
  MEMO.carpeta = $("#mCarpeta").value.trim();
  const elegidas = MEMO.filas.filter((x) => x.elegida && x.calle.trim());
  if (!elegidas.length) return aviso("Marque al menos una calle.", true);
  if (!MEMO.carpeta) return aviso("Elija la carpeta donde están los DTC.", true);
  velo(`<div class="cargando"><div class="giro"></div><div><b>Buscando ${elegidas.length} DTC…</b><br>
    <span class="tenue">Se compara cada calle con los nombres de los archivos y con la vía escrita en el DTC.</span></div></div>`);
  try {
    const r = await api("buscar_dtcs", { carpeta: MEMO.carpeta, filas: elegidas.map(({ calle, parroquia }) => ({ calle, parroquia })) });
    pantallaEncontrados(r);
  } catch (err) {
    if (err.message === "bloqueado") return;
    aviso(err.message, true);
    pantallaMemorando();
  }
}

function relativo(ruta, carpeta) {
  return ruta && ruta.toLowerCase().startsWith(carpeta.toLowerCase()) ? ruta.slice(carpeta.length).replace(/^[\\/]+/, "") : ruta;
}

function pantallaEncontrados(r) {
  const c = r.carpeta;
  const filas = r.encontrados.map((e, i) => {
    const opciones = [e.dtc, ...e.otros].filter(Boolean);
    const estado = !e.dtc ? "rojo" : e.dudosa ? "amarillo" : "";
    const sel = opciones.length
      ? `<select data-d="${i}">${opciones.map((o) => `<option value="${esc(o)}">${esc(relativo(o, c))}</option>`).join("")}
         <option value="">(ninguno)</option></select>`
      : `<span class="falta">No encontré un DTC con ese nombre</span>`;
    const nota = !e.dtc ? "" : e.en_lote ? `<span class="tenue">ya está en la lista</span>`
      : e.dudosa ? `<span class="tenue">hay otro parecido: revise</span>` : "";
    return `<tr class="${estado}"><td class="chk"><input type="checkbox" data-k="${i}" ${e.dtc && !e.en_lote ? "checked" : ""} ${opciones.length ? "" : "disabled"}></td>
      <td><b>${esc(e.calle)}</b><br><span class="tenue">${esc(e.parroquia)}</span></td>
      <td>${sel} ${nota}${e.informe ? `<br><span class="tenue">Informe: ${esc(relativo(e.informe, c))}</span>` : ""}</td></tr>`;
  }).join("");
  const n = r.encontrados.filter((e) => e.dtc).length;
  velo(`<h2>Encontré ${n} de ${r.encontrados.length}</h2>
    <p class="tenue">En ${esc(c)}. Amarillo: hay otro parecido, elija el correcto. Rojo: no lo encontré (búsquelo a mano o abra la lista para elegir otro).</p>
    <table class="ed memo res"><thead><tr><th></th><th>Calle del memorando</th><th>DTC</th></tr></thead><tbody>${filas}</tbody></table>
    <div class="pie"><button class="boton claro" id="mVolver">Volver</button>
      <button class="boton" id="mCargar">Cargar los marcados a la lista</button></div>`);
  $$("#caja select[data-d]").forEach((s) => (s.onchange = () => {
    $(`#caja input[data-k="${s.dataset.d}"]`).checked = !!s.value;
  }));
  $("#mVolver").onclick = pantallaMemorando;
  $("#mCargar").onclick = async () => {
    const archivos = [];
    r.encontrados.forEach((e, i) => {
      if (!$(`#caja input[data-k="${i}"]`).checked) return;
      const s = $(`#caja select[data-d="${i}"]`);
      const dtc = s ? s.value : "";
      if (!dtc) return;
      archivos.push(dtc);
      if (e.informe && dtc === e.dtc) archivos.push(e.informe);
    });
    if (!archivos.length) return aviso("No hay nada marcado para cargar.", true);
    try {
      const x = await api("cargar_encontrados", { carpeta: c, archivos });
      $("#caja").classList.remove("ancha");
      cerrarVelo();
      await cargarLote();
      aviso(`Cargados ${x.copiados.length} archivos a la lista.`);
    } catch (err) { aviso(err.message, true); }
  };
}

// ------------------------------------------------------------------ revisar en lote (DTC vs convenios Word ya hechos)
let LT = null;   // última revisión en lote
const ESTADO_LT = { rojo: "No cuadra", amarillo: "Mirar", verde: "Cuadra", sin_word: "Sin convenio" };

$("#btnLote").addEventListener("click", async () => {
  try { LT = await api("revisar_lote"); } catch (e) { if (e.message === "bloqueado") return; LT = null; }
  pantallaLote();
});

function cerrarLote() { $("#caja").classList.remove("lotes"); cerrarVelo(); }

function pantallaLote(abierta = -1) {
  $("#caja").classList.add("lotes");
  const carpeta = (LT && LT.carpeta) || "";
  let res = "";
  if (LT && LT.filas) {
    const c = LT.cuenta || {};
    const nombre = (r) => (r ? r.split(/[\\/]/).pop() : "");
    const filas = LT.filas.map((f, i) => {
      const r = f.diferencias.filter((x) => x.nivel === "rojo").length;
      const a = f.diferencias.length - r;
      const det = i === abierta ? `<tr class="det"><td colspan="5">
          ${f.diferencias.length ? `<ul class="difs">${f.diferencias.map((x) => `<li class="${x.nivel}"><b>${esc(x.que)}</b>${
            x.dtc !== "—" || x.word !== "—" ? ` · DTC: ${esc(x.dtc)} · Word: ${esc(x.word)}` : ""}</li>`).join("")}</ul>`
            : f.word ? `<p class="tenue">Todo lo que se compara cuadra. La tabla de frentistas se mira en "Ver lado a lado".</p>`
            : `<p class="tenue">No encontré un convenio (Word o PDF) con esta calle en la carpeta.</p>`}
          <div class="acc-lote"><button class="boton" data-lado="${i}">Ver lado a lado</button>
            ${f.word ? `<button class="boton claro" data-abrir="${esc(f.word)}">Abrir el convenio</button>` : ""}
            <button class="boton claro" data-abrir="${esc(f.dtc)}">Abrir el DTC</button></div></td></tr>` : "";
      return `<tr class="fila" data-i="${i}"><td><span class="${"e-" + f.estado}" style="padding:2px 8px;border-radius:9px">${ESTADO_LT[f.estado]}</span></td>
        <td><b>${esc(f.via)}</b><br><span class="tenue">${esc(f.parroquia)} · ${esc(nombre(f.dtc))}</span></td>
        <td>${esc(f.numero)}</td><td>${f.word ? esc(nombre(f.word)) : "—"}</td>
        <td>${r ? `<b style="color:var(--rojo)">${r} rojo${r > 1 ? "s" : ""}</b> ` : ""}${a ? `${a} para mirar` : ""}</td></tr>` + det;
    }).join("");
    const sinDtc = LT.words_sin_dtc.length ? `<h3>Convenios sin su DTC (${LT.words_sin_dtc.length})</h3>
      <ul>${LT.words_sin_dtc.map((g) => `<li>${esc(nombre(g.word))} <span class="tenue">${esc(g.via)}</span></li>`).join("")}</ul>` : "";
    const prob = LT.problemas.length ? `<h3>No se pudieron revisar (${LT.problemas.length})</h3>
      <ul>${LT.problemas.map((p) => `<li>${esc(nombre(p.archivo))}: <span class="tenue">${esc(p.motivo)}</span></li>`).join("")}</ul>` : "";
    res = `<div class="cuenta-lote">
        <span class="e-rojo">${c.rojo || 0} no cuadran</span><span class="e-sin_word">${c.sin_word || 0} sin convenio</span>
        <span class="e-amarillo">${c.amarillo || 0} para mirar</span><span class="e-verde">${c.verde || 0} cuadran</span>
        <span class="tenue" style="font-weight:400">Revisado el ${esc(LT.fecha)}. Toque una fila para ver qué no cuadra.</span></div>
      ${LT.filas.length ? `<div class="lote-tabla"><table class="lt"><thead><tr><th>Estado</th><th>Calle del DTC</th><th>Nro.</th><th>Convenio (Word o PDF)</th><th>Diferencias</th></tr></thead>
        <tbody>${filas}</tbody></table></div>` : `<p class="nota rojo">No encontré DTC en esa carpeta.</p>`}
      ${sinDtc}${prob}`;
  }
  velo(`<h2>Revisar en lote: DTC contra convenios (Word o PDF)</h2>
    <p class="tenue">Ponga en <b>una sola carpeta</b> (puede tener subcarpetas) los DTC y los convenios ya hechos, en Word o en PDF (también escaneados y firmados).
      El nombre de los archivos no importa: cada DTC se empareja con su convenio por la calle. No se cambia nada de esa carpeta.</p>
    <div class="linea-carpeta"><input id="ltCarpeta" placeholder="Ej.: D:\\REVISION CONVENIOS" value="${esc(carpeta)}">
      <button class="boton claro" id="ltElegir">Elegir carpeta…</button>
      <button class="boton" id="ltRevisar">${LT && LT.filas ? "Revisar de nuevo" : "Revisar"}</button></div>
    ${res}
    <div class="pie">${LT && LT.excel ? `<button class="boton claro" id="ltExcel">Abrir el Excel del resumen</button>` : ""}
      <button class="boton" id="ltCerrar">Cerrar</button></div>`);
  $("#ltCerrar").onclick = cerrarLote;
  $("#ltElegir").onclick = async () => {
    try {
      const r = await api("elegir_carpeta", { titulo: "Elija la carpeta con los DTC y los convenios (Word o PDF)" });
      if (r.carpeta) $("#ltCarpeta").value = r.carpeta;
    } catch (err) { aviso(err.message, true); }
  };
  $("#ltRevisar").onclick = async () => {
    const c = $("#ltCarpeta").value.trim();
    if (!c) return aviso("Elija la carpeta donde están los DTC y los convenios.", true);
    velo(`<div class="cargando"><div class="giro"></div><div><b>Revisando todos los DTC y convenios…</b><br>
      <span class="tenue">Se lee cada archivo y se compara montos, presupuesto, adoquines, bordillos y plazo. Un PDF escaneado toma cerca de medio minuto la primera vez (después ya queda leído).</span></div></div>`);
    try { LT = await api("revisar_lote", { carpeta: c }); }
    catch (err) { if (err.message === "bloqueado") return; aviso(err.message, true); }
    pantallaLote();
  };
  if ($("#ltExcel")) $("#ltExcel").onclick = () => api("abrir_archivo", { ruta: LT.excel }).catch((e) => aviso(e.message, true));
  $$("#caja tr.fila").forEach((tr) => (tr.onclick = () => {
    const i = Number(tr.dataset.i);
    pantallaLote(i === abierta ? -1 : i);
    const fila = $(`#caja tr.fila[data-i="${i}"]`);
    if (fila) fila.scrollIntoView({ block: "nearest" });
  }));
  $$("#caja [data-abrir]").forEach((b) => (b.onclick = (e) => {
    e.stopPropagation();
    api("abrir_archivo", { ruta: b.dataset.abrir }).catch((x) => aviso(x.message, true));
  }));
  $$("#caja [data-lado]").forEach((b) => (b.onclick = async (e) => {
    e.stopPropagation();
    const f = LT.filas[Number(b.dataset.lado)];
    velo(`<div class="cargando"><div class="giro"></div><div><b>Abriendo ${esc(f.via)}…</b><br>
      <span class="tenue">Si la tabla de frentistas es una imagen, leerla toma hasta un minuto.</span></div></div>`);
    try {
      const r = await api("abrir_de_lote", { dtc: f.dtc });
      $("#caja").classList.remove("lotes");
      cerrarVelo();
      await abrirDtc(r.archivo);
    } catch (err) { if (err.message !== "bloqueado") { aviso(err.message, true); pantallaLote(abierta); } }
  }));
}
