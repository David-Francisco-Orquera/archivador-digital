// =====================================================================
//  Panel del Asistente de Actores (se inyecta en la pagina del SIGM)
//  IMPORTANTE: este codigo NUNCA llama a guardarPersona() ni envia datos
//  al sistema. El boton Guardar/Actualizar lo presiona solo el usuario.
// =====================================================================
(function () {
  if (window.__asisListo) return;
  window.__asisListo = true;

  let S = null;                 // estado enviado por Python
  let ultLat = '', ultLon = '';
  let revTimer = null, revSeq = 0;
  let revTexto = '';
  let revSug = [];
  let pdfR = null;      // sugerencias de los mapas PDF
  let LISTA = [];       // [idx, apellidos, nombres, estado, cedula]

  const $ = (id) => document.getElementById(id);
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const norm = (s) => String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase().replace(/[^A-Z0-9]+/g, ' ').trim();
  const accion = (a, d) => { try { window.__asis(a, d === undefined ? null : d); } catch (e) { console.log('asis', e); } };

  // ------------------------------------------------------------------ estilos
  const css = document.createElement('style');
  css.textContent = `
  #asisPanel{position:fixed;top:8px;right:8px;width:360px;max-height:94vh;overflow:auto;z-index:2147483000;
    background:#fff;border:2px solid #1565c0;border-radius:8px;box-shadow:0 4px 18px rgba(0,0,0,.35);
    font:11px/1.35 Tahoma,Arial,sans-serif;color:#222}
  #asisPanel.min #asisCuerpo{display:none}
  #asisCab{background:#1565c0;color:#fff;padding:6px 8px;cursor:move;display:flex;justify-content:space-between;align-items:center;font-weight:bold}
  #asisCab button{background:#fff;color:#1565c0;border:0;border-radius:3px;padding:1px 7px;cursor:pointer;font-weight:bold}
  #asisCuerpo{padding:7px 8px}
  .asisSec{border-top:1px solid #ddd;margin-top:6px;padding-top:5px}
  .asisT{font-weight:bold;color:#1565c0;margin-bottom:3px}
  .asisB{display:block;width:100%;text-align:left;margin:2px 0;padding:4px 6px;border:1px solid #bbb;background:#f6f8fb;border-radius:4px;cursor:pointer;font:11px Tahoma,Arial}
  .asisB:hover{background:#e3f0ff}
  .asisB.sel{border:2px solid #2e7d32;background:#e8f5e9}
  .asisNav{display:flex;gap:4px;margin-top:6px}
  .asisNav button{flex:1;padding:6px 2px;border:0;border-radius:4px;cursor:pointer;font:bold 11px Tahoma}
  .bAzul{background:#1565c0;color:#fff}.bGris{background:#9e9e9e;color:#fff}.bNar{background:#ef6c00;color:#fff}
  .asisRojo{background:#ffebee;color:#b71c1c;border:1px solid #ef9a9a;border-radius:4px;padding:3px 5px;margin:2px 0;font-weight:bold}
  .asisVerde{background:#e8f5e9;color:#1b5e20;border:1px solid #a5d6a7;border-radius:4px;padding:3px 5px;margin:2px 0}
  .asisAma{background:#fff8e1;color:#7a5600;border:1px solid #ffe082;border-radius:4px;padding:3px 5px;margin:2px 0}
  .asisChip{display:inline-block;background:#eee;border-radius:9px;padding:0 6px;margin-left:3px;font-size:10px}
  .asisKV b{display:inline-block;min-width:62px;color:#555}
  #asisHoja{position:fixed;inset:20px;z-index:2147483001;background:#fff;border:3px solid #c62828;border-radius:8px;box-shadow:0 6px 30px rgba(0,0,0,.5);display:flex;flex-direction:column;font:12px Tahoma,Arial}
  #asisHojaCab{background:#c62828;color:#fff;padding:6px 10px;display:flex;gap:8px;align-items:center;flex-wrap:wrap}
  #asisHojaCab button{background:#fff;color:#c62828;border:0;border-radius:3px;padding:2px 8px;cursor:pointer;font-weight:bold}
  #asisHojaImg{flex:1;overflow:auto;text-align:center;background:#eee}
  #asisHojaImg img{cursor:zoom-in}
  #asisBusca{padding:6px 8px;background:#e3f0ff;border-bottom:1px solid #90caf9}
  #asisBusca input{width:100%;box-sizing:border-box;padding:5px 6px;border:1px solid #90caf9;border-radius:4px;font:12px Tahoma}
  #asisRes{max-height:220px;overflow:auto}
  #asisRes button{display:block;width:100%;text-align:left;margin:2px 0;padding:3px 6px;border:1px solid #bbb;background:#fff;border-radius:3px;cursor:pointer;font:11px Tahoma}
  #asisRes button:hover{background:#fff8e1}
  #asisPanel.min #asisBusca{display:none}
  #asisGuardar{background:#fff3e0;border:2px dashed #ef6c00;color:#e65100;text-align:center;font-weight:bold;padding:5px;border-radius:5px;margin-top:6px}
  `;
  document.head.appendChild(css);

  const panel = document.createElement('div');
  panel.id = 'asisPanel';
  panel.innerHTML = '<div id="asisCab"><span id="asisTitulo">Asistente de actores</span><span><button id="asisMin" title="Minimizar">_</button></span></div><div id="asisBusca"><input id="asisQ" placeholder="🔍 Buscar por apellidos, nombres, cédula o # número" autocomplete="off"><div id="asisRes"></div></div><div id="asisCuerpo">Cargando...</div>';
  document.body.appendChild(panel);

  // posicion recordada (opcional)
  try {
    const p = JSON.parse(localStorage.getItem('asisPos') || 'null');
    if (p) { panel.style.left = p.l + 'px'; panel.style.top = p.t + 'px'; panel.style.right = 'auto'; }
    if (localStorage.getItem('asisMin') === '1') panel.classList.add('min');
  } catch (e) { }
  $('asisMin').onclick = (e) => {
    e.stopPropagation(); panel.classList.toggle('min');
    try { localStorage.setItem('asisMin', panel.classList.contains('min') ? '1' : '0'); } catch (e2) { }
  };
  // nunca dejar el panel fuera de la pantalla (la barra azul siempre visible)
  function dentro() {
    if (panel.style.right !== 'auto') return;
    const W = window.innerWidth, H = window.innerHeight;
    let l = parseInt(panel.style.left) || 0, t = parseInt(panel.style.top) || 0;
    l = Math.min(Math.max(l, 0), Math.max(0, W - 120));
    t = Math.min(Math.max(t, 0), Math.max(0, H - 40));
    panel.style.left = l + 'px'; panel.style.top = t + 'px';
  }
  function reubicar() {   // doble clic en la barra azul: vuelve a la esquina derecha
    panel.style.left = ''; panel.style.top = '8px'; panel.style.right = '8px';
    try { localStorage.removeItem('asisPos'); } catch (e) { }
  }
  dentro();
  window.addEventListener('resize', dentro);
  // arrastrar
  (function () {
    let dx = 0, dy = 0, mov = false;
    $('asisCab').addEventListener('dblclick', reubicar);
    $('asisCab').addEventListener('mousedown', (e) => { mov = true; const r = panel.getBoundingClientRect(); dx = e.clientX - r.left; dy = e.clientY - r.top; e.preventDefault(); });
    document.addEventListener('mousemove', (e) => { if (!mov) return; panel.style.left = (e.clientX - dx) + 'px'; panel.style.top = (e.clientY - dy) + 'px'; panel.style.right = 'auto'; dentro(); });
    document.addEventListener('mouseup', () => { if (!mov) return; mov = false; dentro(); try { localStorage.setItem('asisPos', JSON.stringify({ l: parseInt(panel.style.left), t: parseInt(panel.style.top) })); } catch (e) { } });
  })();

  // ------------------------------------------------------------ utilidades
  function barrios() {
    const sel = $('sector2'); if (!sel) return [];
    return Array.from(sel.options).filter(o => o.value).map(o => ({ v: o.value, t: o.text }));
  }
  function nombreBarrio(v) { const b = barrios().find(x => x.v === String(v)); return b ? b.t : ''; }

  function ponerBarrio(v) {
    const s2 = $('sector2'); if (!s2) return;
    s2.value = String(v);
    const txt = nombreBarrio(v);
    const parro = txt.indexOf(' - ') >= 0 ? txt.split(' - ').pop() : '';
    const s1 = $('sector1');
    if (s1 && parro) {
      const o = Array.from(s1.options).find(o => norm(o.text) === norm(parro));
      if (o) s1.value = o.value;
    }
    s2.style.outline = '3px solid #2e7d32'; setTimeout(() => s2.style.outline = '', 1500);
    pintar();
  }

  function seleccionar(id) {
    try { seleccionarPersona(String(id)); } catch (e) { console.log(e); }
    accion('elegido', String(id));
  }

  async function buscar(q) {
    const c = $('direccionBusqueda'); if (!c) return;
    c.value = q;
    try { await buscarDireccionMapa(); } catch (e) { console.log(e); }
    setTimeout(pintar, 300);
  }

  function distM(a1, o1, a2, o2) {
    const R = 6371000, r = Math.PI / 180;
    const dA = (a2 - a1) * r, dO = (o2 - o1) * r;
    const h = Math.sin(dA / 2) ** 2 + Math.cos(a1 * r) * Math.cos(a2 * r) * Math.sin(dO / 2) ** 2;
    return 2 * R * Math.asin(Math.sqrt(h));
  }
  function esDefecto(lat, lon) {
    if (!S) return false;
    return Math.abs(parseFloat(lat) - S.coord_def[0]) < 0.00001 && Math.abs(parseFloat(lon) - S.coord_def[1]) < 0.00001;
  }

  // Barrios de vecinos ya ubicados (con coordenada real y barrio)
  function sugVecinos(lat, lon) {
    if (typeof personas === 'undefined') return [];
    const idAct = ($('personaId') || {}).value;
    const lista = [];
    for (const p of personas) {
      if (!p.sector2 || !p.latitud || p.id === idAct) continue;
      if (esDefecto(p.latitud, p.longitud)) continue;
      if (S && S.coords_repetidas && S.coords_repetidas[p.latitud + ',' + p.longitud]) continue;
      const d = distM(lat, lon, parseFloat(p.latitud), parseFloat(p.longitud));
      if (d < 800) lista.push({ d, v: p.sector2 });
    }
    lista.sort((a, b) => a.d - b.d);
    const votos = {};
    lista.slice(0, 8).forEach(x => { votos[x.v] = votos[x.v] || { v: x.v, w: 0, d: x.d, n: 0 }; votos[x.v].w += 1 / (x.d + 30); votos[x.v].n++; votos[x.v].d = Math.min(votos[x.v].d, x.d); });
    return Object.values(votos).sort((a, b) => b.w - a.w).slice(0, 3);
  }

  // Barrio segun OpenStreetMap (geocodificacion inversa) -> coincidencia con lista
  function pedirReverso(lat, lon) {
    clearTimeout(revTimer);
    revTimer = setTimeout(async () => {
      const seq = ++revSeq;
      try {
        const r = await fetch('https://nominatim.openstreetmap.org/reverse?format=json&zoom=17&addressdetails=1&lat=' + lat + '&lon=' + lon);
        const j = await r.json();
        if (seq !== revSeq) return;
        const a = j.address || {};
        const partes = [a.neighbourhood, a.quarter, a.suburb, a.hamlet, a.village, a.residential, a.city_district].filter(Boolean);
        revTexto = (a.road ? a.road + ' · ' : '') + (partes.join(' / ') || '(sin barrio en OSM)');
        revSug = [];
        const bs = barrios();
        for (const p of partes) {
          const np = norm(p).replace(/^(BARRIO|CIUDADELA|URBANIZACION|COMUNIDAD) /, '');
          for (const b of bs) {
            const nb = norm(b.t.split(' - ')[0]).replace(/^(BARRIO|CIUDADELA|URBANIZACION|COMUNIDAD) /, '');
            if (np.length > 3 && (nb === np || nb.indexOf(np) >= 0 || np.indexOf(nb) >= 0) && !revSug.find(x => x.v === b.v)) revSug.push({ v: b.v, t: b.t });
          }
        }
        revSug = revSug.slice(0, 3);
      } catch (e) { revTexto = '(sin respuesta de OpenStreetMap)'; revSug = []; }
      pintar();
    }, 900);
  }

  // -------------------------------------------------------------- dibujar
  function pintar() {
    const cuerpo = $('asisCuerpo'); if (!cuerpo || !S) return;
    const fAb = $('asisForm'); if (fAb && fAb.style.display === 'block') return;  // no borrar mientras escribes
    const it = S.item;
    $('asisTitulo').textContent = (S.modo ? S.modo + ' · ' : 'Asistente · ') + (S.idx + 1) + '/' + S.total + '  ·  ' + (S.modo ? 'Revisados: ' : 'OK: ') + S.hechos + '  ·  Pend: ' + S.pendientes;
    $('asisCab').style.background = S.modo ? '#6a1b9a' : '#1565c0';
    let h = '';
    (S.avisos || []).forEach(a => { h += '<div class="' + (a.tipo === 'ok' ? 'asisVerde' : a.tipo === 'warn' ? 'asisAma' : 'asisRojo') + '">' + esc(a.txt) + '</div>'; });

    if (!it) { cuerpo.innerHTML = h + '<div class="asisVerde">No quedan personas pendientes en la lista.</div>'; return; }

    // --- datos del Excel
    h += '<div class="asisT">Excel' + (it.estado ? ' <span class="asisChip">' + esc(it.estado) + '</span>' : '') + (it.en_libro1 ? ' <span class="asisChip">LIBRO 1</span>' : '') + (it.en_sinbarrio ? ' <span class="asisChip">Sin barrio</span>' : '') + '</div>';
    h += '<div class="asisKV"><b>Apellidos</b> ' + esc(it.apellidos) + '</div>';
    h += '<div class="asisKV"><b>Nombres</b> ' + esc(it.nombres) + '</div>';
    h += '<div class="asisKV"><b>Dirección</b> ' + (it.sin_dir ? '<span style="color:#b71c1c;font-weight:bold">SIN DIRECCIÓN</span>' : esc(it.direccion)) + '</div>';
    if (it.busqueda) h += '<div class="asisKV"><b>Pista</b> <span style="background:#fff59d;padding:0 3px">' + esc(it.busqueda) + '</span></div>';
    if (it.barrio_excel) h += '<div class="asisKV"><b>Barrio</b> ' + esc(it.barrio_excel) + '</div>';
    if (it.duplicado) h += '<div class="asisAma">REPETIDO: esta persona tiene varios registros (ya está en la pestaña REVISION del Excel). Guarda solo el correcto o márcala Pendiente.</div>';
    if (it.coord_defecto) h += '<div class="asisAma">El Excel tiene la coordenada repetida por defecto: hay que ubicarla.</div>';

    // --- candidatos
    h += '<div class="asisSec"><div class="asisT">Persona en el sistema (' + it.candidatos.length + ')</div>';
    if (!it.candidatos.length) h += '<div class="asisRojo">No se encontró en el sistema con esos nombres.</div>';
    if (it.candidatos.length > 1 && !it.elegido) h += '<div class="asisAma">Hay varias: elige la que tenga la MISMA dirección del Excel.</div>';
    const idForm = ($('personaId') || {}).value;
    if (it.candidatos.length && !it.candidatos.find(c => c.id === idForm)) {
      h += '<div class="asisRojo">⚠ El formulario muestra a OTRA persona' + (idForm ? ' (' + esc(($('apellidos') || {}).value) + ', id ' + esc(idForm) + ')' : ' (vacío)') + '. Elige la correcta aquí abajo antes de guardar.</div>';
    }
    it.candidatos.forEach(c => {
      const sel = idForm === c.id;
      h += '<button class="asisB' + (sel ? ' sel' : '') + '" data-cand="' + esc(c.id) + '">' +
        (c.coincide ? '✔ ' : '') + '<b>' + esc(c.apellidos) + ' ' + esc(c.nombres) + '</b><br>' +
        '📍 ' + esc(c.direccion) + '<br>🏘 ' + esc(c.barrio || '— sin barrio —') + (c.coord_def ? ' · <span style="color:#b71c1c">coord. por defecto</span>' : '') +
        ' · id ' + esc(c.id) + '</button>';
    });
    h += '</div>';

    // --- busqueda de direccion
    h += '<div class="asisSec"><div class="asisT">Buscar dirección en el mapa</div>';
    (it.busquedas || []).forEach((q, i) => { h += '<button class="asisB" data-q="' + i + '">🔎 ' + esc(q) + '</button>'; });
    const res = $('resultadoDireccion');
    const resTxt = res && res.style.display !== 'none' ? res.innerText.trim() : '';
    if (resTxt) {
      const generico = /^(📍\s*)?Ubicación encontrada:\s*(San Miguel de )?Ibarra,/i.test(resTxt.replace(/\n/g, ' ')) || /No se encontr|No fue posible/i.test(resTxt);
      h += '<div class="' + (generico ? 'asisRojo' : 'asisAma') + '">' + (generico ? 'Resultado genérico o vacío: haz click en el mapa en el punto correcto. ' : 'Verifica en el mapa que el punto sea correcto: ') + esc(resTxt.slice(0, 160)) + '</div>';
    }
    h += '<div style="color:#666">Si no aparece, escribe otra búsqueda en el buscador del sistema, o haz click directo en el mapa.</div></div>';

    // --- coordenadas actuales del formulario
    const lat = ($('latitud') || {}).value, lon = ($('longitud') || {}).value;
    h += '<div class="asisSec"><div class="asisT">Coordenada en el formulario</div>';
    if (!lat || !lon) h += '<div class="asisRojo">Sin coordenada: haz click en el mapa.</div>';
    else if (esDefecto(lat, lon)) h += '<div class="asisRojo">' + esc(lat) + ', ' + esc(lon) + ' = COORDENADA POR DEFECTO. Haz click en el mapa.</div>';
    else if (S.coords_repetidas && S.coords_repetidas[lat + ',' + lon]) h += '<div class="asisAma">' + esc(lat) + ', ' + esc(lon) + ' — ojo: esta coordenada la comparten ' + S.coords_repetidas[lat + ',' + lon] + ' personas.</div>';
    else h += '<div class="asisVerde">' + esc(lat) + ', ' + esc(lon) + '</div>';
    h += '</div>';

    // --- barrio
    const s2 = $('sector2');
    const bAct = s2 && s2.value ? nombreBarrio(s2.value) : '';
    h += '<div class="asisSec"><div class="asisT">Barrio</div>';
    h += bAct ? '<div class="asisVerde">Seleccionado: <b>' + esc(bAct) + '</b></div>' : '<div class="asisRojo">Barrio sin seleccionar.</div>';
    const vistos = {};
    const boton = (v, etiqueta, origen) => {
      if (!v || vistos[v]) return ''; vistos[v] = 1;
      return '<button class="asisB" data-barrio="' + esc(v) + '">🏘 ' + esc(etiqueta || nombreBarrio(v)) + ' <span class="asisChip">' + esc(origen) + '</span></button>';
    };
    if (lat && lon && !esDefecto(lat, lon)) {
      if (pdfR && pdfR.ok && pdfR.lat == lat && pdfR.lon == lon) {
        if (!pdfR.sug.length) h += '<div class="asisAma">🗺 Mapas PDF: este punto no cae en ningún barrio de los mapas.</div>';
        pdfR.sug.forEach(sg => {
          const pct = Math.round(sg.conf * 100);
          if (sg.ops && sg.ops.length) sg.ops.forEach(o => { h += boton(o.v, o.t, '🗺 mapa ' + pct + '% · ' + sg.pdf); });
          else h += '<div class="asisAma">🗺 Mapa dice <b>' + esc(sg.pdf) + '</b> (' + pct + '%), pero no encontré ese nombre en la lista del sistema: búscalo a mano.</div>';
        });
      } else if (pdfR !== false) h += '<div style="color:#666">🗺 Buscando barrio en los mapas PDF...</div>';
      h += '<button class="asisB" data-hoja="1" style="background:#ffebee;border-color:#ef9a9a">🗺 Ver la hoja del PDF con el punto</button>';
    }
    (it.barrio_excel_sug || []).forEach(b => { h += boton(b.v, b.t, 'Excel'); });
    if (lat && lon && !esDefecto(lat, lon)) {
      sugVecinos(parseFloat(lat), parseFloat(lon)).forEach(b => { h += boton(b.v, null, 'vecinos ' + b.n + ' · ' + Math.round(b.d) + ' m'); });
      revSug.forEach(b => { h += boton(b.v, b.t, 'OpenStreetMap'); });
      if (revTexto) h += '<div style="color:#666">OSM: ' + esc(revTexto) + '</div>';
    }
    (it.barrio_texto_sug || []).forEach(b => { h += boton(b.v, b.t, 'texto dirección'); });
    h += '<div style="color:#666">Las sugerencias son ayuda: confirma con tus mapas antes de guardar.</div></div>';

    h += '<div id="asisGuardar">Revisa todo y presiona TÚ el botón Guardar/Actualizar del sistema.<br>Al guardar, el Excel se actualiza solo y paso a la siguiente.</div>';
    if (S.modo) h += '<div class="asisNav"><button style="background:#2e7d32;color:#fff" data-nav="revisado">✔ Está bien, siguiente</button></div><div style="color:#666">Si algo está mal: corrígelo y presiona Guardar/Actualizar.</div>';
    h += '<div class="asisNav"><button class="bGris" data-nav="anterior">◀ Anterior</button><button class="bNar" data-nav="pendiente">Pendiente</button><button class="bAzul" data-nav="saltar">Saltar ▶</button></div>';
    h += '<div class="asisNav"><button class="bGris" data-nav="ir">Ir a #</button><button class="bGris" data-nav="repetir">Repetir búsqueda automática</button></div>';
    h += '<div class="asisNav"><button style="background:#00695c;color:#fff" data-nav="reporte">📊 Reporte del sistema (quiénes faltan)</button></div>';
    h += '<div id="asisForm" style="display:none;margin-top:5px"><input id="asisInput" style="width:68%;padding:4px;font:11px Tahoma"> <button id="asisOk" class="bAzul" style="padding:4px 8px;border:0;border-radius:3px">OK</button> <button id="asisCancel" class="bGris" style="padding:4px 6px;border:0;border-radius:3px">x</button><div id="asisFormT" style="color:#555"></div></div>';
    if (S.ultimo) h += '<div style="color:#666;margin-top:4px">Último guardado: ' + esc(S.ultimo) + '</div>';

    cuerpo.innerHTML = h;
    cuerpo.querySelectorAll('[data-cand]').forEach(b => b.onclick = () => { seleccionar(b.dataset.cand); setTimeout(pintar, 200); });
    cuerpo.querySelectorAll('[data-q]').forEach(b => b.onclick = () => buscar(it.busquedas[+b.dataset.q]));
    cuerpo.querySelectorAll('[data-barrio]').forEach(b => b.onclick = () => ponerBarrio(b.dataset.barrio));
    cuerpo.querySelectorAll('[data-hoja]').forEach(b => b.onclick = () => verHoja(null));
    cuerpo.querySelectorAll('[data-nav]').forEach(b => b.onclick = () => {
      const a = b.dataset.nav;
      if (a === 'pendiente') {
        pedir('Motivo (ej: sin dirección, no está en mapas, repetido):', it.sin_dir ? 'sin dirección' : (it.duplicado ? 'repetido en sistema' : ''), (m) => accion('pendiente', m));
      } else if (a === 'ir') {
        pedir('Ir a la persona número (1-' + S.total + '):', String(S.idx + 1), (n) => { const k = parseInt(n, 10); if (k) accion('ir', k - 1); });
      } else if (a === 'repetir') { window.__asisAuto(); }
      else accion(a);
    });
  }

  function pedir(titulo, valor, cb) {
    const f = $('asisForm'); if (!f) return;
    f.style.display = 'block'; $('asisFormT').textContent = titulo;
    const inp = $('asisInput'); inp.value = valor || ''; inp.focus(); inp.select();
    const fin = (ok) => { f.style.display = 'none'; if (ok) cb(inp.value); };
    $('asisOk').onclick = () => fin(true); $('asisCancel').onclick = () => fin(false);
    inp.onkeydown = (e) => { if (e.key === 'Enter') fin(true); if (e.key === 'Escape') fin(false); };
  }

  function verHoja(pag) {
    const lat = ($('latitud') || {}).value, lon = ($('longitud') || {}).value;
    if (!lat || !lon) return;
    mostrarHoja({ cargando: true });
    accion('hoja', { lat: lat, lon: lon, pag: pag });
  }
  function mostrarHoja(d) {
    let o = $('asisHoja');
    if (!o) { o = document.createElement('div'); o.id = 'asisHoja'; document.body.appendChild(o); }
    if (d.cargando) {
      o.innerHTML = '<div id="asisHojaCab">🗺 Cargando hoja del PDF... <span style="flex:1"></span><button data-cerrar="1">Cerrar ✕</button></div>';
      o.querySelector('[data-cerrar]').onclick = () => o.remove();
      const marca = o.dataset.t = String(Date.now());
      setTimeout(() => { if (o.isConnected && o.dataset.t === marca && o.innerText.indexOf('Cargando') >= 0)
        o.innerHTML = '<div id="asisHojaCab">🗺 La hoja no respondió. Mira la ventana negra del asistente para ver el motivo. <span style="flex:1"></span><button data-cerrar="1">Cerrar ✕</button></div>',
        o.querySelector('[data-cerrar]').onclick = () => o.remove(); }, 30000);
      return;
    }
    o.dataset.t = '';
    let cab = '<b>🗺 ' + esc(d.titulo || '') + '</b><span style="opacity:.85">· punto rojo = coordenada actual</span>';
    (d.hojas || []).forEach(x => { if (x[0] !== d.pag) cab += '<button data-pg="' + x[0] + '">Hoja ' + x[0] + ': ' + esc(x[1]) + '</button>'; });
    cab += '<span style="flex:1"></span><button data-z="1">Zoom</button><button data-cerrar="1">Cerrar ✕</button>';
    o.innerHTML = '<div id="asisHojaCab">' + cab + '</div><div id="asisHojaImg">' + (d.img ? '<img id="asisImgH" src="' + d.img + '" style="width:100%;max-width:1400px">' : '<div style="padding:30px">' + esc(d.titulo) + '</div>') + '</div>';
    o.querySelector('[data-cerrar]').onclick = () => o.remove();
    o.querySelectorAll('[data-pg]').forEach(b => b.onclick = () => verHoja(parseInt(b.dataset.pg, 10)));
    const zb = o.querySelector('[data-z]'), im = $('asisImgH');
    if (zb && im) zb.onclick = () => { im.style.maxWidth = im.style.maxWidth === 'none' ? '1400px' : 'none'; im.style.width = im.style.maxWidth === 'none' ? '220%' : '100%'; };
  }
  window.__asisHoja = function (d) { mostrarHoja(d); };
  window.__asisPDF = function (d) { pdfR = d && d.ok ? d : false; pintar(); };

  // ------------------------------------------------ buscador (panel <-> pagina)
  function buscarLista(q) {
    const res = $('asisRes'); if (!res) return;
    const t = norm(q);
    if (t.length < 2 && !/^\d+$/.test(t)) { res.innerHTML = ''; return; }
    let hits = [];
    if (/^#?\d{1,4}$/.test(q.trim())) {
      const n = parseInt(q.replace('#', ''), 10) - 1;
      hits = LISTA.filter(x => x[0] === n);
    } else if (/^\d{5,}$/.test(t)) {
      hits = LISTA.filter(x => String(x[4]).indexOf(t) >= 0);
    } else {
      const pal = t.split(' ');
      hits = LISTA.filter(x => { const k = norm(x[1] + ' ' + x[2]); return pal.every(p => k.indexOf(p) >= 0); });
    }
    if (!hits.length) { res.innerHTML = '<div style="color:#b71c1c;padding:3px">No está en tu lista de trabajo.</div>'; return; }
    res.innerHTML = hits.slice(0, 30).map(x => '<button data-ir="' + x[0] + '"><b>#' + (x[0] + 1) + '</b> ' + esc(x[1]) + ' ' + esc(x[2]) +
      (x[3] ? ' <span class="asisChip">' + esc(x[3]) + '</span>' : '') + '</button>').join('') +
      (hits.length > 30 ? '<div style="color:#666">... ' + (hits.length - 30) + ' más, escribe más letras</div>' : '');
    res.querySelectorAll('[data-ir]').forEach(b => b.onclick = () => { res.innerHTML = ''; accion('ir', parseInt(b.dataset.ir, 10)); });
  }
  // escribir en el panel -> filtra tambien la lista de la pagina
  $('asisQ').addEventListener('input', () => {
    const q = $('asisQ').value;
    buscarLista(q);
    const t = q.trim();
    if (/^#?\d{1,4}$/.test(t)) return;
    const fa = $('filtroApellidos'), fi = $('filtroIdentificacion');
    try {
      if (/^\d{5,}$/.test(t)) { if (fi) fi.value = t; if (fa) fa.value = ''; }
      else { if (fa) fa.value = q; if (fi) fi.value = ''; }
      if (typeof aplicarFiltros === 'function') aplicarFiltros();
    } catch (e) { console.log(e); }
  });
  $('asisQ').addEventListener('keydown', (e) => {
    if (e.key === 'Enter') { const b = document.querySelector('#asisRes [data-ir]'); if (b) b.click(); }
    if (e.key === 'Escape') { $('asisQ').value = ''; $('asisRes').innerHTML = ''; }
  });
  // escribir en el filtro de la pagina -> aparece en el panel
  document.addEventListener('input', (e) => {
    if (!e.target || (e.target.id !== 'filtroApellidos' && e.target.id !== 'filtroIdentificacion')) return;
    const q = e.target.value; const pq = $('asisQ');
    if (pq) pq.value = q;
    buscarLista(q);
  }, true);
  // seleccionar una persona en la pagina (lista o mapa) -> el panel salta a ella
  let ultIdForm = ($('personaId') || {}).value || '';   // solo reaccionar a CAMBIOS hechos por el usuario
  setInterval(() => {
    const id = ($('personaId') || {}).value || '';
    if (id === ultIdForm) return;
    ultIdForm = id;
    if (!id || !S || !S.item) return;
    if ((S.item.candidatos || []).find(c => c.id === id)) return;   // es la persona actual
    accion('ir_id', id);
  }, 500);
  window.__asisLista = function (l) { LISTA = l || []; const q = $('asisQ'); if (q && q.value) buscarLista(q.value); };

  // ------------------------------------------------ API para Python
  window.__asisRender = function (estado) { ultIdForm = ($('personaId') || {}).value || ''; S = estado; revTexto = ''; revSug = []; pdfR = null; ultLat = ''; pintar(); };

  // Pasos automaticos al llegar a una persona (NO guarda nada)
  window.__asisAuto = async function () {
    if (!S || !S.item) return;
    const it = S.item;
    try {
      const f = $('filtroApellidos');
      if (f) { f.value = it.apellidos_busqueda || it.apellidos; if (typeof aplicarFiltros === 'function') aplicarFiltros(); }
    } catch (e) { console.log(e); }
    if (it.elegido) seleccionar(it.elegido);
    if (S.auto_buscar && it.busquedas && it.busquedas.length && it.elegido) {
      await buscar(it.busquedas[0]);
    }
    setTimeout(pintar, 400);
  };

  // vigilar cambios de coordenada (click en el mapa o busqueda)
  setInterval(() => {
    const lat = ($('latitud') || {}).value, lon = ($('longitud') || {}).value;
    if (lat !== ultLat || lon !== ultLon) {
      ultLat = lat; ultLon = lon;
      revTexto = ''; revSug = [];
      pdfR = null;
      if (lat && lon && !esDefecto(lat, lon)) { pedirReverso(lat, lon); accion('coord', { lat: lat, lon: lon }); }
      pintar();
    }
  }, 700);
  // repintar si cambia el barrio a mano
  document.addEventListener('change', (e) => { if (e.target && (e.target.id === 'sector2' || e.target.id === 'sector1')) pintar(); }, true);
})();
