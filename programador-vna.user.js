// ==UserScript==
// @name         Programador VNA · Calendario Dinámico
// @namespace    govi-vna
// @version      1.1.0
// @description  Arma la programación de Venta No Autorizada con reglas por polígono y la carga en bloque en el Calendario Dinámico, salteando lo que ya está cargado.
// @match        https://calendario-fiscalizacion.web.app/*
// @grant        none
// @updateURL    https://raw.githubusercontent.com/vna-auto/programador-vna/main/programador-vna.user.js
// @downloadURL  https://raw.githubusercontent.com/vna-auto/programador-vna/main/programador-vna.user.js
// @run-at       document-idle
// ==/UserScript==

(function () {
  'use strict';
  if (window.__pvna) return; window.__pvna = true;

  /* ================= configuración ================= */
  const VERSION = '1.1.0';
  const AREA = 'VNA', AREA_NOMBRE = 'Venta No Autorizada';
  const REP_MAX = 31;                     // la app deja replicar hasta 31 días por carga
  const K_PLANT = 'pvna.plantillas', K_ACT = 'pvna.actual', K_FER = 'pvna.feriados', K_EV = 'pvna.eventos';
  // Feriados nacionales que aplican en CABA (argentina.gob.ar). Se pueden editar desde el panel.
  const FERIADOS_BASE = {
    '2026-11-09': 'Visita del Papa', '2026-11-10': 'Visita del Papa (CABA)', '2026-11-23': 'Soberanía Nacional',
    '2026-12-07': 'No laborable turístico', '2026-12-08': 'Inmaculada Concepción', '2026-12-25': 'Navidad',
    '2027-01-01': 'Año Nuevo'
  };
  // Semana tipo relevada de las hojas de ruta (nov-2026). F = feriado.
  function plantillaBase() { return {
    nombre: 'VNA semana tipo',
    reglas: [
      ['avellaneda', [1, 2, 3, 4, 5], '07:00', '20:00'], ['liniers', [1, 2, 3, 4, 5], '07:00', '20:00'],
      ['once', [1, 2, 3, 4, 5], '07:30', '20:00'], ['retiro', [1, 2, 3, 4, 5], '07:00', '22:00'],
      ['constitucion', [1, 2, 3, 4, 5], '07:00', '22:00'],
      ['avellaneda', [6, 0, 'F'], '08:00', '18:00'], ['liniers', [6, 0, 'F'], '08:00', '18:00'],
      ['once', [6, 0, 'F'], '08:00', '18:00'], ['retiro', [6, 0, 'F'], '09:00', '22:00'],
      ['constitucion', [6, 0, 'F'], '09:00', '22:00']
    ].map(([p, d, h, hf]) => regla({ pols: [p], dias: d, hora: h, horaFin: hf }))
  }; }
  // ids del Calendario que usa el script: si alguno falta, la app cambió y el script se apaga solo
  const NECESARIOS = ['nueva', 'fFecha', 'fTipo', 'fModo', 'fModoPol', 'cLista', 'cSelTxt', 'fHora', 'fHoraFin', 'fEq', 'fObs', 'fNP',
    'fRep', 'fRepRes', 'rCal', 'rNext', 'rOk', 'mSave', 'mCancel', 'err', 'toast', 'back', 'uNombre', 'perm', 'app'];

  /* ================= utilidades ================= */
  const $ = id => document.getElementById(id);
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  const pad = n => String(n).padStart(2, '0');
  const iso = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  const parse = s => { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d); };
  const addDays = (d, n) => { const x = new Date(d); x.setDate(x.getDate() + n); return x; };
  const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const uid = () => Math.random().toString(36).slice(2, 9);
  const DIAS = ['Dom', 'Lun', 'Mar', 'Mié', 'Jue', 'Vie', 'Sáb'];
  const CHIPS = [[1, 'L'], [2, 'M'], [3, 'X'], [4, 'J'], [5, 'V'], [6, 'S'], [0, 'D'], ['F', 'Fer']];
  const ddmm = s => { const [, m, d] = s.split('-'); return `${+d}/${+m}`; };
  const leer = (k, def) => { try { const v = JSON.parse(localStorage.getItem(k)); return v ?? def; } catch (e) { return def; } };
  const guardar = (k, v) => { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { } };
  function regla(o = {}) { return { id: uid(), activa: true, pols: [], dias: [1, 2, 3, 4, 5], hora: '', horaFin: '', tipo: 'Venta ilegal', equipos: '', obs: '', noProg: false, ...o }; }
  function evento(o = {}) { return { id: uid(), fecha: '', pols: [], hora: '', horaFin: '', tipo: 'Venta ilegal', equipos: '', obs: '', ...o }; }
  const setV = (el, v) => { el.value = v; el.dispatchEvent(new Event('input', { bubbles: true })); el.dispatchEvent(new Event('change', { bubbles: true })); };

  /* ================= estado ================= */
  let POLS = [];                                      // [{id, nombre}]
  const nombrePol = id => POLS.find(p => p.id === id)?.nombre || id;
  let plantillas = leer(K_PLANT, null);
  if (!Array.isArray(plantillas) || !plantillas.length) plantillas = [plantillaBase()];
  let actual = structuredClone(plantillas.find(p => p.nombre === leer(K_ACT, '')) || plantillas[0]);
  let feriados = leer(K_FER, null) || { ...FERIADOS_BASE };
  let eventos = leer(K_EV, []);
  const per = proximoPeriodo();
  let previa = [];                                    // actividades calculadas
  let cargando = false, frenar = false;

  function proximoPeriodo() {   // de mañana al viernes siguiente
    const m = addDays(new Date(), 1), d = new Date(m);
    let v = addDays(d, (5 - d.getDay() + 7) % 7); if (iso(v) === iso(m) || v - m < 3 * 864e5) v = addDays(v, 7);
    return { desde: iso(m), hasta: iso(v) };
  }

  /* ================= acceso de lectura a la base (para no duplicar) ================= */
  let fb = null;
  async function base() {
    if (fb) return fb;
    const src = await fetch('/js/app.js', { cache: 'no-store' }).then(r => r.text());
    const v = (src.match(/firebasejs\/(\d+\.\d+\.\d+)/) || [])[1];
    if (!v) throw new Error('No encontré la versión de Firebase de la app');
    const A = await import(`https://www.gstatic.com/firebasejs/${v}/firebase-app.js`);
    const F = await import(`https://www.gstatic.com/firebasejs/${v}/firebase-firestore.js`);
    const app = A.getApps()[0]; if (!app) throw new Error('La app todavía no inició');
    fb = { F, db: F.getFirestore(app) };
    return fb;
  }
  async function existentes(desde, hasta) {
    const { F, db } = await base();
    const s = await F.getDocs(F.query(F.collection(db, 'actividades'), F.where('fecha', '>=', desde), F.where('fecha', '<=', hasta)));
    return s.docs.map(d => ({ id: d.id, ...d.data() })).filter(a => a.area === AREA);
  }

  /* ================= cálculo de la programación ================= */
  const claveAct = a => [a.fecha, [...a.pols].sort().join('+'), a.hora, a.horaFin, a.tipo.trim().toLowerCase()].join('|');
  const anulada = a => a.estado === 'cancelada' || a.estado === 'reprogramada';
  function erroresRegla(r) {
    const e = [];
    if (!r.pols.length) e.push('sin polígono');
    if (!r.tipo.trim()) e.push('sin tipo de trabajo');
    if (Array.isArray(r.dias) && !r.dias.length) e.push('sin días');
    if (r.hora && r.horaFin && r.horaFin <= r.hora) e.push('el horario «hasta» tiene que ser posterior');
    if (r.fecha !== undefined && !r.fecha) e.push('sin fecha');
    return e;
  }
  function calcular(desde, hasta) {
    const out = [];
    for (let d = parse(desde); iso(d) <= hasta; d = addDays(d, 1)) {
      const f = iso(d), esF = !!feriados[f];
      actual.reglas.filter(r => r.activa && !erroresRegla(r).length).forEach(r => {
        if (esF ? r.dias.includes('F') : r.dias.includes(d.getDay())) out.push({ fecha: f, pols: r.pols, hora: r.hora, horaFin: r.horaFin, tipo: r.tipo.trim(), equipos: r.equipos.trim(), obs: r.obs.trim(), noProg: !!r.noProg, origen: 'regla' });
      });
    }
    eventos.filter(e => e.fecha >= desde && e.fecha <= hasta && !erroresRegla(e).length).forEach(e =>
      out.push({ fecha: e.fecha, pols: e.pols, hora: e.hora, horaFin: e.horaFin, tipo: e.tipo.trim(), equipos: e.equipos.trim(), obs: e.obs.trim(), noProg: false, origen: 'evento' }));
    return out.sort((a, b) => a.fecha.localeCompare(b.fecha) || (a.hora || '99').localeCompare(b.hora || '99') || nombrePol(a.pols[0]).localeCompare(nombrePol(b.pols[0])));
  }
  async function armarPrevia() {
    const desde = $('pvDesde').value, hasta = $('pvHasta').value;
    if (!desde || !hasta || hasta < desde) { msg('Revisá el período: la fecha «hasta» tiene que ser igual o posterior a «desde».', 'mal'); return; }
    if ((parse(hasta) - parse(desde)) / 864e5 > 62) { msg('El período puede tener hasta 2 meses.', 'mal'); return; }
    msg('Calculando y revisando lo que ya está cargado…');
    const lista = calcular(desde, hasta);
    let ya = [];
    try { ya = (await existentes(desde, hasta)).filter(a => !anulada(a)); }
    catch (e) { console.error(e); msg('No pude leer lo ya cargado (' + e.message + '). Igual podés revisar la vista previa, pero no voy a poder evitar duplicados.', 'mal'); }
    const claves = new Set(ya.map(a => claveAct({ fecha: a.fecha, pols: a.poligonos || [], hora: a.hora || '', horaFin: a.horaFin || '', tipo: a.tipo || '' })));
    const polDia = new Set(ya.flatMap(a => (a.poligonos || []).map(p => a.fecha + '|' + p)));
    previa = lista.map(a => {
      const dup = claves.has(claveAct(a));
      const sup = !dup && a.pols.some(p => polDia.has(a.fecha + '|' + p));
      return { ...a, id: uid(), estado: dup ? 'ya' : sup ? 'sup' : 'nueva', sel: !dup };
    });
    pintarPrevia();
  }

  /* ================= carga usando el formulario de la app ================= */
  function grupos(sel) {   // mismas características en distintos días → una sola carga con «Replicar evento»
    const m = new Map();
    sel.forEach(a => { const k = [[...a.pols].sort().join('+'), a.hora, a.horaFin, a.tipo, a.equipos, a.obs, a.noProg].join('|'); (m.get(k) || m.set(k, []).get(k)).push(a); });
    const out = [];
    m.forEach(l => { l.sort((x, y) => x.fecha.localeCompare(y.fecha)); for (let i = 0; i < l.length; i += REP_MAX + 1) out.push(l.slice(i, i + REP_MAX + 1)); });
    return out;
  }
  async function cargarGrupo(g) {
    const a = g[0], fechas = g.map(x => x.fecha);
    if ($('back').classList.contains('show')) { $('mCancel').click(); await sleep(300); }
    $('nueva').click(); await sleep(450);
    if (!$('back').classList.contains('show')) throw new Error('no se abrió el formulario');
    setV($('fFecha'), fechas[0]); setV($('fTipo'), a.tipo);
    $('fModoPol').click();
    for (let i = 0; i < 40 && !a.pols.every(p => document.querySelector(`#cLista input[value="${p}"]`)); i++) await sleep(200);
    for (const p of a.pols) {
      const cb = document.querySelector(`#cLista input[value="${p}"]`); if (!cb) throw new Error('no encontré el polígono ' + nombrePol(p));
      if (!cb.checked) { cb.checked = true; cb.dispatchEvent(new Event('change', { bubbles: true })); await sleep(120); }
    }
    setV($('fHora'), a.hora); setV($('fHoraFin'), a.horaFin); setV($('fEq'), a.equipos); setV($('fObs'), a.obs);
    if ($('fNP').checked !== a.noProg) $('fNP').click();
    if (fechas.length > 1) {
      $('fRep').checked = true; $('fRep').dispatchEvent(new Event('change', { bubbles: true })); await sleep(350);
      for (const f of fechas.slice(1)) {
        for (let k = 0; k < 4 && !document.querySelector(`#rCal button[data-f="${f}"]`); k++) { $('rNext').click(); await sleep(150); }
        const b = document.querySelector(`#rCal button[data-f="${f}"]`); if (!b) throw new Error('no pude marcar el ' + ddmm(f));
        if (b.getAttribute('aria-pressed') !== 'true') { b.click(); await sleep(90); }
      }
      $('rOk').click(); await sleep(250);
    }
    // control antes de guardar
    const elegidos = document.querySelectorAll('#cLista input:checked').length;
    if ($('fFecha').value !== fechas[0] || $('fHora').value !== a.hora || $('fHoraFin').value !== a.horaFin || elegidos !== a.pols.length)
      throw new Error('el formulario no quedó como esperaba');
    if ($('err').textContent) throw new Error($('err').textContent);
    const t = $('toast'); t.className = 'toast'; t.textContent = '';
    $('mSave').click();
    for (let i = 0; i < 75; i++) { await sleep(200); if (t.classList.contains('show') || $('err').textContent) break; }
    if ($('err').textContent) throw new Error($('err').textContent);
    if (!/Guardado/.test(t.textContent)) throw new Error('no se confirmó el guardado');
  }
  async function cargar() {
    const sel = previa.filter(a => a.sel);
    if (!sel.length) { msg('No hay nada marcado para cargar.', 'mal'); return; }
    const gs = grupos(sel);
    cargando = true; frenar = false; pintarBotones();
    let ok = 0, okAct = 0; const fallas = [];
    for (let i = 0; i < gs.length; i++) {
      if (frenar) break;
      const g = gs[i];
      msg(`Cargando ${i + 1} de ${gs.length}: ${g[0].pols.map(nombrePol).join(', ')} ${g[0].hora}–${g[0].horaFin} (${g.length} día${g.length > 1 ? 's' : ''})…`);
      $('pvBarra').style.width = (100 * i / gs.length) + '%';
      try { await cargarGrupo(g); ok++; okAct += g.length; g.forEach(a => { a.estado = 'cargada'; a.sel = false; }); }
      catch (e) { console.error(e); fallas.push(`${g[0].pols.map(nombrePol).join(', ')} ${g[0].hora}–${g[0].horaFin}: ${e.message}`); if ($('back').classList.contains('show')) $('mCancel').click(); await sleep(400); }
      await sleep(500);
    }
    $('pvBarra').style.width = '100%';
    cargando = false; pintarBotones(); pintarPrevia(false);
    msg(`${frenar ? 'Frenado. ' : ''}Cargadas ${okAct} actividades (${ok} guardados).${fallas.length ? ' Fallaron ' + fallas.length + ': ' + fallas.join(' · ') : ''}`, fallas.length ? 'mal' : 'ok');
  }

  /* ================= interfaz ================= */
  const CSS = `
  #pvBtn{margin-left:6px}
  #pvBack{position:fixed;inset:0;background:rgba(15,23,42,.5);z-index:2500;display:none;align-items:flex-start;justify-content:center;padding:24px 12px;overflow:auto}
  #pvBack.show{display:flex}
  #pv{background:#fff;color:#1b2733;border-radius:12px;width:min(1260px,100%);box-shadow:0 20px 50px rgba(0,0,0,.3);font:14px "Segoe UI",system-ui,sans-serif}
  #pv .top{background:#5e7f96;color:#fff;padding:14px 18px;border-radius:12px 12px 0 0;display:flex;align-items:center;gap:10px}
  #pv .top h2{margin:0;font-size:17px;flex:1}#pv .top small{opacity:.8}
  #pv .top button{background:none;border:0;color:#fff;font-size:22px;cursor:pointer}
  #pv section{padding:14px 18px;border-bottom:1px solid #dde3ea}
  #pv h3{margin:0 0 10px;font-size:14px;text-transform:uppercase;letter-spacing:.04em;color:#64748b}
  #pv .fila{display:flex;flex-wrap:wrap;gap:10px;align-items:center}
  #pv input,#pv select{border:1px solid #dde3ea;border-radius:6px;padding:6px 8px;font:inherit;background:#fff;color:inherit}
  #pv input[type=time]{width:92px;padding:5px 4px}#pv input.tx{width:108px}
  #pv .b{border:1px solid #dde3ea;background:#fff;border-radius:6px;padding:6px 12px;cursor:pointer;font:inherit}
  #pv .b:hover{background:#eef2f6}#pv .b:disabled{opacity:.5;cursor:default}
  #pv .b.pri{background:#0b5a7a;border-color:#0b5a7a;color:#fff}#pv .b.del{color:#b42318}
  #pv table{width:100%;border-collapse:collapse}
  #pv th{text-align:left;font-size:12px;color:#64748b;font-weight:600;padding:4px 6px;border-bottom:1px solid #dde3ea}
  #pv td{padding:5px 6px;border-bottom:1px solid #f1f4f7;vertical-align:middle}
  #pv tr.off td{opacity:.45}#pv tr.mal td{background:#fdecea}
  #pv .dias{display:inline-flex;gap:3px}
  #pv .dias button{width:30px;height:28px;border:1px solid #dde3ea;background:#fff;border-radius:5px;cursor:pointer;font-size:12px;padding:0}
  #pv .dias button[data-d=F]{width:38px}
  #pv .dias button.on{background:#5e7f96;border-color:#5e7f96;color:#fff}
  #pv .pols{display:flex;flex-wrap:wrap;gap:4px;align-items:center}
  #pv .pvchip{background:#5e7f96;color:#fff;border-radius:12px;padding:2px 8px;font-size:12px;cursor:pointer;white-space:nowrap}
  #pv .pvchip:after{content:" ×";opacity:.7}
  #pv .pols select{width:120px;padding:4px 6px}
  #pv .tabla{overflow-x:auto}
  #pv .tag{font-size:11px;font-weight:700;border-radius:4px;padding:1px 6px}
  #pv .tag.nueva{background:#e3f4ea;color:#17663a}#pv .tag.ya{background:#eef2f6;color:#64748b}#pv .tag.sup{background:#fff4d6;color:#8a5a00}#pv .tag.cargada{background:#d6eefc;color:#0b5a7a}
  #pv .fer{display:flex;flex-wrap:wrap;gap:6px}#pv .fer span{background:#fbeaea;border-radius:12px;padding:2px 8px;font-size:12px}
  #pv .fer span b{cursor:pointer;margin-left:4px}
  #pv .res{font-size:13px;color:#64748b;margin-top:8px}
  #pv .pie{position:sticky;bottom:0;background:#fff;padding:12px 18px;border-top:1px solid #dde3ea;border-radius:0 0 12px 12px;display:flex;gap:10px;align-items:center;flex-wrap:wrap}
  #pv .msg{flex:1;font-size:13px}#pv .msg.ok{color:#17663a}#pv .msg.mal{color:#b42318}
  #pv .barra{height:4px;background:#eef2f6;border-radius:2px;overflow:hidden;width:100%}#pv .barra i{display:block;height:100%;width:0;background:#0b5a7a;transition:width .3s}
  #pv .dia td{background:#f6f8fa;font-weight:600;font-size:12.5px}
  #pv details summary{cursor:pointer;color:#0b5a7a;font-size:13px}
  #pv textarea{width:100%;min-height:80px;font:12px Consolas,monospace;border:1px solid #dde3ea;border-radius:6px}
  `;

  function montar() {
    if ($('pvBack')) return;
    const st = document.createElement('style'); st.textContent = CSS; document.head.appendChild(st);
    const btn = document.createElement('button'); btn.id = 'pvBtn'; btn.className = 'btn'; btn.type = 'button'; btn.textContent = '📋 Programar';
    btn.title = 'Programador VNA: cargar la semana o el mes en bloque';
    $('nueva').insertAdjacentElement('afterend', btn);
    btn.onclick = abrir;
    const back = document.createElement('div'); back.id = 'pvBack';
    back.innerHTML = `<div id="pv" role="dialog" aria-modal="true" aria-labelledby="pvT">
      <div class="top"><h2 id="pvT">Programar Venta No Autorizada</h2><small>v${VERSION}</small><button id="pvX" aria-label="Cerrar">×</button></div>
      <section><h3>1 · Período</h3>
        <div class="fila"><label>Desde <input type="date" id="pvDesde"></label><label>Hasta <input type="date" id="pvHasta"></label>
          <button class="b" data-per="sem">Próxima semana</button><button class="b" data-per="vie">Hasta el próximo viernes</button><button class="b" data-per="mes">Mes que viene</button></div>
        <div class="res">Feriados (se programan con las reglas que tienen «Fer»):</div>
        <div class="fila" style="margin-top:6px"><div class="fer" id="pvFer"></div><input type="date" id="pvFerN" title="Agregar feriado"><input class="tx" id="pvFerD" placeholder="Motivo"><button class="b" id="pvFerA">+ Feriado</button></div>
      </section>
      <section><h3>2 · Reglas</h3>
        <div class="fila" style="margin-bottom:10px">Plantilla <select id="pvPl"></select>
          <button class="b" id="pvPlG">Guardar</button><button class="b" id="pvPlC">Guardar como…</button><button class="b del" id="pvPlB">Borrar</button></div>
        <div class="tabla"><table><thead><tr><th></th><th>Polígono</th><th>Días</th><th>Desde</th><th>Hasta</th><th>Tipo de trabajo</th><th>Equipos</th><th>Observaciones</th><th></th></tr></thead><tbody id="pvReglas"></tbody></table></div>
        <button class="b" id="pvRA" style="margin-top:8px">+ Regla</button>
        <h3 style="margin-top:16px">Eventos sueltos (partidos, operativos especiales)</h3>
        <div class="tabla"><table><thead><tr><th>Fecha</th><th>Polígono</th><th>Desde</th><th>Hasta</th><th>Tipo de trabajo</th><th>Equipos</th><th>Observaciones</th><th></th></tr></thead><tbody id="pvEv"></tbody></table></div>
        <button class="b" id="pvEA" style="margin-top:8px">+ Evento</button>
        <details style="margin-top:12px"><summary>Compartir plantilla con otra PC</summary>
          <p class="res">Copiá este texto y pegalo en el Programador de la otra PC (incluye reglas, eventos y feriados).</p>
          <textarea id="pvJson"></textarea><div class="fila" style="margin-top:6px"><button class="b" id="pvJsonC">Copiar</button><button class="b" id="pvJsonP">Usar el texto pegado</button></div></details>
      </section>
      <section><h3>3 · Vista previa</h3><div id="pvPrev" class="res">Tocá «Ver vista previa» para calcular las actividades del período y compararlas con lo que ya está en el Calendario.</div></section>
      <div class="pie"><div class="barra"><i id="pvBarra"></i></div><div class="msg" id="pvMsg"></div>
        <button class="b" id="pvVer">Ver vista previa</button><button class="b" id="pvFrenar" hidden>Frenar</button><button class="b pri" id="pvCargar" disabled>Cargar</button></div>
    </div>`;
    document.body.appendChild(back);
    $('pvX').onclick = cerrar; back.addEventListener('mousedown', e => { if (e.target === back) cerrar(); });
    document.addEventListener('keydown', e => { if (e.key === 'Escape' && back.classList.contains('show') && !cargando) { e.stopPropagation(); cerrar(); } }, true);
    $('pvDesde').value = per.desde; $('pvHasta').value = per.hasta;
    back.querySelectorAll('[data-per]').forEach(b => b.onclick = () => { const p = periodo(b.dataset.per); $('pvDesde').value = p.desde; $('pvHasta').value = p.hasta; invalidar(); });
    ['pvDesde', 'pvHasta'].forEach(id => $(id).addEventListener('change', invalidar));
    $('pvFerA').onclick = () => { const f = $('pvFerN').value; if (!f) return; feriados[f] = $('pvFerD').value.trim() || 'Feriado'; guardar(K_FER, feriados); $('pvFerN').value = ''; $('pvFerD').value = ''; pintarFer(); invalidar(); };
    $('pvFer').onclick = e => { const b = e.target.closest('b[data-f]'); if (!b) return; delete feriados[b.dataset.f]; guardar(K_FER, feriados); pintarFer(); invalidar(); };
    $('pvPl').onchange = e => { const p = plantillas.find(x => x.nombre === e.target.value); if (p) { actual = structuredClone(p); guardar(K_ACT, p.nombre); pintarReglas(); invalidar(); } };
    $('pvPlG').onclick = () => { const i = plantillas.findIndex(x => x.nombre === actual.nombre); if (i >= 0) plantillas[i] = structuredClone(actual); else plantillas.push(structuredClone(actual)); guardar(K_PLANT, plantillas); pintarPl(); msg(`Plantilla «${actual.nombre}» guardada.`, 'ok'); };
    $('pvPlC').onclick = () => { const n = (prompt('Nombre de la plantilla nueva:', actual.nombre + ' (copia)') || '').trim(); if (!n) return; actual = { ...structuredClone(actual), nombre: n }; plantillas = plantillas.filter(x => x.nombre !== n).concat(structuredClone(actual)); guardar(K_PLANT, plantillas); guardar(K_ACT, n); pintarPl(); msg(`Plantilla «${n}» guardada.`, 'ok'); };
    $('pvPlB').onclick = () => { if (plantillas.length < 2) { msg('Tiene que quedar al menos una plantilla.', 'mal'); return; } if (!confirm(`¿Borrar la plantilla «${actual.nombre}»?`)) return; plantillas = plantillas.filter(x => x.nombre !== actual.nombre); guardar(K_PLANT, plantillas); actual = structuredClone(plantillas[0]); guardar(K_ACT, actual.nombre); pintarPl(); pintarReglas(); invalidar(); };
    $('pvRA').onclick = () => { actual.reglas.push(regla()); pintarReglas(); invalidar(); };
    $('pvEA').onclick = () => { eventos.push(evento({ fecha: $('pvDesde').value })); guardar(K_EV, eventos); pintarEv(); invalidar(); };
    enlazarTabla('pvReglas', () => actual.reglas, false);
    enlazarTabla('pvEv', () => eventos, true);
    $('pvJsonC').onclick = async () => { try { await navigator.clipboard.writeText($('pvJson').value); msg('Texto copiado.', 'ok'); } catch (e) { $('pvJson').select(); msg('Seleccioné el texto: copialo con Ctrl+C.'); } };
    $('pvJsonP').onclick = () => {
      try { const j = JSON.parse($('pvJson').value); if (!j || !Array.isArray(j.reglas)) throw 0;
        actual = { nombre: String(j.nombre || 'Importada'), reglas: j.reglas.map(r => regla({ ...r, id: uid() })) };
        if (j.feriados && typeof j.feriados === 'object') { feriados = j.feriados; guardar(K_FER, feriados); }
        if (Array.isArray(j.eventos)) { eventos = j.eventos.map(e => evento({ ...e, id: uid() })); guardar(K_EV, eventos); }
        plantillas = plantillas.filter(x => x.nombre !== actual.nombre).concat(structuredClone(actual)); guardar(K_PLANT, plantillas); guardar(K_ACT, actual.nombre);
        pintarPl(); pintarReglas(); pintarEv(); pintarFer(); invalidar(); msg(`Plantilla «${actual.nombre}» importada.`, 'ok');
      } catch (e) { msg('El texto pegado no es una plantilla válida.', 'mal'); }
    };
    $('pvVer').onclick = armarPrevia;
    $('pvCargar').onclick = () => {
      const n = previa.filter(a => a.sel).length, g = grupos(previa.filter(a => a.sel)).length;
      if (confirm(`Se van a cargar ${n} actividades en el Calendario (${g} guardados, aprox. ${Math.ceil(g * 4 / 60)} min). ¿Seguimos?`)) cargar();
    };
    $('pvFrenar').onclick = () => { frenar = true; msg('Frenando después del guardado en curso…'); };
    $('pvPrev').addEventListener('change', e => { const c = e.target.closest('input[data-a]'); if (!c) return; const a = previa.find(x => x.id === c.dataset.a); if (a) { a.sel = c.checked; resumen(); } });
  }

  function periodo(t) {
    const hoy = new Date();
    if (t === 'vie') return proximoPeriodo();
    if (t === 'sem') { const l = addDays(hoy, ((8 - hoy.getDay()) % 7) || 7); return { desde: iso(l), hasta: iso(addDays(l, 6)) }; }
    const a = new Date(hoy.getFullYear(), hoy.getMonth() + 1, 1); return { desde: iso(a), hasta: iso(new Date(a.getFullYear(), a.getMonth() + 1, 0)) };
  }
  function enlazarTabla(id, lista, esEvento) {
    const t = $(id);
    const fila = el => lista().find(r => r.id === el.closest('tr')?.dataset.id);
    const listo = () => { if (esEvento) guardar(K_EV, eventos); invalidar(); };
    t.addEventListener('input', e => { const k = e.target.dataset.k, r = fila(e.target); if (!k || !r) return; r[k] = e.target.type === 'checkbox' ? e.target.checked : e.target.value; marcarErr(e.target.closest('tr'), r); listo(); });
    t.addEventListener('change', e => { if (e.target.dataset.a !== 'pol') return; const r = fila(e.target); if (r && e.target.value && !r.pols.includes(e.target.value)) r.pols.push(e.target.value); e.target.value = ''; esEvento ? pintarEv() : pintarReglas(); listo(); });
    t.addEventListener('click', e => {
      const r = fila(e.target); if (!r) return;
      const d = e.target.closest('[data-d]'); if (d) { const v = d.dataset.d === 'F' ? 'F' : +d.dataset.d; r.dias = r.dias.includes(v) ? r.dias.filter(x => x !== v) : [...r.dias, v]; d.classList.toggle('on'); marcarErr(d.closest('tr'), r); listo(); return; }
      const c = e.target.closest('.pvchip[data-p]'); if (c) { r.pols = r.pols.filter(p => p !== c.dataset.p); esEvento ? pintarEv() : pintarReglas(); listo(); return; }
      if (e.target.closest('[data-x]')) { const l = lista(); l.splice(l.indexOf(r), 1); esEvento ? pintarEv() : pintarReglas(); listo(); return; }
      if (e.target.closest('[data-dup]')) { const l = lista(); l.splice(l.indexOf(r) + 1, 0, { ...structuredClone(r), id: uid() }); esEvento ? pintarEv() : pintarReglas(); listo(); }
    });
  }
  const marcarErr = (tr, r) => { const e = erroresRegla(r); tr.classList.toggle('mal', !!e.length && (r.activa !== false)); tr.title = e.join(' · '); };
  const selPol = r => `<div class="pols">${r.pols.map(p => `<span class="pvchip" data-p="${esc(p)}" title="Quitar">${esc(nombrePol(p))}</span>`).join('')}
      <select data-a="pol"><option value="">+ polígono</option>${POLS.filter(p => !r.pols.includes(p.id)).map(p => `<option value="${esc(p.id)}">${esc(p.nombre)}</option>`).join('')}</select></div>`;
  const comunes = r => `<td><input type="time" data-k="hora" value="${esc(r.hora)}"></td><td><input type="time" data-k="horaFin" value="${esc(r.horaFin)}"></td>
      <td><input class="tx" data-k="tipo" value="${esc(r.tipo)}" maxlength="150"></td><td><input class="tx" data-k="equipos" value="${esc(r.equipos)}" maxlength="300" placeholder="opcional"></td>
      <td><input class="tx" data-k="obs" value="${esc(r.obs)}" maxlength="1000" placeholder="opcional"></td>`;
  function pintarReglas() {
    $('pvReglas').innerHTML = actual.reglas.map(r => `<tr data-id="${r.id}" class="${r.activa ? '' : 'off'}">
      <td><input type="checkbox" data-k="activa" ${r.activa ? 'checked' : ''} title="Activa"></td><td>${selPol(r)}</td>
      <td><div class="dias">${CHIPS.map(([v, t]) => `<button type="button" data-d="${v}" class="${r.dias.includes(v) ? 'on' : ''}" title="${v === 'F' ? 'Feriados' : DIAS[v]}">${t}</button>`).join('')}</div></td>
      ${comunes(r)}<td style="white-space:nowrap"><button class="b" data-dup title="Duplicar">⧉</button> <button class="b del" data-x title="Borrar">✕</button></td></tr>`).join('')
      || '<tr><td colspan="9" class="res">Sin reglas.</td></tr>';
    $('pvReglas').querySelectorAll('tr[data-id]').forEach(tr => marcarErr(tr, actual.reglas.find(r => r.id === tr.dataset.id)));
    $('pvReglas').querySelectorAll('input[data-k=activa]').forEach(c => c.addEventListener('change', () => c.closest('tr').classList.toggle('off', !c.checked)));
    json();
  }
  function pintarEv() {
    $('pvEv').innerHTML = eventos.map(r => `<tr data-id="${r.id}"><td><input type="date" data-k="fecha" value="${esc(r.fecha)}"></td><td>${selPol(r)}</td>
      ${comunes(r)}<td><button class="b del" data-x title="Borrar">✕</button></td></tr>`).join('') || '<tr><td colspan="8" class="res">Sin eventos.</td></tr>';
    $('pvEv').querySelectorAll('tr[data-id]').forEach(tr => marcarErr(tr, eventos.find(r => r.id === tr.dataset.id)));
    json();
  }
  function pintarFer() {
    $('pvFer').innerHTML = Object.keys(feriados).sort().filter(f => f >= iso(addDays(new Date(), -30))).map(f => `<span>${DIAS[parse(f).getDay()]} ${ddmm(f)}/${f.slice(2, 4)} · ${esc(feriados[f])}<b data-f="${f}" title="Quitar">×</b></span>`).join('') || '<span>Sin feriados cargados</span>';
    json();
  }
  function pintarPl() { $('pvPl').innerHTML = plantillas.map(p => `<option ${p.nombre === actual.nombre ? 'selected' : ''}>${esc(p.nombre)}</option>`).join('') + (plantillas.some(p => p.nombre === actual.nombre) ? '' : `<option selected>${esc(actual.nombre)} (sin guardar)</option>`); }
  function json() { if ($('pvJson')) $('pvJson').value = JSON.stringify({ nombre: actual.nombre, reglas: actual.reglas.map(({ id, ...r }) => r), eventos: eventos.map(({ id, ...e }) => e), feriados }, null, 1); }
  function invalidar() { if (cargando) return; previa = []; $('pvCargar').disabled = true; $('pvPrev').innerHTML = 'Hubo cambios: tocá «Ver vista previa» para recalcular.'; json(); }

  function pintarPrevia(limpiarMsg = true) {
    if (!previa.length) { $('pvPrev').innerHTML = 'Con estas reglas no queda ninguna actividad en el período.'; resumen(); return; }
    let h = '<table><thead><tr><th style="width:30px"></th><th>Polígono</th><th>Horario</th><th>Tipo</th><th>Equipos</th><th>Estado</th></tr></thead><tbody>', dia = '';
    previa.forEach(a => {
      if (a.fecha !== dia) { dia = a.fecha; h += `<tr class="dia"><td colspan="6">${DIAS[parse(dia).getDay()]} ${ddmm(dia)}${feriados[dia] ? ' · feriado: ' + esc(feriados[dia]) : ''}</td></tr>`; }
      const tag = { nueva: 'nueva', ya: 'ya estaba', sup: 'superpuesta', cargada: 'cargada' }[a.estado];
      h += `<tr class="${a.sel ? '' : 'off'}"><td><input type="checkbox" data-a="${a.id}" ${a.sel ? 'checked' : ''} ${a.estado === 'cargada' ? 'disabled' : ''}></td>
        <td>${esc(a.pols.map(nombrePol).join(', '))}</td><td>${esc(a.hora)}${a.horaFin ? '–' + esc(a.horaFin) : ''}</td><td>${esc(a.tipo)}</td><td>${esc(a.equipos) || '—'}</td>
        <td><span class="tag ${a.estado}" title="${a.estado === 'sup' ? 'Ese día ya hay otra actividad en el mismo polígono con otro horario' : a.estado === 'ya' ? 'Ya está cargada igual: no se vuelve a cargar' : ''}">${tag}</span></td></tr>`;
    });
    $('pvPrev').innerHTML = h + '</tbody></table>';
    $('pvPrev').querySelectorAll('input[data-a]').forEach(c => c.addEventListener('change', () => c.closest('tr').classList.toggle('off', !c.checked)));
    resumen(limpiarMsg);
  }
  function resumen(limpiar = true) {
    const sel = previa.filter(a => a.sel), n = s => previa.filter(a => a.estado === s).length;
    $('pvCargar').disabled = cargando || !sel.length;
    $('pvCargar').textContent = sel.length ? `Cargar ${sel.length} actividades` : 'Cargar';
    if (limpiar && previa.length) msg(`${n('nueva')} nuevas · ${n('ya')} ya estaban (no se cargan) · ${n('sup')} superpuestas${n('cargada') ? ' · ' + n('cargada') + ' cargadas' : ''} → ${sel.length} marcadas, ${grupos(sel).length} guardados.`);
  }
  function pintarBotones() { $('pvFrenar').hidden = !cargando; $('pvVer').disabled = cargando; $('pvCargar').disabled = cargando || !previa.some(a => a.sel); $('pvX').disabled = cargando; }
  function msg(t, c = '') { const m = $('pvMsg'); if (m) { m.textContent = t; m.className = 'msg ' + c; } }

  async function abrir() {
    if (!POLS.length) {
      try { const l = await fetch('/data/poligonos_vna.json').then(r => r.json()); POLS = l.map(p => ({ id: p.id, nombre: p.nombre })); }
      catch (e) { alert('No pude cargar la lista de polígonos. Revisá la conexión.'); return; }
    }
    pintarPl(); pintarReglas(); pintarEv(); pintarFer(); invalidar();
    $('pvBack').classList.add('show'); msg('');
  }
  function cerrar() { if (cargando) return; $('pvBack').classList.remove('show'); }

  /* ================= arranque ================= */
  function revisar() {
    const faltan = NECESARIOS.filter(id => !$(id));
    const logueado = $('app') && !$('app').hidden && $('uNombre')?.textContent === AREA_NOMBRE && !$('nueva').hidden;
    const b = $('pvBtn');
    if (faltan.length) { if (b) b.remove(); if (!revisar.aviso) { revisar.aviso = true; console.warn('[Programador VNA] El Calendario cambió; faltan: ' + faltan.join(', ')); } return; }
    if (logueado) { montar(); $('pvBtn').hidden = false; } else if (b) { b.hidden = true; cerrar(); }
  }
  new MutationObserver(revisar).observe(document.body, { subtree: true, attributes: true, attributeFilter: ['hidden'], childList: false });
  setInterval(revisar, 3000); revisar();
})();
