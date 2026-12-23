// 18/12: "Preguntar" — la IA (Claude) contesta con los datos que ya tiene la app: bancos, disponible, Cash, impuestos,
// planes de pago, ECHEQ y cheques de financiación. Solo lee: no cambia nada. La llamada pasa por la función "preguntar" de Supabase.
(function () {
  const T = window.TES; if (!T) return;
  const $ = T.$, esc = T.esc;
  const css = document.createElement('style');
  css.textContent = `.ia-fondo{position:fixed;inset:0;background:rgba(3,10,16,.35);z-index:1000;display:flex;justify-content:flex-end;align-items:flex-end;padding:0 14px calc(env(safe-area-inset-bottom) + 14px) 0;box-sizing:border-box}
  .ia{width:360px;max-width:calc(100vw - 28px);height:520px;max-height:calc(100dvh - 40px);background:#0b1d2a;border:1px solid var(--line);border-radius:16px;display:flex;flex-direction:column;overflow:hidden;box-sizing:border-box;box-shadow:0 10px 30px rgba(0,0,0,.5)}
  .ia *{box-sizing:border-box}
  .ia h2{margin:0;padding:8px 8px 8px 12px;font-size:15px;display:flex;justify-content:space-between;align-items:center;border-bottom:1px solid var(--line)}
  .ia-x{width:32px;height:32px;flex:none;border-radius:50%;border:1px solid var(--line);background:#12384d;color:#fff;font-size:16px;line-height:1;cursor:pointer}
  @media(max-width:600px){.ia-fondo{padding:0 0 calc(env(safe-area-inset-bottom) + 8px);justify-content:center}.ia{width:calc(100vw - 16px);max-width:calc(100vw - 16px);height:62dvh}}
  .ia-msgs{flex:1;overflow:auto;padding:10px 12px;display:flex;flex-direction:column;gap:10px}
  .ia-m{padding:8px 10px;border-radius:12px;line-height:1.4;font-size:13px;white-space:pre-wrap;overflow-wrap:anywhere;max-width:92%}
  .ia-m.yo{align-self:flex-end;background:#12384d}.ia-m.ia-r{align-self:flex-start;background:#0f2a3b;border:1px solid var(--line)}
  .ia-m.err{border-color:var(--neg);color:var(--neg)}.ia-m b{color:#fff}
  .ia-ej{display:flex;flex-wrap:wrap;gap:6px}.ia-ej button{font-size:12px}
  .ia form{display:flex;gap:6px;padding:8px 10px;border-top:1px solid var(--line)}.ia form .btn{flex:none;padding:6px 12px}
  .ia textarea{flex:1;min-width:0;resize:none;height:40px;font-size:14px!important;background:#07131d;color:var(--ink);border:1px solid var(--line);border-radius:10px;padding:8px;font:inherit}
  .ia small.n{display:block;color:var(--mut);padding:0 12px 6px;font-size:10px}`;
  css.textContent += `
  .ia-robot{position:fixed;right:16px;bottom:calc(env(safe-area-inset-bottom) + 16px);width:46px;height:46px;border-radius:50%;border:2px solid #fff;background:#0f2a3b;
    box-shadow:0 6px 18px rgba(0,0,0,.45),0 0 0 3px rgba(62,199,244,.25);padding:3px;cursor:pointer;z-index:900;animation:ia-flota 3s ease-in-out infinite}
  .ia-robot:active{transform:scale(.94)}
  .ia-robot .ojos{animation:ia-parpadeo 4s infinite;transform-origin:32px 29px}
  .ia-globo{position:fixed;right:70px;bottom:calc(env(safe-area-inset-bottom) + 22px);background:#fff;color:#0b2f4a;font-weight:700;font-size:12px;padding:6px 10px;border-radius:14px 14px 4px 14px;
    box-shadow:0 4px 14px rgba(0,0,0,.35);z-index:900;cursor:pointer;animation:ia-aparece .4s ease-out}
  @keyframes ia-flota{0%,100%{translate:0 0}50%{translate:0 -5px}}
  @keyframes ia-parpadeo{0%,92%,100%{transform:scaleY(1)}95%{transform:scaleY(.1)}}
  @keyframes ia-aparece{from{opacity:0;translate:10px 0}to{opacity:1;translate:0 0}}
  main,.mn{padding-bottom:72px}
  @media (prefers-reduced-motion:reduce){.ia-robot,.ia-robot .ojos,.ia-globo{animation:none}}`;
  document.head.appendChild(css);
  const ROBOT = `<svg viewBox="0 0 64 64" width="100%" height="100%" aria-hidden="true">
      <line x1="32" y1="6" x2="32" y2="14" stroke="#0b2f4a" stroke-width="3" stroke-linecap="round"/><circle cx="32" cy="6" r="4.5" fill="#dd287a"/>
      <rect x="6" y="26" width="6" height="12" rx="3" fill="#0b2f4a"/><rect x="52" y="26" width="6" height="12" rx="3" fill="#0b2f4a"/>
      <rect x="10" y="13" width="44" height="36" rx="16" fill="#3ec7f4" stroke="#0b2f4a" stroke-width="2.5"/>
      <rect x="16" y="20" width="32" height="20" rx="10" fill="#fff"/>
      <g class="ojos"><circle cx="25" cy="29" r="3.6" fill="#0b2f4a"/><circle cx="39" cy="29" r="3.6" fill="#0b2f4a"/><circle cx="26.2" cy="27.8" r="1.2" fill="#fff"/><circle cx="40.2" cy="27.8" r="1.2" fill="#fff"/></g>
      <path d="M26 35 q6 5 12 0" fill="none" stroke="#dd287a" stroke-width="2.6" stroke-linecap="round"/>
      <circle cx="19" cy="36" r="2.2" fill="#ff9ec8" opacity=".8"/><circle cx="45" cy="36" r="2.2" fill="#ff9ec8" opacity=".8"/>
      <rect x="22" y="49" width="20" height="11" rx="5" fill="#0b2f4a"/><text x="32" y="58" text-anchor="middle" font-family="Arial Black,Arial,sans-serif" font-weight="900" font-size="9" fill="#3ec7f4">G</text>
    </svg>`;

  const historia = []; let cache = null, cacheT = 0, pendiente = null;
  // cuando terminan los robots que pidió la IA, se retoma la pregunta (aunque el cuadro esté cerrado, al reabrirlo se ve)
  const prevFin = T.alTerminar;
  T.alTerminar = (bs) => {
    if (prevFin) prevFin(bs);
    if (!pendiente) return; const p = pendiente; pendiente = null;
    const i = historia.findIndex((m) => m.espera); if (i >= 0) historia.splice(i, 1);
    cache = null;
    if (!document.querySelector('.ia-fondo')) abrir();
    setTimeout(() => { const q = document.getElementById('iaQ'), fm = document.getElementById('iaF'); if (!q || !fm) return;
      q.value = `Ya terminó la consulta del robot (${bs.join(', ')}). Con los datos actualizados respondé: ${p.pregunta}`; fm.requestSubmit(); }, 400);
  };
  const EJ = ['¿Cuánto disponible tenemos hoy por banco?', '¿Qué semana se complica y cuánto falta?', '¿Qué vence mañana?', '¿Cuánto vence de financiación esta semana por banco?', '¿Qué cuotas de planes están sin pagar?', '¿Cómo están los ECHEQ de hoy?'];

  async function juntarDatos() {
    if (cache && Date.now() - cacheT < 5 * 60e3) return cache;
    const d = { hoy: new Date().toLocaleString('es-AR', { timeZone: 'America/Argentina/Buenos_Aires' }) };
    try { d.bancos = T.datosBancosIA(); } catch (e) { d.bancos = { error: 'no cargado' }; }
    try { Object.assign(d, await T.flujoIA()); } catch (e) { d.cash = { error: String(e.message || e) }; }
    try { if (T.echeqIA) d.echeq = await T.echeqIA(); } catch (e) {}
    cache = d; cacheT = Date.now(); return d;
  }
  const formato = (t) => esc(t).replace(/\*\*(.+?)\*\*/g, '<b>$1</b>');

  function abrir() {
    const f = document.createElement('div'); f.className = 'ia-fondo';
    f.innerHTML = `<div class="ia" role="dialog" aria-label="Preguntar a la IA"><h2><span style="display:flex;align-items:center;gap:10px"><span style="width:26px;height:26px;display:inline-block">${ROBOT}</span>Globi, tu ayudante</span> <button class="ia-x" type="button" data-cerrar aria-label="Cerrar">✕</button></h2>
      <div class="ia-msgs" id="iaMsgs"></div>
      <small class="n">La IA contesta con los datos de la app (bancos, Cash, impuestos, ECHEQ). No cambia nada. Puede equivocarse: los números importantes, confirmalos en la pantalla.</small>
      <form id="iaF"><textarea id="iaQ" placeholder="Escribí tu pregunta…" aria-label="Pregunta"></textarea><button class="btn pri" type="submit">Enviar</button></form></div>`;
    document.body.appendChild(f); if ($('btnIA')) $('btnIA').hidden = true;
    // se cierra con la ✕, tocando afuera, con "atrás" del celu o con Esc
    let cerrado = false;
    const cerrar = (desdeAtras) => { if (cerrado) return; cerrado = true; f.remove(); if ($('btnIA')) $('btnIA').hidden = false; removeEventListener('popstate', alAtras); removeEventListener('keydown', alEsc); if (!desdeAtras && history.state && history.state.ia) history.back(); };
    const alAtras = () => cerrar(true), alEsc = (e) => { if (e.key === 'Escape') cerrar(); };
    history.pushState({ ia: 1 }, ''); addEventListener('popstate', alAtras); addEventListener('keydown', alEsc);
    f.addEventListener('click', (e) => { if (e.target === f || e.target.closest('[data-cerrar]')) cerrar(); });
    const msgs = f.querySelector('#iaMsgs'), q = f.querySelector('#iaQ');
    const pintar = () => {
      msgs.innerHTML = historia.length ? historia.map((m) => `<div class="ia-m ${m.rol === 'user' ? 'yo' : 'ia-r'} ${m.err ? 'err' : ''}">${formato(m.texto)}</div>`).join('')
        : `<div class="ia-m ia-r">¡Hola! Soy Globi 🤖 Preguntame lo que quieras sobre los bancos, el Cash, los impuestos o los ECHEQ.</div><div class="ia-ej">${EJ.map((x) => `<button class="chip2" type="button" data-ej="${esc(x)}">${esc(x)}</button>`).join('')}</div>`;
      msgs.scrollTop = msgs.scrollHeight;
    };
    msgs.addEventListener('click', (e) => { const b = e.target.closest('[data-ej]'); if (b) { q.value = b.dataset.ej; enviar(); } });
    async function enviar() {
      const pregunta = q.value.trim(); if (!pregunta) return;
      q.value = ''; historia.push({ rol: 'user', texto: pregunta }); historia.push({ rol: 'assistant', texto: 'Pensando…', espera: true }); pintar();
      try {
        const datos = await juntarDatos();
        const prev = historia.filter((m) => !m.espera && !m.err).slice(0, -1).map(({ rol, texto }) => ({ rol, texto }));
        const { data, error } = await T.sb.functions.invoke('preguntar', { body: { pregunta, historia: prev, datos } });
        let msg = data && data.texto;
        if (error) { let m = error.message; try { const j = await error.context.json(); if (j && j.error) m = j.error; } catch (x) {} throw new Error(m); }
        historia.pop(); historia.push({ rol: 'assistant', texto: msg || '(sin respuesta)' });
        // 23/12 Carla: la IA puede pedir que un robot consulte el banco; cuando termina, vuelve a preguntar sola
        const rob = (data && data.actualizar || []).filter(Boolean);
        if (rob.length) esperarRobots(rob, pregunta);
      } catch (e) { historia.pop(); historia.push({ rol: 'assistant', texto: 'No pude responder: ' + (e.message || e), err: true }); }
      pintar();
    }
    function esperarRobots(rob, pregunta) {
      historia.push({ rol: 'assistant', texto: '⏳ Consultando ' + rob.join(', ') + ' con el robot (tarda entre 1 y 5 minutos; podés cerrar este cuadro, te aviso acá).', espera: true }); pintar();
      pendiente = { rob, pregunta };
      rob.forEach((b) => T.actualizar(b));
    }
    f.querySelector('#iaF').addEventListener('submit', (e) => { e.preventDefault(); enviar(); });
    q.addEventListener('keydown', (e) => { if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); enviar(); } });
    pintar(); if (innerWidth > 600) q.focus();
  }

  // 18/12 Carla: el robot "Globi" flota abajo a la derecha (en vez del botón de arriba)
  function mostrarBoton() {
    const logueado = !$('cab').hidden;
    if (!logueado) { if ($('btnIA')) $('btnIA').remove(); if ($('iaGlobo')) $('iaGlobo').remove(); return; }
    if ($('btnIA')) return;
    const b = document.createElement('button'); b.id = 'btnIA'; b.className = 'ia-robot'; b.type = 'button'; b.title = 'Preguntale a Globi'; b.setAttribute('aria-label', 'Preguntar a la IA');
    b.innerHTML = ROBOT; b.onclick = () => { if ($('iaGlobo')) $('iaGlobo').remove(); abrir(); };
    document.body.appendChild(b);
    let visto = false; try { visto = sessionStorage.getItem('iaGlobo') === '1'; } catch (e) {}
    if (!visto) {
      const g = document.createElement('div'); g.id = 'iaGlobo'; g.className = 'ia-globo'; g.textContent = '¿Te ayudo? 👋'; g.onclick = () => { g.remove(); abrir(); };
      document.body.appendChild(g); setTimeout(() => g.remove(), 7000);
      try { sessionStorage.setItem('iaGlobo', '1'); } catch (e) {}
    }
  }
  mostrarBoton();
  new MutationObserver(mostrarBoton).observe($('cab'), { attributes: true, attributeFilter: ['hidden'] });
  T.sb.auth.onAuthStateChange((ev) => { if (ev === 'SIGNED_OUT') { historia.length = 0; cache = null; } });
})();
