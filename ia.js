// 18/12: "Preguntar" — la IA (Claude) contesta con los datos que ya tiene la app: bancos, disponible, Cash, impuestos,
// planes de pago, ECHEQ y cheques de financiación. Solo lee: no cambia nada. La llamada pasa por la función "preguntar" de Supabase.
(function () {
  const T = window.TES; if (!T) return;
  const $ = T.$, esc = T.esc;
  const css = document.createElement('style');
  css.textContent = `.ia-fondo{position:fixed;inset:0;background:rgba(3,10,16,.6);z-index:1000;display:flex;justify-content:flex-end}
  .ia{width:min(520px,100%);height:100%;height:100dvh;background:#0b1d2a;border-left:1px solid var(--line);display:flex;flex-direction:column}
  .ia h2{margin:0;padding:calc(env(safe-area-inset-top) + 12px) 14px 12px 18px;font-size:18px;display:flex;justify-content:space-between;align-items:center;border-bottom:1px solid var(--line)}
  .ia-x{width:40px;height:40px;border-radius:50%;border:1px solid var(--line);background:#12384d;color:#fff;font-size:20px;line-height:1;cursor:pointer}
  @media(max-width:600px){.ia-fondo{align-items:flex-end}.ia{width:100%;height:88vh;height:88dvh;border-left:0;border-top:1px solid var(--line);border-radius:18px 18px 0 0}
    .ia h2{padding-top:12px}.ia form{padding-bottom:calc(env(safe-area-inset-bottom) + 10px)}.ia-m{max-width:100%}}
  .ia-msgs{flex:1;overflow:auto;padding:14px 18px;display:flex;flex-direction:column;gap:10px}
  .ia-m{padding:10px 12px;border-radius:12px;line-height:1.45;font-size:14px;white-space:pre-wrap;max-width:92%}
  .ia-m.yo{align-self:flex-end;background:#12384d}.ia-m.ia-r{align-self:flex-start;background:#0f2a3b;border:1px solid var(--line)}
  .ia-m.err{border-color:var(--neg);color:var(--neg)}.ia-m b{color:#fff}
  .ia-ej{display:flex;flex-wrap:wrap;gap:6px}.ia-ej button{font-size:12px}
  .ia form{display:flex;gap:8px;padding:12px 18px;border-top:1px solid var(--line)}
  .ia textarea{flex:1;resize:none;height:54px;background:#07131d;color:var(--ink);border:1px solid var(--line);border-radius:10px;padding:8px;font:inherit}
  .ia small.n{display:block;color:var(--mut);padding:0 18px 10px;font-size:11px}`;
  document.head.appendChild(css);

  const historia = []; let cache = null, cacheT = 0;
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
    f.innerHTML = `<div class="ia" role="dialog" aria-label="Preguntar a la IA"><h2>Preguntar <button class="ia-x" type="button" data-cerrar aria-label="Cerrar">✕</button></h2>
      <div class="ia-msgs" id="iaMsgs"></div>
      <small class="n">La IA contesta con los datos de la app (bancos, Cash, impuestos, ECHEQ). No cambia nada. Puede equivocarse: los números importantes, confirmalos en la pantalla.</small>
      <form id="iaF"><textarea id="iaQ" placeholder="Escribí tu pregunta…" aria-label="Pregunta"></textarea><button class="btn pri" type="submit">Enviar</button></form></div>`;
    document.body.appendChild(f);
    // se cierra con la ✕, tocando afuera, con "atrás" del celu o con Esc
    let cerrado = false;
    const cerrar = (desdeAtras) => { if (cerrado) return; cerrado = true; f.remove(); removeEventListener('popstate', alAtras); removeEventListener('keydown', alEsc); if (!desdeAtras && history.state && history.state.ia) history.back(); };
    const alAtras = () => cerrar(true), alEsc = (e) => { if (e.key === 'Escape') cerrar(); };
    history.pushState({ ia: 1 }, ''); addEventListener('popstate', alAtras); addEventListener('keydown', alEsc);
    f.addEventListener('click', (e) => { if (e.target === f || e.target.closest('[data-cerrar]')) cerrar(); });
    const msgs = f.querySelector('#iaMsgs'), q = f.querySelector('#iaQ');
    const pintar = () => {
      msgs.innerHTML = historia.length ? historia.map((m) => `<div class="ia-m ${m.rol === 'user' ? 'yo' : 'ia-r'} ${m.err ? 'err' : ''}">${formato(m.texto)}</div>`).join('')
        : `<div class="ia-m ia-r">Hola, preguntame lo que quieras sobre los bancos, el Cash, los impuestos o los ECHEQ.</div><div class="ia-ej">${EJ.map((x) => `<button class="chip2" type="button" data-ej="${esc(x)}">${esc(x)}</button>`).join('')}</div>`;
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
      } catch (e) { historia.pop(); historia.push({ rol: 'assistant', texto: 'No pude responder: ' + (e.message || e), err: true }); }
      pintar();
    }
    f.querySelector('#iaF').addEventListener('submit', (e) => { e.preventDefault(); enviar(); });
    q.addEventListener('keydown', (e) => { if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); enviar(); } });
    pintar(); if (innerWidth > 600) q.focus();
  }

  function mostrarBoton() {
    if ($('btnIA') || $('cab').hidden) return;
    const b = document.createElement('button'); b.id = 'btnIA'; b.className = 'salir'; b.textContent = 'Preguntar';
    b.onclick = abrir; ($('btnClaves') || $('salir')).before(b);
  }
  mostrarBoton();
  new MutationObserver(() => { if (!$('cab').hidden) mostrarBoton(); }).observe($('cab'), { attributes: true, attributeFilter: ['hidden'] });
  T.sb.auth.onAuthStateChange((ev) => { if (ev === 'SIGNED_OUT') { historia.length = 0; cache = null; } });
})();
