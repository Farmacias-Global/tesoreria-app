// 16/12: cambiar las claves de bancos y ARCA que usan los robots, desde la app.
// La clave se cifra ACÁ, en el navegador, con la llave pública del repo de los robots (sello libsodium, como pide GitHub).
// Viaja cifrada a la función "claves" de Supabase, que solo la pasa a GitHub Secrets. Nadie puede leerla después: solo se puede reemplazar.
// Solo la ven los administradores (tabla claves_admin).
(function () {
  const T = window.TES, $ = T.$, esc = T.esc, FN = 'smooth-handleclavesr';
  const GRUPOS = [
    ['Nación', 'Nacion', [['BNA_DNI', 'DNI'], ['BNA_USUARIO', 'Usuario'], ['BNA_CLAVE', 'Clave']]],
    ['Galicia', 'Galicia', [['GALICIA_USUARIO', 'Usuario'], ['GALICIA_CLAVE', 'Clave']]],
    ['BPN', 'BPN', [['BPN_USUARIO', 'Usuario'], ['BPN_CLAVE', 'Clave']]],
    ['Credicoop', 'Credicoop', [['CREDICOOP_ADHERENTES', 'Adherentes (separados por coma)'], ['CREDICOOP_DNI', 'DNI'], ['CREDICOOP_CLAVE', 'Clave']]],
    ['Macro', 'Macro', [['MACRO_USUARIO', 'Usuario'], ['MACRO_CLAVE', 'Clave']]],
    ['Hipotecario', 'Hipotecario', [['HIPO_DNI', 'DNI'], ['HIPO_USUARIO', 'Usuario'], ['HIPO_CLAVE', 'Clave']]],
    ['Chubut', 'Chubut', [['CHUBUT_USUARIO', 'Usuario'], ['CHUBUT_CLAVE', 'Clave']]],
    ['Santander', 'Santander', [['SANTANDER_USUARIO', 'Usuario'], ['SANTANDER_CLAVE', 'Clave']]],
    // 17/12: BBVA Empresas (PB, AP, HS). Sin robot todavía: primero se exploran las pantallas.
    ['BBVA', '', [['BBVA_EMPRESA', 'Código de empresa'], ['BBVA_USUARIO', 'Código de usuario'], ['BBVA_CLAVE', 'Clave de acceso']]],
    ['ARCA · Silvestrini (MT, RT, GB)', 'ARCA', [['ARCA1_CUIT', 'CUIT'], ['ARCA1_CLAVE', 'Clave fiscal']]],
    ['ARCA · Pérez (FQ, CR, TF, DB, RH, BP, OS, HS, TR, PB)', 'ARCA', [['ARCA2_CUIT', 'CUIT'], ['ARCA2_CLAVE', 'Clave fiscal']]],
    ['ARCA · Lanz (LJ, PS, HB, AP)', 'ARCA', [['ARCA3_CUIT', 'CUIT'], ['ARCA3_CLAVE', 'Clave fiscal']]],
    ['ARCA · Pascual (SE)', 'ARCA', [['ARCA4_CUIT', 'CUIT'], ['ARCA4_CLAVE', 'Clave fiscal']]],
  ];
  let sodium = null, info = null;

  const css = document.createElement('style');
  css.textContent = `.cv-fondo{position:fixed;inset:0;background:rgba(0,0,0,.6);z-index:50;display:flex;justify-content:center;align-items:flex-start;overflow:auto;padding:16px}
  .cv{background:var(--card);border:1px solid var(--line);border-radius:14px;max-width:560px;width:100%;padding:16px}
  .cv h2{font-size:17px;margin:0 0 4px}.cv p.n{color:var(--mut);font-size:12.5px;margin:0 0 12px}
  .cv details{border-top:1px solid var(--line);padding:8px 0}.cv summary{cursor:pointer;font-weight:700;display:flex;justify-content:space-between;gap:8px}
  .cv summary small{color:var(--mut);font-weight:400}
  .cv-f{display:grid;grid-template-columns:1fr;gap:6px;margin:10px 0 4px}.cv-f label{font-size:12.5px;color:var(--mut)}
  .cv-f input{background:#07131d;color:var(--ink);border:1px solid var(--line);border-radius:10px;padding:10px;font-size:15px}
  .cv-ok{color:var(--pos);font-size:12.5px}.cv-mal{color:var(--neg);font-size:12.5px}
  .cv-b{display:flex;gap:8px;flex-wrap:wrap;margin-top:6px}`;
  document.head.appendChild(css);

  async function llamar(metodo, cuerpo) {
    const { data, error } = await T.sb.functions.invoke(FN, { method: metodo, body: cuerpo });
    if (error) { let m = error.message; try { m = (await error.context.json()).error || m; } catch (e) {} throw new Error(m); }
    return data;
  }
  const fecha = (s) => s ? new Date(s).toLocaleDateString('es-AR', { day: '2-digit', month: '2-digit', year: 'numeric' }) : 'sin cargar';

  async function abrir() {
    const f = document.createElement('div'); f.className = 'cv-fondo';
    f.innerHTML = `<div class="cv" role="dialog" aria-label="Claves de los robots"><h2>Claves de los robots</h2><p class="n">Cargando…</p></div>`;
    document.body.appendChild(f);
    f.addEventListener('click', (e) => { if (e.target === f || e.target.dataset.cerrar !== undefined) f.remove(); });
    const caja = f.querySelector('.cv');
    try {
      [info] = await Promise.all([llamar('GET'), cargarSodium()]);
    } catch (e) { caja.innerHTML = `<h2>Claves de los robots</h2><p class="cv-mal">${esc(e.message)}</p><div class="cv-b"><button class="btn sec" data-cerrar>Cerrar</button></div>`; return; }
    const cam = Object.fromEntries(info.secretos.map((s) => [s.nombre, s.cambiado]));
    caja.innerHTML = `<h2>Claves de los robots</h2>
      <p class="n">Cuando cambies una clave en el banco o en ARCA, cargala acá. Se guarda cifrada en GitHub y nadie la puede volver a ver (ni la app, ni Supabase, ni Claude): solo se puede reemplazar. Completá solo lo que cambió.</p>
      ${GRUPOS.map(([tit, robot, cs]) => {
        const ult = cs.map(([n]) => cam[n]).filter(Boolean).sort().pop();
        return `<details><summary><span>${esc(tit)}</span><small>últ. cambio ${fecha(ult)}</small></summary>
          <form class="cv-f" data-robot="${esc(robot)}" autocomplete="off">
          ${cs.map(([n, l]) => { const clave = /CLAVE$/.test(n);
            return `<label>${esc(l)} <small>(${fecha(cam[n])})</small></label><input name="${n}" type="${clave ? 'password' : 'text'}" autocomplete="${clave ? 'new-password' : 'off'}" spellcheck="false">
            ${clave ? `<label>Repetí la clave</label><input name="${n}__2" type="password" autocomplete="new-password">` : ''}`; }).join('')}
          <div class="cv-b"><button class="btn pri" type="submit">Guardar</button><span class="cv-msg" role="status"></span></div></form></details>`;
      }).join('')}
      <div class="cv-b" style="margin-top:12px"><button class="btn sec" data-cerrar>Cerrar</button></div>`;
    caja.querySelectorAll('form').forEach((fm) => fm.addEventListener('submit', (e) => { e.preventDefault(); guardar(fm); }));
  }

  async function guardar(fm) {
    const msg = fm.querySelector('.cv-msg'), btn = fm.querySelector('button[type=submit]');
    const vals = [...fm.querySelectorAll('input')].filter((i) => !i.name.endsWith('__2') && i.value.trim() !== '');
    msg.className = 'cv-msg cv-mal';
    if (!vals.length) { msg.textContent = 'No completaste nada.'; return; }
    for (const i of vals) { const r = fm.querySelector(`[name="${i.name}__2"]`); if (r && r.value !== i.value) { msg.textContent = 'Las dos claves no coinciden.'; return; } }
    btn.disabled = true; msg.className = 'cv-msg'; msg.textContent = 'Guardando…';
    try {
      const pk = sodium.from_base64(info.key, sodium.base64_variants.ORIGINAL);
      for (const i of vals) {
        const v = /CUIT|DNI/.test(i.name) ? i.value.replace(/\D/g, '') : i.value.trim();
        const cifrado = sodium.to_base64(sodium.crypto_box_seal(sodium.from_string(v), pk), sodium.base64_variants.ORIGINAL);
        await llamar('POST', { nombre: i.name, cifrado, key_id: info.key_id });
      }
      fm.querySelectorAll('input').forEach((i) => { i.value = ''; });
      const robot = fm.dataset.robot;
      msg.className = 'cv-msg cv-ok';
      if (!robot) { msg.textContent = `Guardado (${vals.length}).`; btn.disabled = false; return; }
      msg.innerHTML = `Guardado (${vals.length}). <button class="lnk" type="button">Probar ahora: actualizar ${esc(robot === 'ARCA' ? 'ARCA' : robot)}</button>`;
      msg.querySelector('button').onclick = () => { document.querySelector('.cv-fondo').remove(); T.actualizar(robot); };
    } catch (e) { msg.className = 'cv-msg cv-mal'; msg.textContent = 'No se pudo: ' + e.message; }
    btn.disabled = false;
  }

  async function cargarSodium() {
    if (sodium) return;
    const m = await import('https://cdn.jsdelivr.net/npm/libsodium-wrappers@0.7.15/+esm');
    sodium = m.default || m; await sodium.ready;
  }

  // botón "Claves" arriba, solo para administradores
  async function mostrarBoton() {
    if ($('btnClaves')) return;
    const { data } = await T.sb.rpc('es_admin_claves');
    if (!data || $('btnClaves')) return;
    const b = document.createElement('button'); b.id = 'btnClaves'; b.className = 'salir'; b.textContent = 'Claves';
    b.onclick = abrir; $('salir').before(b);
  }
  mostrarBoton().catch(() => {});
  T.sb.auth.onAuthStateChange((ev) => { if (ev === 'SIGNED_IN') mostrarBoton().catch(() => {}); if (ev === 'SIGNED_OUT' && $('btnClaves')) $('btnClaves').remove(); });
})();
