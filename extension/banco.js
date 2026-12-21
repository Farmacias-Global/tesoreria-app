// Botón "Enviar a Tesorería" en la página del banco. Solo LEE la pantalla: no hace clics ni operaciones.
(function () {
  if (window.top !== window) return; // el botón va solo en la ventana principal
  const host = location.hostname;
  const BANCO = /bbva/.test(host) ? 'BBVA' : /comafi/.test(host) ? 'Comafi' : /santander/.test(host) ? 'Santander' : null;
  if (!BANCO) return;
  const SOCS = { BBVA: ['AP', 'HS', 'PB'], Comafi: ['FQ'], Santander: ['TF', 'PB', 'DB', 'FQ'] }[BANCO];
  const NOMBRES = { APTEEK: 'AP', HEILSA: 'HS', 'PILL BOX': 'PB', PILLBOX: 'PB', FARMAQUEN: 'FQ', TECFIELD: 'TF', 'DON BOSCO': 'DB' };
  const norm = (s) => String(s || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, ' ').trim();

  function num(v) {
    let s = String(v == null ? '' : v).replace(/[$\sA-Za-z]/g, '').replace(/\u2212/g, '-');
    if (!s || !/\d/.test(s)) return null;
    let neg = false; if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
    if (s.endsWith('-')) { neg = true; s = s.slice(0, -1); }
    if (s.includes(',')) s = s.replace(/\./g, '').replace(',', '.'); else if ((s.match(/\./g) || []).length > 1) s = s.replace(/\./g, '');
    const n = Number(s); return isNaN(n) ? null : (neg ? -Math.abs(n) : n);
  }
  function fecha(v) {
    const m = String(v || '').match(/(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})/);
    if (!m) return null; const a = m[3].length === 2 ? '20' + m[3] : m[3];
    return `${a}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
  }

  // arma los movimientos a partir de las filas leídas (busca la fila de títulos con "Fecha")
  function movimientos(filas) {
    const out = [], vistos = new Set();
    let map = null;
    for (const f of filas) {
      const t = f.map(norm);
      if (t.some((x) => /^fecha/.test(x)) && !f.some((x) => fecha(x))) {
        const i = (re, no) => t.findIndex((x) => re.test(x) && !(no && no.test(x)));
        map = { f: i(/^fecha/), c: i(/concepto|descripcion|detalle|movimiento|leyenda|operacion/, /fecha/), d: i(/^(debito|debitos|debe|egreso)/), h: i(/^(credito|creditos|haber|ingreso)/),
          i: i(/^(importe|monto)/), n: i(/comprobante|referencia|^nro|numero/, /cuenta/), s: i(/^saldo/) };
        continue;
      }
      if (!map || map.f < 0) continue;
      const fe = fecha(f[map.f]); if (!fe) continue;
      let imp = map.i >= 0 ? num(f[map.i]) : null;
      if (map.d >= 0 || map.h >= 0) { const d = num(f[map.d]) || 0, h = num(f[map.h]) || 0; if (d || h) imp = h - Math.abs(d); }
      if (!imp) continue;
      const concepto = (map.c >= 0 ? f[map.c] : f.filter((x, k) => k !== map.f && num(x) == null).join(' ')) || '';
      const k = f.join('|'); if (vistos.has(k)) continue; vistos.add(k);
      out.push({ fecha: fe, concepto: concepto.trim(), importe: Math.round(imp * 100) / 100, comprobante: map.n >= 0 ? String(f[map.n] || '').trim() : '' });
    }
    // n° de orden de los iguales (misma fecha e importe), para no duplicar al volver a enviar
    const cuenta = {};
    out.sort((a, b) => a.fecha.localeCompare(b.fecha)).forEach((m) => { const k = m.fecha + '|' + m.importe.toFixed(2); m.n = cuenta[k] = (cuenta[k] || 0) + 1; });
    return out;
  }
  // saldo: el primer importe después de "saldo disponible / saldo actual / saldo contable"
  function saldo(texto) {
    const m = texto.replace(/\s+/g, ' ').match(/saldo (?:disponible|actual|contable|en cuenta)?[^0-9\-$]{0,40}(-?\s?\$?\s?-?[\d.]+,\d{2})/i);
    return m ? num(m[1]) : null;
  }

  const css = `#tes-btn{position:fixed;right:18px;bottom:18px;z-index:2147483647;background:#dd287a;color:#fff;border:0;border-radius:24px;padding:11px 18px;font:600 14px system-ui;box-shadow:0 4px 14px rgba(0,0,0,.25);cursor:pointer}
  #tes-pan{position:fixed;right:18px;bottom:70px;z-index:2147483647;background:#fff;color:#0b2f4a;border-radius:12px;box-shadow:0 8px 30px rgba(0,0,0,.3);padding:16px;width:330px;font:14px system-ui}
  #tes-pan h3{margin:0 0 10px;font-size:16px}#tes-pan label{display:block;margin:8px 0 3px;font-size:12px;color:#557}
  #tes-pan select,#tes-pan input{width:100%;box-sizing:border-box;padding:7px;border:1px solid #ccd;border-radius:6px;font:14px system-ui}
  #tes-pan .r{display:flex;gap:8px;margin-top:14px}#tes-pan button{flex:1;padding:9px;border-radius:8px;border:1px solid #ccd;background:#fff;cursor:pointer;font:600 13px system-ui}
  #tes-pan button.ok{background:#3ec7f4;border-color:#3ec7f4;color:#0b2f4a}#tes-pan .m{font-size:12px;color:#557;margin-top:8px;line-height:1.4}`;
  const st = document.createElement('style'); st.textContent = css; document.documentElement.appendChild(st);
  const btn = document.createElement('button'); btn.id = 'tes-btn'; btn.textContent = 'Enviar a Tesorería'; document.documentElement.appendChild(btn);

  btn.onclick = async () => {
    document.getElementById('tes-pan')?.remove();
    btn.textContent = 'Leyendo…';
    const r = await chrome.runtime.sendMessage({ tipo: 'leer' });
    btn.textContent = 'Enviar a Tesorería';
    if (!r || r.error) { alert('No pude leer la página: ' + (r && r.error)); return; }
    const movs = movimientos(r.filas), sal = saldo(r.texto);
    const emp = norm(r.empresa + ' ' + r.texto.slice(0, 3000)).toUpperCase();
    const soc = SOCS.find((s) => Object.entries(NOMBRES).some(([n, c]) => c === s && emp.includes(n))) || SOCS[0];
    const fs = movs.map((m) => m.fecha);
    const p = document.createElement('div'); p.id = 'tes-pan';
    p.innerHTML = `<h3>${BANCO} → Tesorería</h3>
      <label>Sociedad</label><select id="tes-soc">${SOCS.map((s) => `<option ${s === soc ? 'selected' : ''}>${s}</option>`).join('')}</select>
      <label>Saldo de la cuenta (dejalo vacío si no querés cargarlo)</label><input id="tes-sal" value="${sal == null ? '' : sal.toLocaleString('es-AR', { minimumFractionDigits: 2 })}">
      <div class="m">${movs.length ? `${movs.length} movimientos del ${fs[0].split('-').reverse().join('/')} al ${fs[fs.length - 1].split('-').reverse().join('/')}` : 'No veo movimientos en esta pantalla. Abrí la consulta de movimientos de la cuenta y volvé a tocar el botón (o mandá solo el saldo).'}</div>
      <div class="r"><button id="tes-no">Cancelar</button><button class="ok" id="tes-si">Enviar</button></div>`;
    document.documentElement.appendChild(p);
    p.querySelector('#tes-no').onclick = () => p.remove();
    p.querySelector('#tes-si').onclick = async () => {
      const sv = p.querySelector('#tes-sal').value.trim(), s = sv ? num(sv) : null;
      if (sv && s == null) { alert('Saldo inválido'); return; }
      if (s == null && !movs.length) { alert('No hay nada para enviar'); return; }
      await chrome.runtime.sendMessage({ tipo: 'enviar', datos: { banco: BANCO, sociedad: p.querySelector('#tes-soc').value, saldo: s, movs, cuando: new Date().toISOString() } });
      p.remove();
    };
  };
})();
