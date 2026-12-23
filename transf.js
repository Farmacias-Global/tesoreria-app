// 23/12 Carla: Transferencias. Cualquiera de Tesorería las carga en la app (a mano o con Excel); el robot las deja cargadas
// SIN FIRMAR en el banco (controla que el titular del CBU tenga el CUIT indicado) y Silvestrini las firma en el banco.
// El estado (firmada / rechazada / enviada) sale del Registro de Operaciones que lee el robot.
(function () {
  const T = window.TES; if (!T) return;
  const sb = T.sb, $ = T.$, esc = T.esc;
  const M = (n) => Number(n || 0).toLocaleString('es-AR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const BANCOS_OK = ['Credicoop']; // bancos donde el robot ya sabe cargar
  const EST = { pendiente: ['', 'En la app'], enviar: ['amb', 'Enviada al robot…'], cargando: ['amb', 'Cargando en el banco…'], cargada: ['ok', 'Cargada (falta firma)'],
    firmada: ['ok', '✓ Firmada'], rechazada: ['mal', '✗ Rechazada'], error: ['mal', 'Error'], anulada: ['', 'Anulada'] };
  let filas = [], socs = {}, sel = new Set();

  const css = document.createElement('style');
  css.textContent = `#transf .tr-f{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:8px;margin-top:8px}
  #transf .tr-f label{font-size:12px;color:var(--mut);display:flex;flex-direction:column;gap:3px}
  #transf .tr-f input,#transf .tr-f select{background:#07131d;color:var(--ink);border:1px solid var(--line);border-radius:8px;padding:8px;font:inherit;min-width:0}
  #transf table{width:100%;border-collapse:collapse;font-size:13px;margin-top:10px}#transf th,#transf td{padding:7px 6px;border-bottom:1px solid var(--line);text-align:left;vertical-align:top}
  #transf th{color:var(--mut);font-size:12px}#transf .num{text-align:right;white-space:nowrap}#transf small.d{display:block;color:var(--mut)}
  #transf .ok{color:var(--pos)}#transf .mal{color:var(--neg)}#transf .amb{color:var(--amb)}#transf .ops{display:flex;flex-wrap:wrap;gap:8px;margin-top:10px;align-items:center}
  #transf .wrap{overflow-x:auto}`;
  document.head.appendChild(css);

  // CBU: 22 dígitos con sus dos dígitos verificadores
  function cbuOk(c) {
    if (!/^\d{22}$/.test(c)) return false;
    const v = (d, p) => { const s = d.split('').reduce((a, x, i) => a + Number(x) * p[i % p.length], 0); return (10 - (s % 10)) % 10; };
    return v(c.slice(0, 7), [7, 1, 3, 9, 7, 1, 3]) === Number(c[7]) && v(c.slice(8, 21), [3, 9, 7, 1, 3, 9, 7, 1, 3, 9, 7, 1, 3]) === Number(c[21]);
  }
  const aliasOk = (a) => /^[A-Za-z0-9.\-]{6,20}$/.test(a) && !/^\d+$/.test(a);
  function cuitOk(c) {
    if (!/^\d{11}$/.test(c)) return false;
    const p = [5, 4, 3, 2, 7, 6, 5, 4, 3, 2], s = p.reduce((a, x, i) => a + x * Number(c[i]), 0); let d = 11 - (s % 11); if (d === 11) d = 0; if (d === 10) d = 9;
    return d === Number(c[10]);
  }
  const num = (v) => { if (typeof v === 'number') return v; let s = String(v || '').replace(/[$\s]/g, ''); if (s.includes(',')) s = s.replace(/\./g, '').replace(',', '.'); const n = Number(s); return isNaN(n) ? null : n; };
  function validar(f) {
    const e = [];
    if (!f.soc) e.push('falta sociedad');
    if (!f.banco) e.push('falta banco');
    const d = String(f.destino || '').replace(/\s/g, '');
    if (!(cbuOk(d) || aliasOk(d))) e.push(/^\d{22}$/.test(d) ? 'CBU con dígito verificador mal' : 'CBU/alias inválido');
    const c = String(f.cuit || '').replace(/\D/g, '');
    if (!cuitOk(c)) e.push('CUIT inválido (se usa para controlar el titular)');
    if (!(num(f.importe) > 0)) e.push('importe inválido');
    return e;
  }

  async function cargar() {
    const desde = T.isoDia(new Date(Date.now() - 20 * 864e5));
    const [a, c] = await Promise.all([
      sb.from('transf').select('*').or(`estado.in.(pendiente,enviar,cargando,cargada,error),creado.gte.${desde}`).order('id', { ascending: false }).limit(300),
      sb.from('cuentas').select('banco,sociedad').eq('incluir', true),
    ]);
    if (a.error) throw new Error(a.error.message);
    filas = a.data || []; socs = {};
    (c.data || []).forEach((x) => { const s = x.sociedad.replace(/\d+$/, ''); (socs[x.banco] = socs[x.banco] || new Set()).add(s); });
  }

  async function pintar() {
    const el = $('transf'); if (!el) return;
    el.innerHTML = '<div class="mn-card"><div class="mn-l">Transferencias</div><p>Cargando…</p></div>';
    try { await cargar(); } catch (e) { el.innerHTML = `<div class="mn-card"><p class="mal">No se pudo leer: ${esc(e.message)}</p></div>`; return; }
    const bancos = Object.keys(socs).sort((x, y) => (BANCOS_OK.includes(y) - BANCOS_OK.includes(x)) || x.localeCompare(y));
    const pend = filas.filter((f) => ['pendiente', 'error'].includes(f.estado)), curso = filas.filter((f) => ['enviar', 'cargando', 'cargada'].includes(f.estado)), hechas = filas.filter((f) => ['firmada', 'rechazada', 'anulada'].includes(f.estado));
    const totSel = pend.filter((f) => sel.has(f.id)).reduce((a, f) => a + Number(f.importe), 0);
    const tabla = (lista, conSel) => lista.length ? `<div class="wrap"><table><thead><tr>${conSel ? '<th></th>' : ''}<th>Soc.</th><th>Destino</th><th class="num">Importe</th><th>Estado</th></tr></thead><tbody>
      ${lista.map((f) => { const e = EST[f.estado] || ['', f.estado]; return `<tr>${conSel ? `<td><input type="checkbox" data-trsel="${f.id}" ${sel.has(f.id) ? 'checked' : ''} ${BANCOS_OK.includes(f.banco) ? '' : 'disabled title="El robot todavía no carga en este banco"'}></td>` : ''}
        <td><b>${esc(f.soc)}</b><small class="d">${esc(f.banco)}</small></td>
        <td>${esc(f.titular || '')}<small class="d">${esc(f.destino)} · CUIT ${esc(f.cuit_destino || '—')}</small>${f.concepto || f.referencia ? `<small class="d">${esc([f.concepto, f.referencia].filter(Boolean).join(' · '))}</small>` : ''}</td>
        <td class="num">$ ${M(f.importe)}</td>
        <td><span class="${e[0]}">${e[1]}</span>${f.nro_operacion ? `<small class="d">op. ${esc(f.nro_operacion)}</small>` : ''}${f.detalle ? `<small class="d">${esc(f.detalle)}</small>` : ''}<small class="d">${esc(String(f.creado_por || '').split('@')[0])} ${new Date(f.creado).toLocaleString('es-AR', { day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit' })}</small></td></tr>`; }).join('')}
      </tbody></table></div>` : '<p class="d" style="color:var(--mut)">No hay.</p>';
    el.innerHTML = `<div class="mn-card"><div class="mn-l">Nueva transferencia</div>
      <form id="trForm" class="tr-f" autocomplete="off">
        <label>Banco<select name="banco">${bancos.map((b) => `<option ${b === 'Credicoop' ? 'selected' : ''}>${esc(b)}</option>`).join('')}</select></label>
        <label>Sociedad (origen)<select name="soc"></select></label>
        <label>CBU o alias destino<input name="destino" inputmode="text" placeholder="22 dígitos o alias"></label>
        <label>CUIT del destinatario<input name="cuit" inputmode="numeric" placeholder="11 dígitos"></label>
        <label>Importe<input name="importe" inputmode="decimal" placeholder="1.234.567,89"></label>
        <label>Concepto<input name="concepto" placeholder="Ej. Varios / Facturas"></label>
        <label>Referencia<input name="referencia" placeholder="opcional"></label>
      </form>
      <div class="ops"><button class="btn pri" data-tr="agregar">Agregar</button><button class="btn sec" data-tr="excel">Subir Excel</button>
        <small style="color:var(--mut)">Excel: columnas Sociedad, Banco, CBU (o Alias), CUIT, Importe, Concepto, Referencia.</small></div></div>
      <div class="mn-card"><div class="mn-l">Para cargar en el banco (${pend.length})</div>${tabla(pend, true)}
        <div class="ops"><button class="btn pri" data-tr="enviar" ${sel.size ? '' : 'disabled'}>Cargar en el banco (${sel.size}) · $ ${M(totSel)}</button><button class="btn sec" data-tr="anular" ${sel.size ? '' : 'disabled'}>Anular</button>
        <small style="color:var(--mut)">El robot las deja cargadas SIN FIRMAR. Antes controla que el titular del CBU tenga ese CUIT; si no coincide, no la carga. Por ahora el robot carga en: ${BANCOS_OK.join(', ')}.</small></div></div>
      <div class="mn-card"><div class="mn-l">En el banco (${curso.length})</div>${tabla(curso, false)}
        <div class="ops"><button class="btn sec" data-tr="estado">Ver si ya se firmaron</button></div></div>
      <div class="mn-card"><div class="mn-l">Últimos 20 días</div>${tabla(hechas, false)}</div>`;
    const fm = el.querySelector('#trForm');
    const ponerSocs = () => { const b = fm.banco.value; fm.soc.innerHTML = [...(socs[b] || [])].sort().map((s) => `<option>${esc(s)}</option>`).join(''); };
    fm.banco.onchange = ponerSocs; ponerSocs();
  }

  async function guardar(lista) {
    const malas = lista.map((f, i) => ({ i, e: validar(f) })).filter((x) => x.e.length);
    if (malas.length) { alert('Revisá:\n' + malas.slice(0, 15).map((x) => `renglón ${x.i + 1}: ${x.e.join(', ')}`).join('\n')); return false; }
    const { error } = await sb.rpc('transf_guardar', { p_filas: lista.map((f) => ({ ...f, destino: String(f.destino).replace(/\s/g, ''), cuit: String(f.cuit).replace(/\D/g, ''), importe: num(f.importe) })) });
    if (error) { alert('No se pudo guardar: ' + error.message); return false; }
    return true;
  }

  async function excel() {
    const inp = document.createElement('input'); inp.type = 'file'; inp.accept = '.xlsx,.xls,.csv';
    inp.onchange = async () => {
      const f = inp.files[0]; if (!f) return;
      const wb = XLSX.read(await f.arrayBuffer(), { type: 'array' });
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: '' });
      const k = (r, re) => { const c = Object.keys(r).find((x) => re.test(x.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim())); return c ? r[c] : ''; };
      const lista = rows.map((r) => ({ soc: String(k(r, /^(soc|sociedad|empresa)/)).trim().toUpperCase(), banco: String(k(r, /^banco/) || 'Credicoop').trim(),
        destino: String(k(r, /cbu|alias|destino/)).trim(), cuit: String(k(r, /cuit/)), importe: k(r, /importe|monto/), concepto: String(k(r, /concepto/)).trim(), referencia: String(k(r, /referencia|detalle|obs/)).trim() }))
        .filter((r) => r.destino || r.importe);
      if (!lista.length) { alert('No encontré transferencias en el archivo.'); return; }
      const bn = (b) => Object.keys(socs).find((x) => x.toLowerCase() === b.toLowerCase()) || b;
      lista.forEach((r) => { r.banco = bn(r.banco); });
      if (!confirm(`${lista.length} transferencias por $ ${M(lista.reduce((a, r) => a + (num(r.importe) || 0), 0))}. ¿Las agrego?`)) return;
      if (await guardar(lista)) pintar();
    };
    inp.click();
  }

  document.addEventListener('change', (e) => {
    const c = e.target.closest('[data-trsel]'); if (!c) return;
    const id = Number(c.dataset.trsel); c.checked ? sel.add(id) : sel.delete(id); pintar();
  });
  document.addEventListener('click', async (e) => {
    const b = e.target.closest('[data-tr]'); if (!b) return;
    const a = b.dataset.tr;
    if (a === 'agregar') { const fm = $('trForm'); const f = Object.fromEntries(new FormData(fm)); if (await guardar([f])) pintar(); }
    else if (a === 'excel') excel();
    else if (a === 'anular' || a === 'enviar') {
      const ids = [...sel]; const ls = filas.filter((f) => ids.includes(f.id));
      const txt = a === 'enviar' ? `Cargar en el banco SIN FIRMAR ${ls.length} transferencia(s) por $ ${M(ls.reduce((s, f) => s + Number(f.importe), 0))}?` : `¿Anular ${ls.length} transferencia(s)?`;
      if (!confirm(txt)) return;
      const { error } = await sb.rpc('transf_estado', { p_ids: ids, p_estado: a === 'enviar' ? 'enviar' : 'anulada' });
      if (error) { alert('No se pudo: ' + error.message); return; }
      sel.clear();
      if (a === 'enviar') T.actualizar('Transferencias');
      pintar();
    } else if (a === 'estado') T.actualizar('Credicoop');
  });

  T.pintarTransf = pintar;
  const prev = T.alTerminar;
  T.alTerminar = (bs) => { if (prev) prev(bs); if ((bs.includes('transf') || bs.includes('credicoop')) && !$('transf').hidden) pintar(); };
})();
