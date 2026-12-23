// 23/12 Carla: Transferencias. Cualquiera de Tesorería las carga en la app (a mano o con Excel); el robot las deja cargadas
// SIN FIRMAR en el banco (controla que el titular del CBU tenga el CUIT indicado) y Silvestrini las firma en el banco.
// El estado (firmada / rechazada / enviada) sale del Registro de Operaciones que lee el robot.
(function () {
  const T = window.TES; if (!T) return;
  const sb = T.sb, $ = T.$, esc = T.esc;
  const M = (n) => Number(n || 0).toLocaleString('es-AR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const BANCOS_OK = ['Credicoop', 'Galicia', 'BPN', 'Macro']; // bancos donde el robot ya sabe cargar
  const EST = { pendiente: ['', 'En la app'], enviar: ['amb', 'Enviada al robot…'], cargando: ['amb', 'Cargando en el banco…'], cargada: ['ok', 'Cargada (falta firma)'],
    firmada: ['ok', '✓ Firmada'], rechazada: ['mal', '✗ Rechazada'], error: ['mal', 'Error'], anulada: ['', 'Anulada'] };
  let filas = [], socs = {}, sel = new Set(), benef = [], ctas = [], tipo = 'grupo', terceros = false; // 23/12 Carla: terceros deshabilitado hasta que lo habilite Silvestrini
  const SILVESTRINI = 'lsilvestrini@farmaciasglobal.com.ar';
  // 23/12 Carla: solapas — a terceros / entre cuentas del grupo / entre cuentas propias
  const SOC_CUIT = { MT: '30564621222', RT: '30715276670', GB: '33709997489', AP: '30712129723', FQ: '30649266499', CR: '30660237751', TF: '30684496340', DB: '30714361984',
    RH: '30714518514', BP: '30716424959', OS: '30716947676', HS: '30716957809', TR: '30716957841', PB: '33715952039', LJ: '30719477417', PS: '30719477506', HB: '33719477459', SE: '30718787382' };
  const TIPOS = { terceros: 'A terceros', grupo: 'Entre cuentas del grupo', propias: 'Entre cuentas propias' };
  const sinNum = (s) => String(s || '').replace(/\d+$/, '');
  // destino de una cuenta del grupo: su CBU, o la cuenta Credicoop (se transfiere dentro del banco)
  const destCta = (c) => c.cbu || (c.banco === 'Credicoop' ? 'CREDICOOP' + (String(c.descripcion || '').match(/191-\d{3}-\d{6}\/\d/) || [''])[0] : '');
  const usdCta = (c) => /USD|U\$S/i.test(c.descripcion || '');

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
    const enAgenda = benef.some((b) => b.destino.replace(/\s/g, '') === d); // ya guardado como beneficiario en el banco
    const grupo = f.tipo && f.tipo !== 'terceros';
    if (!(cbuOk(d) || aliasOk(d) || ((enAgenda || grupo) && /^CREDICOOP/.test(d)))) e.push(/^\d{22}$/.test(d) ? 'CBU con dígito verificador mal' : 'CBU/alias inválido');
    const c = String(f.cuit || '').replace(/\D/g, '');
    if (c ? !cuitOk(c) : !(enAgenda || grupo)) e.push('CUIT inválido (se usa para controlar el titular)');
    if (!(num(f.importe) > 0)) e.push('importe inválido');
    return e;
  }

  async function cargar() {
    const desde = T.isoDia(new Date(Date.now() - 20 * 864e5));
    const [a, c] = await Promise.all([
      sb.from('transf').select('*').or(`estado.in.(pendiente,enviar,cargando,cargada,error),creado.gte.${desde}`).order('id', { ascending: false }).limit(300),
      sb.from('cuentas').select('id,banco,sociedad,nro_cuenta,descripcion,cbu').eq('incluir', true),
      sb.from('beneficiarios').select('*').eq('activo', true).order('nombre').limit(5000),
      sb.from('config_app').select('valor').eq('clave', 'transf_terceros').maybeSingle(),
    ]).then((r) => { benef = (r[2] && r[2].data) || []; terceros = !!(r[3] && r[3].data && r[3].data.valor === 'si'); if (!terceros && tipo === 'terceros') tipo = 'grupo'; return r; });
    if (a.error) throw new Error(a.error.message);
    filas = a.data || []; socs = {}; ctas = (c.data || []).filter((x) => !usdCta(x));
    (c.data || []).forEach((x) => { const s = x.sociedad.replace(/\d+$/, ''); (socs[x.banco] = socs[x.banco] || new Set()).add(s); });
  }

  async function pintar() {
    const el = $('transf'); if (!el) return;
    el.innerHTML = '<div class="mn-card"><div class="mn-l">Transferencias</div><p>Cargando…</p></div>';
    try { await cargar(); } catch (e) { el.innerHTML = `<div class="mn-card"><p class="mal">No se pudo leer: ${esc(e.message)}</p></div>`; return; }
    const bancos = Object.keys(socs).sort((x, y) => (BANCOS_OK.includes(y) - BANCOS_OK.includes(x)) || x.localeCompare(y));
    const pend = filas.filter((f) => ['pendiente', 'error'].includes(f.estado)), curso = filas.filter((f) => ['enviar', 'cargando', 'cargada'].includes(f.estado)), hechas = filas.filter((f) => ['firmada', 'rechazada', 'anulada'].includes(f.estado));
    const totSel = pend.filter((f) => sel.has(f.id)).reduce((a, f) => a + Number(f.importe), 0);
    const tabla = (lista, conSel) => lista.length ? `<div class="wrap"><table><thead><tr>${conSel ? (() => { const ok = lista.filter((f) => BANCOS_OK.includes(f.banco) && ((f.tipo || 'terceros') !== 'terceros' || terceros)); const todas = ok.length && ok.every((f) => sel.has(f.id));
      return `<th><label title="Seleccionar todas"><input type="checkbox" data-trall ${todas ? 'checked' : ''} aria-label="Seleccionar todas"> Todas</label></th>`; })() : ''}<th>Soc.</th><th>Destino</th><th class="num">Importe</th><th>Estado</th></tr></thead><tbody>
      ${lista.map((f) => { const e = EST[f.estado] || ['', f.estado]; return `<tr>${conSel ? `<td><input type="checkbox" data-trsel="${f.id}" ${sel.has(f.id) ? 'checked' : ''} ${!BANCOS_OK.includes(f.banco) ? 'disabled title="El robot todavía no carga en este banco"' : ((f.tipo || 'terceros') === 'terceros' && !terceros) ? 'disabled title="A terceros: deshabilitado (lo habilita Silvestrini)"' : ''}></td>` : ''}
        <td><b>${esc(f.soc)}</b><small class="d">${esc(f.banco)}</small></td>
        <td>${f.tipo && f.tipo !== 'terceros' ? `<small class="d" style="color:var(--acc,#3ec7f4)">${esc(TIPOS[f.tipo] || f.tipo)}</small>` : ''}${esc(f.titular || '')}<small class="d">${esc(f.destino)} · CUIT ${esc(f.cuit_destino || '—')}</small>${f.concepto || f.referencia ? `<small class="d">${esc([f.concepto, f.referencia].filter(Boolean).join(' · '))}</small>` : ''}</td>
        <td class="num">$ ${M(f.importe)}</td>
        <td><span class="${e[0]}">${e[1]}</span>${f.nro_operacion ? `<small class="d">op. ${esc(f.nro_operacion)}</small>` : ''}${f.detalle ? `<small class="d">${esc(f.detalle)}</small>` : ''}<small class="d">${esc(String(f.creado_por || '').split('@')[0])} ${new Date(f.creado).toLocaleString('es-AR', { day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit' })}</small></td></tr>`; }).join('')}
      </tbody></table></div>` : '<p class="d" style="color:var(--mut)">No hay.</p>';
    const soySil = String(T.usuario() || '').toLowerCase() === SILVESTRINI;
    const tabs = `<div class="fl-tabs" style="display:flex;gap:6px;flex-wrap:wrap;margin-top:6px;align-items:center">${Object.entries(TIPOS).map(([k, v]) => {
        const off = k === 'terceros' && !terceros;
        return `<button class="chip2" data-trtipo="${k}" ${off ? 'disabled title="Deshabilitado: lo habilita Silvestrini"' : ''} aria-pressed="${tipo === k}" style="${tipo === k ? 'background:#12384d;color:#fff' : ''}${off ? ';opacity:.45' : ''}">${v}${off ? ' 🔒' : ''}</button>`; }).join('')}
      ${soySil ? `<button class="btn sec" data-trterc="${terceros ? 'no' : 'si'}" style="margin-left:auto">${terceros ? 'Deshabilitar transferencias a terceros' : 'Habilitar transferencias a terceros'}</button>`
        : (!terceros ? '<small style="color:var(--mut);margin-left:6px">A terceros: deshabilitado (lo habilita Silvestrini)</small>' : '')}</div>`;
    const campoDestino = tipo === 'terceros' ? `
        <label style="grid-column:1/-1">Beneficiario (de la agenda)<input name="nombre" list="trBenef" placeholder="Escribí nombre o CUIT y elegí"><datalist id="trBenef">${benef.map((b) => `<option value="${esc(b.nombre)} · ${esc(b.cuit || '')}">${esc(b.destino)}</option>`).join('')}</datalist></label>
        <label>CBU o alias destino<input name="destino" inputmode="text" placeholder="22 dígitos o alias"></label>
        <label>CUIT del destinatario<input name="cuit" inputmode="numeric" placeholder="11 dígitos (opcional si está en la agenda)"></label>`
      : `<label style="grid-column:1/-1">Cuenta destino<select name="ctadest"></select></label>`;
    el.innerHTML = `<div class="mn-card"><div class="mn-l">Nueva transferencia</div>${tabs}
      <form id="trForm" class="tr-f" autocomplete="off">
        <label>Banco<select name="banco">${bancos.map((b) => `<option ${b === 'Credicoop' ? 'selected' : ''}>${esc(b)}</option>`).join('')}</select></label>
        <label>Sociedad (origen)<select name="soc"></select></label>
        ${campoDestino}
        <label>Importe<input name="importe" inputmode="decimal" placeholder="1.234.567,89"></label>
        <label>Concepto<input name="concepto" placeholder="Ej. Varios / Facturas"></label>
        <label>Referencia<input name="referencia" placeholder="opcional"></label>
      </form>
      <div class="ops"><button class="btn pri" data-tr="agregar">Agregar</button><button class="btn sec" data-tr="excel">Subir Excel</button>
        <small style="color:var(--mut)">Excel: columnas Sociedad, Banco, Beneficiario (de la agenda) o CBU/Alias + CUIT, Importe, Concepto, Referencia.</small></div></div>
      <div class="mn-card"><details><summary class="mn-l" style="cursor:pointer">Beneficiarios (${benef.length}) — agenda</summary>
        <div class="ops"><button class="btn sec" data-tr="benefxls">Subir lista (Excel)</button><input id="trBusca" placeholder="Buscar…" style="background:#07131d;color:var(--ink);border:1px solid var(--line);border-radius:8px;padding:7px;min-width:0;flex:1">
        <small style="color:var(--mut);flex-basis:100%">Excel: columnas Nombre, CBU (o Alias), CUIT y, si querés, Concepto. Si el CBU ya está, se actualiza. Las transferencias nuevas con nombre también se guardan acá.</small></div>
        <div class="wrap"><table><thead><tr><th>Nombre</th><th>CBU / alias</th><th>CUIT</th><th></th></tr></thead><tbody id="trBenefT">${filasBenef('')}</tbody></table></div></details></div>
      <div class="mn-card"><div class="mn-l">Para cargar en el banco (${pend.length})</div>${tabla(pend, true)}
        <div class="ops"><button class="btn pri" data-tr="enviar" ${sel.size ? '' : 'disabled'}>Cargar en el banco (${sel.size}) · $ ${M(totSel)}</button><button class="btn sec" data-tr="anular" ${sel.size ? '' : 'disabled'}>Anular</button>
        <small style="color:var(--mut)">El robot las deja cargadas SIN FIRMAR. Antes controla que el titular del CBU tenga ese CUIT; si no coincide, no la carga. Por ahora el robot carga en: ${BANCOS_OK.join(', ')}.</small></div></div>
      <div class="mn-card"><div class="mn-l">En el banco (${curso.length})</div>${tabla(curso, false)}
        <div class="ops"><button class="btn sec" data-tr="estado">Ver si ya se firmaron</button></div></div>
      <div class="mn-card"><div class="mn-l">Últimos 20 días</div>${tabla(hechas, false)}</div>`;
    const fm = el.querySelector('#trForm');
    const ponerSocs = () => { const b = fm.banco.value; fm.soc.innerHTML = [...(socs[b] || [])].sort().map((s) => `<option>${esc(s)}</option>`).join(''); };
    const ponerDest = () => { if (!fm.ctadest) return; const so = sinNum(fm.soc.value);
      const ls = ctas.filter((c) => (tipo === 'propias' ? sinNum(c.sociedad) === so : sinNum(c.sociedad) !== so))
        .sort((x, y) => x.sociedad.localeCompare(y.sociedad) || x.banco.localeCompare(y.banco));
      fm.ctadest.innerHTML = ls.map((c) => { const d = destCta(c); return `<option value="${c.id}" ${d ? '' : 'disabled'}>${esc(c.sociedad)} · ${esc(c.banco)} · ${esc(c.nro_cuenta)}${d ? '' : ' (falta CBU)'}</option>`; }).join('') || '<option disabled>No hay cuentas</option>'; };
    fm.banco.addEventListener('change', ponerDest); fm.soc.addEventListener('change', ponerDest);
    fm.banco.onchange = () => { ponerSocs(); ponerDest(); }; ponerSocs(); ponerDest();
    if (fm.nombre) fm.nombre.addEventListener('input', () => { const b = buscarBenef(fm.nombre.value); if (!b) return;
      fm.nombre.value = b.nombre; fm.destino.value = b.destino; fm.cuit.value = b.cuit || ''; if (b.concepto && !fm.concepto.value) fm.concepto.value = b.concepto; fm.importe.focus(); });
    const bu = el.querySelector('#trBusca'); if (bu) bu.oninput = () => { el.querySelector('#trBenefT').innerHTML = filasBenef(bu.value); };
  }

  // beneficiario elegido de la lista ("Nombre · CUIT") o escrito igual que en la agenda
  function buscarBenef(v) {
    const t = String(v || '').trim(); if (!t) return null;
    const m = t.match(/^(.*) · (\d*)$/);
    if (m) return benef.find((b) => b.nombre === m[1].trim() && (b.cuit || '') === m[2]) || null;
    const d = t.replace(/\D/g, '');
    return benef.find((b) => b.nombre.toLowerCase() === t.toLowerCase()) || (d.length === 11 ? benef.find((b) => b.cuit === d) : null) || (d.length === 22 ? benef.find((b) => b.destino === d) : null) || null;
  }
  function filasBenef(q) {
    const n = String(q || '').toLowerCase(), ls = benef.filter((b) => !n || (b.nombre + ' ' + b.destino + ' ' + (b.cuit || '') + ' ' + (b.titular_banco || '')).toLowerCase().includes(n));
    return ls.slice(0, 200).map((b) => `<tr><td>${esc(b.nombre)}${b.titular_banco ? `<small class="d">banco: ${esc(b.titular_banco)}</small>` : ''}</td><td>${esc(b.destino)}</td><td>${esc(b.cuit || '—')}</td><td><button class="lnk" data-trbaja="${b.id}" title="Quitar de la agenda">✕</button></td></tr>`).join('')
      + (ls.length > 200 ? `<tr><td colspan="4" style="color:var(--mut)">… y ${ls.length - 200} más (buscá para filtrar)</td></tr>` : '') || '<tr><td colspan="4" style="color:var(--mut)">Sin beneficiarios cargados.</td></tr>';
  }
  async function benefExcel() {
    const inp = document.createElement('input'); inp.type = 'file'; inp.accept = '.xlsx,.xls,.csv';
    inp.onchange = async () => {
      const f = inp.files[0]; if (!f) return;
      const wb = XLSX.read(await f.arrayBuffer(), { type: 'array' });
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: '', raw: false });
      const k = (r, re) => { const c = Object.keys(r).find((x) => re.test(x.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim())); return c ? r[c] : ''; };
      const lista = rows.map((r) => ({ nombre: String(k(r, /^(nombre|beneficiario|razon|proveedor|titular)/)).trim(), destino: String(k(r, /cbu|alias|destino|cuenta/)).replace(/\s|-/g, ''), cuit: String(k(r, /cuit|cuil/)).replace(/\D/g, ''), concepto: String(k(r, /concepto/)).trim() }))
        .filter((r) => r.nombre || r.destino);
      const malas = lista.map((r, i) => ({ i, e: [!r.nombre && 'falta nombre', !(cbuOk(r.destino) || aliasOk(r.destino)) && 'CBU/alias inválido', r.cuit && !cuitOk(r.cuit) && 'CUIT inválido'].filter(Boolean) })).filter((x) => x.e.length);
      const buenas = lista.filter((r, i) => !malas.some((m) => m.i === i));
      if (!buenas.length) { alert('No encontré beneficiarios válidos. Columnas: Nombre, CBU (o Alias), CUIT.' + (malas.length ? '\n' + malas.slice(0, 10).map((x) => `fila ${x.i + 2}: ${x.e.join(', ')}`).join('\n') : '')); return; }
      if (!confirm(`${buenas.length} beneficiarios para guardar` + (malas.length ? `\n${malas.length} con errores NO se guardan:\n` + malas.slice(0, 10).map((x) => `fila ${x.i + 2} (${lista[x.i].nombre || lista[x.i].destino}): ${x.e.join(', ')}`).join('\n') : '') + '\n\n¿Sigo?')) return;
      const { data, error } = await sb.rpc('benef_guardar', { p_filas: buenas });
      if (error) { alert('No se pudo: ' + error.message); return; }
      alert(`Listo: ${data} beneficiarios guardados.`); pintar();
    };
    inp.click();
  }

  async function guardar(lista) {
    lista.forEach((f) => { if (!f.destino) { const b = buscarBenef(f.nombre) || (f.cuit ? buscarBenef(String(f.cuit).replace(/\D/g, '')) : null); if (b) { f.destino = b.destino; f.cuit = f.cuit || b.cuit; f.concepto = f.concepto || b.concepto; } } });
    const malas = lista.map((f, i) => ({ i, e: validar(f) })).filter((x) => x.e.length);
    if (malas.length) { alert('Revisá:\n' + malas.slice(0, 15).map((x) => `renglón ${x.i + 1}: ${x.e.join(', ')}`).join('\n')); return false; }
    const { error } = await sb.rpc('transf_guardar', { p_filas: lista.map((f) => ({ ...f, destino: String(f.destino).replace(/\s/g, ''), cuit: String(f.cuit).replace(/\D/g, ''), importe: num(f.importe) })) });
    if (error) { alert('No se pudo guardar: ' + error.message); return false; }
    // las que tienen nombre y no están en la agenda, se suman
    const nuevos = lista.filter((f) => f.nombre && !/ · /.test(f.nombre) && !benef.some((b) => b.destino === String(f.destino).replace(/\s/g, ''))).map((f) => ({ nombre: f.nombre, destino: f.destino, cuit: f.cuit, concepto: f.concepto }));
    if (nuevos.length) await sb.rpc('benef_guardar', { p_filas: nuevos });
    return true;
  }

  async function excel() {
    const inp = document.createElement('input'); inp.type = 'file'; inp.accept = '.xlsx,.xls,.csv';
    inp.onchange = async () => {
      const f = inp.files[0]; if (!f) return;
      const wb = XLSX.read(await f.arrayBuffer(), { type: 'array' });
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: '' });
      const k = (r, re) => { const c = Object.keys(r).find((x) => re.test(x.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim())); return c ? r[c] : ''; };
      const lista = rows.map((r) => ({ nombre: String(k(r, /^(beneficiario|nombre|proveedor)/)).trim(), soc: String(k(r, /^(soc|sociedad|empresa)/)).trim().toUpperCase(), banco: String(k(r, /^banco/) || 'Credicoop').trim(),
        destino: String(k(r, /cbu|alias|destino/)).trim(), cuit: String(k(r, /cuit/)), importe: k(r, /importe|monto/), concepto: String(k(r, /concepto/)).trim(), referencia: String(k(r, /referencia|detalle|obs/)).trim() }))
        .filter((r) => r.destino || r.nombre || r.importe);
      if (!lista.length) { alert('No encontré transferencias en el archivo.'); return; }
      const bn = (b) => Object.keys(socs).find((x) => x.toLowerCase() === b.toLowerCase()) || b;
      lista.forEach((r) => { r.banco = bn(r.banco); });
      if (!confirm(`${lista.length} transferencias por $ ${M(lista.reduce((a, r) => a + (num(r.importe) || 0), 0))}. ¿Las agrego?`)) return;
      if (await guardar(lista)) pintar();
    };
    inp.click();
  }

  document.addEventListener('change', (e) => {
    // 23/12 Carla: tildar / destildar todas las que se pueden cargar
    if (e.target.closest('[data-trall]')) {
      const ok = filas.filter((f) => ['pendiente', 'error'].includes(f.estado) && BANCOS_OK.includes(f.banco) && ((f.tipo || 'terceros') !== 'terceros' || terceros));
      if (e.target.checked) ok.forEach((f) => sel.add(f.id)); else ok.forEach((f) => sel.delete(f.id));
      pintar(); return;
    }
    const c = e.target.closest('[data-trsel]'); if (!c) return;
    const id = Number(c.dataset.trsel); c.checked ? sel.add(id) : sel.delete(id); pintar();
  });
  document.addEventListener('click', async (e) => {
    const bj = e.target.closest('[data-trbaja]');
    if (bj) { if (!confirm('¿Quitar este beneficiario de la agenda?')) return; const { error } = await sb.rpc('benef_baja', { p_id: Number(bj.dataset.trbaja) }); if (error) alert(error.message); else pintar(); return; }
    const tc = e.target.closest('[data-trterc]');
    if (tc) { const si = tc.dataset.trterc === 'si';
      if (!confirm(si ? '¿Habilitar transferencias a TERCEROS desde la app?' : '¿Deshabilitar transferencias a terceros?')) return;
      const { error } = await sb.rpc('transf_terceros_cambiar', { p_si: si }); if (error) { alert(error.message); return; } pintar(); return; }
    const tt = e.target.closest('[data-trtipo]'); if (tt) { if (tt.disabled) return; tipo = tt.dataset.trtipo; pintar(); return; }
    const b = e.target.closest('[data-tr]'); if (!b) return;
    const a = b.dataset.tr;
    if (a === 'agregar') {
      const fm = $('trForm'); const f = Object.fromEntries(new FormData(fm)); f.tipo = tipo;
      if (tipo !== 'terceros') {
        const c = ctas.find((x) => String(x.id) === String(f.ctadest)); if (!c) { alert('Elegí la cuenta destino'); return; }
        f.destino = destCta(c); f.cuit = SOC_CUIT[sinNum(c.sociedad)] || ''; f.destino_soc = c.sociedad; f.titular = `${c.sociedad} · ${c.banco} ${c.nro_cuenta}`;
        if (!f.concepto) f.concepto = 'Varios';
        if (c.banco === f.banco && sinNum(c.sociedad) === sinNum(f.soc) && tipo === 'propias' && c.banco !== 'Credicoop') { /* propias en otro banco: va por CBU */ }
      }
      delete f.ctadest; if (await guardar([f])) pintar();
    }
    else if (a === 'excel') excel();
    else if (a === 'benefxls') benefExcel();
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
