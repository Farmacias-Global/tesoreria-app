// 16/12: ECHEQ a emitir en Credicoop.
// 1) Carla (o Valeria) sube la OP = lo AUTORIZADO (sociedad, CUIT, importe, fecha de pago, nro de cheque). Solo ellas pueden.
// 2) Ailin sube los archivos ECHEQ_FARMAQUEN_<SOCIEDAD>_AAAAMMDD.xls que va a cargar en el banco.
// 3) La app cruza renglón por renglón: solo lo que coincide en todo se puede mandar a Credicoop.
// 4) El robot lo carga en el adherente de cada sociedad SIN FIRMAR y después lee en el banco lo que quedó, para volver a cruzarlo.
(function () {
  const T = window.TES, $ = T.$, esc = T.esc, sb = T.sb;
  const SOC = { 30564621222: 'MT', 30715276670: 'RT', 33709997489: 'GB', 30712129723: 'AP', 30649266499: 'FQ', 30660237751: 'CR', 30684496340: 'TF',
    30714361984: 'DB', 30714518514: 'RH', 30716424959: 'BP', 30716947676: 'OS', 30716957809: 'HS', 30716957841: 'TR', 33715952039: 'PB',
    30719477417: 'LJ', 30719477506: 'PS', 33719477459: 'HB', 30718787382: 'SE' };
  const NOMBRE = { MARTOGLIO: 'MT', ROSTER: 'RT', 'GLOBAL BUSINESS': 'GB', APTEEK: 'AP', FARMAQUEN: 'FQ', CRAM: 'CR', TECFIELD: 'TF', 'DON BOSCO': 'DB',
    'REMEDY HOUSE': 'RH', 'BEAUTY PHARMA': 'BP', OSASUN: 'OS', HEILSA: 'HS', TERVIS: 'TR', 'PILL BOX': 'PB', LIJEK: 'LJ', 'PHARMA SOLUTION': 'PS', 'HEALTHY BOX': 'HB', SENA: 'SE' };
  const hoy = () => T.isoDia(new Date());
  let fecha = hoy(), datos = { aut: [], arch: [] }, esAdmin = false;
  const css = document.createElement('style');
  css.textContent = `#echeq .eq-t{width:100%;border-collapse:collapse;font-size:13px;margin-top:10px}
  #echeq .eq-t th,#echeq .eq-t td{padding:7px 6px;border-bottom:1px solid var(--line);text-align:left;vertical-align:top}
  #echeq .eq-t th{color:var(--mut);font-weight:600;font-size:12px}#echeq .num{text-align:right;white-space:nowrap}
  #echeq .ok{color:var(--pos);font-weight:700}#echeq .mal{color:var(--neg);font-weight:700}#echeq .amb{color:var(--amb);font-weight:700}
  #echeq .eq-ops{display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin:10px 0}#echeq small.d{display:block;color:var(--mut);font-size:11.5px}
  #echeq .eq-wrap{overflow-x:auto}#echeq input[type=date]{background:#07131d;color:var(--ink);border:1px solid var(--line);border-radius:10px;padding:8px}`;
  document.head.appendChild(css);

  const num = (v) => typeof v === 'number' ? v : Number(String(v || '').replace(/\./g, '').replace(',', '.')) || 0;
  const fechaDe = (v) => {
    if (v instanceof Date) return T.isoDia(new Date(v.getTime() + 12 * 3600e3));
    if (typeof v === 'number') { const d = XLSX.SSF.parse_date_code(v); return `${d.y}-${String(d.m).padStart(2, '0')}-${String(d.d).padStart(2, '0')}`; }
    const m = String(v || '').match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/); return m ? `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}` : null;
  };
  const dd = (f) => f ? f.split('-').reverse().join('/') : '—';
  const M = (n) => Number(n || 0).toLocaleString('es-AR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const digitos = (s) => String(s || '').replace(/\D/g, '');
  const normal = (s) => String(s || '').toUpperCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\b(S\.?R\.?L\.?|S\.?A\.?|Y CIA)\b/g, '').replace(/[^A-Z ]/g, ' ').replace(/\s+/g, ' ').trim();
  const aB64 = (u) => { let s = ''; for (let i = 0; i < u.length; i += 8192) s += String.fromCharCode.apply(null, u.subarray(i, i + 8192)); return btoa(s); };
  const leerLibro = (f) => new Promise((ok, mal) => { const r = new FileReader(); r.onload = () => { try { ok({ wb: XLSX.read(new Uint8Array(r.result), { type: 'array', cellDates: true }), b64: aB64(new Uint8Array(r.result)) }); } catch (e) { mal(e); } }; r.onerror = mal; r.readAsArrayBuffer(f); });

  async function cargar() {
    const [a, b, adm] = await Promise.all([
      sb.from('echeq_aut').select('*').eq('fecha_op', fecha).order('soc'),
      sb.from('echeq_arch').select('id,fecha_op,soc,archivo,filas,estado,detalle,subido_por,creado,actualizado').eq('fecha_op', fecha).order('creado'),
      sb.rpc('es_admin_claves'),
    ]);
    if (a.error || b.error) throw new Error((a.error || b.error).message);
    datos = { aut: a.data || [], arch: b.data || [] }; esAdmin = !!adm.data;
  }

  // ---- 1) OP autorizada
  async function subirOP(f) {
    const { wb } = await leerLibro(f);
    const ws = wb.Sheets[wb.SheetNames[0]], filas = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
    const h = filas.findIndex((r) => r.some((c) => /^sociedad$/i.test(String(c || '').trim())));
    if (h < 0) throw new Error('No encuentro la columna "Sociedad" en la OP');
    const cab = filas[h].map((c) => String(c || '').trim().toUpperCase());
    const col = (re) => cab.findIndex((c) => re.test(c));
    const iS = col(/^SOCIEDAD/), iC = col(/^CUIT$|^CUIT (SOC|EMIS)/), iI = col(/IMPORTE/), iF = col(/FECHA/), iN = col(/CHEQUE/), iB = col(/CUIT.*(BENEF|PROVEED)|BENEF|PROVEED/);
    const out = [];
    for (const r of filas.slice(h + 1)) {
      if (!r[iS] || !num(r[iI])) continue;
      const cuit = digitos(r[iC]);
      out.push({ fecha_op: fecha, soc: SOC[cuit] || NOMBRE[normal(r[iS])] || null, sociedad: String(r[iS]).trim(), cuit, importe: Math.round(num(r[iI]) * 100) / 100,
        fecha_pago: fechaDe(r[iF]), nro: iN >= 0 && r[iN] ? digitos(r[iN]) : null, beneficiario_cuit: iB >= 0 && r[iB] ? digitos(r[iB]) : null }); // el beneficiario solo se controla si la OP lo trae
    }
    if (!out.length) throw new Error('La OP no tiene renglones con importe');
    // 16/12 Carla: el CUIT del beneficiario viene en el Excel (columna "CUIT BENEFICIARIO"), uno por renglón
    if (iB >= 0) {
      const malos = out.filter((o) => !o.beneficiario_cuit || o.beneficiario_cuit.length !== 11);
      if (malos.length) throw new Error(`falta o está mal el CUIT del beneficiario en ${malos.length} renglón(es): ${malos.slice(0, 5).map((o) => o.sociedad + ' ' + M(o.importe)).join(', ')}`);
    }
    // si la OP no trae esa columna, se pregunta una vez para toda la OP
    else if (out.some((o) => !o.beneficiario_cuit)) {
      const sug = /OP_FQ/i.test(f.name) ? '1' : /SUD|DDS/i.test(f.name) ? '2' : '';
      const r = prompt('¿A quién se le paga esta OP?\n1 = Farmaquen (30-64926649-9)\n2 = Droguería del Sud (30-53888062-7)\no escribí el CUIT del beneficiario', sug);
      if (r === null) return;
      const ben = r.trim() === '1' ? '30649266499' : r.trim() === '2' ? '30538880627' : digitos(r);
      if (ben.length !== 11) throw new Error('El CUIT del beneficiario tiene que tener 11 números');
      out.forEach((o) => { if (!o.beneficiario_cuit) o.beneficiario_cuit = ben; });
    }
    if (datos.aut.length && !confirm(`Ya hay una OP cargada para el ${dd(fecha)} (${datos.aut.length} renglones). ¿Reemplazarla por la nueva?`)) return;
    const del = await sb.from('echeq_aut').delete().eq('fecha_op', fecha); if (del.error) throw new Error(del.error.message);
    const ins = await sb.from('echeq_aut').insert(out); if (ins.error) throw new Error(ins.error.message);
    T.aviso(`OP del ${dd(fecha)} cargada: ${out.length} renglones autorizados.`);
  }

  // ---- 2) archivos ECHEQ de Ailin
  async function subirArchivos(files) {
    let n = 0;
    for (const f of files) {
      const { wb, b64 } = await leerLibro(f);
      const filas = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { raw: true, defval: '' }).filter((r) => r.numEcheq || r.importe)
        .map((r) => ({ nro: digitos(r.numEcheq), benef: String(r.beneficiario || '').trim(), benef_cuit: digitos(r.nroCuiCdi), importe: Math.round(num(r.importe) * 100) / 100,
          fecha_pago: fechaDe(r.fechaPago), tipo: r.tipoCheque, concepto: r.concepto }));
      if (!filas.length) { T.aviso(`${f.name}: no tiene cheques (¿es el archivo del banco?)`, true); continue; }
      // la sociedad que emite sale del nombre del archivo (ECHEQ_FARMAQUEN_TERVIS_..., ECHEQ DEL SUD APTEEK ...): la que aparece último
      const nom = ' ' + normal(f.name.replace(/\.[^.]+$/, '').replace(/[_\-]/g, ' ')) + ' ';
      const cands = [];
      for (const a of datos.aut) { const n = normal(a.sociedad); const i = nom.lastIndexOf(' ' + n + ' '); if (n && i >= 0 && a.soc) cands.push([i, a.soc]); }
      if (!cands.length) for (const [n, sc] of Object.entries(NOMBRE)) { const i = nom.lastIndexOf(' ' + n + ' '); if (i >= 0) cands.push([i, sc]); }
      const soc = cands.length ? cands.sort((x, y) => y[0] - x[0])[0][1] : null;
      if (!soc) { T.aviso(`${f.name}: no sé de qué sociedad es (el nombre tiene que ser ECHEQ_FARMAQUEN_SOCIEDAD_AAAAMMDD)`, true); continue; }
      const viejos = datos.arch.filter((a) => a.soc === soc && ['subido', 'diferencias'].includes(a.estado)).map((a) => a.id);
      if (viejos.length) await sb.from('echeq_arch').delete().in('id', viejos);
      const ins = await sb.from('echeq_arch').insert({ fecha_op: fecha, soc, archivo: f.name, contenido: b64, filas });
      if (ins.error) throw new Error(ins.error.message);
      n++;
    }
    if (n) T.aviso(`${n} archivo(s) ECHEQ subidos para el ${dd(fecha)}.`);
  }

  // ---- 3) cruce
  function cruzar() {
    const socs = [...new Set(datos.aut.map((a) => a.soc || a.sociedad).concat(datos.arch.map((a) => a.soc)))].sort();
    return socs.map((s) => {
      const aut = datos.aut.filter((a) => (a.soc || a.sociedad) === s);
      const arch = datos.arch.filter((a) => a.soc === s).slice(-1)[0] || null; // el último archivo subido de esa sociedad
      const filas = arch ? arch.filas || [] : [];
      const probs = [], avisos = [], usados = new Set();
      for (const r of filas) {
        // 16/12 Carla: el número de cheque es indistinto (la app de Pagos puede asignarlo a otra fecha); lo que tiene que coincidir es importe, fecha de pago y beneficiario
        const libre = (x, i) => !usados.has(i);
        const igual = (x) => Math.abs(Number(x.importe) - r.importe) < 0.005 && x.fecha_pago === r.fecha_pago;
        const a = aut.find((x, i) => libre(x, i) && igual(x) && x.nro === r.nro) || aut.find((x, i) => libre(x, i) && igual(x))
          || aut.find((x, i) => libre(x, i) && x.nro && x.nro === r.nro);
        if (!a) { probs.push(`cheque ${r.nro} por ${M(r.importe)} al ${dd(r.fecha_pago)}: no está autorizado`); continue; }
        usados.add(aut.indexOf(a));
        if (Math.abs(Number(a.importe) - r.importe) >= 0.005) probs.push(`cheque ${r.nro}: importe ${M(r.importe)}, autorizado ${M(a.importe)}`);
        if (a.fecha_pago !== r.fecha_pago) probs.push(`cheque ${r.nro}: fecha ${dd(r.fecha_pago)}, autorizada ${dd(a.fecha_pago)}`);
        if (a.nro && a.nro !== r.nro && igual(a)) avisos.push(`cheque ${r.nro}: en la OP figura con el nro ${a.nro} (no importa)`);
        if (digitos(a.beneficiario_cuit) && r.benef_cuit !== digitos(a.beneficiario_cuit)) probs.push(`cheque ${r.nro}: beneficiario ${r.benef} (${r.benef_cuit})`);
      }
      aut.forEach((a, i) => { if (!usados.has(i) && arch) probs.push(`falta en el archivo: ${a.nro ? 'cheque ' + a.nro + ' ' : ''}${M(a.importe)} al ${dd(a.fecha_pago)}`); });
      let estado;
      if (!aut.length) estado = ['mal', 'Archivo SIN autorizar'];
      else if (!arch) estado = ['amb', 'Falta el archivo'];
      else if (probs.length) estado = ['mal', 'Con diferencias'];
      else estado = ['ok', 'Coincide'];
      return { s, aut, arch, filas, probs, avisos, estado, ok: estado[0] === 'ok' };
    });
  }

  const BANCO = { subido: ['', 'En la app'], enviar: ['amb', 'Enviado al robot…'], cargando: ['amb', 'Cargando en Credicoop…'], cargado: ['ok', 'Cargado en Credicoop (falta firma)'],
    revisar: ['amb', 'Revisar en Credicoop'], error: ['mal', 'Error al cargar'], firmado: ['ok', '✓ Firmado y emitido'] };

  async function pintar() {
    const el = $('echeq'); if (!el) return;
    el.innerHTML = '<div class="mn-card"><div class="mn-l">ECHEQ a emitir</div><p>Cargando…</p></div>';
    try { await cargar(); } catch (e) { el.innerHTML = `<div class="mn-card"><div class="mn-l">ECHEQ a emitir</div><p class="mal">No se pudo leer: ${esc(e.message)}</p></div>`; return; }
    const cr = cruzar(), listos = cr.filter((c) => c.ok && c.arch && ['subido', 'revisar', 'error'].includes(c.arch.estado));
    const totA = datos.aut.reduce((s, a) => s + Number(a.importe || 0), 0), totF = cr.reduce((s, c) => s + c.filas.reduce((x, r) => x + r.importe, 0), 0);
    // 16/12: panel para quien firma (Silvestrini): qué está pendiente de firma en Credicoop y que todo esté controlado
    const aFirmar = cr.filter((c) => c.arch && c.arch.estado === 'cargado');
    const quien = (e) => ({ cmarchant: 'Carla', proveedorescyo: 'Valeria', proveedores: 'Ailin' }[String(e || '').split('@')[0]] || String(e || '').split('@')[0]);
    const hora = (t) => t ? new Date(t).toLocaleString('es-AR', { day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit' }) : '';
    const firma = aFirmar.length ? `<div class="mn-card" style="border:2px solid ${aFirmar.every((c) => c.ok) ? 'var(--pos)' : 'var(--neg)'}">
      <div class="mn-l">Pendiente de firma en Credicoop · ${dd(fecha)}</div>
      <div class="${aFirmar.every((c) => c.ok) ? 'ok' : 'mal'}" style="font-size:16px;margin:6px 0 2px">${aFirmar.every((c) => c.ok) ? '✓ Todo OK para firmar' : '✗ NO FIRMAR: hay diferencias'}</div>
      <div class="eq-wrap"><table class="eq-t"><thead><tr><th>Soc.</th><th>Cheques</th><th class="num">Total</th><th>Controles</th></tr></thead><tbody>
      ${aFirmar.map((c) => { const tot = c.filas.reduce((x, r) => x + r.importe, 0), aut = c.aut[0] || {};
        return `<tr><td><b>${esc(c.s)}</b></td><td>${c.filas.map((r) => `${esc(r.nro)} · ${M(r.importe)}<small class="d">pago ${dd(r.fecha_pago)} · ${esc(r.benef)}</small>`).join('')}</td><td class="num">${M(tot)}</td>
          <td><span class="${c.aut.length ? 'ok' : 'mal'}">${c.aut.length ? '✓' : '✗'} Autorizado</span><small class="d">${c.aut.length ? 'por ' + esc(quien(aut.cargado_por)) + ' ' + esc(hora(aut.creado)) : 'sin OP'}</small>
            <span class="${c.ok ? 'ok' : 'mal'}">${c.ok ? '✓' : '✗'} Coincide con la OP</span><small class="d">importe, fecha de pago y beneficiario</small>
            <span class="ok">✓ El banco importó lo mismo</span><small class="d">controlado por el robot antes de enviar a la firma ${esc(hora(c.arch.actualizado))}</small></td></tr>`; }).join('')}
      </tbody></table></div>
      <div class="eq-ops"><button class="btn sec" data-eq="estado">Ver si ya se firmó</button></div>
      <div class="mn-src">Total a firmar: <b>$ ${M(aFirmar.reduce((s, c) => s + c.filas.reduce((x, r) => x + r.importe, 0), 0))}</b> en ${aFirmar.reduce((s, c) => s + c.filas.length, 0)} cheque(s). Se firma en Credicoop → Firmar operaciones.</div></div>` : '';
    el.innerHTML = firma + `<div class="mn-card"><div class="mn-l">ECHEQ a emitir en Credicoop</div>
      <div class="eq-ops"><label>Día de la OP <input type="date" id="eqFecha" value="${fecha}"></label>
        ${esAdmin ? '<button class="btn pri" data-eq="op">Subir OP (autorizado)</button>' : ''}
        <button class="btn sec" data-eq="arch">Subir archivos ECHEQ</button>
        <button class="btn pri" data-eq="enviar" ${listos.length ? '' : 'disabled'}>Cargar en Credicoop (${listos.length})</button></div>
      <div class="mn-grid g3"><div><small>Autorizado</small><b class="num">${M(totA)}</b></div><div><small>En archivos</small><b class="num">${M(totF)}</b></div>
        <div><small>Coinciden</small><b class="num ${cr.every((c) => c.ok) && cr.length ? 'ok' : 'mal'}">${cr.filter((c) => c.ok).length} de ${cr.length}</b></div></div>
      <div class="eq-wrap"><table class="eq-t"><thead><tr><th>Soc.</th><th>Autorizado (OP)</th><th>Archivo ECHEQ</th><th>Control</th><th>Banco</th></tr></thead><tbody>
      ${cr.map((c) => `<tr><td><b>${esc(c.s)}</b></td>
        <td>${c.aut.map((a) => `${a.nro ? esc(a.nro) + ' · ' : ''}<span class="num">${M(a.importe)}</span><small class="d">pago ${dd(a.fecha_pago)}</small>`).join('<br>') || '—'}</td>
        <td>${c.filas.map((r) => `${esc(r.nro)} · <span class="num">${M(r.importe)}</span><small class="d">pago ${dd(r.fecha_pago)} · ${esc(r.benef)}</small>`).join('<br>') || '—'}${c.arch ? `<small class="d">${esc(c.arch.archivo)} · ${esc((c.arch.subido_por || '').split('@')[0])}</small>` : ''}</td>
        <td><span class="${c.estado[0]}">${c.ok ? '✓' : '✗'} ${esc(c.estado[1])}</span>${c.probs.map((p) => `<small class="d mal">${esc(p)}</small>`).join('')}${c.avisos.map((p) => `<small class="d">${esc(p)}</small>`).join('')}</td>
        <td>${c.arch ? `<span class="${(BANCO[c.arch.estado] || ['', c.arch.estado])[0]}">${esc((BANCO[c.arch.estado] || ['', c.arch.estado])[1])}</span>${c.arch.detalle && c.arch.estado !== 'subido' ? `<small class="d">${esc(c.arch.detalle)}</small>` : ''}` : '—'}</td></tr>`).join('') || '<tr><td colspan="5">Todavía no hay OP ni archivos para este día.</td></tr>'}
      </tbody></table></div>
      <div class="mn-src">Solo se puede mandar a Credicoop lo que coincide en todo (importe, fecha de pago y beneficiario; el número de cheque no importa) con la OP autorizada. El robot lo carga SIN firmar; la firma se hace en el banco.${esAdmin ? '' : ' La OP solo la pueden subir Carla y Valeria.'}</div>
      <input type="file" id="eqOP" accept=".xlsx,.xls" hidden><input type="file" id="eqArch" accept=".xls,.xlsx" multiple hidden></div>`;
  }

  document.addEventListener('click', async (e) => {
    const b = e.target.closest('[data-eq]'); if (!b || !$('echeq') || $('echeq').hidden) return;
    const k = b.dataset.eq;
    if (k === 'op') $('eqOP').click();
    if (k === 'arch') $('eqArch').click();
    if (k === 'estado') { T.actualizar('ECHEQ'); return; }
    if (k === 'enviar') {
      const listos = cruzar().filter((c) => c.ok && c.arch && ['subido', 'revisar', 'error'].includes(c.arch.estado));
      if (!listos.length) return;
      const tot = listos.reduce((s, c) => s + c.filas.reduce((x, r) => x + r.importe, 0), 0);
      if (!confirm(`Se van a cargar en Credicoop ${listos.length} archivo(s) por $ ${M(tot)} (${listos.map((c) => c.s).join(', ')}), SIN firmar. ¿Seguir?`)) return;
      b.disabled = true;
      const r = await sb.rpc('echeq_enviar', { p_ids: listos.map((c) => c.arch.id) });
      if (r.error) { T.aviso('No se pudo: ' + r.error.message, true); b.disabled = false; return; }
      T.actualizar('ECHEQ'); pintar();
    }
  });
  document.addEventListener('change', async (e) => {
    const t = e.target;
    if (t.id === 'eqFecha') { fecha = t.value || hoy(); pintar(); return; }
    if (t.id === 'eqOP' || t.id === 'eqArch') {
      const fs = [...t.files]; t.value = ''; if (!fs.length) return;
      try { if (t.id === 'eqOP') await subirOP(fs[0]); else await subirArchivos(fs); } catch (err) { T.aviso('No se pudo leer el archivo: ' + err.message, true); }
      pintar();
    }
  });

  // aviso en la pestaña: cuántos ECHEQ están pendientes de firma
  async function marca() {
    const r = await sb.from('echeq_arch').select('id', { count: 'exact', head: true }).eq('estado', 'cargado').gte('fecha_op', T.isoDia(new Date(Date.now() - 7 * 864e5)));
    const b = document.querySelector('[data-vista=echeq]'); if (b) b.textContent = r.count ? `ECHEQ · ${r.count} a firmar` : 'ECHEQ';
  }
  marca().catch(() => {}); setInterval(() => marca().catch(() => {}), 120000);
  T.pintarEcheq = async () => { await pintar(); marca().catch(() => {}); };
  const prev = T.alTerminar;
  T.alTerminar = (bs) => { if (prev) prev(bs); if (bs.includes('echeq')) { marca().catch(() => {}); if (!$('echeq').hidden) pintar(); } };
})();
