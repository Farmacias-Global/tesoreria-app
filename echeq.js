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
  // 17/12 Carla: en el nombre del archivo los nombres compuestos van con una sola palabra (BEAUTY, PILL, GLOBAL...) o con la sigla
  const ALIAS_ARCH = { ...NOMBRE, BEAUTY: 'BP', PILL: 'PB', PILLBOX: 'PB', GLOBAL: 'GB', REMEDY: 'RH', BOSCO: 'DB', HEALTHY: 'HB', SOLUTION: 'PS', ...Object.fromEntries(Object.values(NOMBRE).map((c) => [c, c])) };
  const hoy = () => T.isoDia(new Date());
  let fecha = hoy(), datos = { aut: [], arch: [] }, esAdmin = false, miMail = '';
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
    const [a, b, adm, ant] = await Promise.all([
      sb.from('echeq_aut').select('*').eq('fecha_op', fecha).order('soc'),
      sb.from('echeq_arch').select('id,fecha_op,soc,archivo,filas,estado,detalle,subido_por,creado,actualizado,autorizado').eq('fecha_op', fecha).order('creado'),
      sb.rpc('es_admin_claves'),
      // 21/12 Carla: lo que quedó sin firmar (o retenido) de días anteriores se sigue viendo, sin cambiar la fecha
      sb.from('echeq_arch').select('id,fecha_op,soc,archivo,filas,estado,detalle,subido_por,creado,actualizado,autorizado').in('estado', ['cargado', 'retenido'])
        .lt('fecha_op', fecha).gte('fecha_op', T.isoDia(new Date(new Date(fecha + 'T12:00').getTime() - 30 * 864e5))).order('fecha_op'),
    ]);
    if (a.error || b.error) throw new Error((a.error || b.error).message);
    datos = { aut: a.data || [], arch: (ant.data || []).filter((x) => x.autorizado).concat(b.data || []) }; esAdmin = !!adm.data;
    try { const ss = await sb.auth.getSession(); miMail = String((ss.data.session && ss.data.session.user.email) || T.usuario() || '').toLowerCase(); } catch (e) { miMail = String(T.usuario() || '').toLowerCase(); }
  }

  // ---- 1) OP autorizada. 16/12: puede haber varias OP por día (Del Sud, Farmaquen...): una OP con el mismo nombre de archivo reemplaza
  // solo sus renglones que todavía no se usaron; lo que ya se mandó a Credicoop queda congelado.
  // 17/12 Carla: también sube el libro "Venta de cheques" (una pestaña por día, ej. 17122026) con DE | A | IMPORTE | F. EMISION | FECHA | BANCO.
  // DE = sociedad que emite, A = sociedad del grupo que lo recibe (beneficiario). Se toma la pestaña del día elegido arriba.
  const NOM_SOC = Object.fromEntries(Object.entries(NOMBRE).map(([n, c]) => [c, n]));
  const CUIT_SOC = Object.fromEntries(Object.entries(SOC).map(([c, s]) => [s, c]));
  const diaPestana = (n) => { const d = String(n).replace(/\D/g, ''); if (d.length < 7 || d.length > 8) return null; const y = d.slice(-4), m = d.slice(-6, -4), x = d.slice(0, -6).padStart(2, '0'); return `${y}-${m}-${x}`; };
  // 18/12 Carla: banco donde se vende cada cheque de financiación, para no tener que buscarlo en la planilla
  const nomBanco = (x) => { const t = normal(x); if (!t) return null;
    for (const [re, n] of [[/NACION|BNA/, 'Nación'], [/GALICIA/, 'Galicia'], [/CREDICOOP/, 'Credicoop'], [/MACRO/, 'Macro'], [/BPN|PROVINCIA DEL NEUQUEN|NEUQUEN/, 'BPN'], [/HIPOTEC/, 'Hipotecario'], [/SUPERVIELLE/, 'Supervielle'], [/BBVA|FRANCES/, 'BBVA'], [/SANTANDER/, 'Santander'], [/CHUBUT/, 'Chubut'], [/COMAFI/, 'Comafi'], [/PATAGONIA/, 'Patagonia'], [/ICBC/, 'ICBC']]) if (re.test(t)) return n;
    return String(x).trim(); };
  const registrados = new Set();
  async function registrarBancos(xs) {
    const nuevos = xs.filter((x) => x.cheque && x.banco && !registrados.has(x.cheque + '|' + x.banco));
    if (!nuevos.length) return;
    nuevos.forEach((x) => registrados.add(x.cheque + '|' + x.banco));
    const { error } = await sb.rpc('registrar_banco_cheques', { filas: nuevos });
    if (error) { nuevos.forEach((x) => registrados.delete(x.cheque + '|' + x.banco)); console.warn('registrar_banco_cheques', error.message); }
  }
  function opVentaCheques(f, wb) {
    const esCab = (r) => String(r[0] || '').trim().toUpperCase() === 'DE' && String(r[1] || '').trim().toUpperCase() === 'A';
    const tabs = wb.SheetNames.filter((n) => diaPestana(n));
    let tab;
    if (tabs.length >= 3) { // libro de Venta de cheques: la pestaña del día elegido arriba
      tab = tabs.find((n) => diaPestana(n) === fecha);
      if (!tab) throw new Error(`no hay pestaña del ${dd(fecha)} (busco "${fecha.slice(8)}${fecha.slice(5, 7)}${fecha.slice(0, 4)}"). Elegí arriba el día de la pestaña.`);
    } else { // 17/12 Carla: también un archivo suelto (ej. pagos_17122026.xlsx) con una hoja DE | A | IMPORTE
      tab = wb.SheetNames.find((n) => XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: null }).slice(0, 15).some(esCab));
      if (!tab) return null; // no es formato DE | A
    }
    const filas = XLSX.utils.sheet_to_json(wb.Sheets[tab], { header: 1, raw: true, defval: null });
    const h = filas.findIndex(esCab);
    if (h < 0) throw new Error(`en la pestaña ${tab} no encuentro el encabezado DE | A | IMPORTE`);
    const cab = filas[h].map((c) => String(c || '').trim().toUpperCase());
    const col = (re) => cab.findIndex((c) => re.test(c));
    const iI = col(/^IMPORTE/), iE = col(/EMISI/), iF = cab.findIndex((c, i) => /^FECHA/.test(c) && i !== iE), iN = col(/^CHEQUE/), iBk = col(/^BANCO/);
    const out = [], malos = [];
    for (const r of filas.slice(h + 1)) {
      const de = String(r[0] || '').trim().toUpperCase(), a = String(r[1] || '').trim().toUpperCase(), imp = num(r[iI]);
      if (!de && !a) continue; if (!imp) continue;
      const fp = fechaDe(r[iF]), fe = iE >= 0 ? fechaDe(r[iE]) : fecha;
      if (!CUIT_SOC[de] || !CUIT_SOC[a]) { malos.push(`${de}→${a} ${M(imp)}: no conozco la sigla`); continue; }
      if (!fp || fp <= (fe || fecha)) { malos.push(`${de}→${a} ${M(imp)}: la fecha de pago ${dd(fp)} es anterior a la emisión ${dd(fe)}`); continue; }
      const nro = iN >= 0 ? digitos(r[iN]) : '';
      out.push({ fecha_op: fecha, op: `${f.name} · ${tab}`, soc: de, sociedad: NOM_SOC[de] || de, cuit: CUIT_SOC[de], importe: Math.round(imp * 100) / 100,
        fecha_pago: fp, nro: nro || null, beneficiario_cuit: CUIT_SOC[a], banco: iBk >= 0 ? nomBanco(r[iBk]) : null });
    }
    if (malos.length) throw new Error(`pestaña ${tab}: ${malos.length} renglón(es) a corregir antes de subir: ` + malos.slice(0, 4).join(' · ') + (malos.length > 4 ? ` · y ${malos.length - 4} más` : ''));
    if (!out.length) throw new Error(`la pestaña ${tab} no tiene cheques`);
    return out;
  }

  // 18/12 Carla: pagos a proveedores de UNA sociedad (ej. pagos_FARMAQUEN_18122026.xlsx): una fila por factura/NC con
  // N° Factura | Proveedor | CUIT | Tipo | Estado | Monto | Fecha pago. La sociedad sale del nombre del archivo.
  // Se autoriza UN cheque por proveedor (CUIT) y fecha de pago: suma de sus facturas menos las notas de crédito.
  function opProveedores(f, wb) {
    for (const n of wb.SheetNames) {
      const filas = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: null });
      const h = filas.slice(0, 15).findIndex((r) => { const c = r.map((x) => String(x || '').trim().toUpperCase()); return c.includes('PROVEEDOR') && c.includes('CUIT') && c.some((x) => /^MONTO|^IMPORTE/.test(x)) && c.some((x) => /FECHA/.test(x)) && !c.includes('SOCIEDAD'); });
      if (h < 0) continue;
      const cab = filas[h].map((c) => String(c || '').trim().toUpperCase()), col = (re) => cab.findIndex((c) => re.test(c));
      const iP = col(/^PROVEEDOR/), iC = col(/^CUIT/), iI = col(/^MONTO|^IMPORTE/), iF = col(/FECHA.*PAGO|^FECHA/), iN = col(/FACTURA|^N°|^NRO/);
      const nom = ' ' + normal(f.name.replace(/\.[^.]+$/, '').replace(/[_\-]/g, ' ')) + ' ', cands = [];
      for (const [k, sc] of Object.entries(ALIAS_ARCH)) { const i = nom.lastIndexOf(' ' + k + ' '); if (i >= 0) cands.push([i, sc]); }
      let soc = cands.length ? cands.sort((x, y) => y[0] - x[0])[0][1] : null;
      if (!soc) { const r = prompt('¿De qué sociedad son estos pagos? (sigla, ej. FQ)', ''); if (r === null) return []; soc = r.trim().toUpperCase(); }
      if (!CUIT_SOC[soc]) throw new Error(`no conozco la sociedad "${soc}" (el nombre del archivo tiene que decirla, ej. pagos_FARMAQUEN_18122026)`);
      const g = {}, malos = [];
      for (const r of filas.slice(h + 1)) {
        const imp = num(r[iI]); if (!imp && !r[iP]) continue;
        const ben = digitos(r[iC]), fp = fechaDe(r[iF]);
        if (ben.length !== 11 || !fp) { malos.push(`${r[iP] || '?'} ${M(imp)}`); continue; }
        const k = ben + '|' + fp, x = g[k] = g[k] || { prov: String(r[iP] || '').trim(), ben, fp, imp: 0, facts: [] };
        x.imp += imp; if (iN >= 0 && r[iN]) x.facts.push(String(r[iN]).trim());
      }
      if (malos.length) throw new Error(`falta el CUIT o la fecha de pago en ${malos.length} renglón(es): ${malos.slice(0, 4).join(', ')}`);
      const out = Object.values(g).filter((x) => x.imp > 0.009).map((x) => ({ fecha_op: fecha, op: f.name, soc, sociedad: NOM_SOC[soc] || soc, cuit: CUIT_SOC[soc],
        importe: Math.round(x.imp * 100) / 100, fecha_pago: x.fp, nro: null, beneficiario_cuit: x.ben }));
      const cero = Object.values(g).filter((x) => x.imp <= 0.009);
      if (cero.length) T.aviso(`${cero.length} proveedor(es) quedan en cero o a favor (notas de crédito mayores que las facturas) y no se autorizan: ${cero.map((x) => x.prov).join(', ')}`, true);
      return out;
    }
    return null;
  }

  // 18/12 Carla: otro formato (ej. ECHEQ_VARIOS.xls): emisor | Beneficiario | tipo | numero | importe | fecha pago
  // emisor = "SOC SENA", "SOC GLOBAL BUSINESS"…; numero = CUIT del beneficiario (tipo CUIT). Un cheque autorizado por renglón.
  function opEmisor(f, wb) {
    for (const n of wb.SheetNames) {
      const filas = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: null });
      const h = filas.slice(0, 15).findIndex((r) => { const c = r.map((x) => String(x || '').trim().toUpperCase()); return c.includes('EMISOR') && c.some((x) => /^BENEFICIARIO/.test(x)) && c.includes('IMPORTE'); });
      if (h < 0) continue;
      const cab = filas[h].map((c) => String(c || '').trim().toUpperCase()), col = (re) => cab.findIndex((c) => re.test(c));
      const iE = col(/^EMISOR/), iB = col(/^BENEFICIARIO/), iT = col(/^TIPO/), iN = col(/^NUMERO|^NÚMERO|^CUIT/), iI = col(/^IMPORTE/), iF = col(/FECHA/), iCh = col(/CHEQUE/);
      const out = [], malos = [];
      for (const r of filas.slice(h + 1)) {
        if (!r[iE] && !r[iB]) continue;
        const em = normal(String(r[iE] || '').replace(/^\s*SOC\.?\s+/i, '')), soc = ALIAS_ARCH[em] || NOMBRE[em] || (Object.entries(ALIAS_ARCH).find(([k]) => em.includes(k)) || [])[1];
        const ben = digitos(r[iN]), crudo = String(r[iI] == null ? '' : r[iI]).trim(), imp = typeof r[iI] === 'number' ? r[iI] : num(crudo.replace(/\./g, '').replace(',', '.'));
        const fp = fechaDe(r[iF]), quien = `${r[iE]} → ${r[iB]}`;
        if (!soc || !CUIT_SOC[soc]) { malos.push(`${quien}: no reconozco la sociedad emisora`); continue; }
        if (/^\d{2}-?\d{8}-?\d$/.test(crudo.replace(/\s/g, '')) || digitos(crudo) === ben) { malos.push(`${quien}: en "importe" está el CUIT, no el monto`); continue; }
        if (!imp || imp <= 0) { malos.push(`${quien}: sin importe`); continue; }
        if (iT >= 0 && !/CUIT|CUIL/i.test(String(r[iT] || 'CUIT')) || ben.length !== 11) { malos.push(`${quien}: falta el CUIT del beneficiario`); continue; }
        if (!fp) { malos.push(`${quien}: sin fecha de pago`); continue; }
        out.push({ fecha_op: fecha, op: f.name, soc, sociedad: NOM_SOC[soc] || soc, cuit: CUIT_SOC[soc], importe: Math.round(imp * 100) / 100, fecha_pago: fp, nro: iCh >= 0 && r[iCh] ? digitos(r[iCh]) : null, beneficiario_cuit: ben });
      }
      if (malos.length) throw new Error(`${malos.length} renglón(es) a corregir: ` + malos.slice(0, 4).join(' · ') + (malos.length > 4 ? ` · y ${malos.length - 4} más` : ''));
      if (!out.length) throw new Error('el archivo no tiene pagos');
      return out;
    }
    return null;
  }

  async function subirOP(f) {
    const { wb } = await leerLibro(f);
    const vc = opVentaCheques(f, wb);
    if (vc) { await guardarOP(vc[0].op, vc); return registrarBancos(vc.filter((o) => o.nro && o.banco).map((o) => ({ cheque: String(o.nro).replace(/^0+/, ''), banco: o.banco, importe: o.importe, fecha: o.fecha_pago }))); }
    const em = opEmisor(f, wb);
    if (em) return guardarOP(f.name, em);
    const pv = opProveedores(f, wb);
    if (pv) { if (!pv.length) return; return guardarOP(f.name, pv); }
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
      out.push({ fecha_op: fecha, op: f.name, soc: SOC[cuit] || NOMBRE[normal(r[iS])] || null, sociedad: String(r[iS]).trim(), cuit, importe: Math.round(num(r[iI]) * 100) / 100,
        fecha_pago: fechaDe(r[iF]), nro: iN >= 0 && r[iN] ? digitos(r[iN]) : null, beneficiario_cuit: iB >= 0 && r[iB] ? digitos(r[iB]) : null });
    }
    if (!out.length) throw new Error('La OP no tiene renglones con importe');
    // 16/12 Carla: el CUIT del beneficiario viene en el Excel (columna "CUIT BENEFICIARIO"), uno por renglón
    if (iB >= 0) {
      const malos = out.filter((o) => !o.beneficiario_cuit || o.beneficiario_cuit.length !== 11);
      if (malos.length) throw new Error(`falta o está mal el CUIT del beneficiario en ${malos.length} renglón(es): ${malos.slice(0, 5).map((o) => o.sociedad + ' ' + M(o.importe)).join(', ')}`);
    } else {
      const sug = /OP_FQ/i.test(f.name) ? '1' : /SUD|DDS/i.test(f.name) ? '2' : '';
      const r = prompt('Esta OP no tiene la columna "CUIT BENEFICIARIO". ¿A quién se le paga?\n1 = Farmaquen (30-64926649-9)\n2 = Droguería del Sud (30-53888062-7)\no escribí el CUIT', sug);
      if (r === null) return;
      const ben = r.trim() === '1' ? '30649266499' : r.trim() === '2' ? '30538880627' : digitos(r);
      if (ben.length !== 11) throw new Error('El CUIT del beneficiario tiene que tener 11 números');
      out.forEach((o) => { o.beneficiario_cuit = ben; });
    }
    return guardarOP(f.name, out);
  }
  // 23/12 Carla: ECHEQ individual con chequera, SIN OP y sin archivo de Ailin. Solo ella (la base lo controla).
  // La app arma el archivo de importación de Credicoop (mismo formato de 12 columnas) y el robot lo carga SIN firmar; firma Silvestrini.
  const limpio = (t, n) => String(t || '').toUpperCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^A-Z0-9.]/g, '').slice(0, n);
  async function sinOp() {
    document.getElementById('eqSinOp')?.remove();
    const ult = {}; try { const r = await sb.rpc('echeq_ult_nro'); (r.data || []).forEach((x) => { ult[x.soc] = Number(x.nro); }); } catch (e) { /* sin sugerencia */ }
    let agenda = []; try { const r = await sb.from('beneficiarios').select('nombre,cuit,titular_banco').not('cuit', 'is', null); agenda = r.data || []; } catch (e) { /* */ }
    const sig = (s) => ult[s] ? String(ult[s] + 1) : '';
    const txtUlt = (s) => ult[s] ? 'sigue al último usado: ' + ult[s] : 'sin número anterior registrado: ponelo a mano';
    const socs = [...new Set(Object.values(SOC))].sort();
    const d = document.createElement('div'); d.id = 'eqSinOp'; d.className = 'mn-card';
    d.innerHTML = `<div class="mn-l">ECHEQ individual sin OP · lo cargás vos, firma Silvestrini</div>
      <form style="display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:8px">
        <label>Sociedad que emite<select name="soc">${socs.map((x) => `<option>${x}</option>`).join('')}</select></label>
        <label>Nro. de cheque<input name="nro" inputmode="numeric" value="${sig(socs[0])}"><small class="d" id="eqSoUlt">${txtUlt(socs[0])}</small></label>
        <label>CUIT beneficiario<input name="ben" inputmode="numeric" placeholder="11 dígitos"></label>
        <label>Nombre beneficiario<input name="nom" placeholder="como figura en ARCA"></label>
        <label>Importe<input name="imp" inputmode="decimal" placeholder="1.234.567,89"></label>
        <label>Fecha de pago<input name="fp" type="date" value="${fecha}"></label>
        <label>Concepto<select name="con"><option value="FAC">FAC · factura</option><option value="VAR">VAR · varios</option></select></label>
        <label>Mail beneficiario (opcional)<input name="mail" type="email"></label>
        <label style="grid-column:1/-1">Motivo<input name="mot" placeholder="Por qué va sin OP / referencia del pago" maxlength="120"></label>
      </form>
      <div class="eq-ops"><button class="btn pri" data-eqso="ok">Cargar en Credicoop (sin firmar)</button><button class="btn sec" data-eqso="no">Cancelar</button></div>`;
    $('echeq').prepend(d);
    const campo = (n) => d.querySelector(`[name=${n}]`);
    campo('soc').addEventListener('change', (ev) => { campo('nro').value = sig(ev.target.value); d.querySelector('#eqSoUlt').textContent = txtUlt(ev.target.value); });
    campo('ben').addEventListener('change', () => {
      const c = digitos(campo('ben').value), b = agenda.find((x) => digitos(x.cuit) === c);
      if (b && !campo('nom').value) campo('nom').value = b.titular_banco || b.nombre || '';
    });
    d.addEventListener('click', async (ev) => {
      const b = ev.target.closest('[data-eqso]'); if (!b) return;
      if (b.dataset.eqso === 'no') { d.remove(); return; }
      const f = Object.fromEntries(new FormData(d.querySelector('form')));
      const imp = Math.round(num(f.imp) * 100) / 100, ben = digitos(f.ben), nro = digitos(f.nro), nom = limpio(f.nom, 50);
      if (!(imp > 0)) { alert('Importe inválido'); return; }
      if (nro.length < 6) { alert('Falta el número de cheque'); return; }
      if (ben.length !== 11) { alert('El CUIT del beneficiario tiene que tener 11 números'); return; }
      if (!nom) { alert('Falta el nombre del beneficiario'); return; }
      if (!f.fp) { alert('Falta la fecha de pago'); return; }
      if (!String(f.mot || '').trim()) { alert('Poné el motivo'); return; }
      if (!confirm(`Se carga en Credicoop SIN firmar:\n${f.soc} · cheque ${nro}\na ${nom} (${ben})\npor $ ${M(imp)}, pago ${dd(f.fp)}\n\nDespués lo firma Silvestrini. ¿Seguir?`)) return;
      // archivo de importación Credicoop (12 columnas, igual al de Ailin)
      const [y, m, dia] = f.fp.split('-').map(Number), serial = (Date.UTC(y, m - 1, dia) - Date.UTC(1899, 11, 30)) / 864e5;
      const ws = XLSX.utils.aoa_to_sheet([['numEcheq', 'beneficiario', 'tipoCuiCdi', 'nroCuiCdi', 'importe', 'fechaPago', 'concepto', 'motivoPago', 'tipoCheque', 'caracter', 'modo', 'mail'],
        [Number(nro), nom, 'CUIT', Number(ben), imp, serial, f.con, limpio('PAG' + f.mot, 60), 'ECHD', 1, 1, String(f.mail || '').trim()]]);
      ws.F2.z = 'dd/mm/yyyy';
      const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Hoja1');
      const b64 = XLSX.write(wb, { bookType: 'biff8', type: 'base64' });
      const cuit = Object.keys(SOC).find((c) => SOC[c] === f.soc) || '';
      b.disabled = true;
      const { error } = await sb.rpc('echeq_individual', { p_fecha_op: fecha, p_soc: f.soc, p_cuit_soc: cuit, p_nro: nro, p_benef: nom, p_benef_cuit: ben, p_importe: imp,
        p_fecha_pago: f.fp, p_motivo: f.mot, p_archivo: `ECHEQ_INDIVIDUAL_${f.soc}_${nro}.xls`, p_contenido: b64 });
      if (error) { alert('No se pudo: ' + error.message); b.disabled = false; return; }
      d.remove(); T.aviso(`ECHEQ ${nro} de ${f.soc} por ${M(imp)}: el robot lo carga en Credicoop sin firmar.`);
      T.actualizar('ECHEQ'); pintar();
    });
  }
  async function guardarOP(nombre, out) {
    const misma = datos.aut.filter((a) => a.op === nombre && !a.arch_id);
    if (misma.length && !confirm(`Ya subiste "${nombre}" para el ${dd(fecha)}. ¿Reemplazar sus ${misma.length} renglones pendientes?`)) return;
    if (misma.length) { const del = await sb.from('echeq_aut').delete().in('id', misma.map((a) => a.id)); if (del.error) throw new Error(del.error.message); }
    const ins = await sb.from('echeq_aut').insert(out); if (ins.error) throw new Error(ins.error.message);
    const tot = out.reduce((s, o) => s + o.importe, 0);
    T.aviso(`OP "${nombre}" cargada: ${out.length} cheques autorizados por ${M(tot)}.`);
  }

  // ---- 2) archivos ECHEQ de Ailin
  async function subirArchivos(files) {
    let n = 0;
    for (const f of files) {
      const { wb, b64 } = await leerLibro(f);
      // 17/12: se lee por posición (las 12 columnas del formato de importación de Credicoop), así sirve con encabezados
      // "numEcheq, beneficiario..." o "numero de echeq, Beneficiario...": nro | beneficiario | tipo | CUIT | importe | fecha pago | concepto | motivo | tipo ch
      const crudo = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: true, defval: '' });
      const ini = crudo.findIndex((r) => /echeq/i.test(String(r[0] || ''))) + 1;
      const filas = crudo.slice(ini).filter((r) => r[0] || num(r[4]))
        .map((r) => ({ nro: digitos(r[0]), benef: String(r[1] || '').trim(), benef_cuit: digitos(r[3]), importe: Math.round(num(r[4]) * 100) / 100,
          fecha_pago: fechaDe(r[5]), tipo: r[8], concepto: r[6] }));
      if (!filas.length) { T.aviso(`${f.name}: no tiene cheques (¿es el archivo del banco?)`, true); continue; }
      // la sociedad que emite sale del nombre del archivo (ECHEQ_FARMAQUEN_TERVIS_..., ECHEQ DEL SUD APTEEK ...): la que aparece último
      const nom = ' ' + normal(f.name.replace(/\.[^.]+$/, '').replace(/[_\-]/g, ' ')) + ' ';
      const cands = [];
      for (const a of datos.aut) { const n = normal(a.sociedad); const i = nom.lastIndexOf(' ' + n + ' '); if (n && i >= 0 && a.soc) cands.push([i, a.soc]); }
      for (const [n, sc] of Object.entries(ALIAS_ARCH)) { const i = nom.lastIndexOf(' ' + n + ' '); if (i >= 0) cands.push([i, sc]); }
      const soc = cands.length ? cands.sort((x, y) => y[0] - x[0])[0][1] : null;
      if (!soc) { T.aviso(`${f.name}: no sé de qué sociedad es (el nombre tiene que decir la sociedad, ej. ECHEQ_FARMAQUEN_TERVIS_AAAAMMDD)`, true); continue; }
      const ya = datos.arch.find((a) => a.archivo === f.name && !['subido'].includes(a.estado));
      if (ya) { T.aviso(`${f.name}: ese archivo ya se mandó a Credicoop (${(BANCO[ya.estado] || [, ya.estado])[1]}); no se vuelve a subir`, true); continue; }
      const viejos = datos.arch.filter((a) => a.archivo === f.name && a.estado === 'subido').map((a) => a.id);
      if (viejos.length) await sb.from('echeq_arch').delete().in('id', viejos);
      const ins = await sb.from('echeq_arch').insert({ fecha_op: fecha, soc, archivo: f.name, contenido: b64, filas });
      if (ins.error) throw new Error(ins.error.message);
      n++;
    }
    if (n) T.aviso(`${n} archivo(s) ECHEQ subidos para el ${dd(fecha)}.`);
  }

  // ---- 3) cruce. Cada archivo se compara contra los renglones autorizados de su sociedad que todavía no usó otro archivo.
  // Los archivos ya mandados a Credicoop se comparan contra lo autorizado que quedó congelado cuando se mandaron.
  // 18/12 Carla: la OP autoriza la factura (bruto) y el cheque sale neto de retenciones. Se acepta un cheque MENOR que lo autorizado
  // hasta RET_MAX (15%), con la misma fecha de pago y el mismo CUIT de beneficiario (si la OP no trae CUIT, no se acepta). Queda a la vista.
  const RET_MAX = 0.15;
  // 18/12 Carla: Ailin puede pagar por factura o agrupado por proveedor. La OP autoriza por proveedor + fecha (suma de facturas),
  // así que se acepta UN cheque por ese total o VARIOS cheques al mismo CUIT y fecha que lo sumen (con retenciones, hasta RET_MAX menos).
  function comparar(filas, aut) {
    const probs = [], avisos = [], usados = new Set(), hechos = new Set();
    const libre = (i) => !usados.has(i);
    const cuitA = (x) => digitos(x.beneficiario_cuit);
    const tomar = (r, a, ret) => {
      usados.add(aut.indexOf(a)); hechos.add(r); if (ret) r.ret = ret; if (a.banco) r.banco = a.banco;
      if (cuitA(a) && r.benef_cuit !== cuitA(a)) probs.push(`cheque ${r.nro}: beneficiario ${r.benef} (${r.benef_cuit}), autorizado ${a.beneficiario_cuit}`);
      if (a.nro && a.nro !== r.nro) avisos.push(`cheque ${r.nro}: en la OP figura con el nro ${a.nro} (no importa)`);
    };
    // 1) coincidencia exacta, un cheque contra un renglón autorizado (el número de cheque es indistinto)
    for (const r of filas) {
      const igual = (x) => Math.abs(Number(x.importe) - r.importe) < 0.005 && x.fecha_pago === r.fecha_pago && (!cuitA(x) || cuitA(x) === r.benef_cuit);
      const a = aut.find((x, i) => libre(i) && igual(x) && x.nro === r.nro) || aut.find((x, i) => libre(i) && igual(x))
        || aut.find((x, i) => libre(i) && Math.abs(Number(x.importe) - r.importe) < 0.005 && x.fecha_pago === r.fecha_pago);
      if (a) tomar(r, a, 0);
    }
    // 2) varios cheques (por factura) al mismo CUIT y fecha que suman un renglón autorizado (exacto o con retenciones)
    const grupos = {};
    for (const r of filas) if (!hechos.has(r) && r.benef_cuit) (grupos[r.benef_cuit + '|' + r.fecha_pago] = grupos[r.benef_cuit + '|' + r.fecha_pago] || []).push(r);
    for (const rs of Object.values(grupos)) {
      if (rs.length < 2) continue;
      const tot = Math.round(rs.reduce((t, r) => t + r.importe, 0) * 100) / 100;
      const a = aut.find((x, i) => libre(i) && cuitA(x) === rs[0].benef_cuit && x.fecha_pago === rs[0].fecha_pago && Number(x.importe) + 0.005 >= tot && tot >= Number(x.importe) * (1 - RET_MAX));
      if (!a) continue;
      const ret = Math.round((Number(a.importe) - tot) * 100) / 100;
      rs.forEach((r) => { hechos.add(r); r.grupo = rs.length; if (a.banco) r.banco = a.banco; });
      usados.add(aut.indexOf(a));
      if (ret > 0.004) rs[0].ret = ret;
      avisos.push(`${rs.length} cheques a ${rs[0].benef} (${rs.map((r) => r.nro).join(', ')}) suman ${M(tot)} contra ${M(a.importe)} autorizado${ret > 0.004 ? ` → retenciones ${M(ret)} (${(ret / Number(a.importe) * 100).toFixed(1)}%)` : ''}`);
    }
    // 3) un cheque con retenciones: el autorizado más cercano por encima, mismo beneficiario (CUIT) y fecha
    for (const r of filas) {
      if (hechos.has(r)) continue;
      const cands = aut.filter((x, i) => libre(i) && x.fecha_pago === r.fecha_pago && cuitA(x) && cuitA(x) === r.benef_cuit
        && Number(x.importe) > r.importe && r.importe >= Number(x.importe) * (1 - RET_MAX)).sort((x, y) => Number(x.importe) - Number(y.importe));
      if (!cands.length) continue;
      const a = cands[0], ret = Math.round((Number(a.importe) - r.importe) * 100) / 100;
      avisos.push(`cheque ${r.nro}: ${M(r.importe)} contra ${M(a.importe)} autorizado → retenciones ${M(ret)} (${(ret / Number(a.importe) * 100).toFixed(1)}%)`);
      tomar(r, a, ret);
    }
    for (const r of filas) if (!hechos.has(r)) probs.push(`cheque ${r.nro} por ${M(r.importe)} al ${dd(r.fecha_pago)} a ${r.benef}: no está autorizado`);
    return { probs, avisos, usados };
  }
  function cruzar() {
    const enviados = datos.arch.filter((a) => a.estado !== 'subido' && a.autorizado);
    const pool = datos.aut.filter((a) => !a.arch_id);
    const socs = [...new Set(pool.map((a) => a.soc || a.sociedad).concat(datos.arch.filter((a) => a.estado === 'subido' || !a.autorizado).map((a) => a.soc)))].sort();
    const pend = [];
    for (const s of socs) {
      let libres = pool.filter((a) => (a.soc || a.sociedad) === s);
      for (const arch of datos.arch.filter((a) => a.soc === s && (a.estado === 'subido' || !a.autorizado))) {
        const filas = arch.filas || [], c = comparar(filas, libres);
        const aut = libres.filter((x, i) => c.usados.has(i));
        if (!libres.length) c.probs.unshift('no hay OP autorizada para esta sociedad');
        else if (aut.length !== filas.length) { /* ya se anotaron los no autorizados */ }
        const ok = !c.probs.length && aut.length === filas.length;
        const cr = filas.some((r) => r.ret);
        pend.push({ s, arch, filas, aut, probs: c.probs, avisos: c.avisos, ok, estado: ok ? ['ok', cr ? 'Coincide (con retenciones)' : 'Coincide'] : !libres.length ? ['mal', 'Archivo SIN autorizar'] : ['mal', 'Con diferencias'] });
        if (ok) libres = libres.filter((x, i) => !c.usados.has(i));
      }
      if (libres.length) pend.push({ s, arch: null, filas: [], aut: libres, probs: [], avisos: [], ok: false, estado: ['amb', 'Falta el archivo'] });
    }
    const env = enviados.map((arch) => { const aut = arch.autorizado || [], c = comparar(arch.filas || [], aut);
      const ok = !c.probs.length && c.usados.size === (arch.filas || []).length && aut.length === (arch.filas || []).length;
      return { s: arch.soc, arch, filas: arch.filas || [], aut, probs: c.probs, avisos: c.avisos, ok, estado: ok ? ['ok', (arch.filas || []).some((r) => r.ret) ? 'Coincidía (con retenciones)' : 'Coincidía'] : ['mal', 'Con diferencias'] }; });
    // 18/12: los cheques de financiación ya mandados quedan registrados con su banco de venta (los usa el Cash)
    registrarBancos(env.flatMap((e) => e.filas.filter((r) => r.banco && r.nro).map((r) => ({ cheque: String(r.nro).replace(/^0+/, ''), banco: r.banco, importe: r.importe, fecha: r.fecha_pago }))));
    return { pend, env };
  }

  const BANCO = { subido: ['', 'En la app'], enviar: ['amb', 'Enviado al robot…'], cargando: ['amb', 'Cargando en Credicoop…'], cargado: ['ok', 'Cargado en Credicoop (falta firma)'],
    revisar: ['amb', 'Revisar en Credicoop'], error: ['mal', 'Error al cargar'], firmado: ['ok', '✓ Firmado'], retenido: ['mal', '✗ RETENIDA en Credicoop'], sin_pendiente: ['ok', 'Ya no está pendiente de firma (firmada o cancelada)'] };
  const quien = (e) => ({ cmarchant: 'Carla', proveedorescyo: 'Valeria', proveedores: 'Ailin', lsilvestrini: 'Silvestrini' }[String(e || '').split('@')[0]] || String(e || '').split('@')[0]);
  const hora = (t) => t ? new Date(t).toLocaleString('es-AR', { day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit' }) : '';
  const listosDe = (cr) => cr.pend.filter((c) => c.ok && c.arch && c.arch.estado === 'subido').concat(cr.env.filter((c) => c.ok && ['revisar', 'error'].includes(c.arch.estado)));
  const totF = (c) => c.filas.reduce((x, r) => x + r.importe, 0);
  const celdaAut = (c) => c.aut.map((a) => `${a.nro ? esc(a.nro) + ' · ' : ''}<span class="num">${M(a.importe)}</span><small class="d">pago ${dd(a.fecha_pago)}${a.op ? ' · ' + esc(a.op) : ''}</small>`).join('<br>') || '—';
  const celdaArch = (c) => (c.filas.map((r) => `${esc(r.nro)} · <span class="num">${M(r.importe)}</span><small class="d">pago ${dd(r.fecha_pago)} · ${esc(r.benef)}</small>`).join('<br>') || '—') + (c.arch ? `<small class="d">${esc(c.arch.archivo)} · ${esc(quien(c.arch.subido_por))}</small>` : '');
  const celdaCtl = (c) => `<span class="${c.estado[0]}">${c.ok ? '✓' : '✗'} ${esc(c.estado[1])}</span>${c.probs.map((p) => `<small class="d mal">${esc(p)}</small>`).join('')}${c.avisos.map((p) => `<small class="d">${esc(p)}</small>`).join('')}`;
  const celdaBco = (c) => c.arch ? `<span class="${(BANCO[c.arch.estado] || ['', c.arch.estado])[0]}">${esc((BANCO[c.arch.estado] || ['', c.arch.estado])[1])}</span>${c.arch.detalle && c.arch.estado !== 'subido' ? `<small class="d">${esc(c.arch.detalle)}</small>` : ''}` : '—';

  // 17/12 Carla: para Silvestrini, a qué razones sociales tiene que entrar en Credicoop y un cuadrito resumen
  const nombreSoc = (sc) => (NOM_SOC[sc] || sc).toLowerCase().replace(/\b\w/g, (l) => l.toUpperCase());
  function resumenFirma(lista) {
    const por = {};
    for (const c of lista) {
      const r = por[c.s] || (por[c.s] = { n: 0, tot: 0, adh: new Set(), ok: true });
      r.n += c.filas.length; r.tot += totF(c); r.ok = r.ok && c.ok;
      const m = String(c.arch.detalle || '').match(/adherente\s+(\d+)/i); if (m) r.adh.add(m[1]);
    }
    const socs = Object.keys(por).sort((a, b) => nombreSoc(a).localeCompare(nombreSoc(b)));
    const todo = lista.every((c) => c.ok);
    return `<p style="margin:8px 0 4px">${todo ? 'Tenés que entrar en Credicoop a' : 'Revisar antes de firmar. Razones sociales con operaciones'}
      ${socs.length === 1 ? 'esta razón social' : `estas ${socs.length} razones sociales`} → <b>Firmar operaciones</b>:</p>
      <table class="eq-t" style="margin-top:4px"><thead><tr><th>Razón social</th><th>Adherente</th><th class="num">Cheques</th><th class="num">Total</th><th></th></tr></thead><tbody>
      ${socs.map((sc) => { const r = por[sc]; return `<tr><td><b>${esc(nombreSoc(sc))}</b> <small style="color:var(--mut)">${esc(sc)}</small></td><td>${esc([...r.adh].join(', ') || '—')}</td>
        <td class="num">${r.n}</td><td class="num">${M(r.tot)}</td><td class="${r.ok ? 'ok' : 'mal'}">${r.ok ? '✓' : '✗'}</td></tr>`; }).join('')}
      <tr><td><b>Total</b></td><td></td><td class="num"><b>${socs.reduce((s, sc) => s + por[sc].n, 0)}</b></td><td class="num"><b>${M(socs.reduce((s, sc) => s + por[sc].tot, 0))}</b></td><td></td></tr>
      </tbody></table>`;
  }

  async function pintar() {
    const el = $('echeq'); if (!el) return;
    el.innerHTML = '<div class="mn-card"><div class="mn-l">ECHEQ a emitir</div><p>Cargando…</p></div>';
    try { await cargar(); } catch (e) { el.innerHTML = `<div class="mn-card"><div class="mn-l">ECHEQ a emitir</div><p class="mal">No se pudo leer: ${esc(e.message)}</p></div>`; return; }
    const cr = cruzar(), listos = listosDe(cr);
    const totA = datos.aut.filter((a) => !a.arch_id).reduce((s, a) => s + Number(a.importe || 0), 0), totP = cr.pend.reduce((s, c) => s + totF(c), 0);
    // panel para quien firma (Silvestrini)
    const aFirmar = cr.env.filter((c) => c.arch.estado === 'cargado');
    const firma = aFirmar.length ? `<div class="mn-card" style="border:2px solid ${aFirmar.every((c) => c.ok) ? 'var(--pos)' : 'var(--neg)'}">
      <div class="mn-l">Pendiente de firma en Credicoop${[...new Set(aFirmar.map((c) => c.arch.fecha_op))].length > 1 || aFirmar[0].arch.fecha_op !== fecha ? ' · incluye de días anteriores: ' + [...new Set(aFirmar.map((c) => c.arch.fecha_op))].sort().map(dd).join(', ') : ' · ' + dd(fecha)}</div>
      <div class="${aFirmar.every((c) => c.ok) ? 'ok' : 'mal'}" style="font-size:16px;margin:6px 0 2px">${aFirmar.every((c) => c.ok) ? '✓ Todo OK para firmar' : '✗ NO FIRMAR: hay diferencias'}</div>
      ${resumenFirma(aFirmar)}
      <details><summary class="mn-src" style="cursor:pointer">Ver detalle de cada cheque y controles</summary>
      <div class="eq-wrap"><table class="eq-t"><thead><tr><th>Soc.</th><th>Cheques</th><th class="num">Total</th><th>Controles</th></tr></thead><tbody>
      ${aFirmar.map((c) => { const a0 = c.aut[0] || {};
        return `<tr><td><b>${esc(c.s)}</b>${c.arch.fecha_op !== fecha ? `<small class="d" style="color:var(--amb)">subido el ${dd(c.arch.fecha_op)}</small>` : ''}</td><td>${c.filas.map((r) => `${esc(r.nro)} · ${M(r.importe)}<small class="d">pago ${dd(r.fecha_pago)} · ${esc(r.benef)}</small>`).join('')}</td><td class="num">${M(totF(c))}</td>
          <td><span class="${c.aut.length ? 'ok' : 'mal'}">${c.aut.length ? '✓' : '✗'} Autorizado</span><small class="d">${c.aut.length ? 'por ' + esc(quien(a0.cargado_por)) + ' ' + esc(hora(a0.creado)) : 'sin OP'}</small>
            <span class="${c.ok ? 'ok' : 'mal'}">${c.ok ? '✓' : '✗'} Coincide con la OP</span><small class="d">importe, fecha de pago y beneficiario</small>${c.avisos.filter((x) => /retenciones|suman/.test(x)).map((x) => `<small class="d" style="color:var(--amb)">${esc(x)}</small>`).join('')}
            <span class="ok">✓ El banco importó lo mismo</span><small class="d">controlado por el robot antes de enviar a la firma ${esc(hora(c.arch.actualizado))}</small></td></tr>`; }).join('')}
      </tbody></table></div></details>
      <div class="eq-ops"><button class="btn sec" data-eq="estado">Ver si ya se firmó</button></div>
      <div class="mn-src">Total a firmar: <b>$ ${M(aFirmar.reduce((s, c) => s + totF(c), 0))}</b> en ${aFirmar.reduce((s, c) => s + c.filas.length, 0)} cheque(s). Se firma en Credicoop → Firmar operaciones${aFirmar.some((c) => c.arch.fecha_op < fecha) ? ` (en Credicoop poné fecha desde ${dd(aFirmar.map((c) => c.arch.fecha_op).sort()[0])} para ver las de días anteriores)` : ''}.</div></div>` : '';
    const otros = cr.env.filter((c) => c.arch.estado !== 'cargado');
    el.innerHTML = firma + `<div class="mn-card"><div class="mn-l">ECHEQ a emitir en Credicoop</div>
      <div class="eq-ops"><label>Día de la OP <input type="date" id="eqFecha" value="${fecha}"></label>
        ${esAdmin ? '<button class="btn pri" data-eq="op">Subir OP (autorizado)</button>' : ''}
        ${miMail === 'cmarchant@farmaquen.com.ar' ? '<button class="btn sec" data-eq="sinop">ECHEQ individual sin OP</button><span id="eqAvAil"></span>' : ''}
        <button class="btn sec" data-eq="arch">Subir archivos ECHEQ</button>
        <button class="btn pri" data-eq="enviar" ${listos.length ? '' : 'disabled'}>Cargar en Credicoop (${listos.length})</button></div>
      <div class="mn-grid g3"><div><small>Autorizado pendiente</small><b class="num">${M(totA)}</b></div><div><small>En archivos pendientes</small><b class="num">${M(totP)}</b></div>
        <div><small>Coinciden</small><b class="num ${cr.pend.every((c) => c.ok) && cr.pend.length ? 'ok' : 'mal'}">${cr.pend.filter((c) => c.ok).length} de ${cr.pend.length}</b></div></div>
      <div class="eq-wrap"><table class="eq-t"><thead><tr><th>Soc.</th><th>Autorizado (OP)</th><th>Archivo ECHEQ</th><th>Control</th><th>Banco</th></tr></thead><tbody>
      ${cr.pend.map((c) => `<tr><td><b>${esc(c.s)}</b></td><td>${celdaAut(c)}</td><td>${celdaArch(c)}</td><td>${celdaCtl(c)}</td><td>${celdaBco(c)}</td></tr>`).join('') || '<tr><td colspan="5">No hay nada pendiente para este día.</td></tr>'}
      </tbody></table></div>
      <div class="mn-src">Solo se puede mandar a Credicoop lo que coincide en todo (importe, fecha de pago y beneficiario; el número de cheque no importa) con la OP autorizada. Si el cheque es menor que lo autorizado por retenciones (hasta 15%, mismo beneficiario por CUIT y misma fecha), se acepta y se muestra la diferencia. Si se paga por factura, varios cheques al mismo proveedor y fecha que suman lo autorizado también se aceptan. Lo que ya se mandó sale de esta lista.${esAdmin ? ' Podés subir varias OP en el mismo día (una por proveedor).' : ' La OP solo la pueden subir Carla y Valeria.'}</div>
      <input type="file" id="eqOP" accept=".xlsx,.xls" hidden><input type="file" id="eqArch" accept=".xls,.xlsx" multiple hidden></div>
      ${otros.length ? `<details class="mn-g" ${otros.some((c) => ['error', 'revisar', 'enviar', 'cargando', 'retenido'].includes(c.arch.estado)) ? 'open' : ''}><summary><span>Ya mandados a Credicoop <small>(${otros.length})</small></span><b class="num">${M(otros.reduce((s, c) => s + totF(c), 0))}</b></summary>
        ${otros.some((c) => c.arch.estado === 'retenido') ? '<div class="eq-ops"><button class="btn sec" data-eq="estado">Volver a consultar las retenidas en Credicoop</button><small class="d">si ya se liberaron, pasan a ✓ Firmado</small></div>' : ''}
        <div class="eq-wrap"><table class="eq-t"><tbody>${otros.map((c) => `<tr><td><b>${esc(c.s)}</b></td><td>${celdaArch(c)}</td><td>${celdaCtl(c)}</td><td>${celdaBco(c)}</td></tr>`).join('')}</tbody></table></div></details>` : ''}`;
    avisoAilin().catch(() => {});
  }

  document.addEventListener('click', async (e) => {
    const b = e.target.closest('[data-eq]'); if (!b || !$('echeq') || $('echeq').hidden) return;
    const k = b.dataset.eq;
    if (k === 'op') $('eqOP').click();
    else if (k === 'sinop') sinOp();
    else if (k === 'avisoail') panelAilin();
    if (k === 'arch') $('eqArch').click();
    if (k === 'estado') { T.actualizar('ECHEQ firma'); return; }
    if (k === 'enviar') {
      const listos = listosDe(cruzar());
      if (!listos.length) return;
      const tot = listos.reduce((s, c) => s + totF(c), 0);
      if (!confirm(`Se van a cargar en Credicoop ${listos.length} archivo(s) por $ ${M(tot)} (${listos.map((c) => c.s).join(', ')}), SIN firmar. ¿Seguir?`)) return;
      b.disabled = true;
      const r = await sb.rpc('echeq_enviar2', { p: listos.map((c) => ({ arch: c.arch.id, aut: c.arch.autorizado ? [] : c.aut.map((a) => a.id) })) });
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
  // 18/12: lo que ve la IA de ECHEQ (archivos del día elegido y su estado en Credicoop)
  T.echeqIA = async () => {
    try { await cargar(); } catch (e) {}
    return { fecha_op: fecha, archivos: (datos.arch || []).map((a) => ({ soc: a.soc, archivo: a.archivo, estado: a.estado, detalle: a.detalle || null, cheques: (a.filas || []).length,
      total: Math.round((a.filas || []).reduce((t, r) => t + Number(r.importe || 0), 0)) })),
      autorizado_pendiente: (datos.aut || []).filter((a) => !a.arch_id).map((a) => ({ soc: a.soc, importe: Number(a.importe), fecha_pago: a.fecha_pago, beneficiario_cuit: a.beneficiario_cuit })) };
  };
  T.pintarEcheq = async () => { await pintar(); marca().catch(() => {}); };
  // 23/12 Carla: cuando el robot terminó de cargar los ECHEQ individuales sin OP, avisarle a Ailin para que los registre
  let sinAviso = [];
  async function avisoAilin() {
    const el = document.getElementById('eqAvAil'); if (!el) return;
    const r = await sb.from('echeq_arch').select('id,soc,filas,estado,autorizado,actualizado').like('archivo', 'ECHEQ_INDIVIDUAL_%').in('estado', ['cargado', 'firmado', 'retenido']).is('aviso_ailin', null).order('id');
    sinAviso = r.data || [];
    el.innerHTML = sinAviso.length ? ` <button class="btn pri" data-eq="avisoail">Avisar a Ailin (${sinAviso.length} sin OP)</button>` : '';
  }
  function textoAilin() {
    const l = sinAviso.map((a) => { const f = a.filas[0] || {}, mot = String(((a.autorizado || [])[0] || {}).op || '').replace(/^SIN OP — /, '');
      return `• ${a.soc} · ECHEQ ${f.nro} · ${f.benef} (CUIT ${f.benef_cuit}) · $ ${M(f.importe)} · pago ${dd(f.fecha_pago)} · ${a.estado === 'firmado' ? 'firmado' : a.estado === 'retenido' ? 'retenido en Credicoop' : 'a firmar'}${mot ? ' · ' + mot : ''}`; });
    const tot = sinAviso.reduce((s, a) => s + Number((a.filas[0] || {}).importe || 0), 0);
    return `Hola Ailin! Emití estos ECHEQ sin OP desde la app, para que hagas las registraciones:\n${l.join('\n')}\nTotal: $ ${M(tot)}\nGracias!`;
  }
  function panelAilin() {
    document.getElementById('eqAilPan')?.remove();
    const txt = textoAilin(), d = document.createElement('div'); d.id = 'eqAilPan'; d.className = 'mn-card';
    d.innerHTML = `<div class="mn-l">Mensaje para Ailin</div><textarea style="width:100%;min-height:140px;box-sizing:border-box">${esc(txt)}</textarea>
      <div class="eq-ops"><button class="btn pri" data-ail="wa">WhatsApp</button><button class="btn sec" data-ail="mail">Mail</button><button class="btn sec" data-ail="cp">Copiar</button><button class="btn sec" data-ail="no">Cerrar</button></div>
      <small class="d">Al enviarlo quedan marcados como avisados y el botón desaparece.</small>`;
    $('echeq').prepend(d);
    d.addEventListener('click', async (ev) => {
      const b = ev.target.closest('[data-ail]'); if (!b) return;
      const t = d.querySelector('textarea').value;
      if (b.dataset.ail === 'no') { d.remove(); return; }
      if (b.dataset.ail === 'wa') window.open('https://wa.me/?text=' + encodeURIComponent(t), '_blank');
      if (b.dataset.ail === 'mail') location.href = 'mailto:?subject=' + encodeURIComponent('ECHEQ emitidos sin OP') + '&body=' + encodeURIComponent(t);
      if (b.dataset.ail === 'cp') { try { await navigator.clipboard.writeText(t); T.aviso('Copiado: pegáselo a Ailin.'); } catch (e) { d.querySelector('textarea').select(); } }
      if (!confirm('¿Ya se lo mandaste a Ailin? (quedan marcados como avisados)')) return;
      const { error } = await sb.rpc('echeq_sinop_avisar', { ids: sinAviso.map((a) => a.id) });
      if (error) { alert('No se pudo marcar: ' + error.message); return; }
      d.remove(); avisoAilin();
    });
  }
  const prev = T.alTerminar;
  T.alTerminar = (bs) => { if (prev) prev(bs); if (bs.includes('echeq') || bs.includes('echeq_firma')) { marca().catch(() => {}); if (!$('echeq').hidden) pintar(); } };
})();
