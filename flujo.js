// Flujo de fondos (14/12/2026): compromisos del Cash_Completo + saldo real de los bancos.
// Carla sube el Cash del día; la app guarda cada compromiso pendiente y arma el saldo proyectado día por día.
// Las fechas se pueden mover: primero como simulación (solo en esta pantalla) y, si sirve, se guardan para todos.
// Las fechas guardadas se reconocen en el Cash del día siguiente por su "clave" (proveedor + número + importe).
(function () {
  const T = window.TES; if (!T) return;
  const { sb, $, esc, $$, millones, isoDia, aviso } = T;
  const DIAS = 180;
  // columnas del CASH UNIFICADO que salen de compromisos (las demás vienen tal cual del Cash)
  const COLS = {
    J: { n: 'Mercadería aprobada', saldo: true },
    G: { n: 'Cheques emitidos', saldo: true },
    F: { n: 'Cheques de financiación', saldo: true },
    E: { n: 'Impuestos, sueldos, préstamos y otros', saldo: true },
    L: { n: 'Mercadería facturada (informativa)', saldo: false },
    M: { n: 'Mercadería presupuestada (informativa)', saldo: false },
    T: { n: 'Impuestos ARCA (elegidos)', saldo: true },
  };
  let F = null; // datos cargados
  const abiertosMn = new Set(); // grupos desplegados (se mantienen al redibujar)
  let sim = {}; // clave -> fecha simulada (sin guardar)
  // 28/12 Carla: Facturado y Presupuestado se suman por defecto (se pueden apagar en la pestaña Tabla)
  let vista = { arranque: 'saldo', fact: true, pres: true, modo: 'semanas', tab: 'res', per: 'semana', ref: null, filtro: '', col: '', abiertos: new Set() };

  const hoy = () => isoDia(new Date());
  const sumar = (iso, d) => { const x = new Date(iso + 'T12:00:00'); x.setDate(x.getDate() + d); return isoDia(x); };
  const dd = (iso) => (iso ? iso.slice(8, 10) + '/' + iso.slice(5, 7) : '');
  const ddy = (iso) => (iso ? dd(iso) + '/' + iso.slice(2, 4) : '');
  const DIA = ['dom', 'lun', 'mar', 'mié', 'jue', 'vie', 'sáb'];
  const nomDia = (iso) => DIA[new Date(iso + 'T12:00:00').getDay()];
  const lunes = (iso) => { const x = new Date(iso + 'T12:00:00'); const w = (x.getDay() + 6) % 7; x.setDate(x.getDate() - w); return isoDia(x); };

  // ---------- lectura del Excel ----------
  function fechaXL(v) {
    if (v instanceof Date) return isoDia(new Date(v.getTime() + 12 * 36e5)); // +12 h: evita que medianoche caiga en el día anterior por el huso
    if (typeof v === 'number' && v > 30000) return isoDia(new Date(Math.round((v - 25569) * 864e5) + 12 * 36e5));
    if (typeof v === 'string' && /^\d{1,2}\/\d{1,2}\/\d{4}$/.test(v.trim())) { const [d, m, a] = v.trim().split('/'); return `${a}-${m.padStart(2, '0')}-${d.padStart(2, '0')}`; }
    return '';
  }
  const num = (v) => (typeof v === 'number' ? v : Number(String(v || '').replace(/\./g, '').replace(',', '.')) || 0);
  const r2 = (n) => Math.round(n * 100) / 100;
  // avisos: arriba (como el resto de la app) y también dentro del panel, que tapa el aviso de arriba
  const decir = (t, fin) => { aviso(t, fin); if ($('hoja').classList.contains('on')) $('hMovs').innerHTML = `<div class="vacio">${esc(t)}${fin && F && F.carga ? '<br><br><button class="btn sec" data-fl="tab:flujo">Volver al flujo</button>' : ''}</div>`; };
  async function subirCash(file) {
    const aviso = decir;
    aviso('Leyendo ' + file.name + '…');
    try {
      const wb = XLSX.read(await file.arrayBuffer(), { type: 'array', cellDates: true });
      const hoja = (n) => { const k = wb.SheetNames.find((s) => s.trim().toUpperCase() === n); return k ? XLSX.utils.sheet_to_json(wb.Sheets[k], { header: 1, raw: true }) : null; };
      const cu = hoja('CASH UNIFICADO'), dc = hoja('DETALLE COMPRAS'), de = hoja('DETALLE EGRESOS');
      if (!cu || !dc || !de) { aviso('No parece un Cash_Completo: faltan las hojas CASH UNIFICADO, DETALLE COMPRAS o DETALLE EGRESOS.', true); return; }
      const ws = wb.Sheets[wb.SheetNames.find((s) => s.trim().toUpperCase() === 'CASH UNIFICADO')];
      const factor = ws.O3 ? num(ws.O3.v) : (ws.N3 ? num(ws.N3.v) : 0.88);
      // días: filas con fecha en la columna A. C ingresos · D financiación · K droguerías · N egresos estimados
      const dias = [];
      for (const r of cu) { const f = fechaXL(r[0]); if (f && r[1] && typeof r[1] === 'string') dias.push({ fecha: f, ingresos: r2(num(r[2])), financ: r2(num(r[3])), drogs: r2(num(r[10])), estimados: r2(num(r[13])) }); }
      if (!dias.length) { aviso('No encontré días en CASH UNIFICADO.', true); return; }
      const items = [], vistas = {};
      const clave = (k) => { vistas[k] = (vistas[k] || 0) + 1; return vistas[k] > 1 ? k + '#' + vistas[k] : k; };
      // DETALLE COMPRAS: N° Factura/OC · Proveedor · CUIT · Tipo · Estado · Monto · Recepción · Fecha pago · Fecha banco · Situación · Plazo · Rigidez · Fecha tope
      const TIPO = { aprobado: 'J', facturado: 'L', presupuestado: 'M' };
      for (const r of dc.slice(1)) {
        if (!r[0] || String(r[4] || '').toUpperCase() !== 'PENDIENTE') continue;
        const col = TIPO[String(r[3] || '').toLowerCase().trim()]; const f = fechaXL(r[8]); if (!col || !f) continue;
        const monto = -r2(num(r[5]));
        items.push({ clave: clave(['C', String(r[0]).trim(), String(r[2] || '').trim(), monto.toFixed(2)].join('|')), origen: 'compras', col, rubro: String(r[3] || ''),
          proveedor: String(r[1] || ''), cuit: String(r[2] || ''), nro: String(r[0]), soc: '', monto, fecha: f, vence: fechaXL(r[7]), situacion: String(r[9] || ''),
          rigidez: String(r[11] || ''), tope: fechaXL(r[12]), emision: '' });
      }
      // DETALLE EGRESOS: Bloque · Tipo · Proveedor · Estado · Monto · Fecha banco · Fecha venc. · Situación · N° Cheque · Emisión · Entidad · Sociedad
      const BLOQUE = { 'RESTO': 'E', 'NO TILD FIN': 'F', 'NO TILD RESTO': 'G' };
      for (const r of de.slice(1)) {
        const col = BLOQUE[String(r[0] || '').toUpperCase().trim()];
        if (!col || String(r[3] || '').toUpperCase() !== 'PENDIENTE') continue;
        const f = fechaXL(r[5]); if (!f) continue;
        const monto = -r2(num(r[4]));
        items.push({ clave: clave(['E', String(r[0]).trim(), String(r[2] || '').trim(), String(r[8] || ''), monto.toFixed(2), fechaXL(r[6])].join('|')), origen: 'egresos', col,
          rubro: String(r[1] || ''), proveedor: String(r[2] || ''), cuit: '', nro: r[8] ? String(r[8]) : '', soc: String(r[11] || r[10] || ''), monto, fecha: f,
          vence: fechaXL(r[6]), situacion: String(r[7] || ''), rigidez: '', tope: '', emision: fechaXL(r[9]) });
      }
      items.forEach((it, i) => { it.n = i + 1; });
      aviso(`Subiendo ${items.length} compromisos y ${dias.length} días…`);
      const { data, error } = await sb.rpc('cargar_cash', { meta: { archivo: file.name, factor, desde: dias[0].fecha, hasta: dias[dias.length - 1].fecha }, dias, items });
      if (error) throw error;
      aviso(`Listo: Cash cargado (${data.items} compromisos${data.fechas_movidas ? `, ${data.fechas_movidas} con fecha movida que se mantiene` : ''}).`, true);
      F = null; if ($('manana') && !$('manana').hidden) await pintarManana(); else await abrir();
    } catch (e) { aviso('No se pudo subir el Cash: ' + (e.message || e), true); }
  }

  // ---------- planilla "Venta de cheques UNIFICADO" (banco donde se vendió cada cheque de financiación) ----------
  // Cada hoja tiene su formato. Se toma, fila por fila: el banco (escrito en la fila o en un título arriba),
  // los números de cheque (8 dígitos), los importes y las fechas.
  const BANCOS = [['BPN', /\bbpn\b|neuquen/], ['Macro', /macro/], ['Galicia', /galicia/], ['BBVA', /bbva|frances/], ['Hipotecario', /hipo/], ['Nación', /\bbna\b|nacion/],
    ['Supervielle', /supervielle/], ['Credicoop', /credicoop/], ['Santander', /santander/], ['Patagonia', /patagonia/], ['Comafi', /comafi/], ['ICBC', /icbc/], ['Chubut', /chubut/]];
  const sinTilde = (x) => String(x || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
  const bancoDeTexto = (t) => { const x = sinTilde(t); for (const [b, rx] of BANCOS) if (rx.test(x)) return b; return null; };
  async function subirVenta(file) {
    const aviso = decir;
    aviso('Leyendo ' + file.name + '…');
    try {
      const wb = XLSX.read(await file.arrayBuffer(), { type: 'array', cellDates: true });
      const filas = [];
      for (const hoja of wb.SheetNames) {
        const a = XLSX.utils.sheet_to_json(wb.Sheets[hoja], { header: 1, raw: true });
        let ctx = null;
        for (const r of a) {
          if (!r || !r.length) continue;
          let b = null; const ch = [], imp = [], fe = [];
          for (const c of r) {
            if (typeof c === 'string') {
              if (c.length < 40 && bancoDeTexto(c)) b = bancoDeTexto(c);
              if (/^\s*\d{8}\s*$/.test(c)) ch.push(c.trim().replace(/^0+/, ''));
            } else if (typeof c === 'number') {
              if (Number.isInteger(c) && c >= 1e7 && c < 1e8) ch.push(String(c));
              if (c >= 1e5) imp.push(Math.round(c * 100) / 100);
            } else if (c instanceof Date) fe.push(fechaXL(c));
          }
          if (b && !ch.length && !imp.length) { ctx = b; continue; }
          const bk = b || ctx; if (!bk) continue;
          for (const x of ch) filas.push({ cheque: x, banco: bk, importe: '', fecha: '', hoja });
          if (!ch.length) for (const i of imp) for (const f of fe) filas.push({ cheque: '', banco: bk, importe: i, fecha: f, hoja });
        }
      }
      if (!filas.length) { aviso('No encontré cheques con banco en esa planilla.', true); return; }
      aviso(`Subiendo ${filas.length} filas…`);
      const { data, error } = await sb.rpc('cargar_venta_cheques', { filas });
      if (error) throw error;
      F = null; await cargarYPintar();
      const fin = F && F.items ? F.items.filter((i) => i.col === 'F') : [], con = fin.filter((i) => bancoDe(i));
      aviso(`Listo: planilla cargada. ${con.length} de ${fin.length} cheques de financiación del Cash tienen banco.`, true);
      refrescar();
    } catch (e) { aviso('No se pudo subir la planilla: ' + (e.message || e), true); }
  }
  async function cargarYPintar() { if ($('manana') && !$('manana').hidden) await pintarManana(); else await abrir(); }
  // banco de un cheque de financiación: por número de cheque; si no está, por importe y vencimiento (día y mes iguales, año ±1)
  function bancoDe(it) {
    if (it.col !== 'F' || !F || !F.venta) return null;
    if (it._b !== undefined) return it._b;
    const n = String(it.nro || '').replace(/\D/g, '').replace(/^0+/, '');
    let b = n && F.venta.porCheque[n] ? { banco: F.venta.porCheque[n], seguro: true } : null;
    if (!b && it.vence) {
      const imp = Math.round(-it.monto * 100) / 100, v = it.vence;
      const c = new Set((F.venta.porImporte[imp.toFixed(2)] || []).filter((x) => x.fecha.slice(5) === v.slice(5) && Math.abs(+x.fecha.slice(0, 4) - +v.slice(0, 4)) <= 1).map((x) => x.banco));
      if (c.size === 1) b = { banco: [...c][0], seguro: false };
    }
    it._b = b; return b;
  }
  // 18/12 Carla: cheques de financiación ya debitados → quedan guardados con el banco donde se vendieron
  // (para volver a venderlos ahí), aunque el Cash nuevo ya no los traiga. Se muestran los de esta semana y la anterior.
  // 18/12 Carla: vencimientos de financiación de la semana por banco donde se vendieron (fuente: NO TILDADOS),
  // con lo ya debitado y lo pendiente — para saber cuánto volver a vender en cada banco. Queda aunque ya se hayan pagado.
  const FS = { sem: 0, datos: {}, cargando: {} };
  function bloqueSemana() {
    const d1 = sumar(lunes(hoy()), 7 * FS.sem), d2 = sumar(d1, 6), k = d1;
    if (!FS.datos[k] && !FS.cargando[k]) { FS.cargando[k] = true;
      sb.rpc('financ_semana', { desde: d1, hasta: d2 }).then(({ data, error }) => { FS.datos[k] = error ? { error: error.message } : data || []; FS.cargando[k] = false; if (vista.tab === 'banco') refrescar(); }); }
    const sel = `<div class="fl-ops"><span>Vencimientos de financiación</span>${[[-1, 'Semana anterior'], [0, 'Esta semana'], [1, 'Próxima']].map(([n, l]) => `<button class="chip2" data-fl="fsem:${n}" aria-pressed="${FS.sem === n}">${l}</button>`).join('')}<span class="fl-meta">${dd(d1)} al ${dd(d2)}</span></div>`;
    const xs = FS.datos[k];
    if (!xs) return sel + '<div class="vacio">Buscando…</div>';
    if (xs.error) return sel + `<div class="vacio">No se pudo leer (${esc(xs.error)}).</div>`;
    if (!xs.length) return sel + '<div class="mn-n">No hay cheques de financiación en NO TILDADOS que venzan esa semana.</div>';
    const g = {}; for (const x of xs) (g[x.banco_venta || 'Sin dato'] = g[x.banco_venta || 'Sin dato'] || []).push(x);
    const T_ = (a) => a.reduce((t, x) => t + Number(x.monto), 0), tot = T_(xs), deb = T_(xs.filter((x) => x.debito_fecha));
    let html = sel + `<div class="mn-card"><div class="mn-l">Por banco donde se vendieron · millones $</div>
      <div class="mn-grid g3"><div><small>Vencen</small><b class="num neg">${millones(-tot)}</b><small>${xs.length} cheques</small></div><div><small>Ya debitado</small><b class="num">${millones(-deb)}</b></div><div><small>Falta debitar</small><b class="num neg">${millones(-(tot - deb))}</b></div></div>
      <div class="fs-t">${Object.entries(g).sort((a, b) => T_(b[1]) - T_(a[1])).map(([b, ds]) => { const db = T_(ds.filter((x) => x.debito_fecha)), id = 'fs:' + k + ':' + b;
        return `<details class="mn-g" data-g="${esc(id)}" ${abiertosMn.has(id) ? 'open' : ''}><summary><span><b>${esc(b)}</b> <small>(${ds.length}) · debitado ${millones(db)}${T_(ds) - db > 1 ? ` · <b class="neg">falta ${millones(T_(ds) - db)}</b>` : ' · ✓ todo'}</small></span><b class="num neg">${millones(-T_(ds))}</b></summary>
          <div class="mn-its">${ds.sort((a, b) => a.pago.localeCompare(b.pago) || b.monto - a.monto).map((x) => `<div class="fl-it"><div class="fl-itx"><b>${esc(x.proveedor || '')}</b><small>cheque ${esc(x.cheque)} · emite ${esc(x.soc || '')} · vence ${nomDia(x.pago)} ${dd(x.pago)} · ${x.debito_fecha ? `<span class="pos">debitado ${dd(x.debito_fecha)} en ${esc(x.debito_cta)}</span>` : '<span class="esp">sin débito todavía</span>'}</small></div><span class="num neg">${$$(-Number(x.monto), 0)}</span></div>`).join('')}</div></details>`; }).join('')}</div>
      <div class="mn-src">Fuente: NO TILDADOS (tipo FINANCIACIÓN) + banco de la planilla de venta o de lo registrado en la app. "Debitado" se busca en los movimientos de la sociedad que emite.</div></div>`;
    return html;
  }
  const BANCOS_VENTA = ['Nación', 'Galicia', 'Credicoop', 'Macro', 'BPN', 'Hipotecario', 'Supervielle', 'BBVA', 'Santander', 'Chubut', 'Comafi'];
  // 18/12 Carla: elegir a mano el banco de un cheque de financiación (queda registrado para todos y manda sobre la planilla)
  async function elegirBanco(clave, banco) {
    const it = F.items.find((i) => i.clave === clave); if (!it || !banco) return;
    const n = String(it.nro || '').replace(/\D/g, '').replace(/^0+/, '');
    const { error } = await sb.rpc('registrar_banco_cheques', { filas: [{ cheque: n, banco, importe: -it.monto, fecha: it.vence || it.fecha }] });
    if (error) { aviso('No se pudo guardar el banco: ' + error.message, true); return; }
    F.venta = F.venta || { porCheque: {}, porImporte: {}, filas: 0 }; F.venta.porCheque[n] = banco;
    F.items.forEach((i) => { delete i._b; }); aviso(`Cheque ${it.nro}: vendido en ${banco} (queda registrado).`, true); refrescar();
  }
  function porBanco(xs) {
    const t = {}; for (const it of xs) { const b = (bancoDe(it) || {}).banco || 'Sin dato'; t[b] = (t[b] || 0) + it.monto; }
    return Object.entries(t).sort((a, b) => a[1] - b[1]);
  }

  // ---------- datos ----------
  async function todo(tabla, q) {
    let out = [];
    for (let i = 0; i < 50; i++) {
      const { data, error } = await q(sb.from(tabla)).range(i * 1000, i * 1000 + 999);
      if (error) throw error; out = out.concat(data); if (data.length < 1000) break;
    }
    return out;
  }
  async function cargarDatos() {
    const { data: cg, error } = await sb.from('cash_carga').select('*').order('id', { ascending: false }).limit(1);
    if (error) throw error;
    if (!cg.length) return { carga: null, arca: await cargarArca().catch(() => null) };
    const carga = cg[0];
    const [dias, items, fechas, venta, ign] = await Promise.all([
      todo('cash_dia', (q) => q.select('*').eq('carga_id', carga.id).order('fecha')),
      todo('cash_item', (q) => q.select('*').eq('carga_id', carga.id).order('n')),
      todo('cash_fecha', (q) => q.select('*')),
      todo('cheques_vendidos', (q) => q.select('cheque,banco,importe,fecha,hoja').order('id')).catch(() => []),
      todo('cash_ignorado', (q) => q.select('*')).catch(() => []),
    ]);
    const arca = await cargarArca().catch(() => null);
    // 28/12 Carla: ingresos proyectados = lo REAL que entró en los bancos los últimos 30 días, por día hábil, llevado a los días hábiles que vienen
    let ingReal = null;
    try {
      // 28/12 Carla: base = noviembre 2026 (diciembre es inusual), para enero y febrero y en adelante
      const d0 = '2026-11-01', d1 = '2026-11-30';
      const rr = await sb.rpc('ingresos_dia', { p_desde: d0, p_hasta: d1 });
      if (!rr.error && rr.data && rr.data.length) {
        const tot = rr.data.reduce((t, x) => t + Number(x.total), 0);
        const hab = rr.data.filter((x) => { const w = new Date(x.fecha + 'T12:00:00').getDay(); return w > 0 && w < 6 && Number(x.total) > 50e6; }).length;
        const habD = rr.data.filter((x) => { const w = new Date(x.fecha + 'T12:00:00').getDay(); return w > 0 && w < 6 && Number(x.total) > 50e6; }).map((x) => ({ dm: Number(String(x.fecha).slice(8, 10)), v: Number(x.total) }));
        if (hab >= 10) ingReal = { prom: tot / hab, tot, hab, desde: d0, hasta: d1, habD };
      }
    } catch (e) { /* si falla, quedan los del Cash */ }
    // cheques del Cash que ya se debitaron en el banco (los trae el robot): se dan por pagados
    const pg = await sb.rpc('cash_pagados'); const pag = {};
    for (const x of (pg.data || [])) pag[x.clave] = x;
    // 18/12 Carla: lo que se cambia en la app manda sobre el Cash que se suba después.
    // Los cheques se reconocen por sociedad + número (clave estable), aunque el Cash nuevo cambie la fecha o el importe.
    const fxRaw = Object.fromEntries(fechas.map((f) => [f.clave, f])), igRaw = Object.fromEntries(ign.map((x) => [x.clave, x]));
    const fx = {};
    for (const i of items) { const r = fxRaw[estable(i)] || fxRaw[i.clave]; if (r) fx[i.clave] = r; }
    const v = { porCheque: {}, porImporte: {}, filas: venta.length };
    // 18/12: lo registrado desde la app (OP de venta, ECHEQ mandados o elegido a mano) manda sobre la planilla
    for (const r of venta.slice().sort((a, b) => (a.hoja === 'app') - (b.hoja === 'app'))) {
      if (r.cheque) v.porCheque[r.cheque] = r.banco;
      else if (r.importe != null && r.fecha) (v.porImporte[Number(r.importe).toFixed(2)] = v.porImporte[Number(r.importe).toFixed(2)] || []).push(r);
    }
    const todos = items.map((i) => ({ ...i, monto: Number(i.monto) }));
    const ignDe = (i) => igRaw[estable(i)] || igRaw[i.clave];
    return { carga, ingReal, dias, items: todos.filter((i) => !pag[i.clave] && !ignDe(i)), ignorados: todos.filter((i) => !pag[i.clave] && ignDe(i)).map((i) => ({ ...i, ign: ignDe(i) })), pagados: todos.filter((i) => pag[i.clave]).map((i) => ({ ...i, pago: pag[i.clave] })), fx, venta: venta.length ? v : null, arca };
  }

  // ---------- Impuestos ARCA (14/12) ----------
  // Vencimiento estimado según el impuesto y la terminación del CUIT (hasta que el robot traiga la Agenda de Vencimientos de ARCA)
  function venceARCA(r) {
    const cod = parseInt(r.impuesto, 10), y = +String(r.periodo).slice(0, 4), m = +String(r.periodo).slice(4, 6), d = +String(r.cuit).slice(-1);
    const f = (yy, mm, dd) => { const x = new Date(yy, mm - 1, dd, 12); return isoDia(x); };
    const sig = (dd) => (m ? f(m === 12 ? y + 1 : y, m === 12 ? 1 : m + 1, dd) : null);
    if (/inter[eé]s|multa/i.test(r.concepto)) return null; // accesorios: ya vencidos
    if (cod === 30) { // IVA: todas las sociedades tienen pago diferido (vence 2 meses después del vencimiento original), salvo Global Business y Tecfield (Carla, 14/12)
      const dia = [18, 18, 19, 19, 20, 20, 21, 21, 22, 22][d];
      if (['GB', 'TF'].includes(r.soc)) return sig(dia);
      const mm = m + 3; return f(y + Math.floor((mm - 1) / 12), ((mm - 1) % 12) + 1, dia);
    }
    if ([301, 302, 312, 351, 352, 28, 270, 360, 935].includes(cod)) return sig([9, 9, 9, 9, 10, 10, 10, 11, 11, 11][d]);
    if ([217, 787].includes(cod)) return sig(20);
    if (cod === 10 && /anticipo/i.test(r.concepto)) { // anticipo 1 en junio (el 8 vence en enero y el 9 en febrero); si cae sábado o domingo pasa al lunes. Verificado con ARCA, CR (Carla, 28/12)
      const k = parseInt(r.cuota, 10) || 1, x = new Date(y, k + 4, [13, 13, 13, 14, 14, 14, 15, 15, 15, 15][d], 12), w = x.getDay();
      if (w === 6 || w === 0) x.setDate(x.getDate() + (w === 6 ? 2 : 1));
      return isoDia(x);
    }
    if (cod === 10) return f(y + 1, 5, 13);
    return sig(20);
  }
  async function cargarArca() {
    const [res, deuda, elec, cuo, mfl] = await Promise.all([
      sb.from('arca_resumen').select('*').then((r) => r.data || []),
      todo('arca_deuda', (q) => q.select('*').order('id')).catch(() => []),
      sb.from('arca_flujo').select('*').then((r) => r.data || []),
      todo('arca_cuotas', (q) => q.select('*').order('vence')).catch(() => []),
      sb.from('arca_mf_leido').select('*').then((r) => r.data || []).catch(() => []),
    ]);
    // Tecfield: Tesorería solo paga SICORE; el resto de sus impuestos va por otro circuito de la empresa (Carla, 14/12)
    const otro = (r) => r.soc === 'TF' && parseInt(r.impuesto, 10) !== 217;
    const todas = deuda.map((r) => ({ ...r, deuda: Number(r.deuda), clave: [r.cuit, r.impuesto, r.periodo, r.concepto, r.cuota].join('|') }))
      .map((r) => ({ ...r, vto: r.vence || venceARCA(r), estimado: !r.vence }));
    // Mis Facilidades (15/12): cuotas de los planes vigentes. Tecfield va por otro circuito.
    const cuotas = cuo.filter((c) => c.soc !== 'TF').map((c) => ({ ...c, mf: true, deuda: Number(c.total || 0), vto: c.vence, clave: ['mf', c.cuit, c.plan, c.cuota].join('|') }));
    const A = { res, todasRows: todas.filter((r) => !otro(r)), otros: todas.filter(otro), elec: Object.fromEntries(elec.map((e) => [e.clave, e])), cuotas, mfLeido: mfl };
    return repartir(A);
  }
  // 18/12 Carla: impuestos y cuotas marcados "Pagado" desde la app: salen de la deuda y del flujo (mandan sobre lo que lea el robot)
  const pagApp = (A, r) => !!(A.elec[r.clave] && A.elec[r.clave].pagado);
  function repartir(A) {
    A.rows = A.todasRows.filter((r) => !pagApp(A, r));
    for (const c of A.cuotas) c.pagadoApp = pagApp(A, c);
    A.pagadosApp = A.todasRows.filter((r) => pagApp(A, r)).concat(A.cuotas.filter((c) => c.pagadoApp));
    return A;
  }
  // renglones de ARCA elegidos para el flujo, con su fecha
  function arcaEnFlujo() {
    if (!F || !F.arca) return [];
    const h = hoy();
    return F.arca.rows.concat((F.arca.cuotas || []).filter((c) => !c.pagadoApp)).filter((r) => F.arca.elec[r.clave] && F.arca.elec[r.clave].incluir).map((r) => {
      const e = F.arca.elec[r.clave]; let f = e.fecha || (r.vto && r.vto >= h ? r.vto : h); if (f < h) f = h;
      return { ...r, fecha: f };
    });
  }

  // ---------- cálculo ----------
  // clave estable de un cheque (no tildados F/G): sociedad + número. Si no tiene número, la clave del Cash.
  // 18/12: el resto (sueldos, impuestos, mercadería…) por proveedor + número + vencimiento, sin el importe (puede cambiar de un Cash a otro)
  const U = (x) => String(x || '').trim().toUpperCase();
  function estable(it) {
    const n = String(it.nro || '').replace(/\D/g, '').replace(/^0+/, '');
    if (it.col === 'F' || it.col === 'G') return n.length >= 5 ? ['CH', U(it.soc), n].join('|') : it.clave;
    if (it.origen === 'compras') return ['CO', U(it.nro), U(it.cuit)].join('|');
    return ['EG', it.col, U(it.proveedor), U(it.rubro), U(it.nro), it.vence || ''].join('|');
  }
  const esCheque = (it) => it.col === 'F' || it.col === 'G';
  function fechaDe(it) { return sim[it.clave] || (F.fx[it.clave] && F.fx[it.clave].fecha) || it.fecha; }
  // 15/12 (Carla): un cheque que tenía que debitarse y no entró pasa solo al próximo día hábil.
  // Los de hoy pasan recién cuando el robot ya leyó los movimientos de hoy (si no, todavía pueden entrar).
  function sigHabil(f) { return (F.dias.find((d) => d.fecha > f) || {}).fecha || sumar(f, 1); }
  function noEntro(it) {
    if (it.col !== 'F' && it.col !== 'G') return false;
    if (sim[it.clave] || F.fx[it.clave]) return false; // si le moviste la fecha a mano, manda tu fecha
    const h = hoy(); return it.fecha < h || (it.fecha === h && T.leidoHoy && T.leidoHoy());
  }
  function fechaEf(it) { const h = hoy(); if (noEntro(it)) return sigHabil(h); const f = fechaDe(it); return f < h ? h : f; }
  function calcular() {
    const h = hoy(), fin = sumar(h, DIAS);
    const habiles = F.dias.map((d) => d.fecha); const pos = Object.fromEntries(habiles.map((f, i) => [f, i]));
    const mas2 = (f) => { // 2 días hábiles después (la financiación de un cheque entra 2 hábiles después de su fecha)
      let i = pos[f]; if (i == null) { i = habiles.findIndex((x) => x > f); if (i < 0) return null; i -= 1; }
      return habiles[i + 2] || null; };
    const dia = {}; const D = (f) => (dia[f] = dia[f] || { fecha: f, ingresos: 0, financ: 0, drogs: 0, estimados: 0, J: 0, G: 0, F: 0, E: 0, L: 0, M: 0, T: 0 });
    // financiación: la del Cash + lo que cambia si se mueve un cheque de financiación (factor × monto, 2 hábiles después)
    const fac = Number(F.carga.factor || 0.88);
    // 28/12 Carla: el total del mes = promedio real por día hábil × hábiles del mes, repartido con el patrón real del mes
    // (cada día hábil pesa como el día hábil real de los últimos 30 días con el número de día más cercano: así se ven los picos de Obras Sociales)
    const peso = {};
    if (F.ingReal && vista.ingReal !== false && F.ingReal.habD) {
      const ref = F.ingReal.habD, pmes = {};
      for (const d of F.dias) { const dm = Number(d.fecha.slice(8, 10)); const r = ref.reduce((b, x) => (Math.abs(x.dm - dm) < Math.abs(b.dm - dm) ? x : b), ref[0]); peso[d.fecha] = r.v; (pmes[d.fecha.slice(0, 7)] = pmes[d.fecha.slice(0, 7)] || []).push(d.fecha); }
      for (const fs of Object.values(pmes)) { const sp = fs.reduce((t, f) => t + peso[f], 0) || 1; for (const f of fs) peso[f] = peso[f] / sp * F.ingReal.prom * fs.length; }
    }
    for (const d of F.dias) { const x = D(d.fecha); x.ingresos = peso[d.fecha] != null ? peso[d.fecha] : Number(d.ingresos); x.financ = Number(d.financ); x.drogs = Number(d.drogs); x.estimados = Number(d.estimados); }
    for (const it of F.items) {
      const orig = it.fecha < h ? h : it.fecha, nueva = fechaEf(it);
      D(nueva)[it.col] += it.monto;
      if (it.col === 'F' && nueva !== orig) { const a = mas2(orig), b = mas2(nueva); if (a) D(a).financ += fac * it.monto; if (b) D(b).financ -= fac * it.monto; }
    }
    for (const r of arcaEnFlujo()) D(r.fecha).T -= r.deuda;
    const usa = (c) => COLS[c].saldo || (c === 'L' && vista.fact) || (c === 'M' && vista.pres);
    const ini = vista.arranque === 'disp' ? T.totales().disp : T.totales().saldo;
    let s = ini; const filas = [];
    for (const f of Object.keys(dia).sort()) {
      if (f < h || f > fin) continue;
      const x = dia[f];
      // hoy: los ingresos de hoy ya están en el saldo de los bancos (igual que en el Cash, que los pone en 0)
      const ing = f === h ? 0 : x.ingresos;
      const comp = ['J', 'G', 'F', 'E', 'L', 'M', 'T'].filter(usa).reduce((a, c) => a + x[c], 0);
      const neto = ing + x.financ + x.drogs + x.estimados + comp;
      s += neto;
      filas.push({ ...x, ing, comp, neto, saldo: s });
    }
    const min = filas.reduce((m, r) => (r.saldo < m.saldo ? r : m), filas[0] || { saldo: ini, fecha: h });
    return { ini, filas, min, fin };
  }

  // ---------- pantalla ----------
  function grafico(filas, ini) {
    if (!filas.length) return '';
    const W = 640, H = 150, P = 4;
    const vals = [ini, ...filas.map((r) => r.saldo)];
    const mx = Math.max(0, ...vals), mn = Math.min(0, ...vals), rg = mx - mn || 1;
    const x = (i) => P + (i / (vals.length - 1 || 1)) * (W - 2 * P), y = (v) => P + ((mx - v) / rg) * (H - 2 * P);
    const pts = vals.map((v, i) => `${x(i).toFixed(1)},${y(v).toFixed(1)}`).join(' ');
    const meses = []; let ant = '';
    filas.forEach((r, i) => { const m = r.fecha.slice(0, 7); if (m !== ant) { ant = m; meses.push(`<text x="${x(i + 1).toFixed(0)}" y="${H + 12}" class="gm">${['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'][+m.slice(5) - 1]}</text>`); } });
    return `<svg class="graf" viewBox="0 0 ${W} ${H + 16}" preserveAspectRatio="none" role="img" aria-label="Saldo proyectado">
      <line x1="0" x2="${W}" y1="${y(0).toFixed(1)}" y2="${y(0).toFixed(1)}" class="g0"/>
      <polyline points="${pts}" class="gl"/>${meses.join('')}</svg>`;
  }
  const cel = (v) => `<span class="num ${v < 0 ? 'neg' : ''}">${v ? millones(v) : '–'}</span>`;
  function pintar() {
    const c = calcular(), h = hoy();
    const nSim = Object.keys(sim).length;
    const base = nSim ? (() => { const g = sim; sim = {}; const r = calcular(); sim = g; return r; })() : null;
    const a = (dias) => { const f = sumar(h, dias); const r = [...c.filas].reverse().find((x) => x.fecha <= f); return r ? r.saldo : c.ini; };
    const cg = F.carga;
    let html = `<div class="fl-top">
      <div class="fl-meta">Cash <b>${esc(cg.archivo || '')}</b> · subido ${esc(ddy(String(cg.subido_en).slice(0, 10)))} ${esc(String(cg.subido_en).slice(11, 16))} por ${esc((cg.subido_por || '').split('@')[0])}</div>
      <div class="fl-bts"><button class="lnk" data-fl="subir">Subir Cash nuevo</button><button class="lnk" data-fl="venta">Subir Venta de cheques</button><button class="lnk" data-fl="excel">Excel</button></div></div>
      <div class="fl-tabs" role="tablist"><button data-fl="tab:res" aria-pressed="${vista.tab === 'res'}">Resumen</button><button data-fl="tab:pan" aria-pressed="${vista.tab === 'pan'}">Panorama</button><button data-fl="tab:pvr" aria-pressed="${vista.tab === 'pvr'}">Proyectado vs real</button><button data-fl="tab:flujo" aria-pressed="${vista.tab === 'flujo'}">Tabla</button><button data-fl="tab:comp" aria-pressed="${vista.tab === 'comp'}">Compromisos</button><button data-fl="tab:banco" aria-pressed="${vista.tab === 'banco'}">Financiación por banco</button></div>`;
    if (nSim) html += `<div class="fl-sim"><b>${nSim} fecha${nSim > 1 ? 's' : ''} movida${nSim > 1 ? 's' : ''} (simulación).</b> Saldo mínimo: ${millones(base.min.saldo)} el ${dd(base.min.fecha)} → <b class="num ${c.min.saldo < 0 ? 'neg' : ''}">${millones(c.min.saldo)}</b> el ${dd(c.min.fecha)}
      <div class="fl-simb"><button class="btn pri" data-fl="guardar">Guardar para todos</button><button class="btn sec" data-fl="descartar">Descartar</button></div></div>`;
    if (vista.tab === 'flujo') {
      html += `<div class="fl-ops">
        <span>Arranca con</span><button class="chip2" data-fl="arr:saldo" aria-pressed="${vista.arranque === 'saldo'}">Saldo bancos</button><button class="chip2" data-fl="arr:disp" aria-pressed="${vista.arranque === 'disp'}">Disponible (con acuerdos)</button>
        ${F.ingReal ? `<label><input type="checkbox" data-flc="ingReal" ${vista.ingReal !== false ? 'checked' : ''}> ingresos según lo real de noviembre</label>` : ''}<label><input type="checkbox" data-flc="fact" ${vista.fact ? 'checked' : ''}> sumar Facturado</label><label><input type="checkbox" data-flc="pres" ${vista.pres ? 'checked' : ''}> sumar Presupuestado</label></div>
        <div class="fl-kpis">
          <div><small>Hoy</small><b class="num ${c.ini < 0 ? 'neg' : ''}">${millones(c.ini)}</b></div>
          <div><small>Mínimo · ${dd(c.min.fecha)}</small><b class="num ${c.min.saldo < 0 ? 'neg' : ''}">${millones(c.min.saldo)}</b></div>
          <div><small>a 30 días</small><b class="num ${a(30) < 0 ? 'neg' : ''}">${millones(a(30))}</b></div>
          <div><small>a 90 días</small><b class="num ${a(90) < 0 ? 'neg' : ''}">${millones(a(90))}</b></div>
          <div><small>a 180 días</small><b class="num ${a(180) < 0 ? 'neg' : ''}">${millones(a(180))}</b></div></div>
        <div class="fl-ops"><button class="chip2" data-fl="modo:semanas" aria-pressed="${vista.modo === 'semanas'}">Por semana</button><button class="chip2" data-fl="modo:dias" aria-pressed="${vista.modo === 'dias'}">Por día</button><button class="chip2" data-fl="modo:meses" aria-pressed="${vista.modo === 'meses'}">Por mes</button></div>
        <div class="fl-t"><div class="fl-h"><span>Fecha</span><span>Ingresos</span><span>Egresos</span><span>Neto</span><span>Saldo</span></div>`;
      const fila = (lab, rs, clave, abrible) => {
        const ing = rs.reduce((t, r) => t + r.ing + Math.max(r.financ, 0), 0), neto = rs.reduce((t, r) => t + r.neto, 0), eg = neto - ing, sal = rs[rs.length - 1].saldo;
        return `<button class="fl-r ${abrible ? 'ab' : ''} ${vista.abiertos.has(clave) ? 'on' : ''}" data-fl="${abrible ? 'abrir:' + clave : 'dia:' + clave}">
          <span>${lab}</span>${cel(ing)}${cel(eg)}${cel(neto)}<span class="num b ${sal < 0 ? 'neg' : ''}">${millones(sal)}</span></button>`;
      };
      const linDia = (r) => fila(`${nomDia(r.fecha)} ${dd(r.fecha)}`, [r], r.fecha, false) + (vista.abiertos.has('d' + r.fecha) ? detalleDia(r) : '');
      const MES = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];
      if (vista.modo === 'dias') html += c.filas.map(linDia).join('');
      else if (vista.modo === 'meses') {
        const ms = {}; for (const r of c.filas) (ms[r.fecha.slice(0, 7)] = ms[r.fecha.slice(0, 7)] || []).push(r);
        html += Object.entries(ms).map(([m, rs]) => { const k = 'm' + m;
          const sem = {}; for (const r of rs) (sem[lunes(r.fecha)] = sem[lunes(r.fecha)] || []).push(r);
          return fila(`${MES[+m.slice(5) - 1]} ${m.slice(2, 4)}`, rs, k, true) + (vista.abiertos.has(k) ? `<div class="fl-sub">${Object.entries(sem).map(([l, xs]) => fila(`sem. ${dd(l)}`, xs, l, true) + (vista.abiertos.has(l) ? `<div class="fl-sub">${xs.map(linDia).join('')}</div>` : '')).join('')}</div>` : ''); }).join('');
      } else {
        const sem = {}; for (const r of c.filas) (sem[lunes(r.fecha)] = sem[lunes(r.fecha)] || []).push(r);
        html += Object.entries(sem).map(([l, rs]) => fila(`sem. ${dd(l)}`, rs, l, true) + (vista.abiertos.has(l) ? `<div class="fl-sub">${rs.map(linDia).join('')}</div>` : '')).join('');
      }
      html += '</div><div class="nota">Facturado y Presupuestado se suman (destildalos arriba para verlo como el Cash). Los compromisos vencidos se cuentan hoy. Tocá un día para ver y mover sus pagos.</div>';
    } else if (vista.tab === 'res') html += resumen(c);
    else if (vista.tab === 'pan') html += panorama();
    else if (vista.tab === 'pvr') html += proyReal();
    else if (vista.tab === 'banco') html += financPorBanco();
    else html += compromisos();
    $('hMovs').innerHTML = html;
  }
  function detalleDia(r) {
    const its = F.items.filter((it) => fechaEf(it) === r.fecha);
    const lin = (lab, v) => (v ? `<div class="fl-d"><span>${lab}</span>${cel(v)}</div>` : '');
    let h = '<div class="fl-det">' + lin('Ingresos estimados', r.ing) + lin('Financiación (cheques descontados)', r.financ) + lin('Droguerías', r.drogs) + lin('Egresos estimados', r.estimados);
    for (const c of Object.keys(COLS)) {
      const xs = its.filter((it) => it.col === c); if (!xs.length) continue;
      h += `<details class="fl-g"><summary><span>${COLS[c].n} · ${xs.length}${c === 'F' && F.venta ? `<small class="fl-pb">${porBanco(xs).map(([b, v]) => `${esc(b)} ${millones(v)}`).join(' · ')}</small>` : ''}</span>${cel(xs.reduce((t, x) => t + x.monto, 0))}</summary>${xs.sort((a, b) => a.monto - b.monto).map(item).join('')}</details>`;
    }
    return h + '</div>';
  }
  function item(it) {
    const f = fechaDe(it), movida = f !== it.fecha, guardada = F.fx[it.clave] && !sim[it.clave];
    const fuera = it.tope && f > it.tope && /FIJA|FIN DE MES/i.test(it.rigidez);
    return `<div class="fl-it ${movida ? 'mov' : ''}">
      <div class="fl-itx"><b>${esc(it.proveedor)}</b><small>${it.col === 'F' ? (bancoDe(it) ? `<span class="fl-bco">vendido en ${esc(bancoDe(it).banco)}${bancoDe(it).seguro ? '' : ' (por importe y fecha)'}</span> · ` : '<span class="fl-bco sd">banco sin dato</span> · ') : ''}${it.col === 'F' && it.nro && !(bancoDe(it) || {}).seguro ? `<select class="fl-selb" data-bco="${esc(it.clave)}" aria-label="Banco donde se vendió"><option value="">${bancoDe(it) ? 'confirmar banco…' : 'elegir banco…'}</option>${BANCOS_VENTA.map((b) => `<option>${b}</option>`).join('')}</select> · ` : ''}${esc(it.rubro)}${it.nro ? ' · ' + esc(it.nro) : ''}${it.soc ? ' · ' + esc(it.soc) : ''}${it.rigidez && it.rigidez !== 'S/D' ? ' · ' + esc(it.rigidez) : ''}${it.tope ? ' · tope ' + dd(it.tope) : ''}${it.situacion ? ' · ' + esc(it.situacion) : ''}</small>
      ${noEntro(it) ? `<small class="fl-mv">No se debitó el ${dd(it.fecha)} → pasa al ${dd(fechaEf(it))}</small>` : ''}
      ${movida ? `<small class="fl-mv">Cash: ${dd(it.fecha)} → ${guardada ? 'guardada' : 'simulada'} ${dd(f)}${guardada ? ' por ' + esc((F.fx[it.clave].usuario || '').split('@')[0]) : ''}${fuera ? ' · <b>pasa la fecha tope</b>' : ''}</small>` : ''}</div>
      <span class="num ${it.monto < 0 ? 'neg' : ''}">${$$(it.monto, 0)}</span>
      <input type="date" class="fl-f" data-clave="${esc(it.clave)}" value="${f}" aria-label="Fecha de pago">
      ${movida ? `<button class="lnk" data-fl="orig:${esc(it.clave)}" title="Volver a la fecha del Cash">↺</button>` : ''}
      ${esCheque(it) ? `<button class="lnk fl-ign" data-fl="ign:${esc(it.clave)}" title="No va a entrar: sacarlo del flujo">Ignorar</button>` : `<button class="lnk fl-ign" data-fl="ign:${esc(it.clave)}" title="Ya se pagó: sacarlo del flujo">Ya pagado</button>`}</div>`;
  }
  // 18/12 Carla: cheques que ya no van a entrar → ignorados (para todos, y se mantiene con los Cash que se suban después)
  async function ignorar(c, si) {
    try {
      if (si) {
        const it = F.items.find((i) => i.clave === c); if (!it) return;
        const fila = { clave: estable(it), proveedor: it.proveedor, nro: it.nro, soc: it.soc, monto: it.monto, fecha_cash: it.fecha, nota: esCheque(it) ? 'ignorado' : 'pagado', usuario: T.usuario(), actualizado: new Date().toISOString() };
        const { error } = await sb.from('cash_ignorado').upsert(fila); if (error) throw error;
        F.items = F.items.filter((i) => i !== it); delete sim[c]; (F.ignorados = F.ignorados || []).push({ ...it, ign: fila });
        aviso(`${esCheque(it) ? 'Ignorado' : 'Ya pagado'}: ${it.proveedor} ${it.nro ? '· ' + it.nro : ''}. Ya no cuenta en el flujo (para todos).`, true);
      } else {
        const it = (F.ignorados || []).find((i) => i.clave === c); if (!it) return;
        const { error } = await sb.from('cash_ignorado').delete().in('clave', [estable(it), it.clave]); if (error) throw error;
        F.ignorados = F.ignorados.filter((i) => i !== it); const { ign, ...x } = it; F.items.push(x);
        aviso(`${it.proveedor} vuelve a contar en el flujo.`, true);
      }
      refrescar();
    } catch (e) { aviso('No se pudo guardar: ' + (e.message || e), true); }
  }
  // ---------- Resumen por período (día / semana / mes), estilo tarjetas (14/12) ----------
  const EMISOR = { FCIAS: 'Farmacias', FQ: 'Farmaquen' };
  const titulo = (t) => String(t || '').toLowerCase().replace(/(^|\s)\S/g, (x) => x.toUpperCase());
  const efectiva = (it) => fechaEf(it);
  // barras: [{lab, v, n, items}] → filas con barra proporcional; cada una se abre con sus compromisos
  function barras(xs, id, M) {
    const mx = Math.max(...xs.map((x) => Math.abs(x.v)), 1);
    return xs.map((x) => `<details class="br" data-g="${esc(id + ':' + x.lab)}" ${abiertosMn.has(id + ':' + x.lab) ? 'open' : ''}><summary><span>${esc(x.lab)}${x.n != null ? ` <small>(${x.n})</small>` : ''}</span><b class="num ${x.v < 0 ? 'neg' : 'pos'}">${M(x.v)}</b>
      <i class="bar ${x.v < 0 ? 'n' : 'p'}" style="width:${(Math.abs(x.v) / mx * 100).toFixed(1)}%"></i></summary>${x.items && x.items.length ? `<div class="mn-its">${x.items.sort((a, b) => a.monto - b.monto).map(item).join('')}</div>` : ''}</details>`).join('');
  }
  function agrupar(its, clave) { const g = {}; for (const it of its) { const k = clave(it); (g[k] = g[k] || []).push(it); } return Object.entries(g).map(([lab, xs]) => ({ lab, v: xs.reduce((t, x) => t + x.monto, 0), n: xs.length, items: xs })).sort((a, b) => a.v - b.v); }
  const bancoLab = (it) => ((bancoDe(it) || {}).banco || 'No figura en venta').toUpperCase();
  const emisorLab = (it) => EMISOR[String(it.soc || '').toUpperCase()] || (it.soc ? it.soc : 'Sin dato');
  function seccion(id, lab, v, cuerpo, M, nota = '') {
    return `<details class="mn-g" data-g="${esc(id)}" ${abiertosMn.has(id) ? 'open' : ''}><summary><span>${lab}</span><b class="num ${v < 0 ? 'neg' : v > 0 ? 'pos' : ''}">${M(v)}</b></summary>${nota ? `<div class="mn-n">${nota}</div>` : ''}${cuerpo}</details>`;
  }
  // 28/12 Carla: cheques emitidos = Mercadería (mercadería y droguerías) aparte + Resto (toda la estructura) abierto por tipo
  const rubL = (it) => titulo(String(it.rubro || 'Otros').toLowerCase());
  const esMerc = (it) => /^MERCADER/i.test(String(it.rubro || ''));
  function chequesG(xs, id, M) {
    const mer = xs.filter(esMerc), res = xs.filter((it) => !esMerc(it)), sm = (a) => a.reduce((t, x) => t + x.monto, 0);
    return (mer.length ? `<div class="mn-sub2">${seccion(id + ':m', 'Mercadería', sm(mer), barras(agrupar(mer, rubL), id + 'm', M), M)}</div>` : '')
      + (res.length ? `<div class="mn-sub2">${seccion(id + ':e', 'Resto (estructura)', sm(res), barras(agrupar(res, rubL), id + 'e', M), M)}</div>` : '');
  }
  // bloque de financiación: por banco donde se vendió + por quién lo emitió
  function bloqueFinanc(its, M, id) {
    const fin = its.filter((it) => it.col === 'F'); if (!fin.length) return '';
    const tot = fin.reduce((t, x) => t + x.monto, 0);
    const porB = F.venta ? barras(agrupar(fin, bancoLab), id + 'b', M) : '<div class="mn-n">Subí la planilla Venta de cheques para ver el banco de cada cheque.</div>';
    return seccion(id + 'fin', 'Cheques de financiación por banco', tot, porB + `<div class="mn-sub">Quién los emitió</div>` + barras(agrupar(fin, emisorLab), id + 'e', M), M, 'Banco donde se vendió cada cheque, según la planilla de venta de cheques.');
  }
  function periodo() {
    const h = hoy(); let d = vista.ref;
    if (vista.per === 'dia') { if (!d) d = (F.dias.find((x) => x.fecha > h) || {}).fecha || h; return [d, d]; }
    if (vista.per === 'mes') { if (!d) d = h.slice(0, 8) + '01'; const x = new Date(d + 'T12:00:00'); x.setMonth(x.getMonth() + 1); x.setDate(0); return [d, isoDia(x)]; }
    if (!d) d = lunes(h); return [d, sumar(d, 6)];
  }
  function mover(paso) {
    const [d] = periodo();
    if (vista.per === 'dia') { const ds = F.dias.map((x) => x.fecha), i = ds.indexOf(d); vista.ref = ds[Math.max(0, Math.min(ds.length - 1, (i < 0 ? ds.findIndex((x) => x > d) : i) + paso))] || d; }
    else if (vista.per === 'mes') { const x = new Date(d + 'T12:00:00'); x.setMonth(x.getMonth() + paso); vista.ref = isoDia(x).slice(0, 8) + '01'; }
    else vista.ref = sumar(d, 7 * paso);
  }
  function resumen(c) {
    const [d1, d2] = periodo(), h = hoy();
    const M = (v) => $$(v / 1e6, 1);
    const rs = c.filas.filter((r) => r.fecha >= d1 && r.fecha <= d2);
    const antes = [...c.filas].reverse().find((r) => r.fecha < d1);
    const ini = antes ? antes.saldo : c.ini, fin = rs.length ? rs[rs.length - 1].saldo : ini;
    const its = F.items.filter((it) => { const f = efectiva(it); return f >= d1 && f <= d2; });
    const usa = (col) => COLS[col].saldo || (col === 'L' && vista.fact) || (col === 'M' && vista.pres);
    const ing = rs.reduce((t, r) => t + r.ing, 0), fnc = rs.reduce((t, r) => t + r.financ, 0), drg = rs.reduce((t, r) => t + r.drogs, 0), est = rs.reduce((t, r) => t + r.estimados, 0);
    const obl = its.filter((it) => usa(it.col)); const info = its.filter((it) => !usa(it.col));
    const entradas = ing + Math.max(fnc, 0), oblig = obl.reduce((t, x) => t + x.monto, 0) + rs.reduce((t, r) => t + (r.T || 0), 0) + drg + est + Math.min(fnc, 0);
    const MES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
    const nom = vista.per === 'dia' ? `${['Domingo', 'Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado'][new Date(d1 + 'T12:00:00').getDay()]} ${dd(d1)}`
      : vista.per === 'mes' ? `${titulo(MES[+d1.slice(5, 7) - 1])} ${d1.slice(0, 4)}` : `Semana del ${dd(d1)} al ${dd(d2)}`;
    const cierre = vista.per === 'dia' ? 'del día' : vista.per === 'mes' ? 'del mes' : 'de la semana';
    // 28/12 Carla: Obligaciones = Cheques de financiación + Cheques emitidos (resto) + Estructura (todo lo demás) + Facturado y Presupuestado (si se suman)
    const tipo = (it) => (it.col === 'E' ? titulo(it.rubro || 'Otros') : COLS[it.col].n);
    const estrIt = obl.filter((it) => !['F', 'G', 'L', 'M'].includes(it.col));
    const grupos = agrupar(estrIt, tipo);
    const tA = rs.reduce((t, r) => t + (r.T || 0), 0);
    if (tA) grupos.push({ lab: 'Impuestos ARCA (elegidos)', v: tA, n: null, items: [] });
    if (drg) grupos.push({ lab: 'Droguerías', v: drg, n: null, items: [] });
    if (est) grupos.push({ lab: 'Egresos estimados', v: est, n: null, items: [] });
    if (fnc < 0) grupos.push({ lab: 'Financiación neta', v: fnc, n: null, items: [] });
    grupos.sort((a, b) => a.v - b.v);
    const sumIt = (xs) => xs.reduce((t, x) => t + x.monto, 0);
    const vFin = sumIt(obl.filter((it) => it.col === 'F')), vNt = sumIt(obl.filter((it) => it.col === 'G')), vFP = sumIt(obl.filter((it) => it.col === 'L' || it.col === 'M'));
    const vEstr = grupos.reduce((t, g) => t + g.v, 0);
    // 28/12 Carla: cada clasificación se abre por tipo de gasto (mercadería, insumos, etc.)
    const rub = (it) => titulo(String(it.rubro || 'Otros').toLowerCase());
    const itG = obl.filter((it) => it.col === 'G'), itF = obl.filter((it) => it.col === 'F'), itFP = obl.filter((it) => it.col === 'L' || it.col === 'M');
    const resumenObl = [
      { id: 'g', lab: 'Cheques emitidos', v: vNt, html: chequesG(itG, 'r:oblg', M) },
      { id: 'f', lab: 'Cheques de financiación', v: vFin, det: F.venta ? agrupar(itF, bancoLab).map((x) => ({ ...x, lab: 'Vendidos en ' + x.lab })) : agrupar(itF, rub) },
      { id: 'r', lab: 'Resto', v: vEstr, det: grupos },
      { id: 'p', lab: 'Facturado y Presupuestado', v: vFP, det: agrupar(itFP, (it) => (it.col === 'L' ? 'Mercadería facturada' : 'Mercadería presupuestada')) },
    ].filter((x) => x.v);
    let html = `<div class="fl-ops"><button class="chip2" data-fl="per:dia" aria-pressed="${vista.per === 'dia'}">Día</button><button class="chip2" data-fl="per:semana" aria-pressed="${vista.per === 'semana'}">Semana</button><button class="chip2" data-fl="per:mes" aria-pressed="${vista.per === 'mes'}">Mes</button>
      <span class="per-nav"><button class="chip2" data-fl="pmov:-1" aria-label="Anterior">‹</button><b>${nom}</b><button class="chip2" data-fl="pmov:1" aria-label="Siguiente">›</button></span></div>
      <div class="mn-card">
        <div class="mn-l">Saldo al cierre ${cierre} · millones $</div>
        <div class="mn-big num ${fin < 0 ? 'neg' : 'pos'}">${M(fin)}<small>M</small></div>
        <div class="mn-grid g3">
          <div><small>Saldo al inicio</small><b class="num ${ini < 0 ? 'neg' : 'pos'}">${M(ini)}</b></div>
          <div><small>Entradas</small><b class="num pos">${M(entradas)}</b></div>
          <div><small>Obligaciones</small><b class="num neg">${M(oblig)}</b></div>
        </div>
        ${info.length ? `<div class="mn-ap"><span>Facturado + Presupuestado (informativo)</span><span class="num">${M(info.reduce((t, x) => t + x.monto, 0))} M</span></div>` : ''}
      </div>`;
    const notaIng = F.ingReal && vista.ingReal !== false ? `Ingresos estimados = lo real que entró en los bancos del ${dd(F.ingReal.desde)} al ${dd(F.ingReal.hasta)} (${M(F.ingReal.tot)} M en ${F.ingReal.hab} días hábiles = ${M(F.ingReal.prom)} M por día hábil) × ${rs.filter((r) => r.ing).length} días hábiles del período, repartido día por día con el patrón real del mes (picos de Obras Sociales incluidos).` : 'Ingresos estimados = columna de ingresos del Cash.';
    html += seccion('r:ing', 'Ingresos', entradas, `<div class="mn-n">${notaIng}</div>` + barras([{ lab: 'Ingresos estimados', v: ing, n: null }, { lab: 'Financiación (cheques descontados)', v: fnc, n: null }].filter((x) => x.v), 'r:ingb', M), M);
    html += seccion('r:obl', 'Obligaciones por tipo', oblig, resumenObl.map((x) => `<div class="mn-sub2">${seccion('r:obl:' + x.id, x.lab, x.v, x.html || barras(x.det, 'r:obl' + x.id, M), M)}</div>`).join('') + (Math.abs(vFin + vNt + vEstr + vFP - oblig) > 1 ? `<div class="mn-n">Diferencia sin asignar: ${M(oblig - vFin - vNt - vEstr - vFP)} M</div>` : ''), M);
    // 28/12 Carla: financiación y cheques emitidos ya están abiertos dentro de Obligaciones por tipo; no se repiten abajo
    if (info.length) html += seccion('r:info', 'Facturado y Presupuestado (informativo, sin sumar)', sumIt(info), barras(agrupar(info, (it) => COLS[it.col].n.replace(' (informativa)', '')), 'r:infob', M), M);
    if (vista.per !== 'dia') html += seccion('r:dias', 'Día por día', fin - ini, rs.map((r) => `<div class="fl-d dd"><span>${nomDia(r.fecha)} ${dd(r.fecha)}</span><span class="num ${r.neto < 0 ? 'neg' : 'pos'}">${M(r.neto)}</span><span class="num b ${r.saldo < 0 ? 'neg' : 'pos'}">${M(r.saldo)}</span></div>`).join(''), M, 'Resultado del día y saldo al cierre.');
    return html;
  }

  // ---------- 18/12 PANORAMA: semanas de las próximas 26, entradas vs salidas, saldo, y las semanas que necesitan fondos ----------
  const M = (v) => $$(v / 1e6, 1); // millones, para Panorama y Proyectado vs real
  let colchon = (() => { try { return Number(localStorage.getItem('fl_colchon') || 0); } catch (e) { return 0; } })(); // millones
  const lunesDe = (f) => { const x = new Date(f + 'T12:00:00'); x.setDate(x.getDate() - ((x.getDay() + 6) % 7)); return isoDia(x); };
  const etiq = (it) => (it.col === 'E' ? titulo(it.rubro || 'Otros') : it.col === 'G' ? 'Cheques · ' + titulo(it.rubro || 'Otros') : COLS[it.col].n);
  // 18/12 Carla: el criterio es que ALCANCE usando el 100% del descubierto, e ir bajándolo de a poco.
  // Por eso el Panorama arranca siempre del DISPONIBLE (saldo + acuerdos) y el piso sube con la meta de baja por mes.
  let baja = (() => { try { return Number(localStorage.getItem('fl_baja') || 0); } catch (e) { return 0; } })(); // millones por mes
  const meses = (f) => Math.max(0, (new Date(f + 'T12:00:00') - new Date(hoy() + 'T12:00:00')) / 864e5 / 30.44);
  const pisoDe = (f) => (colchon + baja * meses(f)) * 1e6; // el disponible no debería bajar de esto ese día
  function semanasDe(c) {
    const sem = {}; let prev = c.ini;
    for (const r of c.filas) {
      const k = lunesDe(r.fecha), w = sem[k] = sem[k] || { d1: k, d2: r.fecha, ini: prev, ent: 0, sal: 0, min: Infinity, fmin: null, fin: prev, falta: 0, fpeor: null, falta0: 0 };
      const ent = r.ing + Math.max(r.financ, 0); w.ent += ent; w.sal += r.neto - ent; w.d2 = r.fecha;
      if (r.saldo < w.min) { w.min = r.saldo; w.fmin = r.fecha; }
      const f = pisoDe(r.fecha) - r.saldo; if (f > w.falta) { w.falta = f; w.fpeor = r.fecha; }
      if (-r.saldo > w.falta0) w.falta0 = -r.saldo; // lo que falta aun usando todo el descubierto
      w.fin = r.saldo; prev = r.saldo;
    }
    return Object.values(sem).sort((a, b) => a.d1.localeCompare(b.d1)).slice(0, 26).map((w) => ({ ...w, piso: pisoDe(w.d2), mala: w.falta > 0, sinDesc: w.falta0 > 0 }));
  }
  function graficoSem(ws) {
    if (!ws.length) return '';
    const W = 720, H = 230, PL = 46, PB = 18, PT = 8, bw = (W - PL) / ws.length;
    const vals = ws.flatMap((w) => [w.ent, w.sal, w.min, w.fin, w.ini, w.piso]).concat([0]);
    const mx = Math.max(...vals), mn = Math.min(...vals), rg = mx - mn || 1;
    const y = (v) => PT + ((mx - v) / rg) * (H - PT - PB), x0 = (i) => PL + i * bw;
    const Mm = (v) => (v / 1e6).toLocaleString('es-AR', { maximumFractionDigits: 0 });
    const ticks = [mx, 0, mn].filter((v, i, a) => a.indexOf(v) === i);
    let g = '';
    ws.forEach((w, i) => { if (w.mala) g += `<rect x="${x0(i)}" y="${PT}" width="${bw}" height="${H - PT - PB}" class="${w.sinDesc ? 'gs-mal' : 'gs-plan'}"><title>Semana del ${dd(w.d1)}: ${w.sinDesc ? 'no alcanza ni con todo el descubierto' : 'no cumple la meta de baja'} (faltan ${Mm(w.falta)} M)</title></rect>`; });
    g += ticks.map((v) => `<line x1="${PL}" x2="${W}" y1="${y(v).toFixed(1)}" y2="${y(v).toFixed(1)}" class="${v === 0 ? 'g0' : 'gg'}"/><text x="${PL - 4}" y="${(y(v) + 3).toFixed(1)}" class="gm" text-anchor="end">${Mm(v)}</text>`).join('');
    if (ws.some((w) => w.piso)) g += `<polyline points="${ws.map((w, i) => `${(x0(i) + bw / 2).toFixed(1)},${y(w.piso).toFixed(1)}`).join(' ')}" class="gu"/>`;
    ws.forEach((w, i) => {
      const bx = x0(i) + bw * 0.18, bwi = bw * 0.3;
      g += `<rect x="${bx.toFixed(1)}" y="${y(w.ent).toFixed(1)}" width="${bwi.toFixed(1)}" height="${(y(0) - y(w.ent)).toFixed(1)}" class="gb-ent"><title>Semana del ${dd(w.d1)} · entradas ${Mm(w.ent)} M</title></rect>`;
      g += `<rect x="${(bx + bwi + 1).toFixed(1)}" y="${y(0).toFixed(1)}" width="${bwi.toFixed(1)}" height="${(y(w.sal) - y(0)).toFixed(1)}" class="gb-sal"><title>Semana del ${dd(w.d1)} · salidas ${Mm(w.sal)} M</title></rect>`;
    });
    g += `<polyline points="${ws.map((w, i) => `${(x0(i) + bw / 2).toFixed(1)},${y(w.fin).toFixed(1)}`).join(' ')}" class="gl"/>` + ws.map((w, i) => `<circle cx="${(x0(i) + bw / 2).toFixed(1)}" cy="${y(w.fin).toFixed(1)}" r="2.5" class="${w.fin < w.piso ? 'gp-mal' : 'gp'}"><title>Disponible al ${dd(w.d2)}: ${Mm(w.fin)} M</title></circle>`).join('');
    let ant = ''; ws.forEach((w, i) => { const m = w.d1.slice(5, 7); if (m !== ant) { ant = m; g += `<text x="${x0(i).toFixed(0)}" y="${H - 4}" class="gm">${['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'][+m - 1]}</text>`; } });
    return `<svg class="graf gsem" viewBox="0 0 ${W} ${H}" role="img" aria-label="Entradas, salidas y disponible por semana">${g}</svg>
      <div class="gley"><span><i class="c-ent"></i>Entradas</span><span><i class="c-sal"></i>Salidas</span><span><i class="c-sdo"></i>Disponible al cierre (saldo + descubierto)</span>${baja || colchon ? '<span><i class="c-piso"></i>Piso de la meta</span>' : ''}<span><i class="c-mal"></i>No alcanza ni con todo el descubierto</span>${baja || colchon ? '<span><i class="c-plan"></i>No cumple la meta</span>' : ''}</div>`;
  }
  function panorama() {
    const prev = vista.arranque; vista.arranque = 'disp'; const c = calcular(); vista.arranque = prev;
    const ws = semanasDe(c), malas = ws.filter((w) => w.mala), sinDesc = ws.filter((w) => w.sinDesc);
    const tt = T.totales(), acu = Math.max(0, tt.disp - tt.saldo), libres = T.acuerdosLibres().reduce((t, a) => t + a.libre, 0), uso = Math.max(0, acu - libres);
    const peor = ws.reduce((m, w) => (w.min < m.min ? w : m), ws[0] || { min: c.ini, fmin: hoy() });
    const f6 = ws.length ? ws[ws.length - 1].d2 : hoy(), usoMeta = Math.max(0, uso - baja * 1e6 * meses(f6));
    let html = `<div class="mn-card"><div class="mn-l">Próximas 26 semanas · millones $ · disponible = saldo de los bancos + 100% de los acuerdos</div>
      <div class="mn-grid g3">
        <div><small>Descubierto en uso hoy</small><b class="num ${uso ? 'neg' : 'pos'}">${M(uso)}</b><small>de ${M(acu)} de acuerdos (${acu ? Math.round((uso / acu) * 100) : 0}%)</small></div>
        <div><small>No alcanza ni con todo el descubierto</small><b class="num ${sinDesc.length ? 'neg' : 'pos'}">${sinDesc.length} sem.</b><small>${sinDesc.length ? `la primera: ${dd(sinDesc[0].d1)} · pico ${M(Math.max(...sinDesc.map((w) => w.falta0)))}` : 'alcanza todas las semanas'}</small></div>
        <div><small>Disponible mínimo</small><b class="num ${peor.min < 0 ? 'neg' : 'pos'}">${M(peor.min)}</b><small>el ${dd(peor.fmin)}</small></div>
      </div>
      ${graficoSem(ws)}
      <div class="fl-ops"><label>Meta: bajar el descubierto (millones por mes) <input type="number" class="fl-q" style="width:110px" data-flbaja="1" value="${baja}" step="100" min="0"></label>
        <label>Colchón mínimo (millones) <input type="number" class="fl-q" style="width:100px" data-flcol="1" value="${colchon}" step="50"></label></div>
      <div class="mn-src">${baja ? `Con la meta, el uso del descubierto tendría que bajar de ${M(uso)} hoy a ${M(usoMeta)} al ${dd(f6)}: el disponible tiene que quedar cada día por encima de la línea punteada. ${malas.length} semana${malas.length === 1 ? '' : 's'} no la cumple${malas.length === 1 ? '' : 'n'}.` : 'Cargá cuánto querés bajar el descubierto por mes y te marca qué semanas no cumplen esa meta (y cuánto falta en cada una).'} Se recalcula con las fechas movidas y lo marcado como pagado o ignorado.</div></div>`;
    if (!malas.length) return html + `<div class="mn-nota">✓ ${baja || colchon ? 'Todas las semanas cumplen la meta' : 'Alcanza todas las semanas usando el descubierto'} en los próximos 6 meses.</div>`;
    html += `<div class="mn-card"><div class="mn-l">Semanas a resolver · ordenadas por fecha</div>`;
    for (const w of malas) {
      const its = F.items.filter((it) => { const f = efectiva(it); return f >= w.d1 && f <= w.d2 && COLS[it.col].saldo; });
      const gr = agrupar(its, etiq);
      const tA = c.filas.filter((r) => r.fecha >= w.d1 && r.fecha <= w.d2).reduce((t, r) => t + (r.T || 0) + r.drogs + r.estimados, 0);
      const top = gr.slice(0, 3).map((g) => `${esc(g.lab)} ${M(g.v)}`).join(' · ');
      html += `<div class="pan-s"><div><b>Semana del ${dd(w.d1)} al ${dd(w.d2)}</b> ${w.sinDesc ? '<span class="neg">· no alcanza ni con todo el descubierto</span>' : '<span class="esp">· no cumple la meta de baja</span>'}
          <small>Disponible mínimo <b class="${w.min < 0 ? 'neg' : ''}">${M(w.min)}</b> el ${nomDia(w.fmin)} ${dd(w.fmin)} · piso de la meta ${M(pisoDe(w.fpeor))} · entran ${M(w.ent)} · salen ${M(w.sal)}</small>
          <small>Lo más grande: ${top || '—'}${tA ? ` · impuestos, droguerías y estimados ${M(tA)}` : ''}</small></div>
        <div class="pan-n"><small>Faltan</small><b class="num neg">${M(w.falta)}</b>${w.sinDesc && w.falta0 < w.falta ? `<small>${M(w.falta0)} sin la meta</small>` : ''}<button class="lnk" data-fl="versem:${w.d1}">Ver semana</button></div></div>
        ${opciones({ ...w, fmin: w.fpeor }, w.falta, ws)}`;
    }
    return html + `<div class="mn-src">"Faltan" = lo que hay que conseguir (venta de cheques, mover pagos, más acuerdo) para que ese día el disponible no quede por debajo del piso. Si se cubre una semana, las siguientes mejoran en lo mismo: conviene resolver de a una, empezando por la primera.</div></div>`;
  }
  // 18/12: opciones para conseguir la plata de una semana en rojo, con lo que sabe la app
  // (acuerdos libres, venta de cheques con su fecha límite, pagos que se podrían correr). Son sugerencias: la decisión es de Tesorería.
  const FIJO = /IMPUEST|SUELD|CARGA|PRESTAM|AFIP|ARCA|IIBB|INGRESOS BRUTOS|SINDIC|\bART\b|SICORE|\bIVA\b|GANANC|SEGURO|VEP|AGUINALDO|SAC\b|LEASING|TARJETA/i;
  function opciones(w, falta, ws) {
    const acuLib = []; // el descubierto ya está usado al 100% en el disponible
    const habiles = F.dias.map((d) => d.fecha), h = hoy();
    const i = habiles.indexOf(w.fmin), lim = i >= 2 ? habiles[i - 2] : h;
    const fac = Number(F.carga.factor || 0.88), nominal = falta / fac;
    const libre = acuLib.reduce((t, a) => t + a.libre, 0);
    const sig = ws.find((x) => x.d1 > w.d2 && !x.mala);
    const movibles = F.items.filter((it) => { const f = efectiva(it); return f >= h && f <= w.fmin && COLS[it.col].saldo && (it.col === 'J' || (it.col === 'E' && !FIJO.test((it.rubro || '') + ' ' + (it.proveedor || '')))); })
      .sort((a, b) => a.monto - b.monto).slice(0, 6);
    const flex = vista.fact ? F.items.filter((it) => it.col === 'L' && /FLEX/i.test(it.rigidez || '') && efectiva(it) >= h && efectiva(it) <= w.fmin).sort((a, b) => a.monto - b.monto).slice(0, 4) : [];
    const totMov = movibles.concat(flex).reduce((t, x) => t + x.monto, 0);
    const fila = (it) => `<div class="fl-it"><div class="fl-itx"><b>${esc(it.proveedor)}</b><small>${esc(COLS[it.col].n)} · ${esc(it.rubro || '')}${it.rigidez ? ' · ' + esc(it.rigidez) : ''} · hoy al ${dd(efectiva(it))}</small></div><span class="num neg">${M(it.monto)}</span>
      <input type="date" class="fl-f" data-clave="${esc(it.clave)}" value="${efectiva(it)}" title="Mover (simulación: después tocá Guardar para todos)"></div>`;
    const id = 'pan-op:' + w.d1;
    return `<details class="mn-g pan-op" data-g="${id}" ${abiertosMn.has(id) ? 'open' : ''}><summary><span>Opciones para cubrir ${M(falta)} M</span></summary><div class="mn-its">
      ${acuLib.length ? `<div class="op-o"><b>1 · Acuerdos en cuenta corriente</b> <span class="num">${M(libre)} M libres hoy</span>${libre >= falta ? ' <span class="pos">alcanzan</span>' : ` <span class="neg">no alcanzan (cubren ${Math.round((libre / falta) * 100)}%)</span>`}
        <small>${acuLib.slice(0, 5).map((a) => `${esc(a.banco)} ${esc(a.soc)} ${M(a.libre)}`).join(' · ')}${acuLib.length > 5 ? ` · y ${acuLib.length - 5} más` : ''}</small></div>` : ''}
      <div class="op-o"><b>${acuLib.length ? 2 : 1} · Venta de cheques (financiación)</b> <span class="num">≈ ${M(nominal)} M nominales</span>
        <small>Para que entren ${M(falta)} M (${Math.round(fac * 100)}% del nominal, 2 días hábiles después) hay que venderlos a más tardar el <b>${nomDia(lim)} ${dd(lim)}</b>${lim <= h ? ' — <b class="neg">ya es hoy</b>' : ''}. Ojo con la fecha de pago de esos cheques: que caiga en una semana holgada${sig ? ` (la próxima sin rojo es la del ${dd(sig.d1)})` : ''}, si no se traslada el problema.</small></div>
      <div class="op-o"><b>${acuLib.length ? 3 : 2} · Correr pagos</b> ${totMov ? `<span class="num">${M(totMov)} M candidatos</span>` : '<span class="mn-src">no hay pagos que parezcan movibles antes del ' + dd(w.fmin) + '</span>'}
        ${totMov ? `<small>Mercadería aprobada y otros egresos que no son impuestos, sueldos, préstamos ni cheques, con fecha hasta el ${dd(w.fmin)}${sig ? `. Para que no caigan en otra semana en rojo, movelos al ${dd(sig.d1)} o después` : ''}. Al cambiar la fecha se simula; si sirve, "Guardar para todos".</small>${movibles.concat(flex).map(fila).join('')}` : ''}
        ${!vista.fact ? '<small>La mercadería facturada con rigidez FLEX no se cuenta porque "sumar Facturado" está apagado (pestaña Tabla).</small>' : ''}</div>
    </div></details>`;
  }

  // ---------- 18/12 PROYECTADO vs REAL: lo que el Cash proyectó que entrara cada día contra lo que entró y salió en los bancos ----------
  const PR = { dias: 20, datos: null, cargando: false, por: 'dia' };
  function proyReal() {
    if (!PR.datos && !PR.cargando) cargarPR();
    const sel = `<div class="fl-ops"><span>Período</span>${[[10, '2 semanas'], [20, '1 mes'], [45, 'desde el 18/11']].map(([n, l]) => `<button class="chip2" data-fl="prd:${n}" aria-pressed="${PR.dias === n}">${l}</button>`).join('')}
      <button class="chip2" data-fl="prp:dia" aria-pressed="${PR.por === 'dia'}">Por día</button><button class="chip2" data-fl="prp:sem" aria-pressed="${PR.por === 'sem'}">Por semana</button>
      ${PR.datos ? '<button class="lnk" data-fl="prx">Excel</button>' : ''}</div>`;
    if (!PR.datos) return sel + '<div class="vacio">Trayendo los movimientos de los bancos…</div>';
    const fs = PR.datos.filter((d) => d.fecha >= PR.datos[Math.max(0, PR.datos.length - PR.dias)].fecha);
    let filas = fs;
    if (PR.por === 'sem') { const g = {}; for (const d of fs) { const k = lunesDe(d.fecha), w = g[k] = g[k] || { fecha: k, sem: true, proy: 0, ent: 0, fin: 0, sal: 0, hasta: d.fecha, parcial: false }; w.proy += d.proy; w.ent += d.ent; w.fin += d.fin; w.sal += d.sal; w.hasta = d.fecha; w.parcial = w.parcial || d.parcial; } filas = Object.values(g); }
    const t = fs.reduce((a, d) => ({ proy: a.proy + d.proy, ent: a.ent + d.ent, fin: a.fin + d.fin, sal: a.sal + d.sal }), { proy: 0, ent: 0, fin: 0, sal: 0 });
    const pct = t.proy ? (t.ent / t.proy) * 100 : 0;
    const fila = (d) => { const dif = d.ent - d.proy, neto = d.ent + d.fin + d.sal;
      return `<tr><td>${d.sem ? `Sem. ${dd(d.fecha)}–${dd(d.hasta)}` : `${nomDia(d.fecha)} ${dd(d.fecha)}`}${d.parcial ? ' <small class="esp">(hoy, parcial)</small>' : ''}</td><td class="num">${M(d.proy)}</td><td class="num">${M(d.ent)}</td>
        <td class="num ${dif < 0 ? 'neg' : 'pos'}">${dif > 0 ? '+' : ''}${M(dif)}${d.proy ? `<small>${((d.ent / d.proy) * 100).toFixed(0)}%</small>` : ''}</td><td class="num">${M(d.fin)}</td><td class="num neg">${M(d.sal)}</td><td class="num b ${neto < 0 ? 'neg' : 'pos'}">${M(neto)}</td></tr>`; };
    return sel + `<div class="mn-card"><div class="mn-l">Ingresos: real contra lo proyectado en el Cash · millones $ · ${fs.length} días hábiles</div>
      <div class="mn-big num ${t.ent - t.proy < 0 ? 'neg' : 'pos'}">${t.ent - t.proy > 0 ? '+' : ''}${M(t.ent - t.proy)}<small>M</small></div>
      <div class="mn-grid g3"><div><small>Proyectado</small><b class="num">${M(t.proy)}</b></div><div><small>Entró</small><b class="num pos">${M(t.ent)}</b><small>${pct.toFixed(0)}% de lo proyectado</small></div><div><small>Salió</small><b class="num neg">${M(t.sal)}</b><small>financiación entrada ${M(t.fin)}</small></div></div></div>
      <div class="pr-wrap"><table class="pr-t"><thead><tr><th>${PR.por === 'sem' ? 'Semana' : 'Día'}</th><th class="num">Ingreso proyectado</th><th class="num">Ingreso real</th><th class="num">Diferencia</th><th class="num">Financiación real</th><th class="num">Salidas reales</th><th class="num">Neto real</th></tr></thead>
      <tbody>${filas.slice().reverse().map(fila).join('')}</tbody>
      <tfoot>${fila({ fecha: 'Total', proy: t.proy, ent: t.ent, fin: t.fin, sal: t.sal }).replace(/<td>[^]*?<\/td>/, '<td><b>Total</b></td>')}</tfoot></table></div>
      <div class="mn-src">Ingreso proyectado = columna de ingresos del Cash para ese día (el último Cash subido antes de ese día; lo pasado no se pisa). Ingreso real = Tarjetas, Obras Sociales, Efectivo, Cuentas Corrientes y Mercado Pago que entraron en los bancos (igual que el Informe diario). Financiación = descuentos de cheques y préstamos que entraron. Salidas = todos los egresos del Informe diario más financiación y préstamos pagados. No cuenta transferencias entre cuentas propias.</div>`;
  }
  async function cargarPR() {
    PR.cargando = true;
    try {
      const h = hoy(), desde = sumar(h, -75);
      const [proy, movs] = await Promise.all([todo('cash_proy', (q) => q.select('*').gte('fecha', desde).lte('fecha', h).order('fecha')), T.traerMovs(desde, h)]);
      const dia = {}; const D = (f) => (dia[f] = dia[f] || { fecha: f, proy: 0, ent: 0, fin: 0, sal: 0, hayProy: false, hayMov: false });
      for (const p of proy) { const d = D(p.fecha); d.proy = Number(p.ingresos || 0); d.hayProy = true; }
      for (const m of movs) {
        const g = T.grupoInf(m); if (!g) continue; const imp = Number(m.importe), d = D(m.fecha); d.hayMov = true;
        if (g[0] === 'INGRESOS') d.ent += imp; else if (g[0] === 'FINANCIACIÓN' && imp > 0) d.fin += imp; else if (imp < 0) d.sal += imp;
      }
      const habil = (f) => { const w = new Date(f + 'T12:00:00').getDay(); return w > 0 && w < 6; };
      const primero = proy.length ? proy[0].fecha : h;
      PR.datos = Object.values(dia).filter((d) => d.fecha >= primero && (d.hayMov || (d.hayProy && habil(d.fecha)))).sort((a, b) => a.fecha.localeCompare(b.fecha)).map((d) => ({ ...d, parcial: d.fecha === h }));
    } catch (e) { aviso('No se pudo armar proyectado vs real: ' + (e.message || e), true); PR.datos = []; }
    PR.cargando = false; if (vista.tab === 'pvr') refrescar();
  }

  // cheques de financiación que vencen, por banco donde se vendieron, por día / semana / mes
  function financPorBanco() {
    if (!F.venta) return '<div class="vacio">Subí la planilla "Venta de cheques UNIFICADO" para ver en qué banco se vendió cada cheque.<br><br><button class="btn pri" data-fl="venta">Subir Venta de cheques</button></div>';
    const h = hoy(), fin = sumar(h, DIAS);
    const xs = F.items.filter((it) => it.col === 'F').map((it) => ({ it, f: fechaEf(it) })).filter((x) => x.f <= fin);
    const per = (f) => (vista.modo === 'dias' ? f : vista.modo === 'meses' ? f.slice(0, 7) : lunes(f));
    const etq = (k) => (vista.modo === 'dias' ? `${nomDia(k)} ${dd(k)}` : vista.modo === 'meses' ? ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep', 'Oct', 'Nov', 'Dic'][+k.slice(5) - 1] + ' ' + k.slice(2, 4) : `sem. ${dd(k)}`);
    const tot = {}, grid = {};
    for (const { it, f } of xs) { const b = (bancoDe(it) || {}).banco || 'Sin dato', k = per(f); tot[b] = (tot[b] || 0) + it.monto; ((grid[k] = grid[k] || {})[b] = (grid[k][b] || 0) + it.monto); }
    const bs = Object.keys(tot).sort((a, b) => (a === 'Sin dato') - (b === 'Sin dato') || tot[a] - tot[b]);
    const cols = `grid-template-columns:1.1fr repeat(${bs.length + 1},1fr);min-width:${Math.max(520, (bs.length + 2) * 88)}px`;
    let html = bloqueSemana() + `<div class="fl-ops"><button class="chip2" data-fl="modo:dias" aria-pressed="${vista.modo === 'dias'}">Por día</button><button class="chip2" data-fl="modo:semanas" aria-pressed="${vista.modo === 'semanas'}">Por semana</button><button class="chip2" data-fl="modo:meses" aria-pressed="${vista.modo === 'meses'}">Por mes</button></div>
      <div class="fl-meta">Cheques de financiación pendientes que vencen en los próximos 180 días, según el banco donde se vendieron.${tot['Sin dato'] ? ' "Sin dato": el cheque no figura en la planilla de venta.' : ''}</div>
      <div class="fl-bt"><div class="fl-bh" style="${cols}"><span>${vista.modo === 'dias' ? 'Día' : vista.modo === 'meses' ? 'Mes' : 'Semana'}</span>${bs.map((b) => `<span>${esc(b)}</span>`).join('')}<span>Total</span></div>`;
    for (const k of Object.keys(grid).sort()) {
      const g = grid[k], t = Object.values(g).reduce((a, v) => a + v, 0);
      html += `<div class="fl-br" style="${cols}"><span>${etq(k)}</span>${bs.map((b) => cel(g[b] || 0)).join('')}<span class="num b neg">${millones(t)}</span></div>`;
    }
    const tt = Object.values(tot).reduce((a, v) => a + v, 0);
    return html + `<div class="fl-br tot" style="${cols}"><span>Total</span>${bs.map((b) => `<span class="num b neg">${millones(tot[b])}</span>`).join('')}<span class="num b neg">${millones(tt)}</span></div></div>`;
  }
  function compromisos() {
    const q = vista.filtro.toLowerCase();
    const xs = F.items.filter((it) => (!vista.col || it.col === vista.col) && (!q || (it.proveedor + ' ' + it.rubro + ' ' + it.nro + ' ' + it.soc).toLowerCase().includes(q)))
      .sort((a, b) => fechaDe(a).localeCompare(fechaDe(b)) || a.monto - b.monto);
    const tot = xs.reduce((t, x) => t + x.monto, 0), h = hoy();
    const venc = xs.filter((x) => fechaDe(x) < h);
      const pg = F.pagados || [];
    let html = (pg.length ? `<details class="fl-pg"><summary><b>${pg.length} cheque${pg.length > 1 ? 's' : ''} del Cash ya debitado${pg.length > 1 ? 's' : ''} en el banco (${millones(pg.reduce((t, x) => t + x.monto, 0))}).</b> Pasan a PAGO solos y no se cuentan en el flujo.</summary>
      ${pg.map((it) => `<div class="fl-it"><div class="fl-itx"><b>${esc(it.proveedor)}</b><small>${esc(it.rubro)} · ${esc(it.nro)} · Cash ${dd(it.fecha)} → <span class="fl-bco">debitado ${dd(it.pago.fecha)} en ${esc(it.pago.banco)} ${esc(it.pago.sociedad || '')}</span>${it.col === 'F' && bancoDe(it) ? ` · <b>vendido en ${esc(bancoDe(it).banco)}</b>` : ''}</small></div><span class="num neg">${$$(it.monto, 0)}</span></div>`).join('')}</details>` : '')
      + ((F.ignorados || []).length ? `<details class="fl-pg"><summary><b>${F.ignorados.length} compromiso${F.ignorados.length > 1 ? 's' : ''} ignorado${F.ignorados.length > 1 ? 's' : ''} o ya pagado${F.ignorados.length > 1 ? 's' : ''} (${millones(F.ignorados.reduce((t, x) => t + x.monto, 0))}).</b> No se cuentan en el flujo, aunque vuelvan a venir en el Cash.</summary>
      ${F.ignorados.map((it) => `<div class="fl-it"><div class="fl-itx"><b>${esc(it.proveedor)}</b><small>${esc(COLS[it.col].n)} · ${esc(it.rubro)}${it.nro ? ' · ' + esc(it.nro) : ''}${it.soc ? ' · ' + esc(it.soc) : ''} · Cash ${dd(it.fecha)} · ${it.ign.nota === 'pagado' ? 'marcado pagado' : 'ignorado'} por ${esc(String(it.ign.usuario || '').split('@')[0])}</small></div><span class="num neg">${$$(it.monto, 0)}</span><button class="lnk" data-fl="reinc:${esc(it.clave)}">Volver a incluir</button></div>`).join('')}</details>` : '')
      + `<div class="fl-ops"><input class="fl-q" data-flq="1" placeholder="Buscar proveedor, rubro, número…" value="${esc(vista.filtro)}">
      <select data-fls="1"><option value="">Todos</option>${Object.entries(COLS).map(([k, v]) => `<option value="${k}" ${vista.col === k ? 'selected' : ''}>${v.n}</option>`).join('')}</select></div>
      <div class="fl-meta">${xs.length} compromisos · total <b class="num">${millones(tot)}</b>${venc.length ? ` · <b class="neg">${venc.length} vencidos (${millones(venc.reduce((t, x) => t + x.monto, 0))})</b>` : ''}</div>`;
    let ant = '';
    for (const it of xs.slice(0, 400)) {
      const f = fechaEf(it); const g = fechaDe(it) < h && !noEntro(it) ? 'Vencidos (se cuentan hoy)' : `${nomDia(f)} ${dd(f)}`;
      if (g !== ant) { html += `<div class="fl-gh">${g}</div>`; ant = g; }
      html += item(it);
    }
    if (xs.length > 400) html += `<div class="nota">Se muestran 400 de ${xs.length}. Usá el buscador para encontrar el resto.</div>`;
    return html;
  }

  async function guardar() {
    const u = T.usuario();
    const filas = Object.entries(sim).map(([c, fecha]) => { const it = F.items.find((i) => i.clave === c); return it && { it, fila: { clave: estable(it), fecha, usuario: u, actualizado: new Date().toISOString() } }; }).filter(Boolean);
    const vuelven = filas.filter((x) => x.it.fecha === x.fila.fecha);
    const nuevas = filas.filter((x) => !vuelven.includes(x));
    try {
      if (nuevas.length) { const { error } = await sb.from('cash_fecha').upsert(nuevas.map((x) => x.fila)); if (error) throw error; }
      // se borra también la clave vieja (la del Cash), por si quedó guardada así
      const borrar = [...vuelven.flatMap((x) => [x.fila.clave, x.it.clave]), ...nuevas.filter((x) => x.it.clave !== x.fila.clave).map((x) => x.it.clave)];
      if (borrar.length) { const { error } = await sb.from('cash_fecha').delete().in('clave', borrar); if (error) throw error; }
      for (const x of nuevas) F.fx[x.it.clave] = x.fila; for (const x of vuelven) delete F.fx[x.it.clave];
      sim = {}; aviso(`Guardado: ${filas.length} fecha${filas.length > 1 ? 's' : ''}. Ya lo ven todos.`, true); refrescar();
    } catch (e) { aviso('No se pudo guardar: ' + (e.message || e), true); }
  }
  function excel() {
    const c = calcular();
    const flujo = c.filas.map((r) => ({ Fecha: T.comoFecha(r.fecha), Día: nomDia(r.fecha), Ingresos: r.ing, Financiación: r.financ, Droguerías: r.drogs, 'Egresos estimados': r.estimados,
      'Mercadería aprobada': r.J, 'Cheques emitidos': r.G, 'Cheques financiación': r.F, 'Impuestos, sueldos y otros': r.E, 'Facturado (info)': r.L, 'Presupuestado (info)': r.M, Neto: r.neto, Saldo: r.saldo }));
    const comp = F.items.map((it) => ({ 'Fecha Cash': T.comoFecha(it.fecha), 'Fecha app': T.comoFecha(fechaDe(it)), Movida: fechaDe(it) !== it.fecha ? (sim[it.clave] ? 'simulada' : 'guardada') : '',
      Columna: COLS[it.col].n, Rubro: it.rubro, Proveedor: it.proveedor, 'N°': it.nro, Sociedad: it.soc, Monto: it.monto, Vence: it.vence ? T.comoFecha(it.vence) : '', Rigidez: it.rigidez, Tope: it.tope ? T.comoFecha(it.tope) : '', Situación: it.situacion }));
    const pag = (F.pagados || []).map((it) => ({ 'Fecha Cash': T.comoFecha(it.fecha), Debitado: T.comoFecha(it.pago.fecha), Banco: it.pago.banco, Sociedad: it.pago.sociedad, Proveedor: it.proveedor, 'N° cheque': it.nro, Monto: it.monto }));
    const ig = (F.ignorados || []).map((it) => ({ 'Fecha Cash': T.comoFecha(it.fecha), Columna: COLS[it.col].n, Rubro: it.rubro, Proveedor: it.proveedor, 'N°': it.nro, Sociedad: it.soc, Monto: it.monto, Estado: it.ign.nota === 'pagado' ? 'Ya pagado' : 'Ignorado', Por: String(it.ign.usuario || '').split('@')[0] }));
    T.bajarExcel(`Flujo_${hoy().split('-').reverse().join('')}.xlsx`, [['Ya debitados', pag, [11, 11, 12, 9, 36, 14, 16]], ...(ig.length ? [['Ignorados y pagados', ig, [11, 24, 18, 36, 14, 9, 16, 11, 14]]] : []), ['Flujo', flujo, [11, 6, 16, 16, 14, 16, 18, 16, 18, 20, 16, 18, 16, 18]], ['Compromisos', comp, [11, 11, 9, 30, 22, 36, 16, 9, 16, 11, 14, 11, 16]]]);
  }

  // ---------- "¿Qué tengo para mañana?" (pantalla principal, 14/12) ----------
  const GRUPOS = [['F', 'No tildados · financiero'], ['G', 'No tildados · resto'], ['E', 'Resto de egresos'], ['J', 'Mercadería aprobada']];
  let cargando = null;
  document.addEventListener('toggle', (e) => { const g = e.target.dataset && e.target.dataset.g; if (g) e.target.open ? abiertosMn.add(g) : abiertosMn.delete(g); }, true);
  async function pintarManana() {
    const box = $('manana'); if (!box || box.hidden) return;
    if (!F) {
      box.innerHTML = '<div class="vacio">Cargando…</div>';
      try { cargando = cargando || cargarDatos(); const x = await cargando; F = F || x; } catch (e) { box.innerHTML = `<div class="vacio">No se pudo leer el Cash (${esc(e.message || e)}).</div>`; return; } finally { cargando = null; }
    }
    if (!F.carga) { box.innerHTML = '<div class="vacio">Todavía no se subió ningún Cash.<br><br><button class="btn pri" data-fl="subir">Subir Cash_Completo</button></div>'; return; }
    const h = hoy(), dia = (F.dias.find((d) => d.fecha > h) || {}).fecha;
    if (!dia) { box.innerHTML = '<div class="vacio">El Cash cargado no tiene días hábiles después de hoy. Subí uno nuevo.</div>'; return; }
    if (T.modo) vista.arranque = T.modo() === 'disp' ? 'disp' : 'saldo';
    const c = calcular(), r = c.filas.find((x) => x.fecha === dia) || { ing: 0, financ: 0, drogs: 0, estimados: 0, neto: 0, saldo: c.ini };
    const its = F.items.filter((it) => fechaEf(it) === dia);
    const suma = (cols) => its.filter((it) => cols.includes(it.col)).reduce((t, x) => t + x.monto, 0);
    const compras = suma(['L', 'M']);
    const comp = suma(['F', 'G', 'E', 'J']) + (r.T || 0) + r.drogs + r.estimados + (vista.fact ? suma(['L']) : 0) + (vista.pres ? suma(['M']) : 0);
    const M = (v) => $$(v / 1e6, 1), cls = (v) => (v < 0 ? 'neg' : v > 0 ? 'pos' : '');
    const nSim = Object.keys(sim).length;
    const pb = (xs) => (F.venta && xs.length ? `<small class="mn-pb">${porBanco(xs).map(([b, v]) => `${esc(b)} ${M(v)}`).join(' · ')}</small>` : '');
    const grupo = (lab, xs, extra = '') => (xs.length ? `<details class="mn-g" data-g="${esc(lab)}" ${abiertosMn.has(lab) ? 'open' : ''}><summary><span>${lab} <small>(${xs.length})</small>${extra}</span><b class="num ${cls(xs.reduce((t, x) => t + x.monto, 0))}">${M(xs.reduce((t, x) => t + x.monto, 0))}</b></summary>
      <div class="mn-its">${xs.sort((a, b) => a.monto - b.monto).map(item).join('')}</div></details>` : '');
    const cg = F.carga, sb0 = T.ultimaAct ? T.ultimaAct() : '';
    box.innerHTML = `<div class="mn">
      <div class="mn-q">¿Qué tengo para mañana?</div>
      <h2 class="mn-dia">${['Domingo', 'Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado'][new Date(dia + 'T12:00:00').getDay()]} ${dd(dia)}</h2>
      ${nSim ? `<div class="fl-sim"><b>${nSim} fecha${nSim > 1 ? 's' : ''} movida${nSim > 1 ? 's' : ''} (simulación).</b><div class="fl-simb"><button class="btn pri" data-fl="guardar">Guardar para todos</button><button class="btn sec" data-fl="descartar">Descartar</button></div></div>` : ''}
      <div class="mn-card">
        <div class="mn-l">Compromisos a pagar · millones $</div>
        <div class="mn-big num ${cls(comp)}">${M(comp)}<small>M</small></div>
        <div class="mn-grid">
          <div><small>Ingresos estimados</small><b class="num ${cls(r.ing)}">${M(r.ing)}</b></div>
          <div><small>Financiación</small><b class="num ${cls(r.financ)}">${M(r.financ)}</b></div>
          <div><small>Resultado del día</small><b class="num ${cls(r.neto)}">${M(r.neto)}</b></div>
          <div><small>Saldo proyectado</small><b class="num ${cls(r.saldo)}">${M(r.saldo)}</b></div>
        </div>
        ${compras ? `<div class="mn-ap"><span>Compras a proveedores informadas (aparte)</span><span class="num">${M(compras)} M</span></div>` : ''}
      </div>
      ${bloqueFinanc(its, M, 'm:')}
      ${GRUPOS.filter(([k]) => k !== 'F').map(([k, lab]) => grupo(lab, its.filter((it) => it.col === k), k === 'G' && its.some((it) => it.col === 'G') ? `<small class="mn-pb">${agrupar(its.filter((it) => it.col === 'G'), emisorLab).map((x) => `${esc(x.lab)} ${M(x.v)}`).join(' · ')}</small>` : '')).join('')}
      ${grupo('Compras a proveedores', its.filter((it) => it.col === 'L' || it.col === 'M'), ' <small>· informativas</small>')}
      ${r.T ? `<div class="mn-g1"><span>Impuestos ARCA (elegidos)</span><b class="num neg">${M(r.T)}</b></div>` : ''}${r.drogs ? `<div class="mn-g1"><span>Droguerías</span><b class="num neg">${M(r.drogs)}</b></div>` : ''}${r.estimados ? `<div class="mn-g1"><span>Egresos estimados</span><b class="num neg">${M(r.estimados)}</b></div>` : ''}
      ${(F.ignorados || []).length ? `<div class="mn-nota">${F.ignorados.length} compromiso${F.ignorados.length > 1 ? 's' : ''} ignorado${F.ignorados.length > 1 ? 's' : ''} o ya pagado${F.ignorados.length > 1 ? 's' : ''} (${M(F.ignorados.reduce((t, x) => t + x.monto, 0))} M): no se cuentan. Para volver a incluirlos: Cash → Compromisos.</div>` : ''}
      ${(F.pagados || []).length ? `<div class="mn-nota">✓ ${F.pagados.length} cheque${F.pagados.length > 1 ? 's' : ''} del Cash ya ${F.pagados.length > 1 ? 'figuran debitados' : 'figura debitado'} en el banco (${M(F.pagados.reduce((t, x) => t + x.monto, 0))} M): pasan a PAGO solos y no se cuentan. Detalle en Cash → Compromisos.</div>` : ''}
      <div class="mn-nota">Compromisos del próximo día hábil según el Cash. Montos en millones de $. Tocá un grupo para ver los pagos y cambiarles la fecha.</div>
      <div class="mn-src">Fuente: Cash ${esc(cg.archivo || '')} (subido ${esc(ddy(String(cg.subido_en).slice(0, 10)))} ${esc(String(cg.subido_en).slice(11, 16))}) · saldo proyectado desde ${vista.arranque === 'disp' ? 'el disponible' : 'el saldo'} de los bancos${sb0 ? ' actualizado ' + esc(sb0) : ''}.
        <button class="lnk" data-fl="subir">Subir Cash nuevo</button><button class="lnk" data-fl="venta">Subir Venta de cheques${F.venta ? '' : ' (para ver el banco de cada cheque)'}</button></div>
    </div>`;
  }
  let filtroImp = 'venc', vistaPlan = 'porv', agrupImp = 'imp';
  // 18/12 Carla: impuestos agrupados — intereses todos juntos, lo que compone el F.931, lo de SICORE y lo de Ganancias
  const COD931 = new Set(['301', '302', '303', '304', '312', '351', '352', '360', '935', '28', '270']);
  const CODSICORE = new Set(['217', '787', '767', '218', '219', '788']);
  const CODGAN = new Set(['10', '11', '103']);
  function catImp(r) {
    const cod = (String(r.impuesto || '').match(/^(\d+)/) || [])[1] || '';
    if (/inter[eé]s/i.test(r.concepto || '')) return 'Intereses';
    if (COD931.has(cod)) return 'F.931 · cargas sociales';
    if (CODSICORE.has(cod)) return 'SICORE · retenciones';
    if (CODGAN.has(cod)) return 'Ganancias';
    return String(r.impuesto || 'Otros').replace(/^\d+ - /, '');
  }
  const grupoMn = (id, lab, n, v, cuerpo, M) => `<details class="mn-g" data-g="${esc(id)}" ${abiertosMn.has(id) ? 'open' : ''}><summary><span>${lab} <small>(${n})</small></span><b class="num neg">${M(-v)}</b></summary><div class="mn-its">${cuerpo}</div></details>`;
  // 18/12 Carla: cuota de plan pagada según "Ver Pagos" de Mis Facilidades
  // ARCA dice "Cuota Cancelada" (paga) o "Cuota Impaga"; si hay estado manda el estado
  const cuotaPaga = (c) => c.pagadoApp || (c.estado ? /cancel|pagad|abonad|imputad/i.test(c.estado) && !/impag/i.test(c.estado) : !!c.pagado);
  const MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
  const nomMes = (ym) => MESES[+ym.slice(5, 7) - 1] + ' ' + ym.slice(0, 4);
  // vista por mes de vencimiento REAL (no la fecha en que se va a pagar): pagadas, pendientes y por vencer de cada mes
  function planesPorMes(A, h, M, tot) {
    const todas = (A.cuotas || []).filter((c) => c.vence);
    const conDato = todas.some((c) => c.estado != null || c.pagado);
    const pend = (c) => !cuotaPaga(c);
    const mesH = h.slice(0, 7), hasta = sumar(h, 190).slice(0, 7);
    const meses = [...new Set(todas.map((c) => c.vence.slice(0, 7)))].sort()
      .filter((m) => m <= hasta && (m >= mesH || todas.some((c) => c.vence.slice(0, 7) === m && pend(c))));
    const viejas = todas.filter((c) => c.vence.slice(0, 7) < mesH && pend(c));
    let html = `<div class="mn-nota">${conDato ? `Vencimiento real de cada cuota (Mis Facilidades) y si figura pagada en "Ver Pagos". Se muestran los meses anteriores solo si tienen cuotas sin pago.` : `<b>Todavía no está el dato de qué cuotas se pagaron.</b> Tocá "Actualizar MIS FAC": el robot ahora lee "Ver Pagos" de cada plan.`}</div>`;
    if (conDato) html += `<div class="mn-card"><div class="mn-l">Cuotas de meses anteriores sin pago · millones $</div><div class="mn-big num ${viejas.length ? 'neg' : ''}">${M(-tot(viejas))}<small>M</small></div>
      <div class="mn-src">${viejas.length ? `${viejas.length} cuota${viejas.length > 1 ? 's' : ''} de ${new Set(viejas.map((c) => c.soc + c.plan)).size} plan${new Set(viejas.map((c) => c.soc + c.plan)).size > 1 ? 'es' : ''}` : 'Ninguna: todos los meses anteriores están pagos.'}</div></div>`;
    for (const m of meses) {
      const cs = todas.filter((c) => c.vence.slice(0, 7) === m).sort((a, b) => a.vence.localeCompare(b.vence) || a.soc.localeCompare(b.soc));
      const pg = cs.filter(cuotaPaga), pn = cs.filter(pend), id = 'mfm:' + m;
      const vencidas = pn.filter((c) => (c.vence2 || c.vence) < h);
      html += `<details class="mn-g" data-g="${id}" ${abiertosMn.has(id) ? 'open' : ''}><summary><span>${esc(nomMes(m))} <small>(${cs.length} cuota${cs.length > 1 ? 's' : ''}${conDato ? ` · ${pg.length} pagas` : ''}${vencidas.length ? ` · <b class="neg">${vencidas.length} sin pago</b>` : ''})</small></span><b class="num neg">${M(-tot(conDato ? pn : cs))}</b></summary>
        <div class="mn-its">${(() => { const fC = (c) => {
          const paga = cuotaPaga(c), venc = (c.vence2 || c.vence) < h, en2 = !paga && c.vence < h && c.vence2 && c.vence2 >= h;
          const est = c.pagadoApp ? `<span class="pos">marcada pagada por ${esc(String((A.elec[c.clave] || {}).pagado_por || '').split('@')[0])}</span>` : !conDato ? '' : paga ? `<span class="pos">pagada${c.pagado ? ' ' + dd(c.pagado) : ''}</span>` : venc ? '<b class="neg">sin pago</b>' : en2 ? `<span class="esp">pendiente · 2º vto ${dd(c.vence2)}</span>` : 'por vencer';
          return `<div class="ar-r"><div class="fl-itx"><b>Plan ${esc(c.plan)} · cuota ${esc(c.cuota)}${c.cant_cuotas && /^\d+$/.test(c.cuota) ? '/' + c.cant_cuotas : ''}</b><small>${esc((c.tipo || '').replace(/^RG \d+ - /, ''))} · vence ${dd(c.vence)}${c.vence.slice(0, 4) !== h.slice(0, 4) ? '/' + c.vence.slice(2, 4) : ''}${est ? ' · ' + est : ''}</small></div><span class="num ${paga ? '' : 'neg'}">${$$(-c.deuda, 0)}</span>${paga ? '' : `<button class="lnk fl-ign" data-arca-pag="${esc(c.clave)}">Pagado</button>`}</div>`; };
          // 18/12 Carla: el mes se abre por sociedad y después cada plan
          const g = {}; for (const c of cs) (g[c.soc] = g[c.soc] || []).push(c);
          return Object.entries(g).sort((a, b) => a[0].localeCompare(b[0])).map(([soc, xs]) => { const pn2 = xs.filter(pend), vs = pn2.filter((c) => (c.vence2 || c.vence) < h), sid = id + ':' + soc;
            return `<details class="mn-g" data-g="${sid}" ${abiertosMn.has(sid) ? 'open' : ''}><summary><span>${esc(soc)} <small>(${xs.length} plan${xs.length > 1 ? 'es' : ''}${vs.length ? ` · <b class="neg">${vs.length} sin pago</b>` : ''})</small></span><b class="num neg">${M(-tot(conDato ? pn2 : xs))}</b></summary>
              <div class="mn-its">${xs.sort((a, b) => a.plan.localeCompare(b.plan)).map(fC).join('')}</div></details>`; }).join(''); })()}</div></details>`;
    }
    return html;
  }
  async function pintarImpuestos() {
    const box = $('impuestos'); if (!box || box.hidden) return;
    if (!F) { box.innerHTML = '<div class="vacio">Cargando…</div>'; try { cargando = cargando || cargarDatos(); const x = await cargando; F = F || x; } catch (e) { box.innerHTML = `<div class="vacio">No se pudo leer (${esc(e.message || e)}).</div>`; return; } finally { cargando = null; } }
    const A = F && F.arca;
    if (!A || !A.res.length) { box.innerHTML = '<div class="vacio">Todavía no hay datos de ARCA. Corré el robot "ARCA" en GitHub.</div>'; return; }
    const h = hoy(), M = (v) => $$(v / 1e6, 1);
    const venc = (r) => !r.vto || r.vto < h;
    const tot = (xs) => xs.reduce((t, x) => t + x.deuda, 0);
    const vencidos = A.rows.filter(venc), porv = A.rows.filter((r) => !venc(r));
    const enFlujo = arcaEnFlujo();
    const fav = A.res.filter((r) => r.soc !== 'TF').reduce((t, r) => t + Number(r.saldo_tecnico || 0) + Number(r.sld || 0) + Number(r.otros_creditos || 0), 0);
    const xs = filtroImp === 'venc' ? vencidos : filtroImp === 'porv' ? porv : A.rows;
    const SOC_ORDEN = Object.keys(Object.fromEntries(A.res.map((r) => [r.soc, 1]))).sort();
    const fila = (r) => { const e = A.elec[r.clave], inc = !!(e && e.incluir);
      return `<div class="ar-r ${inc ? 'inc' : ''}"><div class="fl-itx"><b>${esc(r.impuesto.replace(/^\d+ - /, ''))}</b><small>${esc(r.periodo.slice(4, 6) !== '00' ? r.periodo.slice(4, 6) + '/' + r.periodo.slice(0, 4) : r.periodo.slice(0, 4))} · ${esc(r.concepto)}${r.cuota && r.cuota !== '0' ? ' ' + esc(r.cuota) : ''}${r.estado_pago ? ' · ' + esc(r.estado_pago) : ''} · ${r.vto ? (venc(r) ? 'venció' : 'vence') + ' ' + dd(r.vto) + (r.estimado ? ' (estimado)' : '') : 'vencido'}</small></div>
        <span class="num neg">${$$(-r.deuda, 0)}</span>
        <label class="ar-inc"><input type="checkbox" data-arca-inc="${esc(r.clave)}" ${inc ? 'checked' : ''}> flujo</label>
        <input type="date" class="fl-f" data-arca-f="${esc(r.clave)}" value="${(e && e.fecha) || (r.vto && r.vto >= h ? r.vto : h)}" ${inc ? '' : 'disabled'} aria-label="Fecha en el flujo">
        <button class="lnk fl-ign" data-arca-pag="${esc(r.clave)}" title="Ya se pagó: sacarlo de la deuda y del flujo">Pagado</button></div>`; };
    const ult = A.res.map((r) => r.leido).sort().pop() || '';
    let html = `<div class="mn"><div class="mn-q">Impuestos · ARCA</div><h2 class="mn-dia">Deuda por sociedad</h2>
      <div class="fl-ops"><button class="btn pri" data-fl="arcaAct">Actualizar CTAS TR</button><button class="btn pri" data-fl="arcaMf">Actualizar MIS FAC</button><button class="btn sec" data-fl="arcaXls">Descargar Excel</button>
        <span class="fl-meta">Última lectura ${esc(ult.slice(8, 10) + '/' + ult.slice(5, 7) + ' ' + ult.slice(11, 16))} · tarda unos 15 minutos</span></div>
      <div class="mn-card"><div class="mn-l">Deuda total en ARCA · millones $</div><div class="mn-big num neg">${M(-tot(A.rows))}<small>M</small></div>
        <div class="mn-grid g3"><div><small>Vencido</small><b class="num neg">${M(-tot(vencidos))}</b></div><div><small>Por vencer</small><b class="num neg">${M(-tot(porv))}</b></div><div><small>Saldos a favor</small><b class="num pos">${M(fav)}</b></div></div>
        <div class="mn-ap"><span>Incluido en el flujo (${enFlujo.length})</span><span class="num">${M(-tot(enFlujo))} M</span></div></div>
      <div class="fl-ops"><button class="chip2" data-imp="venc" aria-pressed="${filtroImp === 'venc'}">Vencidos (${vencidos.length})</button><button class="chip2" data-imp="porv" aria-pressed="${filtroImp === 'porv'}">Por vencer (${porv.length})</button><button class="chip2" data-imp="todos" aria-pressed="${filtroImp === 'todos'}">Todos</button></div>`;
    // 18/12: por impuesto (agrupado) → sociedad, o por sociedad → impuesto
    html += `<div class="fl-ops"><span>Ver</span><button class="chip2" data-agimp="imp" aria-pressed="${agrupImp === 'imp'}">Por impuesto</button><button class="chip2" data-agimp="soc" aria-pressed="${agrupImp === 'soc'}">Por sociedad</button></div>`;
    const orden = (rr) => rr.sort((a, b) => (a.vto || '').localeCompare(b.vto || '') || b.deuda - a.deuda);
    const porTot = (g) => Object.entries(g).sort((a, b) => tot(b[1]) - tot(a[1]));
    const agrupar2 = (rr, k) => { const g = {}; for (const r of rr) (g[k(r)] = g[k(r)] || []).push(r); return g; };
    if (agrupImp === 'imp') {
      for (const [cat, rr] of porTot(agrupar2(xs, catImp))) {
        const sub = porTot(agrupar2(rr, (r) => r.soc)).map(([soc, rs]) => grupoMn('imp:' + cat + ':' + soc, esc(soc), rs.length, tot(rs), orden(rs).map(fila).join(''), M)).join('');
        html += grupoMn('imp:' + cat, `<b>${esc(cat)}</b>`, rr.length, tot(rr), sub, M);
      }
      if (!xs.length) html += '<div class="mn-n">Sin deuda en este filtro.</div>';
    } else for (const soc of SOC_ORDEN) {
      const rr = xs.filter((r) => r.soc === soc);
      const rs = A.res.find((r) => r.soc === soc) || {};
      if (!rr.length && filtroImp !== 'todos') continue;
      const sub = porTot(agrupar2(rr, catImp)).map(([cat, cs]) => grupoMn('imp:' + soc + ':' + cat, esc(cat), cs.length, tot(cs), orden(cs).map(fila).join(''), M)).join('');
      html += grupoMn('imp:' + soc, `${esc(soc)} <small>· leído ${esc(String(rs.leido || '').slice(8, 10) + '/' + String(rs.leido || '').slice(5, 7))}</small>`, rr.length, tot(rr), sub || '<div class="mn-n">Sin deuda en este filtro.</div>', M);
    }
    // planes de pago (Mis Facilidades): cuotas por vencer
    const cpv = (A.cuotas || []).filter((c) => c.vto >= h && !c.pagadoApp);
    if ((A.mfLeido || []).length || cpv.length) {
      const en30 = cpv.filter((c) => c.vto <= sumar(h, 30)), incC = cpv.filter((c) => A.elec[c.clave] && A.elec[c.clave].incluir);
      const filaC = (c) => { const e = A.elec[c.clave], inc = !!(e && e.incluir);
        return `<div class="ar-r ${inc ? 'inc' : ''}"><div class="fl-itx"><b>Plan ${esc(c.plan)} · cuota ${esc(c.cuota)}${c.cant_cuotas && /^\d+$/.test(c.cuota) ? '/' + c.cant_cuotas : ''}</b><small>${esc((c.tipo || '').replace(/^RG \d+ - /, ''))} · vence ${dd(c.vto)}${c.vence2 ? ' (2º vto ' + dd(c.vence2) + ' ' + $$(-Number(c.total2 || 0), 0) + ')' : ''}</small></div>
          <span class="num neg">${$$(-c.deuda, 0)}</span>
          <label class="ar-inc"><input type="checkbox" data-arca-inc="${esc(c.clave)}" ${inc ? 'checked' : ''}> flujo</label>
          <input type="date" class="fl-f" data-arca-f="${esc(c.clave)}" value="${(e && e.fecha) || c.vto}" ${inc ? '' : 'disabled'} aria-label="Fecha en el flujo">
          <button class="lnk fl-ign" data-arca-pag="${esc(c.clave)}" title="Ya se pagó: sacarla del flujo">Pagado</button></div>`; };
      const ultM = (A.mfLeido || []).map((r) => r.leido).sort().pop() || '';
      html += `<div class="mn-card" style="margin-top:14px"><div class="mn-l">Planes de pago · Mis Facilidades · cuotas por vencer · millones $</div><div class="mn-big num neg">${M(-tot(cpv))}<small>M</small></div>
        <div class="mn-grid g3"><div><small>Próximos 30 días</small><b class="num neg">${M(-tot(en30))}</b></div><div><small>Cuotas</small><b class="num">${cpv.length}</b></div><div><small>En el flujo</small><b class="num neg">${M(-tot(incC))}</b></div></div>
        ${(() => { const cd = (A.cuotas || []).some((c) => c.estado != null), imp = cd ? (A.cuotas || []).filter((c) => (c.vence2 || c.vence) < h && !cuotaPaga(c)) : [];
          return imp.length ? `<div class="mn-ap"><span class="neg">Cuotas vencidas sin pago en ARCA (${imp.length}, ${[...new Set(imp.map((c) => c.vence.slice(0, 7)))].sort().map(nomMes).join(', ')})</span><span class="num neg">${M(-tot(imp))} M</span></div>` : ''; })()}
        <div class="mn-src">Planes vigentes leídos ${esc(ultM.slice(8, 10) + '/' + ultM.slice(5, 7) + ' ' + ultM.slice(11, 16))}</div></div>
        <div class="fl-ops"><button class="chip2" data-plv="porv" aria-pressed="${vistaPlan === 'porv'}">Por vencer · para el flujo</button><button class="chip2" data-plv="mes" aria-pressed="${vistaPlan === 'mes'}">Por mes de vencimiento</button></div>`;
      if (vistaPlan === 'mes') html += planesPorMes(A, h, M, tot);
      else for (const soc of [...new Set(cpv.map((c) => c.soc))].sort()) {
        const rr = cpv.filter((c) => c.soc === soc).sort((a, b) => a.vto.localeCompare(b.vto) || a.plan.localeCompare(b.plan)), id = 'mf:' + soc;
        html += `<details class="mn-g" data-g="${id}" ${abiertosMn.has(id) ? 'open' : ''}><summary><span>${esc(soc)} <small>(${new Set(rr.map((c) => c.plan)).size} planes, ${rr.length} cuotas) · próxima ${dd(rr[0].vto)}</small></span><b class="num neg">${M(-tot(rr))}</b></summary>
          <div class="mn-its">${rr.map(filaC).join('')}</div></details>`;
      }
    }
    if ((A.pagadosApp || []).length) html += `<details class="mn-g" data-g="imp:pag" ${abiertosMn.has('imp:pag') ? 'open' : ''}><summary><span>Marcados como pagados <small>(${A.pagadosApp.length}) · no cuentan en la deuda ni en el flujo</small></span><b class="num">${M(-tot(A.pagadosApp))}</b></summary>
      <div class="mn-its">${A.pagadosApp.map((r) => { const e = A.elec[r.clave] || {};
        return `<div class="ar-r"><div class="fl-itx"><b>${esc(r.soc)} · ${r.mf ? 'plan ' + esc(r.plan) + ' · cuota ' + esc(r.cuota) : esc(String(r.impuesto || '').replace(/^\d+ - /, ''))}</b><small>${r.mf ? '' : esc(String(r.periodo || '').slice(4, 6) + '/' + String(r.periodo || '').slice(0, 4)) + ' · ' + esc(r.concepto || '') + ' · '}vence ${dd(r.vto)} · pagado según ${esc(String(e.pagado_por || '').split('@')[0])}${e.pagado_en ? ' el ' + dd(String(e.pagado_en).slice(0, 10)) : ''}</small></div>
          <span class="num">${$$(-r.deuda, 0)}</span><button class="lnk" data-arca-nopag="${esc(r.clave)}">Deshacer</button></div>`; }).join('')}</div></details>`;
    html += `<details class="mn-g" data-g="imp:fav" ${abiertosMn.has('imp:fav') ? 'open' : ''}><summary><span>Saldos a favor <small>(informativo)</small></span><b class="num pos">${M(fav)}</b></summary>
      <div class="mn-its">${A.res.filter((r) => r.soc !== 'TF').map((r) => `<div class="fl-d dd"><span>${esc(r.soc)}</span><span class="num">téc. ${M(Number(r.saldo_tecnico || 0))} · SLD ${M(Number(r.sld || 0))}</span><span class="num pos">otros ${M(Number(r.otros_creditos || 0))}</span></div>`).join('')}</div></details>
      ${A.otros && A.otros.length ? `<div class="mn-nota">Tecfield: solo se muestra SICORE. Sus otros impuestos (${A.otros.length}, ${M(-tot(A.otros))} M) y sus saldos a favor van por otro circuito y no se cuentan acá.</div>` : ''}
      <div class="mn-nota">Tildá "flujo" en cada impuesto que quieras restar en el flujo de fondos, con la fecha que elijas (queda guardado para todos). No se suman solos porque el Cash ya trae impuestos estimados y se contarían dos veces. Las fechas de vencimiento son estimadas por impuesto y terminación de CUIT hasta que el robot lea la agenda de ARCA. Las cuotas de los planes de pago tienen la fecha real de Mis Facilidades (se debitan solas por CBU; tildalas si el Cash no las trae).</div>
      <div class="mn-src">Faltan leer: ${esc(['MT', 'RT', 'GB', 'AP', 'FQ', 'CR', 'TF', 'DB', 'RH', 'BP', 'OS', 'HS', 'TR', 'PB', 'LJ', 'PS', 'HB', 'SE'].filter((x) => !A.res.some((r) => r.soc === x)).join(', ') || 'ninguna')}</div></div>`;
    box.innerHTML = html;
  }
  function excelArca() {
    const A = F.arca, h = hoy(), fx = (d) => (d ? T.comoFecha(d) : '');
    const det = (A.todasRows || A.rows).map((r) => { const e = A.elec[r.clave];
      return { Sociedad: r.soc, CUIT: r.cuit, Impuesto: r.impuesto, Período: r.periodo.slice(4, 6) !== '00' ? r.periodo.slice(4, 6) + '/' + r.periodo.slice(0, 4) : r.periodo.slice(0, 4),
        Concepto: r.concepto, Cuota: r.cuota, Importe: r.deuda, Vencimiento: fx(r.vto), 'Vto. estimado': r.estimado ? 'sí' : '', Situación: !r.vto || r.vto < h ? 'Vencido' : 'Por vencer',
        'Estado pago': r.estado_pago || '', 'Pagado (app)': e && e.pagado ? 'sí, ' + String(e.pagado_por || '').split('@')[0] : '', 'En el flujo': e && e.incluir ? 'sí' : '', 'Fecha en el flujo': e && e.incluir ? fx(e.fecha || (r.vto && r.vto >= h ? r.vto : h)) : '' }; });
    const res = A.res.map((r) => ({ Sociedad: r.soc, CUIT: r.cuit, 'Deuda (ARCA)': Number(r.deuda || 0), 'Saldo técnico': Number(r.saldo_tecnico || 0), 'Saldo libre disp.': Number(r.sld || 0), 'Otros créditos': Number(r.otros_creditos || 0), Leído: r.leido ? fx(String(r.leido).slice(0, 10)) : '',
      Nota: r.soc === 'TF' ? 'Tesorería solo paga SICORE' : '' }));
    const pl = (A.cuotas || []).map((c) => { const e = A.elec[c.clave];
      return { Sociedad: c.soc, CUIT: c.cuit, Plan: c.plan, Tipo: c.tipo, Presentación: fx(c.presentacion), Cuota: c.cuota, 'Cant. cuotas': c.cant_cuotas, Capital: Number(c.capital || 0), Interés: Number(c.interes || 0), Total: c.deuda, Vencimiento: fx(c.vence),
        '2º vto': fx(c.vence2), 'Total 2º vto': c.total2 != null ? Number(c.total2) : '', Situación: cuotaPaga(c) ? 'Pagada' + (c.pagado ? ' ' + fx(c.pagado) : '') : (c.vence2 || c.vence) >= h ? 'Por vencer' : (c.estado != null || (A.cuotas || []).some((x) => x.estado != null) ? 'Sin pago' : 'Vencida'), 'Estado ARCA': c.estado || '', 'En el flujo': e && e.incluir ? 'sí' : '', 'Fecha en el flujo': e && e.incluir ? fx(e.fecha || c.vence) : '' }; });
    T.bajarExcel(`Impuestos_ARCA_${h.split('-').reverse().join('')}.xlsx`, [['Detalle', det, [9, 13, 34, 10, 26, 7, 16, 12, 10, 11, 22, 10, 14]], ['Planes de pago', pl, [9, 13, 10, 34, 12, 12, 8, 14, 14, 14, 12, 12, 14, 18, 10, 14]], ['Resumen por sociedad', res, [9, 13, 16, 16, 16, 16, 11, 26]]]);
  }
  async function guardarArca(clave, cambios) {
    const prev = F.arca.elec[clave] || { clave, incluir: false, fecha: null };
    const nuevo = { ...prev, ...cambios, clave, usuario: T.usuario(), actualizado: new Date().toISOString() };
    const { error } = await sb.from('arca_flujo').upsert(nuevo);
    if (error) { aviso('No se pudo guardar: ' + error.message, true); return; }
    F.arca.elec[clave] = nuevo; repartir(F.arca); refrescar();
  }

  function refrescar() {
    pintarImpuestos();
    if ($('hoja').classList.contains('on') && $('hoja').querySelector('.panel').classList.contains('ancho')) pintar();
    pintarManana();
  }

  async function abrir() {
    $('hTit').innerHTML = 'Flujo de fondos<small>próximos 180 días</small>';
    $('hoja').querySelector('.panel').classList.add('ancho');
    $('hoja').classList.add('on');
    if (!F) {
      $('hMovs').innerHTML = '<div class="vacio">Cargando…</div>';
      try { F = await cargarDatos(); } catch (e) { $('hMovs').innerHTML = `<div class="vacio">No se pudo leer el flujo (${esc(e.message || e)}).</div>`; return; }
    }
    if (!F.carga) { $('hMovs').innerHTML = '<div class="vacio">Todavía no se subió ningún Cash.<br><br><button class="btn pri" data-fl="subir">Subir Cash_Completo</button></div>'; return; }
    pintar();
  }

  // ---------- eventos ----------
  document.addEventListener('click', (e) => {
    const ti = e.target.closest('[data-imp]'); if (ti) { filtroImp = ti.dataset.imp; pintarImpuestos(); return; }
    const tp = e.target.closest('[data-plv]'); if (tp) { vistaPlan = tp.dataset.plv; pintarImpuestos(); return; }
    const ta = e.target.closest('[data-agimp]'); if (ta) { agrupImp = ta.dataset.agimp; pintarImpuestos(); return; }
    const pa = e.target.closest('[data-arca-pag],[data-arca-nopag]');
    if (pa && F && F.arca) { const si = !!pa.dataset.arcaPag, cl = pa.dataset.arcaPag || pa.dataset.arcaNopag;
      guardarArca(cl, si ? { pagado: true, incluir: false, pagado_por: T.usuario(), pagado_en: new Date().toISOString() } : { pagado: false, pagado_por: null, pagado_en: null });
      aviso(si ? 'Marcado como pagado (para todos). Sale de la deuda y del flujo.' : 'Vuelve a contar como deuda.', true); return; }
    const t = e.target.closest('[data-fl]'); if (!t) return;
    const [k, v] = t.dataset.fl.split(/:(.*)/s);
    if (k === 'arcaAct') { T.actualizar('ARCA'); return; }
    if (k === 'arcaMf') { T.actualizar('Mis Facilidades'); return; }
    if (k === 'arcaXls') { if (F && F.arca) excelArca(); return; }
    if (k === 'subir') $('fCash').click();
    else if (k === 'venta') { let i = $('fVenta'); if (!i) { i = document.createElement('input'); i.type = 'file'; i.id = 'fVenta'; i.accept = '.xlsx,.xls,.xlsm'; i.hidden = true; document.body.appendChild(i); } i.click(); }
    else if (k === 'abrirFlujo') abrir();
    else if (!F || !F.carga) return;
    else if (k === 'tab') { vista.tab = v; refrescar(); }
    else if (k === 'versem') { vista.tab = 'res'; vista.per = 'semana'; vista.ref = v; refrescar(); }
    else if (k === 'prd') { PR.dias = Number(v); refrescar(); }
    else if (k === 'fsem') { FS.sem = Number(v); refrescar(); }
    else if (k === 'prp') { PR.por = v; refrescar(); }
    else if (k === 'prx') { T.bajarExcel(`Proyectado_vs_real_${hoy().split('-').reverse().join('')}.xlsx`, [['Proyectado vs real', PR.datos.map((d) => ({ Fecha: T.comoFecha(d.fecha), 'Ingreso proyectado': d.proy, 'Ingreso real': d.ent, Diferencia: d.ent - d.proy, 'Financiación real': d.fin, 'Salidas reales': d.sal, 'Neto real': d.ent + d.fin + d.sal })), [11, 16, 16, 16, 16, 16, 16]]]); }
    else if (k === 'arr') { vista.arranque = v; refrescar(); }
    else if (k === 'modo') { vista.modo = v; refrescar(); }
    else if (k === 'per') { vista.per = v; vista.ref = null; refrescar(); }
    else if (k === 'pmov') { mover(Number(v)); refrescar(); }
    else if (k === 'abrir') { vista.abiertos.has(v) ? vista.abiertos.delete(v) : vista.abiertos.add(v); refrescar(); }
    else if (k === 'dia') { const d = 'd' + v; vista.abiertos.has(d) ? vista.abiertos.delete(d) : vista.abiertos.add(d); refrescar(); }
    else if (k === 'orig') { const it = F.items.find((i) => i.clave === v); if (it) { if (F.fx[v]) sim[v] = it.fecha; else delete sim[v]; refrescar(); } }
    else if (k === 'ign') ignorar(v, true);
    else if (k === 'reinc') ignorar(v, false);
    else if (k === 'guardar') guardar();
    else if (k === 'descartar') { sim = {}; refrescar(); }
    else if (k === 'excel') excel();
  });
  document.addEventListener('change', (e) => {
    const t = e.target;
    if (t.id === 'fCash') { const f = t.files[0]; t.value = ''; if (f) subirCash(f); return; }
    if (t.id === 'fVenta') { const f = t.files[0]; t.value = ''; if (f) subirVenta(f); return; }
    if (t.dataset.arcaInc) { guardarArca(t.dataset.arcaInc, { incluir: t.checked }); return; }
    if (t.dataset.bco) { elegirBanco(t.dataset.bco, t.value); return; }
    if (t.dataset.flbaja) { baja = Math.max(0, Number(t.value || 0)); try { localStorage.setItem('fl_baja', String(baja)); } catch (x) {} refrescar(); return; }
    if (t.dataset.flcol) { colchon = Number(t.value || 0); try { localStorage.setItem('fl_colchon', String(colchon)); } catch (x) {} refrescar(); return; }
    if (t.dataset.arcaF && t.value) { guardarArca(t.dataset.arcaF, { fecha: t.value, incluir: true }); return; }
    if (!F || !F.carga) return;
    if (t.classList.contains('fl-f') && t.value) {
      const it = F.items.find((i) => i.clave === t.dataset.clave); if (!it) return;
      const guard = F.fx[it.clave] ? F.fx[it.clave].fecha : it.fecha;
      if (t.value === guard) delete sim[it.clave]; else sim[it.clave] = t.value;
      refrescar();
    } else if (t.dataset.flc) { vista[t.dataset.flc] = t.checked; refrescar(); }
    else if (t.dataset.fls) { vista.col = t.value; refrescar(); }
  });
  let tq = null;
  document.addEventListener('input', (e) => {
    if (!e.target.dataset.flq) return;
    clearTimeout(tq); const v = e.target.value;
    tq = setTimeout(() => { vista.filtro = v; pintar(); const q = document.querySelector('.fl-q'); if (q) { q.focus(); q.setSelectionRange(v.length, v.length); } }, 300);
  });
  T.flujoCerrado = () => { $('hoja').querySelector('.panel').classList.remove('ancho'); };
  const prevFinF = T.alTerminar;
  T.alTerminar = (bs) => { if (prevFinF) prevFinF(bs); if (bs.includes('arca') || bs.includes('arca_mf') || bs.includes('credicoop') || bs.includes('macro')) { F = null; refrescar(); } };
  // 18/12: lo que ve la IA del Cash, impuestos y financiación (resumido, en millones donde conviene)
  T.flujoIA = async () => {
    if (!F) { cargando = cargando || cargarDatos(); F = F || await cargando; }
    const out = {};
    if (F.carga) {
      const prev = vista.arranque; vista.arranque = 'disp'; const c = calcular(); vista.arranque = prev;
      const r1 = (v) => Math.round(v / 1e5) / 10;
      out.cash = { archivo: F.carga.archivo, subido: F.carga.subido_en, nota: 'montos en millones; saldo = disponible (saldo bancos + acuerdos) proyectado al cierre del día',
        dias: c.filas.slice(0, 30).map((r) => ({ fecha: r.fecha, ingresos: r1(r.ing), financiacion: r1(r.financ), egresos: r1(r.neto - r.ing - r.financ), neto: r1(r.neto), saldo: r1(r.saldo) })),
        semanas: semanasDe(c).map((w) => ({ desde: w.d1, hasta: w.d2, entradas: r1(w.ent), salidas: r1(w.sal), disponible_min: r1(w.min), dia_min: w.fmin, disponible_cierre: r1(w.fin), no_alcanza_con_descubierto: w.sinDesc })),
        compromisos_proximos_15_dias: F.items.filter((it) => { const f = fechaEf(it); return f <= sumar(hoy(), 15) && COLS[it.col].saldo; }).sort((a, b) => a.monto - b.monto).slice(0, 60)
          .map((it) => ({ fecha: fechaEf(it), tipo: COLS[it.col].n, rubro: it.rubro, proveedor: it.proveedor, nro: it.nro || null, soc: it.soc || null, monto: Math.round(it.monto) })),
        ignorados_o_pagados: (F.ignorados || []).length, meta_baja_descubierto_mensual_M: baja, colchon_M: colchon };
    }
    const A = F.arca;
    if (A) {
      const h = hoy(), venc = (r) => !r.vto || r.vto < h;
      const agr = (xs) => { const g = {}; for (const r of xs) { const k = catImp(r) + ' · ' + r.soc; g[k] = (g[k] || 0) + r.deuda; } return Object.entries(g).map(([k, v]) => ({ grupo: k, monto: Math.round(v) })).sort((a, b) => b.monto - a.monto); };
      out.impuestos = { vencidos: agr(A.rows.filter(venc)), por_vencer: agr(A.rows.filter((r) => !venc(r))),
        cuotas_planes_sin_pago: (A.cuotas || []).filter((x) => (x.vence2 || x.vence) < h && !cuotaPaga(x)).map((x) => ({ soc: x.soc, plan: x.plan, cuota: x.cuota, vence: x.vence, monto: Math.round(x.deuda), estado: x.estado || null })),
        cuotas_proximos_30_dias: (A.cuotas || []).filter((x) => x.vence >= h && x.vence <= sumar(h, 30) && !cuotaPaga(x)).map((x) => ({ soc: x.soc, plan: x.plan, cuota: x.cuota, vence: x.vence, monto: Math.round(x.deuda) })) };
    }
    try { const d1 = lunes(hoy()); const { data } = await sb.rpc('financ_semana', { desde: sumar(d1, -7), hasta: sumar(d1, 13) });
      out.financiacion_cheques = { nota: 'cheques de financiación (NO TILDADOS) que vencen la semana anterior, esta y la próxima; banco_venta = banco donde se vendió', cheques: (data || []).map((x) => ({ cheque: x.cheque, emite: x.soc, a: x.proveedor, monto: Math.round(Number(x.monto)), vence: x.pago, banco_venta: x.banco_venta, debitado: x.debito_fecha })) };
    } catch (e) {}
    return out;
  };
  T.abrirFlujo = abrir; T.pintarManana = pintarManana; T.pintarImpuestos = pintarImpuestos;
})();
