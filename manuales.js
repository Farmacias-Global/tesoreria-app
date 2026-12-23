// 21/12 Carla: cuentas sin robot (Comafi FQ, BBVA PB/HS/AP, Santander TF/PB/DB/FQ).
// Saldo a mano, Excel de movimientos semanal, y editar acuerdos de TODAS las cuentas (solo administradores).
(function () {
  const T = window.TES, sb = T.sb;
  const $$ = (n) => Number(n).toLocaleString('es-AR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

  // los botones de administrador se ven solo si es admin
  sb.rpc('es_admin_claves').then(({ data }) => { if (data) document.body.classList.add('esadmin'); });
  const css = document.createElement('style');
  css.textContent = `.soloadm{display:none!important}body.esadmin .soloadm{display:inline-flex!important}
  .manual-tag{font-size:11px;background:#eef3f8;color:#3a5876;border-radius:8px;padding:1px 6px;margin-left:6px}
  button.lnk.acu{font-size:12px;padding:0 3px;margin:0 0 0 3px;border:0;background:none;min-height:0;height:auto;width:auto;line-height:1;vertical-align:baseline;color:var(--mut)}
  body.esadmin button.lnk.acu{display:inline!important}
  html,body{overflow-x:hidden;max-width:100%}
  .dsoc>.det,.cta>.det{min-width:0;overflow-wrap:anywhere}`;
  document.head.appendChild(css);

  // número escrito a la argentina: "1.234.567,89", "-1234,5", "$ 1.000"
  function num(v) {
    if (typeof v === 'number') return v;
    let s = String(v == null ? '' : v).replace(/[$\s]/g, '');
    if (!s) return null;
    let neg = false; if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
    if (s.endsWith('-')) { neg = true; s = s.slice(0, -1); }
    if (s.includes(',')) s = s.replace(/\./g, '').replace(',', '.');
    else if ((s.match(/\./g) || []).length > 1) s = s.replace(/\./g, '');
    const n = Number(s); return isNaN(n) ? null : (neg ? -Math.abs(n) : n);
  }
  function fecha(v) {
    if (v instanceof Date) return v.toISOString().slice(0, 10);
    if (typeof v === 'number' && v > 30000 && v < 80000) { const d = new Date(Date.UTC(1899, 11, 30) + v * 864e5); return d.toISOString().slice(0, 10); }
    const m = String(v || '').trim().match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})/);
    if (m) { const a = m[3].length === 2 ? '20' + m[3] : m[3]; return `${a}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`; }
    const i = String(v || '').match(/^(\d{4})-(\d{2})-(\d{2})/); return i ? i[0] : null;
  }
  const norm = (s) => String(s || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim();

  // lee cualquier extracto: busca la fila de títulos con "fecha" y columnas de concepto / débito / crédito / importe
  function leerExtracto(wb) {
    for (const hn of wb.SheetNames) {
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[hn], { header: 1, raw: true, defval: '' });
      for (let h = 0; h < Math.min(rows.length, 40); h++) {
        const t = rows[h].map(norm);
        const iF = t.findIndex((x) => /^fecha( (de )?(mov|movimiento|operacion|op\.?|valor|contable))?$/.test(x) || x === 'fecha');
        if (iF < 0) continue;
        const busca = (re, no) => t.findIndex((x, i) => i !== iF && re.test(x) && !(no && no.test(x)));
        const iC = busca(/concepto|descripcion|detalle|movimiento|leyenda|operacion/, /fecha|nro|numero/);
        const iD = busca(/^(debito|debitos|debe|egreso|egresos|salida|importe debito|debito \$)/);
        const iH = busca(/^(credito|creditos|haber|ingreso|ingresos|entrada|importe credito|credito \$)/);
        const iI = busca(/^(importe|monto|importe \$|monto \$|importe en pesos)$/);
        const iN = busca(/comprobante|referencia|nro|numero|n°|cheque/, /cuenta/);
        if (iC < 0 || (iI < 0 && iD < 0 && iH < 0)) continue;
        const filas = [], cuenta = {};
        for (let r = h + 1; r < rows.length; r++) {
          const x = rows[r], f = fecha(x[iF]); if (!f) continue;
          let imp = iI >= 0 ? num(x[iI]) : null;
          if (imp == null || (iD >= 0 && iH >= 0)) { const d = num(x[iD]) || 0, c = num(x[iH]) || 0; if (iD >= 0 || iH >= 0) imp = c - Math.abs(d); }
          if (!imp) continue;
          const concepto = String(x[iC] || '').trim(); if (/^saldo/i.test(concepto)) continue;
          const k = f + '|' + imp.toFixed(2); cuenta[k] = (cuenta[k] || 0) + 1;
          filas.push({ fecha: f, concepto, importe: Math.round(imp * 100) / 100, comprobante: iN >= 0 ? String(x[iN] || '').trim() : '', n: cuenta[k] });
        }
        if (filas.length) return { hoja: hn, filas };
      }
    }
    return null;
  }

  async function subirExcel(cid, nombre) {
    const inp = document.createElement('input'); inp.type = 'file'; inp.accept = '.xlsx,.xls,.csv';
    inp.onchange = async () => {
      const f = inp.files[0]; if (!f) return;
      try {
        const wb = XLSX.read(await f.arrayBuffer(), { type: 'array', cellDates: true });
        const r = leerExtracto(wb);
        if (!r) { alert('No encontré los movimientos en el archivo. Necesito una columna Fecha, una de Concepto/Descripción y el importe (o Débito y Crédito). Pasale el archivo a Claude para que lo adapte.'); return; }
        const fs = r.filas.map((x) => x.fecha).sort(), tot = r.filas.reduce((a, x) => a + x.importe, 0);
        if (!confirm(`${nombre}\n${r.filas.length} movimientos del ${fs[0].split('-').reverse().join('/')} al ${fs[fs.length - 1].split('-').reverse().join('/')}\nNeto $ ${$$(tot)}\n\n¿Los cargo? (los repetidos no se duplican)`)) return;
        const { data, error } = await sb.rpc('cargar_movs_manual', { p_cuenta: Number(cid), p_filas: r.filas });
        if (error) throw error;
        alert(`Listo: ${data.nuevos} movimientos nuevos, ${data.repetidos} ya estaban${data.libro_hasta ? ` (o eran anteriores al libro, hasta ${data.libro_hasta.split('-').reverse().join('/')})` : ''}.`);
        T.cargar && T.cargar();
      } catch (e) { alert('No se pudo: ' + (e.message || e)); }
    };
    inp.click();
  }

  async function cargarSaldo(cid, nombre) {
    const hoy = new Date(Date.now() - 3 * 36e5).toISOString().slice(0, 10);
    const s = prompt(`${nombre}\nSaldo de la cuenta (ej: -12.345.678,90):`); if (s == null) return;
    const v = num(s); if (v == null) { alert('Importe inválido'); return; }
    const fe = prompt('¿A qué fecha es ese saldo? (dd/mm/aaaa)\nLos movimientos del Excel posteriores a esa fecha se le suman solos.', hoy.split('-').reverse().join('/')); if (fe == null) return;
    const f = fecha(fe); if (!f) { alert('Fecha inválida'); return; }
    const { error } = await sb.rpc('cargar_saldo_manual', { p_cuenta: Number(cid), p_fecha: f, p_saldo: v });
    if (error) { alert('No se pudo: ' + error.message); return; }
    T.cargar && T.cargar();
  }

  async function editarAcuerdo(banco, soc, actual) {
    const s = prompt(`Acuerdo de ${banco} ${soc}\nActual: $ ${$$(actual)}\nNuevo importe:`, $$(actual)); if (s == null) return;
    const v = num(s); if (v == null || v < 0) { alert('Importe inválido'); return; }
    const { error } = await sb.rpc('guardar_acuerdo', { p_banco: banco, p_sociedad: soc, p_importe: v });
    if (error) { alert('No se pudo: ' + error.message); return; }
    T.cargar && T.cargar();
  }

  // 21/12: lo que manda la extensión "Tesorería Global" desde la página del banco
  window.addEventListener('message', async (e) => {
    if (e.source !== window || !e.data || e.data.origen !== 'tes-ext' || e.data.tipo !== 'importar') return;
    const d = e.data.datos;
    const { data: ses } = await sb.auth.getSession(); if (!ses || !ses.session) return; // se procesa cuando inicies sesión
    if (window.__tesImp === d.cuando) return; window.__tesImp = d.cuando;
    window.postMessage({ origen: 'tes-app', tipo: 'recibido' }, location.origin);
    try {
      const { data: cs } = await sb.from('cuentas').select('id').eq('banco', d.banco).eq('sociedad', d.sociedad).eq('manual', true);
      if (!cs || !cs.length) { alert(`No encuentro la cuenta manual ${d.banco} ${d.sociedad}.`); return; }
      const cid = cs[0].id, fs = d.movs.map((m) => m.fecha).sort();
      const txt = `Desde ${d.banco} — ${d.sociedad}\n` + (d.saldo != null ? `Saldo: $ ${$$(d.saldo)} (a hoy)\n` : '') +
        (d.movs.length ? `${d.movs.length} movimientos del ${fs[0].split('-').reverse().join('/')} al ${fs[fs.length - 1].split('-').reverse().join('/')}\n` : '') + '\n¿Lo cargo?';
      if (!confirm(txt)) return;
      let msg = [];
      if (d.movs.length) { const { data, error } = await sb.rpc('cargar_movs_manual', { p_cuenta: cid, p_filas: d.movs }); if (error) throw error; msg.push(`${data.nuevos} movimientos nuevos (${data.repetidos} ya estaban)`); }
      if (d.saldo != null) { const hoy = new Date(Date.now() - 3 * 36e5).toISOString().slice(0, 10);
        const { error } = await sb.rpc('cargar_saldo_manual', { p_cuenta: cid, p_fecha: hoy, p_saldo: d.saldo }); if (error) throw error; msg.push('saldo actualizado'); }
      T.aviso(`${d.banco} ${d.sociedad}: ${msg.join(', ')}`, true); T.cargar && T.cargar();
    } catch (x) { alert('No se pudo: ' + (x.message || x)); }
  });
  window.postMessage({ origen: 'tes-app', tipo: 'listo' }, location.origin);
  sb.auth.onAuthStateChange((ev) => { if (ev === 'SIGNED_IN') window.postMessage({ origen: 'tes-app', tipo: 'listo' }, location.origin); });

  document.addEventListener('click', (e) => {
    const t = e.target.closest('button'); if (!t) return;
    if (t.dataset.msaldo) { e.stopPropagation(); cargarSaldo(t.dataset.msaldo, t.dataset.nom); }
    else if (t.dataset.mxls) { e.stopPropagation(); subirExcel(t.dataset.mxls, t.dataset.nom); }
    else if (t.dataset.acub) { e.stopPropagation(); editarAcuerdo(t.dataset.acub, t.dataset.acus, Number(t.dataset.acui || 0)); }
  }, true);
})();
