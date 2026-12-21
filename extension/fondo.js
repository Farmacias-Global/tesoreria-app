// Lee las tablas de TODOS los marcos de la pestaña del banco (BBVA usa marcos) y abre la app con los datos.
function extraer() {
  const filas = [];
  const txt = (e) => (e.innerText || e.textContent || '').replace(/\s+/g, ' ').trim();
  // tablas HTML
  document.querySelectorAll('table').forEach((t) => {
    t.querySelectorAll('tr').forEach((tr) => { const c = [...tr.children].map(txt); if (c.length >= 2) filas.push(c); });
  });
  // grillas hechas con div (role=row)
  document.querySelectorAll('[role=row]').forEach((r) => {
    if (r.closest('table')) return;
    const c = [...r.querySelectorAll('[role=cell],[role=gridcell],[role=columnheader]')].map(txt);
    if (c.length >= 2) filas.push(c);
  });
  const empresa = (() => {
    const p = [...document.querySelectorAll('p,span,div')].find((x) => /CurrentCompany|empresa-actual|companyName/i.test(x.className) && txt(x));
    return p ? txt(p) : '';
  })();
  return { filas, texto: (document.body ? document.body.innerText : '').slice(0, 20000), empresa, url: location.href };
}

chrome.runtime.onMessage.addListener((m, sender, responder) => {
  if (m.tipo === 'leer') {
    chrome.scripting.executeScript({ target: { tabId: sender.tab.id, allFrames: true }, func: extraer })
      .then((rs) => {
        const out = { filas: [], texto: '', empresa: '', url: sender.tab.url };
        rs.forEach((r) => { if (!r.result) return; out.filas.push(...r.result.filas); out.texto += '\n' + r.result.texto; out.empresa = out.empresa || r.result.empresa; });
        responder(out);
      }).catch((e) => responder({ error: e.message }));
    return true;
  }
  if (m.tipo === 'enviar') {
    chrome.storage.local.set({ envio: m.datos }).then(async () => {
      const url = 'https://farmacias-global.github.io/tesoreria-app/';
      const [t] = await chrome.tabs.query({ url: url + '*' });
      if (t) { await chrome.tabs.update(t.id, { active: true }); await chrome.windows.update(t.windowId, { focused: true }); chrome.tabs.sendMessage(t.id, { tipo: 'hay_envio' }).catch(() => {}); }
      else await chrome.tabs.create({ url });
      responder({ ok: true });
    });
    return true;
  }
});
