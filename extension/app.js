// En la app de Tesorería: pasa lo que mandó el banco a la página (que ya tiene la sesión iniciada).
async function pasar() {
  const { envio } = await chrome.storage.local.get('envio');
  if (!envio) return;
  window.postMessage({ origen: 'tes-ext', tipo: 'importar', datos: envio }, location.origin);
}
window.addEventListener('message', (e) => {
  if (e.source !== window || !e.data || e.data.origen !== 'tes-app') return;
  if (e.data.tipo === 'listo') pasar();             // la app terminó de cargar y está lista
  if (e.data.tipo === 'recibido') chrome.storage.local.remove('envio');
});
chrome.runtime.onMessage.addListener((m) => { if (m.tipo === 'hay_envio') pasar(); });
pasar();
