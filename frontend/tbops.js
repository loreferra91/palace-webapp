const base = 'http://127.0.0.1:8000';
const token = sessionStorage.getItem('palace_token');
const message = document.querySelector('#message');
const moduleId = new URLSearchParams(location.search).get('m') || 'cassa';
const importButton = document.querySelector('#importHistory');
if (!token) location.replace('./index.html');

async function request(path, options = {}) {
  const response = await fetch(base + path, {
    ...options,
    headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json', ...(options.headers || {}) },
  });
  const data = await response.json();
  if (!response.ok) throw new Error(typeof data.detail === 'string' ? data.detail : JSON.stringify(data.detail));
  return data;
}

window.tbopsCall = async (method, args) => {
  const data = await request('/tbops/call', { method: 'POST', body: JSON.stringify({ method, args }) });
  return data.result;
};

async function load() {
  try {
    const user = await request('/users/me');
    importButton.hidden = !['admin', 'manager'].includes(user.role);
    const page = await request('/tbops/page/' + encodeURIComponent(moduleId));
    document.querySelector('#modulePage').srcdoc = page.html.replace('<head>', '<head><script src="/tbops-bridge.js"><\/script>');
    message.textContent = 'Moduli locali pronti';
  } catch (error) {
    message.textContent = 'Errore: ' + error.message;
  }
}

importButton.addEventListener('click', async () => {
  if (!confirm('Importare lo storico di Novità? L’operazione è consentita solo se i nuovi moduli sono vuoti.')) return;
  importButton.disabled = true;
  message.textContent = 'Importazione in corso…';
  try {
    const data = await request('/tbops/import-history', { method: 'POST' });
    await load();
    message.textContent = 'Storico importato: ' + Object.values(data.result.imported).reduce((a, b) => a + b, 0) + ' righe.';
  } catch (error) {
    message.textContent = 'Importazione non eseguita: ' + error.message;
  } finally {
    importButton.disabled = false;
  }
});
load();
