const base = 'http://127.0.0.1:8000';
const token = sessionStorage.getItem('palace_token');
const message = document.querySelector('#message');
const moduleId = new URLSearchParams(location.search).get('m') || 'vlt';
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
    if (!user?.email) throw new Error('Accesso non disponibile');
    const page = await request('/tbops/page/' + encodeURIComponent(moduleId));
    document.querySelector('#modulePage').srcdoc = page.html.replace('<head>', '<head><script src="/tbops-bridge.js"><\/script>');
    message.textContent = '';
  } catch (error) {
    message.textContent = 'Errore: ' + error.message;
  }
}

load();
