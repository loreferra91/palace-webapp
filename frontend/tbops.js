const base = 'http://127.0.0.1:8000';
const message = document.querySelector('#message');
const moduleId = new URLSearchParams(location.search).get('m') || 'vlt';
const modulePage = document.querySelector('#modulePage');
let moduleResizeObserver;
if (!sessionStorage.getItem('palace_token')) location.replace('./index.html');

async function request(path, options = {}) {
  const token = sessionStorage.getItem('palace_token');
  if (!token) throw new Error('Sessione non attiva. Accedi di nuovo.');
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
  if (method.startsWith('salva')) window.parent.postMessage({ type: 'palace:tbops-updated', module: moduleId }, location.origin);
  return data.result;
};

async function load() {
  try {
    const user = await request('/users/me');
    if (!user?.email) throw new Error('Accesso non disponibile');
    const page = await request('/tbops/page/' + encodeURIComponent(moduleId));
    modulePage.srcdoc = page.html
      .replace('<head>', '<head><meta name="viewport" content="width=device-width, initial-scale=1"><script src="/tbops-bridge.js"><\/script>')
      .replace('</head>', '<link rel="stylesheet" href="./module-theme.css?v=20261205-responsive"></head>');
    message.textContent = '';
  } catch (error) {
    message.textContent = 'Errore: ' + error.message;
  }
}

modulePage.addEventListener('load', () => {
  moduleResizeObserver?.disconnect();
  const content = modulePage.contentDocument;
  if (!content?.body) return;
  let scheduled = false;
  const fitHeight = () => {
    if (scheduled) return;
    scheduled = true;
    requestAnimationFrame(() => {
      scheduled = false;
      const height = Math.ceil(content.body.scrollHeight);
      modulePage.style.height = `${height}px`;
      if (window.frameElement) window.frameElement.style.height = `${height}px`;
    });
  };
  moduleResizeObserver = new ResizeObserver(fitHeight);
  moduleResizeObserver.observe(content.body);
  fitHeight();
});

load();
