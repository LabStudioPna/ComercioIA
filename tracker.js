/* ComercioIA — Tracker de visitas en vivo (privacy-first, sin cookies ni terceros)
   Envía ping GET liviano al Contador de Visitas en Vivo (n8n: /webhook/labstudio-visitas). */
(function () {
  'use strict';
  if (window.__comercioiaTracked) return;
  window.__comercioiaTracked = true;
  window.__comercioiaVersion = '1.3.1';

  const WEBHOOK_URL = 'https://vps-6064485-x.dattaweb.com/webhook/labstudio-visitas';

  const trackView = () => {
    try {
      const params = new URLSearchParams({
        landing: 'ComercioIA',
        pagina: window.location.href
      });
      fetch(`${WEBHOOK_URL}?${params.toString()}`, {
        method: 'GET',
        mode: 'cors',
        keepalive: true
      }).catch(() => {});
    } catch (_) {}
  };

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', trackView, { once: true });
  } else {
    trackView();
  }
})();
