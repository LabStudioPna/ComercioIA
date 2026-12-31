/* ==========================================================================
   COMERCIOIA — AGENTE DE SOPORTE 24/7 + INSTALADOR PWA (LABStudio.pna)
   ========================================================================== */
(function () {
  if (window.__labAgent247Loaded) return;
  window.__labAgent247Loaded = true;

  const CFG = {"name": "ComercioIA", "accent": "#0E7C5B", "accent2": "#095740", "wa": "https://wa.me/5493425387578?text=Hola%2C%20necesito%20ayuda%20con%20ComercioIA", "welcome": "¡Hola! Soy el Agente 24/7 de ComercioIA. Preguntame sobre alta de productos, importación de Excel, OCR de facturas, modo offline, instalación como App o planes.", "chips": ["¿Cómo cargo productos o Excel?", "¿Funciona sin internet?", "¿Cómo instalo la App?", "Planes y 5 días gratis"], "fallback": "Podés probar ComercioIA gratis 5 días sin tarjeta entrando a la App, leer el paso a paso en la Guía Completa o escribirnos directo por WhatsApp (+54 9 3425 387578) o a labstudio.pna@gmail.com.", "kb": [{"k": ["producto", "excel", "csv", "stock", "cargar", "agregar", "ocr", "factura"], "a": "En la pestaña Stock & OCR podés agregar tus productos de 3 formas:\n1) Manual 1×1 con '+ Nuevo producto'.\n2) Importando tu Excel/CSV masivo (de 10 a 10.000+ SKUs).\n3) Sacándole foto a la factura del mayorista con OCR IA para sumar stock y detectar aumentos."}, {"k": ["offline", "internet", "senal", "corte", "luz"], "a": "Sí, ComercioIA es 100% offline-first: si se corta internet seguís cobrando en mostrador, aplicando promos, registrando fiados e imprimiendo tickets 80mm sin perder ninguna venta."}, {"k": ["instalar", "app", "pwa", "celular", "android", "iphone"], "a": "Tocá el botón '📲 App' arriba en este chat para instalar ComercioIA directo en tu celular, tablet o PC sin pasar por tiendas."}, {"k": ["precio", "plan", "gratis", "prueba", "pago", "mercado", "cuanto"], "a": "Tenés 5 días gratis sin tarjeta. Luego podés elegir Plan Mensual (USD 20/mes), Pack Trimestral (USD 50 cada 3 meses) o Multi-Sucursal (USD 39/mes), abonables en pesos al dólar oficial por Mercado Pago."}, {"k": ["copiloto", "consulta", "promo", "margen", "whatsapp", "catalogo"], "a": "El Copiloto IA lee tus ventas, stock, costos y fiados en tiempo real para responder consultas. Además el Guardián de Margen arma combos 2×1/3×2 sin que pierdas plata y genera flyers y catálogo para WhatsApp."}, {"k": ["privacidad", "datos", "seguro", "terminos", "mail", "contacto"], "a": "Tus ventas, precios y clientes viven localmente en tu dispositivo (arquitectura offline-first y cero-logs). Podés ver los detalles en Términos o escribirnos a labstudio.pna@gmail.com."}]};
  const isStandalone = window.matchMedia("(display-mode: standalone)").matches || window.navigator.standalone === true;
  const isIOS = (/iPad|iPhone|iPod/.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1)) && !window.MSStream;
  let deferredPrompt = window.__labDeferredPrompt || null;

  // 1. Service Worker (PWA)
  if ("serviceWorker" in navigator && (location.protocol === "https:" || location.hostname === "localhost" || location.hostname === "127.0.0.1")) {
    window.addEventListener("load", () => {
      navigator.serviceWorker.register("./sw.js", { scope: "./" }).catch(() => {});
    });
  }

  
  window.addEventListener("lab-pwa-ready", () => {
    if (window.__labDeferredPrompt) {
      deferredPrompt = window.__labDeferredPrompt;
      document.querySelectorAll("[data-install-pwa], #landingInstallPwaBtn, #installPwaBtn, #appInstallPwaBtn, #campoPwaBtn").forEach((b) => {
        if (b) b.style.display = "inline-flex";
      });
    }
  });
  if (window.__labDeferredPrompt) {
    deferredPrompt = window.__labDeferredPrompt;
  }
  window.addEventListener("beforeinstallprompt", (e) => {
    e.preventDefault();
    deferredPrompt = e;
    window.__labDeferredPrompt = e;
    document.querySelectorAll("[data-install-pwa], #landingInstallPwaBtn, #installPwaBtn, #topInstallPwaBtn").forEach((b) => {
      if (b) b.style.display = "inline-flex";
    });
  });

  window.addEventListener("appinstalled", () => {
    deferredPrompt = null;
    window.__labDeferredPrompt = null;
    document.querySelectorAll("[data-install-pwa], #landingInstallPwaBtn, #installPwaBtn, #topInstallPwaBtn").forEach((b) => {
      if (b) b.style.display = "none";
    });
    const m = document.getElementById("lab-pwa-modal");
    if (m) m.classList.remove("open");
  });

  function openInstallModal() {
    let m = document.getElementById("lab-pwa-modal");
    if (!m) {
      m = document.createElement("div");
      m.id = "lab-pwa-modal";
      m.innerHTML = `<div class="lab-m-card" role="dialog" aria-modal="true" aria-label="Instalar ${CFG.name} como App">
        <div class="lab-m-head">
          <div>
            <span style="display:block;font-size:10.5px;font-weight:800;color:#34D399;letter-spacing:.1em;margin-bottom:3px;">APP INSTALABLE · ANDROID, IPHONE &amp; PC</span>
            <strong style="font-size:16.5px;color:#fff;display:inline-flex;align-items:center;gap:7px;"><svg style="width:17px;height:17px;stroke:#2DD4BF;stroke-width:1.9;fill:none;stroke-linecap:round;stroke-linejoin:round;flex-shrink:0;" viewBox="0 0 24 24"><rect x="5" y="2" width="14" height="20" rx="2.5" fill="#2DD4BF" fill-opacity="0.16"/><path d="M12 7v6m0 0-2.5-2.5M12 13l2.5-2.5"/></svg>Instalá ${CFG.name} en tu pantalla de inicio</strong>
          </div>
          <button type="button" id="labMClose" aria-label="Cerrar">✕</button>
        </div>
        <div id="labMBody" style="font-size:13.5px;line-height:1.55;color:#CBD5E1;"></div>
      </div>`;
      document.body.appendChild(m);
      m.addEventListener("click", (e) => { if (e.target === m || e.target.id === "labMClose") m.classList.remove("open"); });
    }
    const body = document.getElementById("labMBody");
    const stepStyle = "background:rgba(7,12,23,.75);border:1px solid rgba(148,163,184,.16);border-radius:11px;padding:10px 13px;font-size:13px;color:#DCE6F4;line-height:1.5;";
    if (isStandalone) {
      body.innerHTML = `<p style="color:#34D399;font-weight:700;">✓ Ya estás usando ${CFG.name} instalada como App.</p>`;
    } else if (isIOS) {
      body.innerHTML = `<p style="margin:0 0 12px;color:#94A3B8;">En iPhone o iPad (Safari), instalala en 10 segundos sin usar App Store:</p>
        <ol style="list-style:none;display:flex;flex-direction:column;gap:9px;padding:0;margin:0;">
          <li style="${stepStyle}"><strong>1.</strong> Tocá el botón <strong>Compartir</strong> (cuadrado con flecha hacia arriba) abajo en Safari.</li>
          <li style="${stepStyle}"><strong>2.</strong> Deslizá hacia abajo y tocá <strong>"Agregar a inicio"</strong>.</li>
          <li style="${stepStyle}"><strong>3.</strong> Tocá <strong>"Agregar"</strong> arriba a la derecha. Queda el ícono de ${CFG.name} en tu pantalla.</li>
        </ol>`;
    } else {
      body.innerHTML = `<p style="margin:0 0 12px;color:#94A3B8;">En Android (Chrome / Samsung) o PC (Chrome / Edge), instalala en 1 toque sin ocupar espacio:</p>
        <ol style="list-style:none;display:flex;flex-direction:column;gap:9px;padding:0;margin:0;">
          <li style="${stepStyle}"><strong>1.</strong> Tocá el menú <strong>⋮</strong> (arriba a la derecha en Chrome) o el ícono de instalar en la barra de direcciones.</li>
          <li style="${stepStyle}"><strong>2.</strong> Elegí <strong>"Instalar aplicación"</strong> o <strong>"Agregar a la pantalla principal"</strong>.</li>
          <li style="${stepStyle}"><strong>3.</strong> Confirmá <strong>"Instalar"</strong> — se abre en pantalla completa y funciona 100% offline.</li>
        </ol>`;
    }
    m.classList.add("open");
  }

  async function triggerInstall() {
    const promptEvt = deferredPrompt || window.__labDeferredPrompt;
    if (promptEvt) {
      promptEvt.prompt();
      try { await promptEvt.userChoice; } catch (_) {}
      deferredPrompt = null;
      window.__labDeferredPrompt = null;
      return;
    }
    if (typeof navigator.install === "function") {
      try { await navigator.install(); return; } catch (_) {}
    }
    openInstallModal();
  }

  if (isStandalone) {
    document.querySelectorAll("[data-install-pwa], #landingInstallPwaBtn, #installPwaBtn, #topInstallPwaBtn").forEach((b) => {
      b.style.display = "none";
    });
  }

  window.__triggerPwaInstall = triggerInstall;
  document.addEventListener("click", (e) => {
    const btn = e.target.closest("[data-install-pwa], #landingInstallPwaBtn, #installPwaBtn, #topInstallPwaBtn");
    if (btn) {
      e.preventDefault();
      const drawer = document.getElementById("landingMobileDrawer");
      if (drawer && drawer.classList.contains("open")) drawer.classList.remove("open");
      triggerInstall();
    }
  });

  // 2. Smart 24/7 response engine (keyword-scored domain KB + instant fallback)
  function answerLocally(raw) {
    const q = (raw || "").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
    let best = null;
    let bestScore = 0;
    for (const item of CFG.kb) {
      let sc = 0;
      for (const kw of item.k) {
        if (q.includes(kw)) sc += kw.length > 4 ? 3 : 2;
      }
      if (sc > bestScore) { bestScore = sc; best = item; }
    }
    if (best && bestScore >= 2) return best.a;
    return CFG.fallback;
  }

  // 3. Styles
  const style = document.createElement("style");
  style.textContent = `
    #lab-agent-btn{position:fixed;right:18px;bottom:18px;z-index:10050;display:inline-flex;align-items:center;gap:9px;padding:11px 16px;border-radius:999px;cursor:pointer;background:linear-gradient(135deg,${CFG.accent},${CFG.accent2});color:#fff;font-family:Inter,system-ui,sans-serif;font-size:13.5px;font-weight:700;border:1px solid rgba(255,255,255,.24);box-shadow:0 12px 30px rgba(0,0,0,.38);transition:transform .18s ease}
    #lab-agent-btn:hover{transform:translateY(-2px) scale(1.02)}
    #lab-agent-btn .dot{width:8px;height:8px;border-radius:50%;background:#4ADE80;box-shadow:0 0 0 3px rgba(74,222,128,.28)}
    #lab-agent-box{position:fixed;right:18px;bottom:74px;width:min(370px,calc(100vw - 28px));max-height:min(540px,calc(100vh - 104px));display:none;flex-direction:column;background:#0C131F;color:#F1F5F9;border:1px solid rgba(255,255,255,.14);border-radius:18px;box-shadow:0 24px 60px rgba(0,0,0,.55);overflow:hidden;z-index:10051;font-family:Inter,system-ui,sans-serif}
    #lab-agent-box.open{display:flex}
    .lab-a-head{display:flex;align-items:center;justify-content:space-between;gap:8px;padding:13px 15px;background:linear-gradient(135deg,${CFG.accent},${CFG.accent2});color:#fff}
    .lab-a-head strong{font-size:14px;display:inline-flex;align-items:center;gap:6px}
    .lab-a-head small{font-size:11px;opacity:.9;display:block}
    .lab-a-hbtns{display:flex;gap:6px;align-items:center}
    .lab-a-hbtn{background:rgba(0,0,0,.22);border:1px solid rgba(255,255,255,.22);color:#fff;border-radius:8px;padding:5px 8px;font-size:11.5px;font-weight:700;cursor:pointer;display:inline-flex;align-items:center;gap:4px}
    .lab-a-feed{flex:1;overflow-y:auto;padding:14px;display:flex;flex-direction:column;gap:10px;background:#0B111C}
    .lab-msg{max-width:88%;padding:10px 12px;border-radius:12px;font-size:13px;line-height:1.5;white-space:pre-line}
    .lab-msg.bot{align-self:flex-start;background:#162033;border:1px solid rgba(255,255,255,.08);color:#E2E8F0}
    .lab-msg.user{align-self:flex-end;background:${CFG.accent};color:#fff}
    .lab-chips{display:flex;flex-wrap:wrap;gap:6px;padding:0 14px 10px;background:#0B111C}
    .lab-chip{background:#162033;border:1px solid rgba(255,255,255,.14);color:#E2E8F0;border-radius:999px;padding:5px 10px;font-size:11.5px;cursor:pointer;transition:border-color .15s}
    .lab-chip:hover{border-color:${CFG.accent};color:#fff}
    .lab-a-form{display:flex;gap:8px;padding:10px 12px;border-top:1px solid rgba(255,255,255,.1);background:#0F172A}
    .lab-a-form input{flex:1;background:#162033;border:1px solid rgba(255,255,255,.14);color:#F8FAFC;border-radius:10px;padding:9px 11px;font-size:13px;outline:none}
    .lab-a-form input:focus{border-color:${CFG.accent}}
    .lab-a-form button{background:${CFG.accent};color:#fff;border:none;border-radius:10px;padding:0 14px;font-weight:700;font-size:13px;cursor:pointer}
    .lab-a-foot{display:flex;justify-content:space-between;align-items:center;padding:8px 13px;background:#090F1A;border-top:1px solid rgba(255,255,255,.08);font-size:11.5px}
    .lab-a-foot a{color:#94A3B8;text-decoration:none;font-weight:600;display:inline-flex;align-items:center;gap:4px}
    .lab-a-foot a:hover{color:#fff}
    #lab-pwa-modal{position:fixed;inset:0;background:rgba(0,0,0,.65);display:none;place-items:center;z-index:10060;padding:16px}
    #lab-pwa-modal.open{display:grid}
    .lab-m-card{width:min(400px,100%);background:#0F172A;border:1px solid rgba(255,255,255,.16);border-radius:16px;padding:18px;color:#F8FAFC;font-family:Inter,system-ui,sans-serif}
    .lab-m-head{display:flex;justify-content:space-between;align-items:center;margin-bottom:10px}
    .lab-m-head button{background:none;border:none;color:#94A3B8;font-size:18px;cursor:pointer}
    @media(max-width:768px){
      #lab-agent-btn{right:12px;bottom:calc(74px + env(safe-area-inset-bottom));padding:9px 13px;font-size:12.5px}
      #lab-agent-box{right:12px;left:12px;width:auto;bottom:calc(128px + env(safe-area-inset-bottom));max-height:calc(100dvh - 152px)}
    }
  `;
  document.head.appendChild(style);

  // 4. DOM
  const launcher = document.createElement("button");
  launcher.id = "lab-agent-btn";
  launcher.type = "button";
  launcher.setAttribute("aria-expanded", "false");
  launcher.innerHTML = `<svg style="width:16px;height:16px;stroke:#4ADE80;stroke-width:1.9;fill:none;stroke-linecap:round;stroke-linejoin:round;flex-shrink:0;" viewBox="0 0 24 24"><path d="M12 3l1.8 4.8L18.6 9.6l-4.8 1.8L12 16.2l-1.8-4.8L5.4 9.6l4.8-1.8L12 3z" fill="#4ADE80" fill-opacity="0.25"/><path d="M19 15l.9 2.1L22 18l-2.1.9L19 21l-.9-2.1L16 18l2.1-.9L19 15z" fill="#4ADE80" fill-opacity="0.3"/></svg><span>Agente 24/7</span>`;

  const box = document.createElement("div");
  box.id = "lab-agent-box";
  box.setAttribute("role", "dialog");
  box.setAttribute("aria-label", "Agente 24/7 " + CFG.name);
  box.innerHTML = `
    <div class="lab-a-head">
      <div><strong><svg style="width:15px;height:15px;stroke:currentColor;stroke-width:1.9;fill:none;stroke-linecap:round;stroke-linejoin:round;flex-shrink:0;" viewBox="0 0 24 24"><path d="M12 3l1.8 4.8L18.6 9.6l-4.8 1.8L12 16.2l-1.8-4.8L5.4 9.6l4.8-1.8L12 3z" fill="currentColor" fill-opacity="0.24"/><path d="M19 15l.9 2.1L22 18l-2.1.9L19 21l-.9-2.1L16 18l2.1-.9L19 15z" fill="currentColor" fill-opacity="0.28"/></svg>Agente 24/7 · ${CFG.name}</strong><small>● En línea · Respuesta instantánea</small></div>
      <div class="lab-a-hbtns">
        ${!isStandalone ? '<button type="button" class="lab-a-hbtn" id="labAInstall" title="Instalar como App"><svg style="width:13px;height:13px;stroke:currentColor;stroke-width:1.9;fill:none;stroke-linecap:round;stroke-linejoin:round;flex-shrink:0;" viewBox="0 0 24 24"><rect x="5" y="2" width="14" height="20" rx="2.5" fill="currentColor" fill-opacity="0.16"/><path d="M12 7v6m0 0-2.5-2.5M12 13l2.5-2.5"/></svg>App</button>' : ''}
        <button type="button" class="lab-a-hbtn" id="labAClose" aria-label="Cerrar">✕</button>
      </div>
    </div>
    <div class="lab-a-feed" id="labAFeed"></div>
    <div class="lab-chips" id="labAChips"></div>
    <form class="lab-a-form" id="labAForm">
      <input type="text" id="labAInput" placeholder="Escribí tu consulta sobre ${CFG.name}..." autocomplete="off" />
      <button type="submit">Enviar</button>
    </form>
    <div class="lab-a-foot">
      <a href="${CFG.wa}" target="_blank" rel="noopener"><svg style="width:13px;height:13px;stroke:currentColor;stroke-width:1.9;fill:none;stroke-linecap:round;stroke-linejoin:round;flex-shrink:0;" viewBox="0 0 24 24"><path d="M21 11.5a8.38 8.38 0 0 1-.9 3.8 8.5 8.5 0 0 1-7.6 4.7 8.38 8.38 0 0 1-3.8-.9L3 21l1.9-5.7a8.38 8.38 0 0 1-.9-3.8 8.5 8.5 0 0 1 4.7-7.6 8.38 8.38 0 0 1 3.8-.9h.5a8.48 8.48 0 0 1 8 8v.5z" fill="currentColor" fill-opacity="0.18"/></svg>WhatsApp</a>
      <a href="./guia-completa.html"><svg style="width:13px;height:13px;stroke:currentColor;stroke-width:1.9;fill:none;stroke-linecap:round;stroke-linejoin:round;flex-shrink:0;" viewBox="0 0 24 24"><path d="M2 4h7a3 3 0 0 1 3 3v13a2 2 0 0 0-2-2H2z" fill="currentColor" fill-opacity="0.16"/><path d="M22 4h-7a3 3 0 0 0-3 3v13a2 2 0 0 1 2-2h8z" fill="currentColor" fill-opacity="0.1"/></svg>Guía</a>
      <a href="./terminos.html"><svg style="width:13px;height:13px;stroke:currentColor;stroke-width:1.9;fill:none;stroke-linecap:round;stroke-linejoin:round;flex-shrink:0;" viewBox="0 0 24 24"><rect x="4" y="11" width="16" height="10" rx="2" fill="currentColor" fill-opacity="0.18"/><path d="M8 11V7a4 4 0 0 1 8 0v4"/></svg>Términos</a>
    </div>
  `;

  document.body.appendChild(box);
  document.body.appendChild(launcher);

  const feed = document.getElementById("labAFeed");
  const chipsEl = document.getElementById("labAChips");
  const input = document.getElementById("labAInput");

  function addMsg(text, who) {
    const div = document.createElement("div");
    div.className = "lab-msg " + who;
    div.textContent = text;
    feed.appendChild(div);
    feed.scrollTop = feed.scrollHeight;
  }

  addMsg(CFG.welcome, "bot");

  CFG.chips.forEach((c) => {
    const b = document.createElement("button");
    b.type = "button";
    b.className = "lab-chip";
    b.textContent = c;
    b.addEventListener("click", () => handleAsk(c));
    chipsEl.appendChild(b);
  });

  function handleAsk(q) {
    const clean = (q || "").trim();
    if (!clean) return;
    addMsg(clean, "user");
    setTimeout(() => addMsg(answerLocally(clean), "bot"), 180);
  }

  document.getElementById("labAForm").addEventListener("submit", (e) => {
    e.preventDefault();
    const q = input.value;
    input.value = "";
    handleAsk(q);
  });

  function setOpen(open) {
    box.classList.toggle("open", open);
    launcher.setAttribute("aria-expanded", String(open));
    if (open) setTimeout(() => input.focus(), 60);
  }
  launcher.addEventListener("click", () => setOpen(!box.classList.contains("open")));
  document.getElementById("labAClose").addEventListener("click", () => setOpen(false));
  const inst = document.getElementById("labAInstall");
  if (inst) inst.addEventListener("click", triggerInstall);
})();
