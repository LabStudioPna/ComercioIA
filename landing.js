/* ==========================================================================
   ComercioIA — Landing Page Interactivity
   Live Mini-POS & Promotions Sandbox · Margin Guardian Slider · USD/ARS Pricing
   ========================================================================== */

(function () {
  'use strict';

  const fmt = window.ComercioPresets.formatARS;
  const PromoEngine = window.ComercioPromoEngine;
  const demoStore = window.ComercioPresets.clonePreset('almacen');

  // Representative USD -> ARS official rate for transparent pricing display
  const OFFICIAL_USD_RATE = 1180;

  let sbCart = [
    { productId: 'p6', name: 'Fernet Clásico 750 ml', price: 13500, cost: 8900, qty: 1 },
    { productId: 'p1', name: 'Gaseosa Cola 2,25 L', price: 4200, cost: 2650, qty: 1 }
  ];
  let sbPay = 'efectivo';

  function initSandbox() {
    const featuredIds = ['p1', 'p6', 'p16', 'p7', 'p11', 'p12'];
    const prodBox = document.getElementById('sbProducts');
    if (!prodBox) return;

    const items = featuredIds.map(id => demoStore.products.find(p => p.id === id)).filter(Boolean);
    const promoBadges = {
      p1: '3x2 / Combo',
      p6: 'Combo Previa',
      p16: 'Combo Previa',
      p7: '2da al 50%',
      p11: 'Almacén',
      p12: 'Almacén'
    };

    prodBox.innerHTML = items.map(p => `
      <button type="button" class="sandbox-btn" data-add-sb="${p.id}">
        <div style="display:flex;justify-content:space-between;align-items:center;gap:6px;">
          <span class="tag ${promoBadges[p.id] === 'Almacén' ? 'tag-neutral' : 'tag-promo'}">${promoBadges[p.id]}</span>
          <span style="font-size:0.75rem;color:var(--text-muted);">+ Sumar</span>
        </div>
        <strong style="font-size:0.9rem;">${p.name}</strong>
        <span class="mono" style="font-weight:800;color:var(--accent-emerald);">${fmt(p.price)}</span>
      </button>
    `).join('');

    prodBox.querySelectorAll('[data-add-sb]').forEach(btn => {
      btn.addEventListener('click', () => addSandboxItem(btn.dataset.addSb));
    });

    document.getElementById('sbClearBtn')?.addEventListener('click', () => {
      sbCart = [];
      renderSandbox();
    });

    document.querySelectorAll('.sb-pay').forEach(btn => {
      btn.addEventListener('click', () => {
        sbPay = btn.dataset.pay;
        document.querySelectorAll('.sb-pay').forEach(b => {
          b.className = b === btn ? 'btn btn-sm btn-ink sb-pay' : 'btn btn-sm btn-secondary sb-pay';
        });
        renderSandbox();
      });
    });

    renderSandbox();
  }

  function addSandboxItem(pid) {
    const prod = demoStore.products.find(p => p.id === pid);
    if (!prod) return;
    const ex = sbCart.find(c => c.productId === pid);
    if (ex) ex.qty += 1;
    else sbCart.push({ productId: prod.id, name: prod.name, price: prod.price, cost: prod.cost, qty: 1 });
    renderSandbox();
  }

  function renderSandbox() {
    const evalRes = PromoEngine.evaluateCart(sbCart, demoStore.products, demoStore.promos, {
      paymentMethod: sbPay
    });

    const listEl = document.getElementById('sbCartList');
    if (!sbCart.length) {
      listEl.innerHTML = `<div style="padding:24px 0;text-align:center;color:var(--text-muted);font-size:0.86rem;">Tocá cualquier producto de la izquierda para probar el cálculo automático.</div>`;
    } else {
      listEl.innerHTML = sbCart.map((item, idx) => `
        <div style="display:flex;justify-content:space-between;align-items:center;font-size:0.85rem;padding:6px 8px;background:var(--bg-canvas);border-radius:8px;">
          <span><strong>${item.qty}×</strong> ${item.name}</span>
          <div style="display:flex;align-items:center;gap:8px;">
            <span class="mono" style="font-weight:700;">${fmt(item.price * item.qty)}</span>
            <button type="button" data-rm-sb="${idx}" style="border:0;background:transparent;color:var(--text-muted);font-weight:700;">×</button>
          </div>
        </div>
      `).join('');

      listEl.querySelectorAll('[data-rm-sb]').forEach(b => {
        b.addEventListener('click', () => {
          sbCart.splice(Number(b.dataset.rmSb), 1);
          renderSandbox();
        });
      });
    }

    const upsellEl = document.getElementById('sbUpsell');
    if (evalRes.upsellHints.length) {
      const h = evalRes.upsellHints[0];
      upsellEl.innerHTML = `
        <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;padding:8px 10px;border-radius:9px;background:var(--accent-promo-soft);color:var(--accent-promo-ink);font-size:0.79rem;font-weight:600;">
          <span>💡 ${h.message}</span>
          <button type="button" id="sbUpsellAdd" style="border:0;background:var(--accent-promo);color:#fff;padding:4px 9px;border-radius:6px;font-weight:700;font-size:0.75rem;flex-shrink:0;">+ Sumar</button>
        </div>
      `;
      document.getElementById('sbUpsellAdd')?.addEventListener('click', () => addSandboxItem(h.productId));
    } else {
      upsellEl.innerHTML = '';
    }

    const promosEl = document.getElementById('sbPromos');
    promosEl.innerHTML = evalRes.appliedPromos.map(p => `
      <div style="display:flex;justify-content:space-between;padding:6px 9px;border-radius:8px;background:var(--accent-emerald-soft);color:var(--accent-emerald-ink);font-size:0.8rem;font-weight:700;margin-bottom:4px;">
        <span>✓ ${p.name}</span>
        <span class="mono">−${fmt(p.amount)}</span>
      </div>
    `).join('');

    document.getElementById('sbSubtotal').textContent = fmt(evalRes.subtotal);
    document.getElementById('sbDiscount').textContent = `−${fmt(evalRes.totalDiscount)}`;
    document.getElementById('sbTotal').textContent = fmt(evalRes.finalTotal);
  }

  /* -------------------- Margin Guardian Live Slider -------------------- */
  function initMarginGuardian() {
    const cIn = document.getElementById('mgCost');
    const pIn = document.getElementById('mgPrice');
    const dIn = document.getElementById('mgDisc');
    if (!cIn) return;

    const update = () => {
      const cost = Number(cIn.value);
      const price = Math.max(cost + 200, Number(pIn.value));
      const disc = Number(dIn.value);
      document.getElementById('mgCostVal').textContent = fmt(cost);
      document.getElementById('mgPriceVal').textContent = fmt(price);
      document.getElementById('mgDiscVal').textContent = `${disc}%`;

      const res = PromoEngine.evaluatePromoMargin({ cost, price, discountPct: disc, feePct: 2.5 });
      const verdict = document.getElementById('mgVerdict');
      verdict.className = `guardian-verdict ${res.status}`;
      verdict.innerHTML = `
        <div style="margin-bottom:4px;">Precio promo: <strong class="mono">${fmt(res.promoPrice)}</strong> · Ganancia neta: <strong class="mono">${fmt(res.netProfit)}</strong> (${res.netMarginPct}%)</div>
        <div>${res.message}</div>
      `;
    };

    [cIn, pIn, dIn].forEach(el => el.addEventListener('input', update));
    update();
  }

  /* -------------------- Pricing USD / ARS Toggle -------------------- */
  function initPricingToggle() {
    const btns = document.querySelectorAll('.currency-btn');
    btns.forEach(btn => {
      btn.addEventListener('click', () => {
        const curr = btn.dataset.curr;
        btns.forEach(b => b.classList.toggle('active', b === btn));

        document.querySelectorAll('[data-usd]').forEach(el => {
          const usd = Number(el.dataset.usd);
          el.textContent = curr === 'ARS' ? fmt(usd * OFFICIAL_USD_RATE) : `USD ${usd}`;
        });
        document.querySelectorAll('[data-usd-monthly]').forEach(el => {
          const usdM = Number(el.dataset.usdMonthly);
          el.textContent = curr === 'ARS' ? `${fmt(usdM * OFFICIAL_USD_RATE)}/mes` : `USD ${usdM.toFixed(2).replace('.', ',')}/mes`;
        });
      });
    });
  }

  /* -------------------- Theme Toggle (Modo Claro <-> Modo Oscuro) -------------------- */
  function initThemeToggle() {
    const THEME_KEY = 'comercioia_theme_v1';
    const root = document.documentElement;
    const btn = document.getElementById('landingThemeToggle');
    const icon = document.getElementById('landingThemeIcon');
    const label = document.getElementById('landingThemeLabel');

    function apply(mode) {
      const dark = mode === 'counter' || mode === 'dark';
      if (dark) {
        root.setAttribute('data-theme', 'counter');
        if (icon) icon.textContent = '☀️';
        if (label) label.textContent = 'Modo Claro';
      } else {
        root.removeAttribute('data-theme');
        if (icon) icon.textContent = '🌙';
        if (label) label.textContent = 'Modo Oscuro';
      }
      try { localStorage.setItem(THEME_KEY, dark ? 'counter' : 'light'); } catch (_) {}
    }

    let initial = 'light';
    try { initial = localStorage.getItem(THEME_KEY) || 'light'; } catch (_) {}
    apply(initial);

    btn?.addEventListener('click', () => {
      const isDark = root.getAttribute('data-theme') === 'counter';
      apply(isDark ? 'light' : 'counter');
    });
  }

  /* -------------------- Dropdown Navigation & Mobile Drawer -------------------- */
  function initNavDropdowns() {
    const drops = document.querySelectorAll('[data-dropdown]');
    function closeAll(except) {
      drops.forEach(d => {
        if (d !== except) {
          d.classList.remove('open');
          d.querySelector('.nav-drop-btn')?.setAttribute('aria-expanded', 'false');
        }
      });
    }
    drops.forEach(drop => {
      const btn = drop.querySelector('.nav-drop-btn');
      btn?.addEventListener('click', (e) => {
        e.stopPropagation();
        const willOpen = !drop.classList.contains('open');
        closeAll(drop);
        drop.classList.toggle('open', willOpen);
        btn.setAttribute('aria-expanded', willOpen ? 'true' : 'false');
      });
      drop.querySelectorAll('a').forEach(a => a.addEventListener('click', () => closeAll(null)));
    });
    document.addEventListener('click', () => closeAll(null));
    document.addEventListener('keydown', (e) => { if (e.key === 'Escape') closeAll(null); });

    const ham = document.getElementById('landingHamburger');
    const drawer = document.getElementById('landingMobileDrawer');
    ham?.addEventListener('click', (e) => {
      e.stopPropagation();
      const open = drawer.classList.toggle('open');
      ham.setAttribute('aria-expanded', open ? 'true' : 'false');
    });
    drawer?.querySelectorAll('a').forEach(a => a.addEventListener('click', () => {
      drawer.classList.remove('open');
      ham?.setAttribute('aria-expanded', 'false');
    }));
  }

  /* -------------------- FAQ Accordion -------------------- */
  function initFaq() {
    document.querySelectorAll('.faq-q').forEach(btn => {
      btn.addEventListener('click', () => {
        const item = btn.closest('.faq-item');
        item.classList.toggle('open');
      });
    });
  }

  document.addEventListener('DOMContentLoaded', () => {
    initThemeToggle();
    initNavDropdowns();
    initSandbox();
    initMarginGuardian();
    initPricingToggle();
    initFaq();
    if ('serviceWorker' in navigator) {
      navigator.serviceWorker.register('sw.js').catch(() => {});
    }
  });
})();
