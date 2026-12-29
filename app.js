/* ==========================================================================
   ComercioIA — Complete 6-Module Offline-First PWA Controller
   ========================================================================== */

(function () {
  'use strict';

  const STORAGE_KEY = 'comercioia_state_v1';
  const THEME_KEY = 'comercioia_theme_v1';

  const fmt = window.ComercioPresets.formatARS;
  const fmtQty = window.ComercioPresets.formatQty;
  const PromoEngine = window.ComercioPromoEngine;
  const AI = window.ComercioAI;
  const Excel = window.ComercioExcel;

  let state = window.ComercioPresets.clonePreset('almacen');
  let skuIndex = new Map();
  let ui = {
    activeTab: 'pos',
    posCategory: 'ALL',
    posQuery: '',
    posLimit: 48,
    stockQuery: '',
    stockPage: 1,
    stockPageSize: 50,
    cart: [],
    paymentMethod: 'efectivo',
    couponCode: '',
    lastOcrResult: null,
    excelDraft: null,
    pendingOrders: [],
    chatHistory: []
  };

  function rebuildIndexes() {
    skuIndex = new Map();
    const catSet = new Set(state.categories || []);
    (state.products || []).forEach(p => {
      if (p.sku) skuIndex.set(String(p.sku).toLowerCase(), p);
      if (p.category) catSet.add(p.category);
    });
    state.categories = Array.from(catSet);
  }

  /* -------------------- Persistence (IndexedDB + localStorage fallback) -------------------- */
  function saveState() {
    rebuildIndexes();
    Excel.dbSaveState(state).catch(() => {});
  }

  function toast(msg) {
    const el = document.getElementById('appToast');
    if (!el) return;
    el.textContent = msg;
    el.classList.add('show');
    clearTimeout(toast._t);
    toast._t = setTimeout(() => el.classList.remove('show'), 2800);
  }

  function escapeHtml(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function openModal(id) {
    document.getElementById(id)?.classList.add('open');
  }

  function closeModal(id) {
    document.getElementById(id)?.classList.remove('open');
  }

  /* -------------------- Initialization -------------------- */
  async function init() {
    // Load persisted state from IndexedDB (supports 10,000+ SKUs offline)
    const saved = await Excel.dbLoadState();
    if (saved) state = saved;

    // Restore Counter Mode theme
    if (localStorage.getItem(THEME_KEY) === 'counter') {
      document.documentElement.setAttribute('data-theme', 'counter');
      document.getElementById('toggleCounterMode').textContent = 'Modo Claro';
    }

    // URL preset param (?rubro=indumentaria)
    const params = new URLSearchParams(window.location.search);
    const reqRubro = params.get('rubro');
    if (reqRubro && window.ComercioPresets.PRESETS[reqRubro] && state.id !== reqRubro) {
      state = window.ComercioPresets.clonePreset(reqRubro);
      saveState();
    }

    rebuildIndexes();

    const presetSelect = document.getElementById('presetSelect');
    if (presetSelect) {
      presetSelect.value = state.id || 'almacen';
      presetSelect.addEventListener('change', (e) => {
        state = window.ComercioPresets.clonePreset(e.target.value);
        ui.cart = [];
        ui.posCategory = 'ALL';
        ui.posLimit = 48;
        ui.stockPage = 1;
        ui.lastOcrResult = null;
        ui.pendingOrders = [];
        ui.chatHistory = [];
        saveState();
        renderAll();
        toast(`Rubro cambiado a ${state.label} (${state.storeName})`);
      });
    }

    // Initial welcome message in Copilot
    ui.chatHistory = [{
      role: 'ai',
      text: `¡Hola! Soy el Copiloto IA de ${state.storeName}. Estoy leyendo tus ventas, stock, costos y fiados en tiempo real. Preguntame lo que necesites o tocá una consulta rápida abajo.`
    }];

    bindGlobalEvents();
    updateOnlineIndicator();
    registerServiceWorker();
    renderAll();

    // Support URL hash tab (#promos, #stock, etc.)
    const hashTab = window.location.hash.replace('#', '');
    if (['pos', 'stock', 'promos', 'caja', 'copilot', 'catalog'].includes(hashTab)) {
      switchTab(hashTab);
    }
  }

  function registerServiceWorker() {
    if ('serviceWorker' in navigator) {
      navigator.serviceWorker.register('sw.js').catch(() => {});
    }
  }

  function updateOnlineIndicator() {
    const el = document.getElementById('onlineStatus');
    if (!el) return;
    if (navigator.onLine) {
      el.textContent = 'Offline-Ready';
      el.classList.remove('offline');
    } else {
      el.textContent = 'Sin conexión (Caja activa)';
      el.classList.add('offline');
    }
  }

  function bindGlobalEvents() {
    window.addEventListener('online', updateOnlineIndicator);
    window.addEventListener('offline', updateOnlineIndicator);

    // Tab Navigation
    document.querySelectorAll('.nav-tab').forEach(btn => {
      btn.addEventListener('click', () => switchTab(btn.dataset.tab));
    });

    // Counter Mode Toggle
    document.getElementById('toggleCounterMode')?.addEventListener('click', () => {
      const isCounter = document.documentElement.getAttribute('data-theme') === 'counter';
      if (isCounter) {
        document.documentElement.removeAttribute('data-theme');
        localStorage.setItem(THEME_KEY, 'light');
        document.getElementById('toggleCounterMode').textContent = 'Modo Mostrador';
      } else {
        document.documentElement.setAttribute('data-theme', 'counter');
        localStorage.setItem(THEME_KEY, 'counter');
        document.getElementById('toggleCounterMode').textContent = 'Modo Claro';
      }
    });

    // Reset Demo
    document.getElementById('resetDemoBtn')?.addEventListener('click', () => {
      state = window.ComercioPresets.clonePreset(state.id || 'almacen');
      ui.cart = [];
      ui.lastOcrResult = null;
      ui.pendingOrders = [];
      saveState();
      renderAll();
      toast('Demo restaurada con datos originales');
    });

    // Modal close buttons & backdrop click
    document.querySelectorAll('[data-close-modal]').forEach(btn => {
      btn.addEventListener('click', () => closeModal(btn.dataset.closeModal));
    });
    document.querySelectorAll('.modal-backdrop').forEach(bg => {
      bg.addEventListener('click', (e) => {
        if (e.target === bg) bg.classList.remove('open');
      });
    });

    // POS Search & Barcode Enter (O(1) SKU lookup for 10,000+ products!)
    const posSearch = document.getElementById('posSearch');
    let posSearchTimer = null;
    posSearch?.addEventListener('input', (e) => {
      ui.posQuery = e.target.value;
      ui.posLimit = 48;
      clearTimeout(posSearchTimer);
      posSearchTimer = setTimeout(() => renderPosProducts(), 80);
    });
    posSearch?.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' && ui.posQuery.trim()) {
        const q = ui.posQuery.trim().toLowerCase();
        const exact = skuIndex.get(q)
          || state.products.find(p => p.name.toLowerCase().includes(q) && !p.paused && p.stock > 0);
        if (exact) {
          handleProductClick(exact.id);
          ui.posQuery = '';
          posSearch.value = '';
          renderPosProducts();
        }
      }
    });

    // Simulated / Camera Barcode Scanner
    document.getElementById('scanCameraBtn')?.addEventListener('click', () => {
      const avail = state.products.filter(p => !p.paused && p.stock > 0 && !p.byWeight);
      if (!avail.length) return;
      const pick = avail[Math.floor(Math.random() * Math.min(avail.length, 40))];
      addToCart(pick.id, 1);
      toast(`Escaneado [${pick.sku}]: ${pick.name}`);
    });

    // Clear Cart
    document.getElementById('clearCartBtn')?.addEventListener('click', () => {
      ui.cart = [];
      ui.couponCode = '';
      document.getElementById('couponInput').value = '';
      renderPosCart();
    });

    // Payment method chips
    document.querySelectorAll('#payMethodChips .pay-chip').forEach(chip => {
      chip.addEventListener('click', () => {
        ui.paymentMethod = chip.dataset.pay;
        document.querySelectorAll('#payMethodChips .pay-chip').forEach(c => c.classList.toggle('active', c === chip));
        renderPosCart();
      });
    });

    // Coupon
    document.getElementById('applyCouponBtn')?.addEventListener('click', () => {
      ui.couponCode = (document.getElementById('couponInput').value || '').trim().toUpperCase();
      renderPosCart();
      toast(ui.couponCode ? `Cupón ${ui.couponCode} evaluado en el ticket` : 'Cupón quitado');
    });

    // Checkout & Quick Fiado
    document.getElementById('checkoutBtn')?.addEventListener('click', () => openCheckoutModal());
    document.getElementById('quickFiadoBtn')?.addEventListener('click', () => {
      ui.paymentMethod = 'fiado';
      document.querySelectorAll('#payMethodChips .pay-chip').forEach(c => c.classList.toggle('active', c.dataset.pay === 'fiado'));
      renderPosCart();
      openCheckoutModal();
    });

    // Keyboard shortcuts (F2 Search, F4 Clear, F8 Fiado, F10 Cobrar)
    document.addEventListener('keydown', (e) => {
      if (ui.activeTab !== 'pos') return;
      if (e.key === 'F2') { e.preventDefault(); posSearch?.focus(); }
      else if (e.key === 'F4') { e.preventDefault(); ui.cart = []; renderPosCart(); toast('Ticket limpiado'); }
      else if (e.key === 'F8') { e.preventDefault(); document.getElementById('quickFiadoBtn')?.click(); }
      else if (e.key === 'F10') { e.preventDefault(); openCheckoutModal(); }
    });

    // Stock tab actions (Excel + OCR + CRUD)
    let stockSearchTimer = null;
    document.getElementById('stockFilterInput')?.addEventListener('input', (e) => {
      ui.stockQuery = e.target.value;
      ui.stockPage = 1;
      clearTimeout(stockSearchTimer);
      stockSearchTimer = setTimeout(() => renderStockTab(), 100);
    });
    document.getElementById('openExcelImportBtn')?.addEventListener('click', () => openExcelImportModal());
    document.getElementById('openExcelImportBtn2')?.addEventListener('click', () => openExcelImportModal());
    document.getElementById('downloadTemplateBtn')?.addEventListener('click', () => {
      const ext = Excel.downloadTemplate();
      toast(`Plantilla .${ext} descargada — pegá tus productos y subila`);
    });
    document.getElementById('exportExcelBtn')?.addEventListener('click', () => {
      const ext = Excel.exportInventoryExcel(state.products, state.storeName);
      toast(`Inventario completo (${state.products.length} SKUs) exportado a .${ext}`);
    });
    document.getElementById('load1500DemoBtn')?.addEventListener('click', () => load1500DemoCatalog());
    document.getElementById('demoOcrBtn')?.addEventListener('click', () => runInvoiceOcr(null));
    document.getElementById('invoiceFileInput')?.addEventListener('change', (e) => {
      const f = e.target.files?.[0];
      if (f) runInvoiceOcr(f);
      e.target.value = '';
    });
    document.getElementById('openNewProdBtn')?.addEventListener('click', () => openProductFormModal(null));
    document.getElementById('openBulkPriceBtn')?.addEventListener('click', () => openBulkPriceModal());
    document.getElementById('whatsappOrderBtn')?.addEventListener('click', () => {
      const text = AI.buildSupplierOrderText(state);
      const supplier = state.suppliers?.[0];
      const url = `https://wa.me/${supplier?.phone || state.phone}?text=${encodeURIComponent(text)}`;
      window.open(url, '_blank', 'noopener');
      toast('Pedido de reposición listo para enviar por WhatsApp');
    });

    // Promo form bindings + live Margin Guardian
    ['promoType', 'promoCategory', 'promoPercent', 'promoBuyQty', 'promoPayQty', 'promoPaymentMethod'].forEach(id => {
      document.getElementById(id)?.addEventListener('input', updatePromoFormFields);
      document.getElementById(id)?.addEventListener('change', updatePromoFormFields);
    });
    document.getElementById('newPromoForm')?.addEventListener('submit', handleCreatePromo);

    // Caja tab actions
    document.getElementById('runBlindCountBtn')?.addEventListener('click', runBlindCashCount);
    document.getElementById('openExpenseBtn')?.addEventListener('click', openExpenseModal);
    document.getElementById('openNewCustomerBtn')?.addEventListener('click', openCustomerModal);
    document.getElementById('exportCsvBtn')?.addEventListener('click', exportSalesCsv);

    // Copilot chat
    document.getElementById('copilotForm')?.addEventListener('submit', async (e) => {
      e.preventDefault();
      const inp = document.getElementById('copilotInput');
      const q = inp.value.trim();
      if (!q) return;
      inp.value = '';
      await sendCopilotMessage(q);
    });
    document.querySelectorAll('.quick-prompt-btn').forEach(btn => {
      btn.addEventListener('click', () => sendCopilotMessage(btn.dataset.q));
    });

    // Catalog & Club actions
    document.getElementById('simulateOrderBtn')?.addEventListener('click', simulateIncomingWhatsAppOrder);
    document.getElementById('copyCatalogLinkBtn')?.addEventListener('click', () => {
      const slug = state.storeName.toLowerCase().replace(/[^a-z0-9]+/g, '-');
      const link = `${window.location.origin}${window.location.pathname.replace('app.html', '')}app.html?rubro=${state.id}#catalog`;
      navigator.clipboard?.writeText(link).catch(() => {});
      toast(`Link del catálogo copiado (comercioia.ar/${slug})`);
    });

    // Flyer Studio download & copy
    document.getElementById('downloadFlyerBtn')?.addEventListener('click', () => {
      const canvas = document.getElementById('promoFlyerCanvas');
      const a = document.createElement('a');
      a.download = `promo-${state.id}-${Date.now()}.png`;
      a.href = canvas.toDataURL('image/png');
      a.click();
      toast('Flyer PNG descargado listo para compartir');
    });
    document.getElementById('copyFlyerTextBtn')?.addEventListener('click', () => {
      const txt = document.getElementById('flyerCopyText').value;
      navigator.clipboard?.writeText(txt).catch(() => {});
      toast('Texto promocional copiado al portapapeles');
    });
  }

  function switchTab(tabId) {
    ui.activeTab = tabId;
    document.querySelectorAll('.nav-tab').forEach(btn => {
      const active = btn.dataset.tab === tabId;
      btn.classList.toggle('active', active);
      btn.setAttribute('aria-selected', String(active));
    });
    document.querySelectorAll('.view-panel').forEach(panel => {
      panel.classList.toggle('active', panel.id === `view-${tabId}`);
    });
    renderAll();
  }

  function renderAll() {
    updateNavBadges();
    renderPosCategories();
    renderPosProducts();
    renderPosCart();
    renderStockTab();
    renderPromosTab();
    renderCajaTab();
    renderCopilotTab();
    renderCatalogTab();
  }

  function updateNavBadges() {
    const lowCount = state.products.filter(p => !p.paused && p.stock <= p.minStock).length;
    const stockBadge = document.getElementById('stockAlertBadge');
    if (stockBadge) {
      stockBadge.style.display = lowCount > 0 ? 'inline-block' : 'none';
      stockBadge.textContent = String(lowCount);
    }
    const activePromos = state.promos.filter(p => p.active).length;
    const promoBadge = document.getElementById('promoCountBadge');
    if (promoBadge) promoBadge.textContent = String(activePromos);
  }

  /* ========================================================================
     MODULE 1: MOSTRADOR (POS)
     ======================================================================== */
  function renderPosCategories() {
    const container = document.getElementById('posCategoryPills');
    if (!container) return;
    const counts = { ALL: state.products.length };
    state.products.forEach(p => { counts[p.category] = (counts[p.category] || 0) + 1; });
    const cats = ['ALL', ...state.categories.filter(c => counts[c] > 0)];
    container.innerHTML = cats.map(c => `
      <button type="button" class="cat-pill ${ui.posCategory === c ? 'active' : ''}" data-cat="${escapeHtml(c)}">
        ${c === 'ALL' ? `Todos (${counts.ALL})` : `${escapeHtml(c)} (${counts[c]})`}
      </button>
    `).join('');
    container.querySelectorAll('.cat-pill').forEach(btn => {
      btn.addEventListener('click', () => {
        ui.posCategory = btn.dataset.cat;
        ui.posLimit = 48;
        renderPosCategories();
        renderPosProducts();
      });
    });
  }

  function getPromoTagForProduct(prod) {
    const active = state.promos.filter(p => PromoEngine.isPromoActiveNow(p));
    for (const pr of active) {
      if (Array.isArray(pr.productIds) && pr.productIds.includes(prod.id)) {
        if (pr.type === 'combo') return 'COMBO';
        if (pr.type === 'nxm') return `${pr.buyQty}x${pr.payQty}`;
        if (pr.type === 'second_pct') return `2da -${pr.percent}%`;
        if (pr.type === 'category_pct') return `-${pr.percent}%`;
        if (pr.type === 'volume_pct') return `VOL -${pr.percent}%`;
      }
      if (pr.category && pr.category === prod.category) {
        if (pr.type === 'second_pct') return `2da -${pr.percent}%`;
        if (pr.type === 'category_pct') return `-${pr.percent}%`;
        if (pr.type === 'volume_pct') return `VOL -${pr.percent}%`;
      }
    }
    return null;
  }

  function renderPosProducts() {
    const grid = document.getElementById('posProductGrid');
    const pager = document.getElementById('posGridPager');
    if (!grid) return;
    const q = ui.posQuery.trim().toLowerCase();
    const list = state.products.filter(p => {
      const catOk = ui.posCategory === 'ALL' || p.category === ui.posCategory;
      const qOk = !q || p.name.toLowerCase().includes(q) || p.sku.toLowerCase().includes(q) || p.category.toLowerCase().includes(q);
      return catOk && qOk;
    });

    if (!list.length) {
      grid.innerHTML = `<div class="panel-card" style="grid-column:1/-1;text-align:center;color:var(--text-muted);">No se encontraron productos para "${escapeHtml(ui.posQuery)}".</div>`;
      if (pager) pager.innerHTML = '';
      return;
    }

    const visible = list.slice(0, ui.posLimit);
    grid.innerHTML = visible.map(p => {
      const promoTag = getPromoTagForProduct(p);
      const isOut = !p.isService && p.stock <= 0;
      const isLow = !p.isService && p.stock <= p.minStock;
      return `
        <button type="button" class="prod-tile ${isOut ? 'out-stock' : ''} ${p.paused ? 'paused' : ''}" data-prod-id="${p.id}">
          <div>
            <div class="prod-tile-top">
              <span class="prod-cat">${escapeHtml(p.category)}</span>
              ${p.paused
                ? '<span class="tag tag-neutral">Pausado</span>'
                : promoTag
                ? `<span class="tag tag-promo">${escapeHtml(promoTag)}</span>`
                : p.isService
                ? '<span class="tag tag-emerald">Servicio</span>'
                : p.byWeight
                ? '<span class="tag tag-neutral">Balanza</span>'
                : ''}
            </div>
            <div class="prod-name">${escapeHtml(p.name)}</div>
          </div>
          <div class="prod-tile-foot">
            <span class="prod-price">${fmt(p.price)}${p.byWeight ? '<small style="font-size:0.7rem;font-weight:600;">/kg</small>' : ''}</span>
            <span class="prod-stock-label ${isLow ? 'low' : ''}">${p.isService ? 'Turno / Salón' : isOut ? 'Sin stock' : fmtQty(p.stock, p.byWeight)}</span>
          </div>
        </button>
      `;
    }).join('');

    grid.querySelectorAll('.prod-tile').forEach(btn => {
      btn.addEventListener('click', () => handleProductClick(btn.dataset.prodId));
    });

    if (pager) {
      if (list.length > visible.length) {
        pager.style.display = 'flex';
        pager.innerHTML = `
          <span>Mostrando <strong class="mono">${visible.length}</strong> de <strong class="mono">${list.length.toLocaleString('es-AR')}</strong> productos · Tip: usá el buscador o lector de barras (F2) para ir directo</span>
          <div style="display:flex;gap:8px;">
            <button type="button" id="posLoadMoreBtn" class="btn btn-secondary btn-sm">Mostrar 48 más</button>
            <button type="button" id="posLoad200Btn" class="btn btn-ghost btn-sm">+200</button>
          </div>
        `;
        document.getElementById('posLoadMoreBtn')?.addEventListener('click', () => {
          ui.posLimit += 48;
          renderPosProducts();
        });
        document.getElementById('posLoad200Btn')?.addEventListener('click', () => {
          ui.posLimit += 200;
          renderPosProducts();
        });
      } else {
        pager.style.display = list.length > 24 ? 'flex' : 'none';
        pager.innerHTML = list.length > 24 ? `<span>Mostrando los ${list.length.toLocaleString('es-AR')} productos de esta vista.</span>` : '';
      }
    }
  }

  function handleProductClick(productId) {
    const prod = state.products.find(p => p.id === productId);
    if (!prod) return;
    if (prod.paused) {
      toast(`${prod.name} está pausado en esta sucursal`);
      return;
    }
    if (prod.stock <= 0) {
      toast(`Sin stock disponible de ${prod.name}`);
      return;
    }

    // Weight product modal (balanza)
    if (prod.byWeight) {
      document.getElementById('itemOptionTitle').textContent = `Balanza: ${prod.name}`;
      document.getElementById('itemOptionBody').innerHTML = `
        <p style="margin:0 0 10px;font-size:0.86rem;color:var(--text-secondary);">Precio por kilo: <strong class="mono">${fmt(prod.price)}</strong></p>
        <div class="bills-grid">
          <button type="button" class="bill-btn" data-kg="0.250">250 g</button>
          <button type="button" class="bill-btn" data-kg="0.350">350 g</button>
          <button type="button" class="bill-btn" data-kg="0.500">500 g</button>
          <button type="button" class="bill-btn" data-kg="0.750">750 g</button>
          <button type="button" class="bill-btn" data-kg="1.000">1 kg</button>
          <button type="button" class="bill-btn" data-kg="1.500">1,5 kg</button>
        </div>
        <div style="display:flex;gap:8px;margin-top:10px;">
          <input id="customWeightKg" type="number" step="0.05" min="0.05" value="0.400" class="input mono" placeholder="Kg exactos (ej. 0.420)" />
          <button type="button" id="confirmWeightBtn" class="btn btn-primary">Agregar</button>
        </div>
      `;
      openModal('itemOptionModal');
      document.querySelectorAll('#itemOptionBody [data-kg]').forEach(b => {
        b.addEventListener('click', () => {
          addToCart(prod.id, Number(b.dataset.kg));
          closeModal('itemOptionModal');
        });
      });
      document.getElementById('confirmWeightBtn')?.addEventListener('click', () => {
        const kg = Number(document.getElementById('customWeightKg').value);
        if (kg > 0) {
          addToCart(prod.id, kg);
          closeModal('itemOptionModal');
        }
      });
      return;
    }

    // Variant selector (indumentaria)
    if (Array.isArray(prod.variants) && prod.variants.length > 0) {
      document.getElementById('itemOptionTitle').textContent = `Talle / Variante: ${prod.name}`;
      document.getElementById('itemOptionBody').innerHTML = `
        <div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;">
          ${prod.variants.map(v => `<button type="button" class="btn btn-secondary" data-var="${escapeHtml(v)}">${escapeHtml(v)}</button>`).join('')}
        </div>
      `;
      openModal('itemOptionModal');
      document.querySelectorAll('#itemOptionBody [data-var]').forEach(b => {
        b.addEventListener('click', () => {
          addToCart(prod.id, 1, b.dataset.var);
          closeModal('itemOptionModal');
        });
      });
      return;
    }

    addToCart(prod.id, 1);
  }

  function addToCart(productId, qty, variantLabel) {
    const prod = state.products.find(p => p.id === productId);
    if (!prod) return;
    const existing = ui.cart.find(c => c.productId === productId && (c.variant || '') === (variantLabel || ''));
    const currentQty = existing ? existing.qty : 0;
    if (currentQty + qty > prod.stock) {
      toast(`Stock máximo alcanzado (${fmtQty(prod.stock, prod.byWeight)})`);
      return;
    }
    if (existing) {
      existing.qty = Number((existing.qty + qty).toFixed(3));
    } else {
      ui.cart.push({
        productId: prod.id,
        name: prod.name,
        variant: variantLabel || '',
        price: prod.price,
        cost: prod.cost,
        byWeight: prod.byWeight,
        qty: Number(qty.toFixed(3))
      });
    }
    renderPosCart();
  }

  function renderPosCart() {
    const listEl = document.getElementById('cartItemsList');
    const storeEl = document.getElementById('ticketStoreName');
    const countEl = document.getElementById('ticketItemCount');
    if (storeEl) storeEl.textContent = state.storeName;

    const evalRes = PromoEngine.evaluateCart(ui.cart, state.products, state.promos, {
      paymentMethod: ui.paymentMethod,
      couponCode: ui.couponCode
    });

    if (countEl) {
      countEl.textContent = `${ui.cart.length} línea(s) · F4 limpiar · F10 cobrar`;
    }

    if (!ui.cart.length) {
      listEl.innerHTML = `<div class="ticket-empty">Tocá un producto o escaneá un código de barras para empezar una venta.<br><br>Las promociones (2x1, 3x2, combos, efectivo) se calculan solas.</div>`;
    } else {
      listEl.innerHTML = ui.cart.map((item, idx) => `
        <div class="cart-row">
          <div>
            <div class="cart-row-name">${escapeHtml(item.name)}${item.variant ? ` <span class="tag tag-neutral">${escapeHtml(item.variant)}</span>` : ''}</div>
            <div class="cart-row-sub mono">${fmt(item.price)}${item.byWeight ? '/kg' : ' c/u'}</div>
          </div>
          <div class="qty-stepper">
            <button type="button" data-dec="${idx}" aria-label="Restar">−</button>
            <span>${item.byWeight ? item.qty.toFixed(2) : item.qty}</span>
            <button type="button" data-inc="${idx}" aria-label="Sumar">+</button>
          </div>
          <div class="cart-line-total">${fmt(item.price * item.qty)}</div>
        </div>
      `).join('');

      listEl.querySelectorAll('[data-dec]').forEach(b => {
        b.addEventListener('click', () => {
          const i = Number(b.dataset.dec);
          const step = ui.cart[i].byWeight ? 0.25 : 1;
          ui.cart[i].qty = Number((ui.cart[i].qty - step).toFixed(3));
          if (ui.cart[i].qty <= 0) ui.cart.splice(i, 1);
          renderPosCart();
        });
      });
      listEl.querySelectorAll('[data-inc]').forEach(b => {
        b.addEventListener('click', () => {
          const i = Number(b.dataset.inc);
          const item = ui.cart[i];
          const prod = state.products.find(p => p.id === item.productId);
          const step = item.byWeight ? 0.25 : 1;
          if (prod && item.qty + step <= prod.stock) {
            item.qty = Number((item.qty + step).toFixed(3));
            renderPosCart();
          } else {
            toast('Sin más stock disponible');
          }
        });
      });
    }

    // Upsell Copilot Hints
    const upsellEl = document.getElementById('upsellStack');
    upsellEl.innerHTML = evalRes.upsellHints.map(h => `
      <div class="upsell-pill">
        <span>💡 ${escapeHtml(h.message)}</span>
        <button type="button" data-upsell-prod="${h.productId}" data-upsell-qty="${h.addQty}">+ Sumar</button>
      </div>
    `).join('');
    upsellEl.querySelectorAll('[data-upsell-prod]').forEach(b => {
      b.addEventListener('click', () => {
        addToCart(b.dataset.upsellProd, Number(b.dataset.upsellQty) || 1);
        toast('¡Promoción activada en el ticket!');
      });
    });

    // Applied Promos
    const appliedEl = document.getElementById('appliedPromosBox');
    if (evalRes.appliedPromos.length) {
      appliedEl.style.display = 'flex';
      appliedEl.innerHTML = evalRes.appliedPromos.map(p => `
        <div class="applied-promo-row">
          <span>✓ ${escapeHtml(p.name)} <small>(${escapeHtml(p.badge)})</small></span>
          <span class="mono">−${fmt(p.amount)}</span>
        </div>
      `).join('');
    } else {
      appliedEl.style.display = 'none';
    }

    // Totals
    document.getElementById('sumSubtotal').textContent = fmt(evalRes.subtotal);
    const discRow = document.getElementById('sumDiscountRow');
    if (evalRes.totalDiscount > 0) {
      discRow.style.display = 'flex';
      document.getElementById('sumDiscount').textContent = `−${fmt(evalRes.totalDiscount)}`;
    } else {
      discRow.style.display = 'none';
    }
    document.getElementById('sumTotal').textContent = fmt(evalRes.finalTotal);
    document.getElementById('sumProfit').textContent = fmt(evalRes.netProfit);
    document.getElementById('sumMargin').textContent = `${evalRes.netMarginPct}%`;
  }

  function openCheckoutModal() {
    if (!ui.cart.length) {
      toast('Agregá al menos un producto al ticket');
      return;
    }
    const evalRes = PromoEngine.evaluateCart(ui.cart, state.products, state.promos, {
      paymentMethod: ui.paymentMethod,
      couponCode: ui.couponCode
    });

    const total = evalRes.finalTotal;
    const body = document.getElementById('checkoutModalBody');
    const payLabels = {
      efectivo: 'Efectivo',
      qr_mp: 'QR Mercado Pago',
      transferencia: 'Transferencia Bancaria',
      tarjeta: 'Tarjeta Débito / Crédito',
      fiado: 'Cuenta Corriente (Fiado)'
    };

    let extraHtml = '';
    if (ui.paymentMethod === 'efectivo') {
      extraHtml = `
        <div style="margin:14px 0;">
          <label style="font-size:0.8rem;font-weight:700;color:var(--text-secondary);">¿Con cuánto paga el cliente?</label>
          <div class="bills-grid">
            <button type="button" class="bill-btn" data-bill="${total}">Justo</button>
            <button type="button" class="bill-btn" data-bill="2000">$2.000</button>
            <button type="button" class="bill-btn" data-bill="5000">$5.000</button>
            <button type="button" class="bill-btn" data-bill="10000">$10.000</button>
            <button type="button" class="bill-btn" data-bill="20000">$20.000</button>
            <button type="button" class="bill-btn" data-bill="${Math.ceil(total / 10000) * 10000}">${fmt(Math.ceil(total / 10000) * 10000)}</button>
          </div>
          <div class="form-grid" style="align-items:center;">
            <div class="form-field">
              <label for="cashReceivedInput">Recibido ($)</label>
              <input id="cashReceivedInput" type="number" class="input mono" value="${total}" />
            </div>
            <div class="panel-card" style="padding:10px 14px;background:var(--accent-emerald-soft);border:0;">
              <div style="font-size:0.74rem;font-weight:700;color:var(--accent-emerald-ink);">VUELTO A ENTREGAR</div>
              <div id="cashChangeDisplay" class="mono" style="font-size:1.35rem;font-weight:800;color:var(--accent-emerald-ink);">$0</div>
            </div>
          </div>
        </div>
      `;
    } else if (ui.paymentMethod === 'qr_mp') {
      extraHtml = `
        <div class="panel-card" style="margin:14px 0;text-align:center;background:var(--bg-canvas);">
          <span class="tag tag-emerald">QR Mercado Pago · Monto enviado automáticamente</span>
          <div style="width:130px;height:130px;margin:12px auto;background:#fff;padding:10px;border-radius:12px;border:1px solid var(--border-default);display:grid;grid-template-columns:repeat(5,1fr);gap:4px;">
            ${Array.from({ length: 25 }).map((_, i) => `<div style="background:${[0,1,2,4,5,7,10,12,14,15,17,18,20,22,23,24].includes(i) ? '#111D18' : '#F6F4EF'};border-radius:2px;"></div>`).join('')}
          </div>
          <div style="font-size:0.84rem;color:var(--text-secondary);">Importe en QR: <strong class="mono">${fmt(total)}</strong> · Esperando acreditación instantánea</div>
        </div>
      `;
    } else if (ui.paymentMethod === 'fiado') {
      extraHtml = `
        <div class="form-field" style="margin:14px 0;">
          <label for="fiadoCustomerSelect">Seleccioná el cliente de Cuenta Corriente</label>
          <select id="fiadoCustomerSelect" class="select">
            ${state.customers.map(c => `<option value="${c.id}">${escapeHtml(c.name)} (Saldo: ${fmt(c.balance)} / Límite: ${fmt(c.creditLimit)})</option>`).join('')}
          </select>
        </div>
      `;
    }

    body.innerHTML = `
      <div class="panel-card" style="background:var(--bg-canvas);display:flex;justify-content:space-between;align-items:center;">
        <div>
          <div style="font-size:0.78rem;color:var(--text-muted);font-weight:700;">MEDIO: ${escapeHtml(payLabels[ui.paymentMethod])}</div>
          <div style="font-size:0.84rem;color:var(--text-secondary);">${evalRes.appliedPromos.length ? `${evalRes.appliedPromos.length} promo(s) aplicadas · Ahorro ${fmt(evalRes.totalDiscount)}` : 'Venta precio de lista'}</div>
        </div>
        <div class="mono" style="font-size:1.7rem;font-weight:800;color:var(--accent-emerald);">${fmt(total)}</div>
      </div>

      ${extraHtml}

      <div class="form-field" style="margin-bottom:14px;">
        <label for="checkoutClientDni">Club de puntos / Cliente (opcional para sumar puntos)</label>
        <select id="checkoutClientDni" class="select">
          <option value="">Consumidor Final (sin acumular puntos)</option>
          ${state.customers.map(c => `<option value="${c.id}">${escapeHtml(c.name)} · DNI ${escapeHtml(c.dni)} (${c.points} pts)</option>`).join('')}
        </select>
      </div>

      <div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;">
        <button type="button" id="confirmSalePrintBtn" class="btn btn-secondary">Confirmar e imprimir 80mm</button>
        <button type="button" id="confirmSaleBtn" class="btn btn-primary btn-lg">Confirmar venta</button>
      </div>
    `;

    openModal('checkoutModal');

    if (ui.paymentMethod === 'efectivo') {
      const recInput = document.getElementById('cashReceivedInput');
      const changeEl = document.getElementById('cashChangeDisplay');
      const updateChange = () => {
        const diff = (Number(recInput.value) || 0) - total;
        changeEl.textContent = diff >= 0 ? fmt(diff) : `Faltan ${fmt(Math.abs(diff))}`;
      };
      recInput?.addEventListener('input', updateChange);
      document.querySelectorAll('#checkoutModalBody [data-bill]').forEach(b => {
        b.addEventListener('click', () => {
          recInput.value = b.dataset.bill;
          updateChange();
        });
      });
    }

    const finalize = (shouldPrint) => {
      const custId = ui.paymentMethod === 'fiado'
        ? document.getElementById('fiadoCustomerSelect')?.value
        : document.getElementById('checkoutClientDni')?.value || null;

      // Validate credit limit for fiado
      if (ui.paymentMethod === 'fiado' && custId) {
        const cust = state.customers.find(c => c.id === custId);
        if (cust && cust.balance + total > cust.creditLimit) {
          toast(`Atención: ${cust.name} supera su límite de crédito (${fmt(cust.creditLimit)})`);
        }
      }

      const sale = {
        id: 'V-' + (1050 + state.sales.length),
        timestamp: new Date().toISOString(),
        items: ui.cart.map(c => ({ ...c })),
        subtotal: evalRes.subtotal,
        discount: evalRes.totalDiscount,
        total: evalRes.finalTotal,
        costTotal: evalRes.costTotal,
        paymentMethod: ui.paymentMethod,
        promosApplied: evalRes.appliedPromos.map(p => p.name),
        customerId: custId
      };

      // Deduct stock
      ui.cart.forEach(item => {
        const prod = state.products.find(p => p.id === item.productId);
        if (prod) {
          prod.stock = Math.max(0, Number((prod.stock - item.qty).toFixed(3)));
          prod.lastSoldDaysAgo = 0;
        }
      });

      // Update promo redemptions
      evalRes.appliedPromos.forEach(ap => {
        const pr = state.promos.find(p => p.id === ap.id);
        if (pr) pr.redemptions = (pr.redemptions || 0) + 1;
      });

      // Update customer fiado & points
      if (custId) {
        const cust = state.customers.find(c => c.id === custId);
        if (cust) {
          cust.points = (cust.points || 0) + Math.max(5, Math.floor(total / 250));
          cust.lastPurchaseDaysAgo = 0;
          if (ui.paymentMethod === 'fiado') {
            cust.balance = Math.round((cust.balance || 0) + total);
            cust.movements = cust.movements || [];
            cust.movements.unshift({
              date: sale.timestamp,
              desc: `Ticket ${sale.id} (${sale.items.length} ítems)`,
              amount: total,
              type: 'charge'
            });
          }
        }
      }

      state.sales.unshift(sale);
      ui.cart = [];
      ui.couponCode = '';
      document.getElementById('couponInput').value = '';
      saveState();
      closeModal('checkoutModal');
      renderAll();

      if (shouldPrint) {
        printThermalTicket(sale);
      } else {
        showPostSaleOptions(sale);
      }
    };

    document.getElementById('confirmSaleBtn')?.addEventListener('click', () => finalize(false));
    document.getElementById('confirmSalePrintBtn')?.addEventListener('click', () => finalize(true));
  }

  function showPostSaleOptions(sale) {
    const waText = buildSaleWhatsAppReceipt(sale);
    const cust = state.customers.find(c => c.id === sale.customerId);
    const waUrl = `https://wa.me/${cust?.phone || ''}?text=${encodeURIComponent(waText)}`;

    document.getElementById('checkoutModalTitle').textContent = `¡Venta ${sale.id} registrada!`;
    document.getElementById('checkoutModalBody').innerHTML = `
      <div class="panel-card" style="background:var(--accent-emerald-soft);border:0;text-align:center;margin-bottom:14px;">
        <div style="font-size:0.84rem;font-weight:700;color:var(--accent-emerald-ink);">COBRO CONFIRMADO · STOCK DESCONTADO</div>
        <div class="mono" style="font-size:2rem;font-weight:800;color:var(--accent-emerald-ink);margin:4px 0;">${fmt(sale.total)}</div>
        ${sale.discount > 0 ? `<div style="font-size:0.82rem;color:var(--accent-emerald-ink);">Ahorro aplicado al cliente: ${fmt(sale.discount)}</div>` : ''}
      </div>
      <div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;margin-bottom:10px;">
        <a href="${waUrl}" target="_blank" rel="noopener" class="btn btn-primary">Enviar comprobante WhatsApp</a>
        <button type="button" id="postPrintBtn" class="btn btn-secondary">Imprimir ticket 80mm</button>
      </div>
      <button type="button" id="postNewSaleBtn" class="btn btn-ink" style="width:100%;">Nueva venta rápida</button>
    `;
    openModal('checkoutModal');
    document.getElementById('postPrintBtn')?.addEventListener('click', () => printThermalTicket(sale));
    document.getElementById('postNewSaleBtn')?.addEventListener('click', () => {
      closeModal('checkoutModal');
      document.getElementById('posSearch')?.focus();
    });
  }

  function buildSaleWhatsAppReceipt(sale) {
    const lines = sale.items.map(i => `• ${i.qty}x ${i.name} — ${fmt(i.price * i.qty)}`).join('\n');
    return `🧾 *Comprobante ${sale.id} — ${state.storeName}*\n${new Date(sale.timestamp).toLocaleString('es-AR')}\n\n${lines}\n\nSubtotal: ${fmt(sale.subtotal)}${sale.discount > 0 ? `\nPromociones: −${fmt(sale.discount)}` : ''}\n*TOTAL: ${fmt(sale.total)}*\n\n${state.ticketFooter}`;
  }

  function printThermalTicket(sale) {
    const area = document.getElementById('printTicketArea');
    area.innerHTML = `
      <div style="text-align:center;border-bottom:1px dashed #000;padding-bottom:6px;margin-bottom:6px;">
        <strong>${escapeHtml(state.storeName)}</strong><br/>
        CUIT: ${escapeHtml(state.cuit)} · ${escapeHtml(state.city)}<br/>
        Ticket ${escapeHtml(sale.id)} · ${new Date(sale.timestamp).toLocaleString('es-AR')}
      </div>
      ${sale.items.map(i => `
        <div style="display:flex;justify-content:space-between;margin-bottom:3px;">
          <span>${i.qty}x ${escapeHtml(i.name)}</span>
          <span>${fmt(i.price * i.qty)}</span>
        </div>
      `).join('')}
      <div style="border-top:1px dashed #000;margin-top:6px;padding-top:6px;">
        <div style="display:flex;justify-content:space-between;"><span>Subtotal</span><span>${fmt(sale.subtotal)}</span></div>
        ${sale.discount > 0 ? `<div style="display:flex;justify-content:space-between;"><span>Descuentos</span><span>-${fmt(sale.discount)}</span></div>` : ''}
        <div style="display:flex;justify-content:space-between;font-weight:bold;font-size:13px;margin-top:4px;"><span>TOTAL</span><span>${fmt(sale.total)}</span></div>
      </div>
      <div style="text-align:center;margin-top:10px;font-size:10px;">${escapeHtml(state.ticketFooter)}<br/>ComercioIA POS</div>
    `;
    window.print();
  }

  /* ========================================================================
     MODULE 2: STOCK & FACTURAS OCR IA
     ======================================================================== */
  async function runInvoiceOcr(file) {
    const box = document.getElementById('ocrResultContainer');
    box.innerHTML = `<div class="ocr-result-box">⏳ Analizando comprobante con OCR IA, cruzando SKU y detectando variaciones de costo...</div>`;
    const result = await AI.analyzeSupplierInvoice(file, state.products);
    ui.lastOcrResult = result;
    renderOcrResult();
  }

  function renderOcrResult() {
    const box = document.getElementById('ocrResultContainer');
    if (!box) return;
    const res = ui.lastOcrResult;
    if (!res) {
      box.innerHTML = '';
      return;
    }

    box.innerHTML = `
      <div class="ocr-result-box">
        <div style="display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:10px;">
          <div>
            <strong>${escapeHtml(res.supplier)}</strong> · <span class="mono">${escapeHtml(res.invoiceNumber)}</span>
            <span class="tag tag-emerald" style="margin-left:6px;">Precisión ${res.confidence}%</span>
            ${res.hikedCount > 0 ? `<span class="tag tag-danger" style="margin-left:6px;">⚠ ${res.hikedCount} aumento(s) detectado(s) (hasta +${res.maxHike}%)</span>` : ''}
          </div>
          <div style="display:flex;gap:8px;">
            <button type="button" id="discardOcrBtn" class="btn btn-ghost btn-sm">Descartar</button>
            <button type="button" id="applyOcrBtn" class="btn btn-primary btn-sm">Aplicar stock y nuevos precios (${fmt(res.totalInvoice)})</button>
          </div>
        </div>
        <div class="table-wrap">
          <table class="data-table">
            <thead>
              <tr>
                <th>Producto</th>
                <th>Ingresa</th>
                <th>Costo Anterior</th>
                <th>Nuevo Costo</th>
                <th>Variación</th>
                <th>Precio Sugerido (conserva margen)</th>
              </tr>
            </thead>
            <tbody>
              ${res.lines.map(l => `
                <tr>
                  <td><strong>${escapeHtml(l.name)}</strong></td>
                  <td class="mono">+${l.qty}</td>
                  <td class="mono">${fmt(l.oldCost)}</td>
                  <td class="mono"><strong>${fmt(l.newCost)}</strong></td>
                  <td>
                    ${l.diffPct >= 12
                      ? `<span class="tag tag-danger">↑ +${l.diffPct}% suba fuerte</span>`
                      : l.diffPct > 0
                      ? `<span class="tag tag-amber">↑ +${l.diffPct}%</span>`
                      : `<span class="tag tag-emerald">Sin cambio</span>`}
                  </td>
                  <td class="mono"><strong>${fmt(l.suggestedPrice)}</strong> <small style="color:var(--text-muted);">(antes ${fmt(l.oldPrice)})</small></td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      </div>
    `;

    document.getElementById('discardOcrBtn')?.addEventListener('click', () => {
      ui.lastOcrResult = null;
      renderOcrResult();
    });
    document.getElementById('applyOcrBtn')?.addEventListener('click', () => {
      res.lines.forEach(l => {
        const prod = state.products.find(p => p.id === l.productId);
        if (prod) {
          prod.stock = Number((prod.stock + l.qty).toFixed(3));
          prod.cost = l.newCost;
          prod.price = l.suggestedPrice;
        }
      });
      ui.lastOcrResult = null;
      saveState();
      renderAll();
      toast('¡Stock sumado y precios actualizados protegiendo tu margen!');
    });
  }

  function renderStockTab() {
    renderOcrResult();
    const tbody = document.getElementById('stockTableBody');
    const summaryEl = document.getElementById('stockSummaryTags');
    const pagerEl = document.getElementById('stockTablePager');
    if (!tbody) return;

    const totalCapital = state.products.reduce((s, p) => s + p.stock * p.cost, 0);
    const lowCount = state.products.filter(p => p.stock <= p.minStock).length;
    if (summaryEl) {
      summaryEl.innerHTML = `
        <span class="tag tag-neutral">${state.products.length.toLocaleString('es-AR')} SKUs</span>
        <span class="tag tag-emerald">Capital en stock: ${fmt(totalCapital)}</span>
        ${lowCount > 0 ? `<span class="tag tag-danger">${lowCount.toLocaleString('es-AR')} bajo mínimo</span>` : ''}
      `;
    }

    const q = ui.stockQuery.trim().toLowerCase();
    const list = state.products.filter(p =>
      !q || p.name.toLowerCase().includes(q) || p.sku.toLowerCase().includes(q) || p.category.toLowerCase().includes(q) || (p.supplier || '').toLowerCase().includes(q)
    );

    const totalPages = Math.max(1, Math.ceil(list.length / ui.stockPageSize));
    if (ui.stockPage > totalPages) ui.stockPage = totalPages;
    const startIdx = (ui.stockPage - 1) * ui.stockPageSize;
    const pageSlice = list.slice(startIdx, startIdx + ui.stockPageSize);

    const today = new Date();
    tbody.innerHTML = pageSlice.map(p => {
      const marginPct = p.price > 0 ? ((p.price - p.cost) / p.price) * 100 : 0;
      const daysCover = p.dailyAvg > 0 ? Math.floor(p.stock / p.dailyAvg) : 30;
      const expDays = p.expiry ? Math.ceil((new Date(p.expiry) - today) / 86400000) : null;
      return `
        <tr style="${p.paused ? 'opacity:0.55;' : ''}">
          <td>
            <strong>${escapeHtml(p.name)}</strong>
            <div class="mono" style="font-size:0.74rem;color:var(--text-muted);">${escapeHtml(p.sku)} · ${escapeHtml(p.supplier || 'Sin prov.')}</div>
          </td>
          <td><span class="tag tag-neutral">${escapeHtml(p.category)}</span></td>
          <td class="mono">${fmt(p.cost)}</td>
          <td class="mono"><strong>${fmt(p.price)}</strong></td>
          <td><span class="tag ${marginPct < 20 ? 'tag-danger' : marginPct < 30 ? 'tag-amber' : 'tag-emerald'}">${marginPct.toFixed(1)}%</span></td>
          <td>
            <div class="mono"><strong>${fmtQty(p.stock, p.byWeight)}</strong></div>
            <div style="font-size:0.74rem;color:${p.stock <= p.minStock ? 'var(--accent-danger)' : 'var(--text-muted)'};">
              ${p.stock <= p.minStock ? `Crítico (~${Math.max(1, daysCover)}d)` : `~${daysCover} días`}
            </div>
          </td>
          <td>
            ${expDays !== null
              ? `<span class="tag ${expDays <= 10 ? 'tag-danger' : expDays <= 20 ? 'tag-amber' : 'tag-neutral'}">${p.expiry} (${expDays}d)</span>`
              : '<span style="color:var(--text-muted);">—</span>'}
          </td>
          <td>
            <div style="display:flex;gap:5px;">
              <button type="button" class="btn btn-secondary btn-sm" data-edit-prod="${p.id}">Editar</button>
              <button type="button" class="btn btn-ghost btn-sm" data-pause-prod="${p.id}">${p.paused ? 'Activar' : 'Pausar'}</button>
            </div>
          </td>
        </tr>
      `;
    }).join('');

    if (pagerEl) {
      const fromN = list.length ? startIdx + 1 : 0;
      const toN = Math.min(list.length, startIdx + pageSlice.length);
      pagerEl.innerHTML = `
        <span>Mostrando <strong class="mono">${fromN}–${toN}</strong> de <strong class="mono">${list.length.toLocaleString('es-AR')}</strong> productos</span>
        <div style="display:flex;align-items:center;gap:8px;">
          <button type="button" id="stockPrevBtn" class="btn btn-secondary btn-sm" ${ui.stockPage <= 1 ? 'disabled' : ''}>← Anterior</button>
          <span class="mono" style="font-weight:700;">Pág. ${ui.stockPage} / ${totalPages}</span>
          <button type="button" id="stockNextBtn" class="btn btn-secondary btn-sm" ${ui.stockPage >= totalPages ? 'disabled' : ''}>Siguiente →</button>
        </div>
      `;
      document.getElementById('stockPrevBtn')?.addEventListener('click', () => {
        if (ui.stockPage > 1) { ui.stockPage--; renderStockTab(); }
      });
      document.getElementById('stockNextBtn')?.addEventListener('click', () => {
        if (ui.stockPage < totalPages) { ui.stockPage++; renderStockTab(); }
      });
    }

    tbody.querySelectorAll('[data-edit-prod]').forEach(b => {
      b.addEventListener('click', () => openProductFormModal(b.dataset.editProd));
    });
    tbody.querySelectorAll('[data-pause-prod]').forEach(b => {
      b.addEventListener('click', () => {
        const p = state.products.find(x => x.id === b.dataset.pauseProd);
        if (p) {
          p.paused = !p.paused;
          saveState();
          renderAll();
          toast(p.paused ? `${p.name} pausado en caja` : `${p.name} reactivado en caja`);
        }
      });
    });
  }

  /* -------------------- Excel / CSV Bulk Importer (1,000 - 10,000+ SKUs) -------------------- */
  function openExcelImportModal() {
    ui.excelDraft = null;
    renderExcelModalBody();
    openModal('excelModal');
  }

  function renderExcelModalBody() {
    const body = document.getElementById('excelModalBody');
    if (!body) return;

    if (!ui.excelDraft) {
      body.innerHTML = `
        <div id="excelDropArea" class="excel-dropzone">
          <div style="font-size:1.05rem;font-weight:800;margin-bottom:6px;">Arrastrá tu archivo Excel (.xlsx, .xls) o CSV aquí</div>
          <p style="margin:0 0 14px;font-size:0.86rem;color:var(--text-secondary);">
            Soporta miles de productos (1.000, 5.000, 10.000+ SKUs). Detectamos automáticamente tus columnas (SKU, Nombre, Rubro, Costo, Precio, Stock, Proveedor, Peso, Variantes) y se refleja en Mostrador con la misma estética.
          </p>
          <div style="display:flex;gap:10px;justify-content:center;flex-wrap:wrap;">
            <label class="btn btn-primary" style="cursor:pointer;">
              Elegir archivo Excel / CSV
              <input id="excelFileInput" type="file" accept=".xlsx,.xls,.csv,.tsv,.ods" style="display:none;" />
            </label>
            <button type="button" id="modalDownloadTplBtn" class="btn btn-secondary">Descargar plantilla .xlsx</button>
          </div>
        </div>
        <div class="panel-card" style="margin-top:14px;display:flex;justify-content:space-between;align-items:center;gap:12px;flex-wrap:wrap;background:var(--bg-canvas);">
          <div>
            <strong>¿Querés ver cómo rinde con miles de productos ahora mismo?</strong>
            <div style="font-size:0.82rem;color:var(--text-secondary);">Generamos un catálogo masivo de 1.500 productos en 10 rubros para que pruebes la velocidad y estética.</div>
          </div>
          <button type="button" id="modalLoad1500Btn" class="btn btn-ink btn-sm">Cargar 1.500 productos de prueba</button>
        </div>
      `;

      const handleFile = async (file) => {
        if (!file) return;
        try {
          body.innerHTML = `<div class="panel-card" style="text-align:center;padding:30px;">⏳ Leyendo <strong>${escapeHtml(file.name)}</strong> y detectando columnas...</div>`;
          const parsed = await Excel.parseSpreadsheetFile(file);
          if (!parsed.rows.length) {
            toast('El archivo no tiene filas de productos válidas');
            ui.excelDraft = null;
            renderExcelModalBody();
            return;
          }
          ui.excelDraft = parsed;
          renderExcelModalBody();
        } catch (err) {
          toast(err.message || 'Error al leer el archivo');
          ui.excelDraft = null;
          renderExcelModalBody();
        }
      };

      document.getElementById('excelFileInput')?.addEventListener('change', (e) => handleFile(e.target.files?.[0]));
      document.getElementById('modalDownloadTplBtn')?.addEventListener('click', () => {
        const ext = Excel.downloadTemplate();
        toast(`Plantilla .${ext} descargada`);
      });
      document.getElementById('modalLoad1500Btn')?.addEventListener('click', () => {
        closeModal('excelModal');
        load1500DemoCatalog();
      });

      const drop = document.getElementById('excelDropArea');
      drop?.addEventListener('dragover', (e) => { e.preventDefault(); drop.classList.add('dragover'); });
      drop?.addEventListener('dragleave', () => drop.classList.remove('dragover'));
      drop?.addEventListener('drop', (e) => {
        e.preventDefault();
        drop.classList.remove('dragover');
        handleFile(e.dataTransfer?.files?.[0]);
      });
      return;
    }

    // Step 2: Column mapping + preview
    const d = ui.excelDraft;
    const fields = [
      { key: 'name', label: 'Nombre / Descripción *' },
      { key: 'sku', label: 'Código / SKU' },
      { key: 'category', label: 'Categoría / Rubro' },
      { key: 'cost', label: 'Costo ($)' },
      { key: 'price', label: 'Precio Venta ($)' },
      { key: 'stock', label: 'Stock actual' },
      { key: 'supplier', label: 'Proveedor' },
      { key: 'byWeight', label: 'Por peso (SI/NO)' },
      { key: 'variants', label: 'Variantes (S|M|L)' }
    ];

    const optsHtml = (selected) => `<option value="">— No usar —</option>` +
      d.headers.map(h => `<option value="${escapeHtml(h)}" ${h === selected ? 'selected' : ''}>${escapeHtml(h)}</option>`).join('');

    const previewRows = d.rows.slice(0, 5);
    body.innerHTML = `
      <div style="display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:10px;">
        <div>
          <span class="tag tag-emerald">${d.rows.length.toLocaleString('es-AR')} filas detectadas</span>
          <strong style="margin-left:6px;">${escapeHtml(d.fileName)}</strong>
        </div>
        <button type="button" id="excelPickOtherBtn" class="btn btn-ghost btn-sm">Cambiar archivo</button>
      </div>

      <div style="font-size:0.8rem;font-weight:700;color:var(--text-secondary);">Confirmá el mapeo de columnas (auto-detectado):</div>
      <div class="mapping-grid">
        ${fields.map(f => `
          <div class="form-field">
            <label>${f.label}</label>
            <select class="select" data-map-field="${f.key}">${optsHtml(d.mapping[f.key])}</select>
          </div>
        `).join('')}
      </div>

      <div class="form-grid" style="margin:12px 0;padding:12px;border-radius:12px;background:var(--bg-canvas);">
        <div class="form-field">
          <label for="excelImportMode">Modo de carga</label>
          <select id="excelImportMode" class="select">
            <option value="merge">Sumar nuevos y actualizar existentes por SKU</option>
            <option value="replace">Reemplazar todo el catálogo actual</option>
          </select>
        </div>
        <div class="form-field">
          <label for="excelDefaultMargin">Margen si falta Precio Venta (%)</label>
          <input id="excelDefaultMargin" type="number" value="45" min="5" max="300" class="input mono" />
        </div>
      </div>

      <div style="font-size:0.78rem;font-weight:700;color:var(--text-muted);margin-bottom:6px;">Vista previa (primeras 5 filas):</div>
      <div class="table-wrap" style="max-height:175px;border:1px solid var(--border-subtle);border-radius:10px;margin-bottom:14px;">
        <table class="data-table">
          <thead><tr>${d.headers.slice(0, 6).map(h => `<th>${escapeHtml(h)}</th>`).join('')}</tr></thead>
          <tbody>
            ${previewRows.map(r => `<tr>${d.headers.slice(0, 6).map(h => `<td>${escapeHtml(r[h])}</td>`).join('')}</tr>`).join('')}
          </tbody>
        </table>
      </div>

      <button type="button" id="confirmExcelImportBtn" class="btn btn-primary btn-lg" style="width:100%;">
        Importar ${d.rows.length.toLocaleString('es-AR')} productos a ComercioIA
      </button>
    `;

    document.getElementById('excelPickOtherBtn')?.addEventListener('click', () => {
      ui.excelDraft = null;
      renderExcelModalBody();
    });
    body.querySelectorAll('[data-map-field]').forEach(sel => {
      sel.addEventListener('change', () => {
        d.mapping[sel.dataset.mapField] = sel.value;
      });
    });
    document.getElementById('confirmExcelImportBtn')?.addEventListener('click', () => {
      const mode = document.getElementById('excelImportMode').value;
      const defaultMarginPct = Number(document.getElementById('excelDefaultMargin').value) || 45;
      if (!d.mapping.name) {
        toast('Seleccioná cuál columna contiene el Nombre / Descripción del producto');
        return;
      }
      const { products: imported, skipped } = Excel.buildProductsFromRows(d.rows, d.mapping, { defaultMarginPct });
      if (!imported.length) {
        toast('No se pudieron leer productos válidos. Revisá la columna Nombre.');
        return;
      }
      mergeOrReplaceCatalog(imported, mode);
      closeModal('excelModal');
      ui.excelDraft = null;
      toast(`¡Listo! ${imported.length.toLocaleString('es-AR')} productos cargados${skipped ? ` (${skipped} filas vacías omitidas)` : ''}.`);
    });
  }

  function mergeOrReplaceCatalog(imported, mode) {
    if (mode === 'replace') {
      state.products = imported;
      state.categories = Array.from(new Set(imported.map(p => p.category)));
    } else {
      const bySku = new Map(state.products.map(p => [String(p.sku).toLowerCase(), p]));
      const toAdd = [];
      imported.forEach(item => {
        const key = String(item.sku).toLowerCase();
        const existing = bySku.get(key);
        if (existing) {
          existing.name = item.name;
          existing.category = item.category;
          existing.cost = item.cost;
          existing.price = item.price;
          existing.stock = item.stock;
          existing.supplier = item.supplier;
        } else {
          toAdd.push(item);
          bySku.set(key, item);
        }
      });
      state.products = [...toAdd, ...state.products];
    }
    ui.posCategory = 'ALL';
    ui.posLimit = 48;
    ui.stockPage = 1;
    saveState();
    renderAll();
  }

  function load1500DemoCatalog() {
    const t0 = performance.now();
    const bulk = Excel.generateLargeCatalog(1500);
    mergeOrReplaceCatalog(bulk, 'merge');
    const ms = Math.round(performance.now() - t0);
    switchTab('pos');
    toast(`¡1.500 productos agregados en ${ms} ms! Total: ${state.products.length.toLocaleString('es-AR')} SKUs listos en Mostrador.`);
  }

  function openProductFormModal(prodId) {
    const prod = prodId ? state.products.find(p => p.id === prodId) : null;
    document.getElementById('formModalTitle').textContent = prod ? 'Editar producto' : 'Nuevo producto';
    document.getElementById('formModalBody').innerHTML = `
      <form id="prodEditForm" class="form-grid">
        <div class="form-field full">
          <label>Nombre del producto</label>
          <input name="name" class="input" required value="${escapeHtml(prod?.name || '')}" placeholder="Ej. Aceite de Oliva Extra Virgen 500 ml" />
        </div>
        <div class="form-field">
          <label>Código de barras / SKU</label>
          <input name="sku" class="input mono" required value="${escapeHtml(prod?.sku || ('779' + Math.floor(1000000000 + Math.random() * 8999999999)))}" />
        </div>
        <div class="form-field">
          <label>Categoría</label>
          <select name="category" class="select">
            ${state.categories.map(c => `<option value="${escapeHtml(c)}" ${prod?.category === c ? 'selected' : ''}>${escapeHtml(c)}</option>`).join('')}
          </select>
        </div>
        <div class="form-field">
          <label>Costo ($ ARS)</label>
          <input name="cost" type="number" class="input mono" required value="${prod?.cost ?? 2000}" />
        </div>
        <div class="form-field">
          <label>Precio de venta ($ ARS)</label>
          <input name="price" type="number" class="input mono" required value="${prod?.price ?? 3200}" />
        </div>
        <div class="form-field">
          <label>Stock actual</label>
          <input name="stock" type="number" step="0.01" class="input mono" required value="${prod?.stock ?? 15}" />
        </div>
        <div class="form-field">
          <label>Stock mínimo alerta</label>
          <input name="minStock" type="number" class="input mono" required value="${prod?.minStock ?? 5}" />
        </div>
        <div class="form-field">
          <label>Proveedor</label>
          <input name="supplier" class="input" value="${escapeHtml(prod?.supplier || state.suppliers[0]?.name || '')}" />
        </div>
        <div class="form-field">
          <label>Fecha vencimiento (opcional)</label>
          <input name="expiry" type="date" class="input" value="${prod?.expiry || ''}" />
        </div>
        <div class="form-field full">
          <label style="display:flex;align-items:center;gap:8px;cursor:pointer;">
            <input name="byWeight" type="checkbox" ${prod?.byWeight ? 'checked' : ''} />
            Se vende por peso / balanza (kg)
          </label>
        </div>
        <div class="form-field full">
          <button type="submit" class="btn btn-primary" style="width:100%;">Guardar producto</button>
        </div>
      </form>
    `;
    openModal('formModal');

    document.getElementById('prodEditForm')?.addEventListener('submit', (e) => {
      e.preventDefault();
      const fd = new FormData(e.target);
      const data = {
        name: fd.get('name').trim(),
        sku: fd.get('sku').trim(),
        category: fd.get('category'),
        cost: Number(fd.get('cost')) || 0,
        price: Number(fd.get('price')) || 0,
        stock: Number(fd.get('stock')) || 0,
        minStock: Number(fd.get('minStock')) || 5,
        supplier: fd.get('supplier').trim(),
        expiry: fd.get('expiry') || null,
        byWeight: fd.get('byWeight') === 'on'
      };
      if (prod) {
        Object.assign(prod, data);
      } else {
        state.products.unshift({ id: 'p-' + Date.now(), dailyAvg: 1.5, lastSoldDaysAgo: 0, paused: false, ...data });
      }
      saveState();
      closeModal('formModal');
      renderAll();
      toast(prod ? 'Producto actualizado' : 'Producto agregado al inventario');
    });
  }

  function openBulkPriceModal() {
    document.getElementById('formModalTitle').textContent = 'Actualización masiva de precios (Inflación / Lista)';
    document.getElementById('formModalBody').innerHTML = `
      <form id="bulkPriceForm" class="form-grid">
        <div class="form-field">
          <label>Aplicar a categoría</label>
          <select name="category" class="select">
            <option value="ALL">Todo el catálogo</option>
            ${state.categories.map(c => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join('')}
          </select>
        </div>
        <div class="form-field">
          <label>Aumento / Ajuste (%)</label>
          <input name="pct" type="number" step="0.5" value="8" class="input mono" required />
        </div>
        <div class="form-field full">
          <p style="margin:0;font-size:0.83rem;color:var(--text-secondary);">Se redondea automáticamente a múltiplos de $50 para facilitar el vuelto en mostrador.</p>
        </div>
        <div class="form-field full">
          <button type="submit" class="btn btn-primary" style="width:100%;">Aplicar actualización ahora</button>
        </div>
      </form>
    `;
    openModal('formModal');

    document.getElementById('bulkPriceForm')?.addEventListener('submit', (e) => {
      e.preventDefault();
      const fd = new FormData(e.target);
      const cat = fd.get('category');
      const pct = Number(fd.get('pct')) || 0;
      let count = 0;
      state.products.forEach(p => {
        if (cat === 'ALL' || p.category === cat) {
          p.price = Math.round((p.price * (1 + pct / 100)) / 50) * 50;
          count++;
        }
      });
      saveState();
      closeModal('formModal');
      renderAll();
      toast(`Actualizados ${count} productos (${pct >= 0 ? '+' : ''}${pct}%)`);
    });
  }

  /* ========================================================================
     MODULE 3: MOTOR DE PROMOCIONES IA & GUARDIÁN DE MARGEN
     ======================================================================== */
  function renderPromosTab() {
    // Category select inside promo form
    const catSel = document.getElementById('promoCategory');
    if (catSel && catSel.options.length !== state.categories.length + 1) {
      catSel.innerHTML = `<option value="ALL">Todo el local</option>` +
        state.categories.map(c => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join('');
    }
    updatePromoFormFields();

    // 1. AI Promo Radar
    const radarEl = document.getElementById('aiPromoRadar');
    const suggestions = PromoEngine.generateAIPromoSuggestions(state.products, state.promos, state.sales);
    if (!suggestions.length) {
      radarEl.innerHTML = `<div class="panel-card" style="grid-column:1/-1;color:var(--text-secondary);">✓ Todas las oportunidades detectadas por la IA ya están activas en mostrador.</div>`;
    } else {
      radarEl.innerHTML = suggestions.map((s, idx) => `
        <div class="radar-card">
          <div>
            <span class="tag tag-${s.tone}">${escapeHtml(s.tag)}</span>
            <h3>${escapeHtml(s.title)}</h3>
            <p>${escapeHtml(s.reason)}</p>
          </div>
          <div style="display:flex;align-items:center;justify-content:space-between;gap:8px;padding-top:8px;border-top:1px solid var(--border-subtle);">
            <span style="font-size:0.78rem;font-weight:700;color:var(--accent-emerald);">${escapeHtml(s.impact)}</span>
            <button type="button" class="btn btn-primary btn-sm" data-activate-ai="${idx}">Activar en 1 clic</button>
          </div>
        </div>
      `).join('');

      radarEl.querySelectorAll('[data-activate-ai]').forEach(btn => {
        btn.addEventListener('click', () => {
          const s = suggestions[Number(btn.dataset.activateAi)];
          if (s) {
            state.promos.unshift({ ...s.promoDraft, id: 'pr-ai-' + Date.now() });
            saveState();
            renderAll();
            toast(`¡Promo IA "${s.promoDraft.name}" activada en mostrador!`);
          }
        });
      });
    }

    // 2. Active Promos List
    const listEl = document.getElementById('activePromosList');
    listEl.innerHTML = state.promos.map(pr => {
      const typeLabels = {
        combo: `Combo ${fmt(pr.comboPrice)}`,
        nxm: `${pr.buyQty}x${pr.payQty}`,
        second_pct: `2da al -${pr.percent}%`,
        volume_pct: `Volumen -${pr.percent}%`,
        category_pct: `-${pr.percent}% directo`,
        payment_pct: `Pago ${pr.paymentMethod} -${pr.percent}%`,
        coupon: `Cupón ${pr.code} (-${pr.percent}%)`
      };
      return `
        <div class="promo-card ${pr.active ? '' : 'inactive'}">
          <div>
            <div style="display:flex;justify-content:space-between;align-items:center;gap:6px;">
              <span class="tag ${pr.active ? 'tag-promo' : 'tag-neutral'}">${escapeHtml(typeLabels[pr.type] || pr.type)}</span>
              <span class="mono" style="font-size:0.75rem;color:var(--text-muted);">${pr.redemptions || 0} usos</span>
            </div>
            <h3 style="margin:8px 0 3px;font-size:0.96rem;font-weight:800;">${escapeHtml(pr.name)}</h3>
            <div style="font-size:0.78rem;color:var(--text-secondary);">
              Horario: ${pr.startHour ?? 0}hs a ${pr.endHour ?? 24}hs · ${pr.stackable ? 'Acumulable' : 'Exclusiva'}
            </div>
          </div>
          <div style="display:flex;gap:6px;flex-wrap:wrap;padding-top:8px;border-top:1px solid var(--border-subtle);">
            <button type="button" class="btn btn-secondary btn-sm" data-flyer-promo="${pr.id}">Flyer &amp; WhatsApp</button>
            <button type="button" class="btn btn-ghost btn-sm" data-toggle-promo="${pr.id}">${pr.active ? 'Pausar' : 'Activar'}</button>
            <button type="button" class="btn btn-ghost btn-sm" style="color:var(--accent-danger);" data-del-promo="${pr.id}">Borrar</button>
          </div>
        </div>
      `;
    }).join('');

    listEl.querySelectorAll('[data-toggle-promo]').forEach(b => {
      b.addEventListener('click', () => {
        const pr = state.promos.find(x => x.id === b.dataset.togglePromo);
        if (pr) { pr.active = !pr.active; saveState(); renderAll(); }
      });
    });
    listEl.querySelectorAll('[data-del-promo]').forEach(b => {
      b.addEventListener('click', () => {
        state.promos = state.promos.filter(x => x.id !== b.dataset.delPromo);
        saveState();
        renderAll();
        toast('Promoción eliminada');
      });
    });
    listEl.querySelectorAll('[data-flyer-promo]').forEach(b => {
      b.addEventListener('click', () => {
        const pr = state.promos.find(x => x.id === b.dataset.flyerPromo);
        if (pr) openFlyerStudio(pr);
      });
    });
  }

  function updatePromoFormFields() {
    const type = document.getElementById('promoType')?.value || 'second_pct';
    document.getElementById('promoPctField').style.display = type === 'nxm' ? 'none' : 'flex';
    document.getElementById('promoNxmField').style.display = type === 'nxm' ? 'flex' : 'none';
    document.getElementById('promoPayField').style.display = type === 'payment_pct' ? 'flex' : 'none';
    document.getElementById('promoCodeField').style.display = type === 'coupon' ? 'flex' : 'none';
    document.getElementById('promoScopeField').style.display = type === 'payment_pct' ? 'none' : 'flex';

    // Run live Margin Guardian against average product of selected category
    const cat = document.getElementById('promoCategory')?.value || 'ALL';
    const matching = state.products.filter(p => cat === 'ALL' || p.category === cat);
    const avgCost = matching.length ? matching.reduce((s, p) => s + p.cost, 0) / matching.length : 3000;
    const avgPrice = matching.length ? matching.reduce((s, p) => s + p.price, 0) / matching.length : 4800;

    let effectiveDisc = Number(document.getElementById('promoPercent')?.value) || 0;
    if (type === 'second_pct') effectiveDisc = effectiveDisc / 2;
    else if (type === 'nxm') {
      const bq = Math.max(2, Number(document.getElementById('promoBuyQty')?.value) || 3);
      const pq = Math.max(1, Math.min(bq - 1, Number(document.getElementById('promoPayQty')?.value) || 2));
      effectiveDisc = ((bq - pq) / bq) * 100;
    }

    const payMethod = type === 'payment_pct' ? document.getElementById('promoPaymentMethod')?.value : 'qr_mp';
    const feePct = payMethod === 'efectivo' || payMethod === 'transferencia' ? 0 : 2.2;

    const audit = PromoEngine.evaluatePromoMargin({
      cost: avgCost,
      price: avgPrice,
      discountPct: effectiveDisc,
      feePct
    });

    const out = document.getElementById('marginGuardianOutput');
    if (out) {
      out.className = `guardian-box ${audit.status}`;
      out.innerHTML = `<strong>Guardián de Margen (desc. efectivo ${effectiveDisc.toFixed(1)}%):</strong><br/>${escapeHtml(audit.message)}`;
    }
  }

  function handleCreatePromo(e) {
    e.preventDefault();
    const type = document.getElementById('promoType').value;
    const name = document.getElementById('promoName').value.trim();
    if (!name) return;

    const newPromo = {
      id: 'pr-' + Date.now(),
      name,
      type,
      active: true,
      category: document.getElementById('promoCategory').value,
      percent: Number(document.getElementById('promoPercent').value) || 15,
      buyQty: Number(document.getElementById('promoBuyQty').value) || 3,
      payQty: Number(document.getElementById('promoPayQty').value) || 2,
      minQty: 3,
      minAmount: 0,
      paymentMethod: document.getElementById('promoPaymentMethod').value,
      code: (document.getElementById('promoCode').value || 'PROMO10').trim().toUpperCase(),
      startHour: Number(document.getElementById('promoStartHour').value) || 0,
      endHour: Number(document.getElementById('promoEndHour').value) || 24,
      days: [0, 1, 2, 3, 4, 5, 6],
      stackable: type === 'payment_pct',
      priority: 8,
      redemptions: 0
    };

    state.promos.unshift(newPromo);
    saveState();
    e.target.reset();
    renderAll();
    toast(`Promoción "${name}" activada en mostrador`);
  }

  function openFlyerStudio(promo) {
    const canvas = document.getElementById('promoFlyerCanvas');
    PromoEngine.renderPromoFlyerCanvas(canvas, promo, state);
    const copy = PromoEngine.buildPromoCopy(promo, state.storeName, state.products);
    document.getElementById('flyerCopyText').value = copy;
    document.getElementById('shareFlyerWaBtn').href = `https://wa.me/?text=${encodeURIComponent(copy)}`;
    openModal('flyerModal');
  }

  /* ========================================================================
     MODULE 4: CAJA, ARQUEO CIEGO & FIADOS
     ======================================================================== */
  function renderCajaTab() {
    const m = AI.computeMetrics(state);
    const expectedCash = state.cashOpening + (m.byPayment.efectivo || 0) - m.totalExpenses;

    document.getElementById('cajaKpis').innerHTML = `
      <div class="kpi-card">
        <div class="kpi-label">Apertura de caja</div>
        <div class="kpi-value">${fmt(state.cashOpening)}</div>
        <div class="kpi-sub">Turno actual abierto</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">Ventas totales hoy</div>
        <div class="kpi-value" style="color:var(--accent-emerald);">${fmt(m.totalRevenue)}</div>
        <div class="kpi-sub">${m.salesCount} tickets · Prom. ${fmt(m.avgTicket)}</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">QR MP + Transferencias</div>
        <div class="kpi-value">${fmt((m.byPayment.qr_mp || 0) + (m.byPayment.transferencia || 0))}</div>
        <div class="kpi-sub">Acreditación bancaria/digital</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">Fiados a cobrar</div>
        <div class="kpi-value" style="color:var(--accent-promo);">${fmt(m.totalFiado)}</div>
        <div class="kpi-sub">Gastos turno: ${fmt(m.totalExpenses)}</div>
      </div>
    `;

    // Fiados List
    const fiadosEl = document.getElementById('fiadosList');
    fiadosEl.innerHTML = state.customers.map(c => {
      const pct = c.creditLimit > 0 ? Math.min(100, Math.round((c.balance / c.creditLimit) * 100)) : 0;
      const waReminder = `Hola ${c.name}, te escribimos de *${state.storeName}* para pasarte tu resumen de cuenta corriente actualizado.\n\nSaldo actual: *${fmt(c.balance)}*\n\nPodés abonarlo en el local o por transferencia/Mercado Pago. ¡Muchas gracias!`;
      return `
        <div style="padding:12px;border-radius:12px;background:var(--bg-canvas);border:1px solid var(--border-subtle);">
          <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;">
            <div>
              <strong>${escapeHtml(c.name)}</strong>
              <span class="tag ${pct >= 80 ? 'tag-danger' : c.balance > 0 ? 'tag-amber' : 'tag-emerald'}" style="margin-left:6px;">
                ${c.balance > 0 ? `${pct}% del límite` : 'Al día'}
              </span>
            </div>
            <div class="mono" style="font-weight:800;font-size:1.05rem;">${fmt(c.balance)}</div>
          </div>
          <div class="bar-track" style="margin:8px 0;">
            <div class="bar-fill ${pct >= 80 ? 'promo' : ''}" style="width:${pct}%;"></div>
          </div>
          <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;">
            <span style="font-size:0.76rem;color:var(--text-muted);">Límite ${fmt(c.creditLimit)} · DNI ${escapeHtml(c.dni)}</span>
            <div style="display:flex;gap:6px;">
              ${c.balance > 0 ? `<button type="button" class="btn btn-primary btn-sm" data-pay-fiado="${c.id}">Registrar pago</button>` : ''}
              ${c.balance > 0 ? `<a href="https://wa.me/${c.phone}?text=${encodeURIComponent(waReminder)}" target="_blank" rel="noopener" class="btn btn-secondary btn-sm">Cobrar por WhatsApp</a>` : ''}
            </div>
          </div>
        </div>
      `;
    }).join('');

    fiadosEl.querySelectorAll('[data-pay-fiado]').forEach(b => {
      b.addEventListener('click', () => openFiadoPaymentModal(b.dataset.payFiado));
    });

    // Recent Sales
    const salesEl = document.getElementById('recentSalesList');
    salesEl.innerHTML = state.sales.slice(0, 6).map(s => `
      <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;padding:9px 10px;border-radius:10px;background:var(--bg-canvas);">
        <div>
          <strong class="mono">${escapeHtml(s.id)}</strong>
          <span class="tag tag-neutral" style="margin-left:5px;">${escapeHtml(s.paymentMethod)}</span>
          <div style="font-size:0.76rem;color:var(--text-muted);">${new Date(s.timestamp).toLocaleTimeString('es-AR', { hour: '2-digit', minute: '2-digit' })} · ${s.items.length} ítems${s.discount > 0 ? ` · Ahorro ${fmt(s.discount)}` : ''}</div>
        </div>
        <div style="display:flex;align-items:center;gap:8px;">
          <strong class="mono">${fmt(s.total)}</strong>
          <button type="button" class="btn btn-ghost btn-sm" data-reprint="${s.id}">Ticket</button>
        </div>
      </div>
    `).join('');

    salesEl.querySelectorAll('[data-reprint]').forEach(b => {
      b.addEventListener('click', () => {
        const s = state.sales.find(x => x.id === b.dataset.reprint);
        if (s) showPostSaleOptions(s);
      });
    });

    // Store expected cash for blind count audit
    renderCajaTab._expectedCash = expectedCash;
  }

  function runBlindCashCount() {
    const val = Number(document.getElementById('blindCashInput').value);
    const expected = renderCajaTab._expectedCash || 0;
    const diff = val - expected;
    const out = document.getElementById('blindCountResult');
    if (isNaN(val) || document.getElementById('blindCashInput').value === '') {
      toast('Ingresá el efectivo contado');
      return;
    }
    const cls = Math.abs(diff) <= 50 ? 'safe' : diff < 0 ? 'loss' : 'caution';
    out.innerHTML = `
      <div class="guardian-box ${cls}">
        <strong>Resultado del Arqueo Ciego:</strong><br/>
        Esperado en sistema: <span class="mono">${fmt(expected)}</span> · Contado: <span class="mono">${fmt(val)}</span><br/>
        ${Math.abs(diff) <= 50
          ? '✓ Caja cuadrada perfectamente.'
          : diff < 0
          ? `⚠ Faltante detectado de ${fmt(Math.abs(diff))}. Revisá vueltos o gastos sin anotar.`
          : `ℹ Sobrante de ${fmt(diff)}.`}
      </div>
    `;
  }

  function openFiadoPaymentModal(customerId) {
    const cust = state.customers.find(c => c.id === customerId);
    if (!cust) return;
    document.getElementById('formModalTitle').textContent = `Registrar pago de ${cust.name}`;
    document.getElementById('formModalBody').innerHTML = `
      <form id="fiadoPayForm" class="form-grid">
        <div class="form-field full">
          <label>Monto entregado ($ ARS) — Saldo actual: ${fmt(cust.balance)}</label>
          <input name="amount" type="number" max="${cust.balance}" min="1" value="${cust.balance}" class="input mono" required />
        </div>
        <div class="form-field full">
          <button type="submit" class="btn btn-primary" style="width:100%;">Acreditar pago y actualizar saldo</button>
        </div>
      </form>
    `;
    openModal('formModal');
    document.getElementById('fiadoPayForm')?.addEventListener('submit', (e) => {
      e.preventDefault();
      const amt = Number(new FormData(e.target).get('amount')) || 0;
      cust.balance = Math.max(0, Math.round(cust.balance - amt));
      cust.movements = cust.movements || [];
      cust.movements.unshift({ date: new Date().toISOString(), desc: 'Pago cuenta corriente', amount: -amt, type: 'payment' });
      saveState();
      closeModal('formModal');
      renderAll();
      toast(`Pago de ${fmt(amt)} registrado a ${cust.name}`);
    });
  }

  function openExpenseModal() {
    document.getElementById('formModalTitle').textContent = 'Registrar gasto / retiro de caja';
    document.getElementById('formModalBody').innerHTML = `
      <form id="expenseForm" class="form-grid">
        <div class="form-field full">
          <label>Concepto</label>
          <input name="concept" class="input" required placeholder="Ej. Bolsas, flete, pago proveedor" />
        </div>
        <div class="form-field">
          <label>Importe ($ ARS)</label>
          <input name="amount" type="number" min="1" class="input mono" required />
        </div>
        <div class="form-field">
          <label>Categoría</label>
          <select name="category" class="select">
            <option>Insumos</option><option>Proveedores</option><option>Servicios</option><option>Retiro dueño</option>
          </select>
        </div>
        <div class="form-field full">
          <button type="submit" class="btn btn-primary" style="width:100%;">Guardar egreso</button>
        </div>
      </form>
    `;
    openModal('formModal');
    document.getElementById('expenseForm')?.addEventListener('submit', (e) => {
      e.preventDefault();
      const fd = new FormData(e.target);
      state.expenses.unshift({
        id: 'e-' + Date.now(),
        timestamp: new Date().toISOString(),
        concept: fd.get('concept').trim(),
        amount: Number(fd.get('amount')) || 0,
        category: fd.get('category')
      });
      saveState();
      closeModal('formModal');
      renderAll();
      toast('Gasto descontado de la caja del turno');
    });
  }

  function openCustomerModal() {
    document.getElementById('formModalTitle').textContent = 'Nuevo cliente (Fiado & Club de Puntos)';
    document.getElementById('formModalBody').innerHTML = `
      <form id="customerForm" class="form-grid">
        <div class="form-field full"><label>Nombre y apellido</label><input name="name" class="input" required /></div>
        <div class="form-field"><label>DNI</label><input name="dni" class="input mono" required /></div>
        <div class="form-field"><label>WhatsApp (con 549)</label><input name="phone" class="input mono" placeholder="549343..." required /></div>
        <div class="form-field full"><label>Límite de fiado ($ ARS)</label><input name="creditLimit" type="number" value="40000" class="input mono" required /></div>
        <div class="form-field full"><button type="submit" class="btn btn-primary" style="width:100%;">Crear cliente</button></div>
      </form>
    `;
    openModal('formModal');
    document.getElementById('customerForm')?.addEventListener('submit', (e) => {
      e.preventDefault();
      const fd = new FormData(e.target);
      state.customers.unshift({
        id: 'c-' + Date.now(),
        name: fd.get('name').trim(),
        dni: fd.get('dni').trim(),
        phone: fd.get('phone').trim(),
        creditLimit: Number(fd.get('creditLimit')) || 30000,
        balance: 0,
        points: 0,
        lastPurchaseDaysAgo: 0,
        tier: 'Nuevo',
        movements: []
      });
      saveState();
      closeModal('formModal');
      renderAll();
      toast('Cliente agregado a Cuentas Corrientes y Club');
    });
  }

  function exportSalesCsv() {
    const header = 'ID,Fecha,MedioPago,Subtotal,Descuento,Total,Costo,GananciaBruta,Promos\n';
    const rows = state.sales.map(s =>
      `${s.id},"${s.timestamp}",${s.paymentMethod},${s.subtotal},${s.discount},${s.total},${s.costTotal},${s.total - s.costTotal},"${(s.promosApplied || []).join(' | ')}"`
    ).join('\n');
    const blob = new Blob([header + rows], { type: 'text/csv;charset=utf-8;' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = `ventas-${state.id}-${new Date().toISOString().slice(0, 10)}.csv`;
    a.click();
    toast('Archivo CSV de ventas exportado (listo para Excel / Libro IVA)');
  }

  /* ========================================================================
     MODULE 5: COPILOTO IA & RENTABILIDAD
     ======================================================================== */
  function renderCopilotTab() {
    const m = AI.computeMetrics(state);
    document.getElementById('copilotKpis').innerHTML = `
      <div class="kpi-card">
        <div class="kpi-label">Facturación jornada</div>
        <div class="kpi-value">${fmt(m.totalRevenue)}</div>
        <div class="kpi-sub">${m.salesCount} operaciones</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">Ganancia bruta real</div>
        <div class="kpi-value" style="color:var(--accent-emerald);">${fmt(m.grossProfit)}</div>
        <div class="kpi-sub">Neto post-gastos: ${fmt(m.netAfterExpenses)}</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">Margen promedio</div>
        <div class="kpi-value">${m.avgMarginPct}%</div>
        <div class="kpi-sub">Sobre precio final cobrado</div>
      </div>
      <div class="kpi-card">
        <div class="kpi-label">Ventas con promo</div>
        <div class="kpi-value" style="color:var(--accent-promo);">${m.promoSalesCount} / ${m.salesCount}</div>
        <div class="kpi-sub">Ahorro entregado: ${fmt(m.totalDiscount)}</div>
      </div>
    `;

    // Chat Feed
    const feed = document.getElementById('copilotChatFeed');
    feed.innerHTML = ui.chatHistory.map(msg => `
      <div class="chat-msg ${msg.role}">${formatSimpleMarkdown(msg.text)}</div>
    `).join('');
    feed.scrollTop = feed.scrollHeight;

    // Anomalies
    const anomalies = AI.detectStoreAnomalies(state);
    const anomEl = document.getElementById('anomalyList');
    if (!anomalies.length) {
      anomEl.innerHTML = `<div class="guardian-box safe">✓ Operación saludable: sin alertas críticas de stock, vencimientos ni márgenes.</div>`;
    } else {
      anomEl.innerHTML = anomalies.map(a => `
        <div style="padding:11px 12px;border-radius:10px;background:var(--bg-canvas);border:1px solid var(--border-subtle);display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;">
          <div>
            <span class="tag tag-${a.level}">${escapeHtml(a.title)}</span>
            <div style="font-size:0.8rem;color:var(--text-secondary);margin-top:4px;">${escapeHtml(a.detail)}</div>
          </div>
          <button type="button" class="btn btn-secondary btn-sm" data-anom-action="${a.actionType}">${escapeHtml(a.actionLabel)}</button>
        </div>
      `).join('');

      anomEl.querySelectorAll('[data-anom-action]').forEach(b => {
        b.addEventListener('click', () => {
          const act = b.dataset.anomAction;
          if (act === 'goto_promos') switchTab('promos');
          else if (act === 'goto_stock') switchTab('stock');
          else if (act === 'goto_caja') switchTab('caja');
          else if (act === 'reorder') document.getElementById('whatsappOrderBtn')?.click();
        });
      });
    }

    // Payment Chart
    const payLabels = { efectivo: 'Efectivo', qr_mp: 'QR Mercado Pago', transferencia: 'Transferencia', tarjeta: 'Tarjeta', fiado: 'Fiado' };
    const maxPay = Math.max(...Object.values(m.byPayment), 1);
    document.getElementById('paymentChart').innerHTML = Object.entries(m.byPayment)
      .filter(([, v]) => v > 0)
      .map(([k, v]) => `
        <div class="bar-row">
          <div class="bar-meta"><span>${payLabels[k]}</span><span class="mono">${fmt(v)}</span></div>
          <div class="bar-track"><div class="bar-fill" style="width:${Math.round((v / maxPay) * 100)}%;"></div></div>
        </div>
      `).join('') || '<div style="font-size:0.84rem;color:var(--text-muted);">Sin cobros registrados aún.</div>';

    // Top Products
    const maxTop = Math.max(...m.topProducts.map(x => x.revenue), 1);
    document.getElementById('topProductsChart').innerHTML = `<div style="font-size:0.78rem;font-weight:700;color:var(--text-muted);margin-bottom:8px;text-transform:uppercase;">Top productos hoy</div>` +
      m.topProducts.map(tp => `
        <div class="bar-row">
          <div class="bar-meta"><span>${escapeHtml(tp.name)}</span><span class="mono">${fmt(tp.revenue)}</span></div>
          <div class="bar-track"><div class="bar-fill promo" style="width:${Math.round((tp.revenue / maxTop) * 100)}%;"></div></div>
        </div>
      `).join('');
  }

  async function sendCopilotMessage(q) {
    ui.chatHistory.push({ role: 'user', text: q });
    renderCopilotTab();
    const answer = await AI.askBusinessCopilot(q, state);
    ui.chatHistory.push({ role: 'ai', text: answer });
    renderCopilotTab();
  }

  function formatSimpleMarkdown(text) {
    return escapeHtml(text)
      .replace(/\*\*(.+?)\*\*/g, '<strong>$1</strong>')
      .replace(/\*(.+?)\*/g, '<em>$1</em>');
  }

  /* ========================================================================
     MODULE 6: CATÁLOGO EXPRESS & CLUB DE FIDELIZACIÓN
     ======================================================================== */
  function renderCatalogTab() {
    document.getElementById('catalogStoreTitle').textContent = state.storeName;
    document.getElementById('catalogStoreSub').textContent = `${state.city} · Pedidos directos sin comisión`;

    // Incoming simulated orders
    const incEl = document.getElementById('incomingOrdersArea');
    if (ui.pendingOrders.length) {
      incEl.innerHTML = ui.pendingOrders.map((ord, idx) => `
        <div class="panel-card" style="background:var(--accent-promo-soft);border-color:var(--accent-promo);display:flex;justify-content:space-between;align-items:center;gap:12px;flex-wrap:wrap;margin-bottom:8px;">
          <div>
            <span class="tag tag-promo">Nuevo pedido WhatsApp / Catálogo</span>
            <h3 style="margin:6px 0 2px;font-size:1rem;">${escapeHtml(ord.customerName)} · ${escapeHtml(ord.delivery)}</h3>
            <div style="font-size:0.84rem;color:var(--text-primary);">${ord.items.map(i => `${i.qty}x ${escapeHtml(i.name)}`).join(' · ')} — <strong class="mono">${fmt(ord.total)}</strong></div>
          </div>
          <div style="display:flex;gap:8px;">
            <button type="button" class="btn btn-secondary btn-sm" data-reject-ord="${idx}">Rechazar</button>
            <button type="button" class="btn btn-primary btn-sm" data-accept-ord="${idx}">Aceptar y mandar a Mostrador</button>
          </div>
        </div>
      `).join('');

      incEl.querySelectorAll('[data-reject-ord]').forEach(b => {
        b.addEventListener('click', () => {
          ui.pendingOrders.splice(Number(b.dataset.rejectOrd), 1);
          renderCatalogTab();
        });
      });
      incEl.querySelectorAll('[data-accept-ord]').forEach(b => {
        b.addEventListener('click', () => {
          const ord = ui.pendingOrders.splice(Number(b.dataset.acceptOrd), 1)[0];
          if (ord) {
            ord.items.forEach(it => addToCart(it.productId, it.qty));
            switchTab('pos');
            toast(`Pedido de ${ord.customerName} cargado en Mostrador con promos aplicadas`);
          }
        });
      });
    } else {
      incEl.innerHTML = '';
    }

    // Loyalty Club
    const loyaltyEl = document.getElementById('loyaltyList');
    loyaltyEl.innerHTML = state.customers.map(c => {
      const inactive = (c.lastPurchaseDaysAgo || 0) >= 25;
      const waWinback = `¡Hola ${c.name}! Hace unos días que no te vemos por *${state.storeName}* 😊 Tenés *${c.points} puntos acumulados* y te regalamos el cupón *VECINO15* (15% OFF) para tu próxima compra esta semana.`;
      return `
        <div style="padding:12px;border-radius:12px;background:var(--bg-canvas);border:1px solid var(--border-subtle);display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;">
          <div>
            <strong>${escapeHtml(c.name)}</strong>
            <span class="tag ${inactive ? 'tag-promo' : 'tag-emerald'}" style="margin-left:6px;">${inactive ? `Inactivo (${c.lastPurchaseDaysAgo}d)` : escapeHtml(c.tier)}</span>
            <div style="font-size:0.78rem;color:var(--text-muted);margin-top:3px;">DNI ${escapeHtml(c.dni)} · <strong class="mono">${c.points} puntos</strong></div>
          </div>
          <a href="https://wa.me/${c.phone}?text=${encodeURIComponent(waWinback)}" target="_blank" rel="noopener" class="btn ${inactive ? 'btn-promo' : 'btn-secondary'} btn-sm">
            ${inactive ? 'Reactivar con cupón WA' : 'Enviar promo WA'}
          </a>
        </div>
      `;
    }).join('');

    // Live phone preview of Express Catalog
    const previewEl = document.getElementById('catalogItemsPreview');
    const visibleProds = state.products.filter(p => !p.paused && p.stock > 0).slice(0, 8);
    const activePromosBanner = state.promos.filter(p => p.active).slice(0, 2);
    previewEl.innerHTML = `
      ${activePromosBanner.map(pr => `
        <div style="background:var(--accent-promo-soft);color:var(--accent-promo-ink);padding:8px 10px;border-radius:10px;font-size:0.78rem;font-weight:700;">
          🔥 ${escapeHtml(pr.name)}
        </div>
      `).join('')}
      ${visibleProds.map(p => {
        const promoTag = getPromoTagForProduct(p);
        return `
          <div class="catalog-item">
            <div>
              <div style="font-weight:700;font-size:0.84rem;">${escapeHtml(p.name)}</div>
              <div style="font-size:0.74rem;color:var(--text-muted);">${escapeHtml(p.category)} ${promoTag ? `· ${escapeHtml(promoTag)}` : ''}</div>
            </div>
            <div style="text-align:right;">
              <div class="mono" style="font-weight:800;font-size:0.88rem;color:var(--accent-emerald);">${fmt(p.price)}</div>
              <span style="font-size:0.7rem;color:var(--text-muted);">En stock</span>
            </div>
          </div>
        `;
      }).join('')}
    `;
  }

  function simulateIncomingWhatsAppOrder() {
    const avail = state.products.filter(p => !p.paused && !p.byWeight && p.stock >= 2);
    if (avail.length < 2) return;
    const p1 = avail[0];
    const p2 = avail[1];
    const items = [
      { productId: p1.id, name: p1.name, qty: 2, price: p1.price },
      { productId: p2.id, name: p2.name, qty: 1, price: p2.price }
    ];
    ui.pendingOrders.unshift({
      customerName: 'Agustina Romero (Barrio Centro)',
      delivery: 'Retira en 20 min · Paga QR MP',
      items,
      total: p1.price * 2 + p2.price
    });
    renderCatalogTab();
    toast('¡Entró un pedido nuevo desde el Catálogo Express!');
  }

  document.addEventListener('DOMContentLoaded', init);
})();
