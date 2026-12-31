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
  const Scanner = window.ComercioScanner;

  let state = window.ComercioPresets.clonePreset('almacen');
  let skuIndex = new Map();
  let scalePluIndex = new Map();
  let scannerSession = null;
  let scannerState = { mode: 'pos', onPick: null, activeCode: null };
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
    chatHistory: [],
    recentScans: []
  };

  function rebuildIndexes() {
    skuIndex = new Map();
    scalePluIndex = new Map();
    const catSet = new Set(state.categories || []);
    (state.products || []).forEach(p => {
      if (p.sku) {
        const key = String(p.sku).trim().toLowerCase();
        skuIndex.set(key, p);
        // Index Argentine balanza PLU (20-29 PPPPP ...)
        if (/^2\d{12}$/.test(key)) {
          scalePluIndex.set(key.slice(2, 7), p);
        }
      }
      if (Array.isArray(p.altSkus)) {
        p.altSkus.forEach(code => {
          const k = String(code || '').trim().toLowerCase();
          if (k) skuIndex.set(k, p);
        });
      }
      if (p.category) catSet.add(p.category);
    });
    state.categories = Array.from(catSet);
  }

  function findProductByBarcode(rawCode) {
    const clean = String(rawCode || '').trim();
    const key = clean.toLowerCase();
    const info = Scanner ? Scanner.analyzeBarcode(clean) : { code: clean, isScaleLabel: false };
    if (!key) return { product: null, weightKg: null, info };

    let product = skuIndex.get(key) || null;
    // UPC-A (12 digits) <-> EAN-13 (leading zero) equivalence
    if (!product && /^\d{12}$/.test(key)) product = skuIndex.get('0' + key) || null;
    if (!product && /^0\d{12}$/.test(key)) product = skuIndex.get(key.slice(1)) || null;

    if (product) return { product, weightKg: null, info };

    // Argentine scale / balanza variable-weight EAN-13 (20-29 + 5-digit PLU + 5-digit grams + check)
    if (info.isScaleLabel && info.scalePlu) {
      const scaleProd = scalePluIndex.get(info.scalePlu) || null;
      if (scaleProd) {
        return { product: scaleProd, weightKg: info.scaleWeightKg || null, info };
      }
    }

    return { product: null, weightKg: null, info };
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
    if (id === 'scannerModal') stopCameraScanner();
    document.getElementById(id)?.classList.remove('open');
  }

  /* -------------------- Initialization -------------------- */
  async function init() {
    // Load persisted state from IndexedDB (supports 10,000+ SKUs offline)
    const saved = await Excel.dbLoadState();
    if (saved) state = saved;

    // Restore Dark / Counter Mode theme
    if (localStorage.getItem(THEME_KEY) === 'counter' || localStorage.getItem(THEME_KEY) === 'dark') {
      document.documentElement.setAttribute('data-theme', 'counter');
      const tBtn = document.getElementById('toggleCounterMode');
      if (tBtn) tBtn.textContent = '☀️ Modo Claro';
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

    // Dark / Counter Mode Toggle
    document.getElementById('toggleCounterMode')?.addEventListener('click', () => {
      const isCounter = document.documentElement.getAttribute('data-theme') === 'counter';
      const tBtn = document.getElementById('toggleCounterMode');
      if (isCounter) {
        document.documentElement.removeAttribute('data-theme');
        localStorage.setItem(THEME_KEY, 'light');
        if (tBtn) tBtn.textContent = '🌙 Modo Oscuro';
      } else {
        document.documentElement.setAttribute('data-theme', 'counter');
        localStorage.setItem(THEME_KEY, 'counter');
        if (tBtn) tBtn.textContent = '☀️ Modo Claro';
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

    // Modal close buttons, backdrop click & Escape key (always stops camera!)
    document.querySelectorAll('[data-close-modal]').forEach(btn => {
      btn.addEventListener('click', () => closeModal(btn.dataset.closeModal));
    });
    document.querySelectorAll('.modal-backdrop').forEach(bg => {
      bg.addEventListener('click', (e) => {
        if (e.target === bg) closeModal(bg.id);
      });
    });
    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') {
        const scannerEl = document.getElementById('scannerModal');
        if (scannerEl?.classList.contains('open')) {
          closeModal('scannerModal');
          return;
        }
        const openModals = Array.from(document.querySelectorAll('.modal-backdrop.open'));
        if (openModals.length) closeModal(openModals[openModals.length - 1].id);
      }
    });

    // POS Search & Barcode Enter (O(1) SKU + altSkus + Balanza PLU + Quick Register!)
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
        e.preventDefault();
        const raw = ui.posQuery.trim();
        const found = findProductByBarcode(raw);
        if (found.product) {
          Scanner?.playBeep('ok');
          if (found.weightKg) {
            addToCart(found.product.id, found.weightKg);
            toast(`Balanza [${raw}]: ${found.product.name} (${found.weightKg} kg)`);
          } else {
            handleProductClick(found.product.id);
            toast(`Escaneado [${found.product.sku}]: ${found.product.name}`);
          }
          ui.posQuery = '';
          posSearch.value = '';
          renderPosProducts();
          return;
        }
        const q = raw.toLowerCase();
        const byName = state.products.find(p => p.name.toLowerCase().includes(q) && !p.paused && p.stock > 0);
        if (byName) {
          handleProductClick(byName.id);
          ui.posQuery = '';
          posSearch.value = '';
          renderPosProducts();
          return;
        }
        // Looks like a new barcode/SKU not yet in catalog -> offer instant registration + charge!
        if (/^[a-z0-9\-_.]{5,}$/i.test(raw)) {
          Scanner?.playBeep('new');
          ui.posQuery = '';
          posSearch.value = '';
          renderPosProducts();
          openProductFormModal(null, { sku: raw, addToCartAfter: true });
          toast(`Código ${raw} no registrado — completalo para guardarlo y cobrarlo`);
        }
      }
    });

    // Real Camera Barcode Scanner Triggers (Mostrador + Stock)
    document.getElementById('scanCameraBtn')?.addEventListener('click', () => {
      Scanner?.unlockAudio();
      openBarcodeScanner({ mode: 'pos' });
    });
    document.getElementById('stockScanCameraBtn')?.addEventListener('click', () => {
      Scanner?.unlockAudio();
      openBarcodeScanner({ mode: 'stock' });
    });
    document.getElementById('stockFilterScanBtn')?.addEventListener('click', () => {
      Scanner?.unlockAudio();
      openBarcodeScanner({ mode: 'lookup' });
    });

    // Scanner Modal Controls
    bindScannerModalEvents();

    // Global USB / Bluetooth Hardware Barcode Gun Support (works even outside search input)
    Scanner?.attachHardwareGunListener((code) => {
      const scannerOpen = document.getElementById('scannerModal')?.classList.contains('open');
      if (scannerOpen) {
        handleScannedBarcode(code, 'USB_GUN');
        return;
      }
      if (document.querySelector('.modal-backdrop.open')) return;
      const found = findProductByBarcode(code);
      if (found.product) {
        Scanner.playBeep('ok');
        if (ui.activeTab === 'stock') {
          ui.stockQuery = code;
          const sf = document.getElementById('stockFilterInput');
          if (sf) sf.value = code;
          renderStockTab();
          toast(`Producto encontrado: ${found.product.name}`);
        } else {
          if (ui.activeTab !== 'pos') switchTab('pos');
          if (found.weightKg) {
            addToCart(found.product.id, found.weightKg);
            toast(`Balanza: ${found.product.name} (${found.weightKg} kg)`);
          } else {
            handleProductClick(found.product.id);
            toast(`Escaneado: ${found.product.name}`);
          }
        }
      } else {
        Scanner.playBeep('new');
        openProductFormModal(null, { sku: code, addToCartAfter: ui.activeTab === 'pos' });
        toast(`Código nuevo ${code} — guardalo para cobrarlo al instante`);
      }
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
      const qOk = !q
        || p.name.toLowerCase().includes(q)
        || p.sku.toLowerCase().includes(q)
        || (Array.isArray(p.altSkus) && p.altSkus.some(c => String(c).toLowerCase().includes(q)))
        || p.category.toLowerCase().includes(q);
      return catOk && qOk;
    });

    if (!list.length) {
      const rawQ = ui.posQuery.trim();
      const looksCode = /^[a-z0-9\-_.]{5,}$/i.test(rawQ);
      grid.innerHTML = `
        <div class="panel-card" style="grid-column:1/-1;text-align:center;color:var(--text-muted);display:flex;flex-direction:column;align-items:center;gap:10px;">
          <div>No se encontraron productos para <strong>"${escapeHtml(rawQ)}"</strong>.</div>
          ${rawQ ? `<button type="button" id="posQuickRegisterNotFoundBtn" class="btn btn-primary btn-sm">+ Registrar ${looksCode ? `código ${escapeHtml(rawQ)}` : `"${escapeHtml(rawQ)}"`} y cobrar</button>` : ''}
        </div>
      `;
      document.getElementById('posQuickRegisterNotFoundBtn')?.addEventListener('click', () => {
        const prefill = looksCode
          ? { sku: rawQ, addToCartAfter: true }
          : { name: rawQ, addToCartAfter: true };
        openProductFormModal(null, prefill);
      });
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
    updateScannerTicketBar(evalRes);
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
    area.classList.remove('print-a4');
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
      !q
      || p.name.toLowerCase().includes(q)
      || p.sku.toLowerCase().includes(q)
      || (Array.isArray(p.altSkus) && p.altSkus.some(c => String(c).toLowerCase().includes(q)))
      || p.category.toLowerCase().includes(q)
      || (p.supplier || '').toLowerCase().includes(q)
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
            <div class="mono" style="font-size:0.74rem;color:var(--text-muted);">${escapeHtml(p.sku)}${p.altSkus?.length ? ` (+${p.altSkus.length})` : ''} · ${escapeHtml(p.supplier || 'Sin prov.')}</div>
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
            <div style="display:flex;gap:5px;flex-wrap:nowrap;">
              <button type="button" class="btn btn-secondary btn-sm" data-label-prod="${p.id}" title="Generar e imprimir etiqueta con código de barras">🏷️</button>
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

    tbody.querySelectorAll('[data-label-prod]').forEach(b => {
      b.addEventListener('click', () => openBarcodeLabelModal(b.dataset.labelProd));
    });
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

  function openProductFormModal(prodId, prefill) {
    const prod = prodId ? state.products.find(p => p.id === prodId) : null;
    const pre = prefill || {};
    const initialSku = prod?.sku || pre.sku || (Scanner ? Scanner.generateValidEan13('290') : ('779' + Math.floor(1000000000 + Math.random() * 8999999999)));
    const initialInfo = Scanner ? Scanner.analyzeBarcode(initialSku) : {};
    const defaultCost = prod?.cost ?? 2000;
    const defaultPrice = prod?.price ?? 3000;

    document.getElementById('formModalTitle').textContent = prod
      ? 'Editar producto'
      : pre.sku
      ? 'Registrar producto por código de barras'
      : 'Nuevo producto';

    document.getElementById('formModalBody').innerHTML = `
      <form id="prodEditForm" class="form-grid">
        <div class="form-field full">
          <label>Código de barras / SKU</label>
          <div style="display:flex;gap:6px;">
            <input id="pfSkuInput" name="sku" class="input mono" required value="${escapeHtml(initialSku)}" placeholder="Escaneá o escribí el código..." />
            <button type="button" id="pfScanSkuBtn" class="btn btn-ink btn-sm" title="Leer código de barras con la cámara">📷 Escanear</button>
            <button type="button" id="pfGenEanBtn" class="btn btn-secondary btn-sm" title="Generar código interno EAN-13 válido">🎲 EAN</button>
          </div>
          <div id="pfSkuHint" style="font-size:0.75rem;color:var(--text-muted);margin-top:2px;">
            ${initialInfo.origin ? `Detectado: ${escapeHtml(initialInfo.formatHint)} · ${escapeHtml(initialInfo.origin)}` : 'Apto para cámara, lector USB y etiquetas propias'}
          </div>
        </div>
        <div class="form-field full">
          <label>Nombre del producto</label>
          <input id="pfNameInput" name="name" class="input" required value="${escapeHtml(prod?.name || pre.name || '')}" placeholder="Ej. Aceite de Oliva Extra Virgen 500 ml" />
        </div>
        <div class="form-field">
          <label>Categoría</label>
          <select id="pfCategorySelect" name="category" class="select">
            ${state.categories.map(c => `<option value="${escapeHtml(c)}" ${(prod?.category || pre.category) === c ? 'selected' : ''}>${escapeHtml(c)}</option>`).join('')}
            <option value="__NEW__">+ Crear nueva categoría...</option>
          </select>
          <input id="pfNewCatInput" type="text" class="input" placeholder="Nombre de la nueva categoría" style="display:none;margin-top:6px;" />
        </div>
        <div class="form-field">
          <label>Códigos alternativos / pack (opcional)</label>
          <input name="altSkus" class="input mono" value="${escapeHtml((prod?.altSkus || []).join(', '))}" placeholder="Ej. 779000111, BOX-01" />
        </div>
        <div class="form-field">
          <label>Costo ($ ARS)</label>
          <input id="pfCostInput" name="cost" type="number" min="0" class="input mono" required value="${defaultCost}" />
        </div>
        <div class="form-field">
          <label>Precio de venta ($ ARS) <span id="pfMarginTag" class="tag tag-emerald" style="margin-left:4px;">—</span></label>
          <input id="pfPriceInput" name="price" type="number" min="0" class="input mono" required value="${defaultPrice}" />
          <div class="markup-chips">
            <button type="button" class="markup-chip" data-markup="35">+35%</button>
            <button type="button" class="markup-chip" data-markup="50">+50%</button>
            <button type="button" class="markup-chip" data-markup="70">+70%</button>
            <button type="button" class="markup-chip" data-markup="100">+100%</button>
          </div>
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
        <div class="form-field full" style="gap:7px;">
          <label style="display:flex;align-items:center;gap:8px;cursor:pointer;">
            <input name="byWeight" type="checkbox" ${prod?.byWeight || initialInfo.isScaleLabel ? 'checked' : ''} />
            Se vende por peso / balanza (kg)
          </label>
          ${!prod ? `
            <label style="display:flex;align-items:center;gap:8px;cursor:pointer;color:var(--accent-emerald-ink);font-weight:700;">
              <input name="addToCartAfter" type="checkbox" ${pre.addToCartAfter ? 'checked' : ''} />
              Agregar automáticamente al ticket actual al guardar
            </label>
          ` : ''}
        </div>
        <div class="form-field full">
          <button type="submit" class="btn btn-primary" style="width:100%;">💾 Guardar producto</button>
        </div>
      </form>
    `;
    openModal('formModal');

    const skuInput = document.getElementById('pfSkuInput');
    const nameInput = document.getElementById('pfNameInput');
    const skuHint = document.getElementById('pfSkuHint');
    const catSel = document.getElementById('pfCategorySelect');
    const newCatInp = document.getElementById('pfNewCatInput');
    const costInp = document.getElementById('pfCostInput');
    const priceInp = document.getElementById('pfPriceInput');
    const marginTag = document.getElementById('pfMarginTag');

    const updateMarginBadge = () => {
      const c = Number(costInp.value) || 0;
      const p = Number(priceInp.value) || 0;
      if (p <= 0) {
        marginTag.textContent = '0%';
        marginTag.className = 'tag tag-neutral';
        return;
      }
      const mPct = ((p - c) / p) * 100;
      marginTag.textContent = `Margen ${mPct.toFixed(0)}%`;
      marginTag.className = `tag ${mPct < 20 ? 'tag-danger' : mPct < 30 ? 'tag-amber' : 'tag-emerald'}`;
    };
    updateMarginBadge();
    costInp?.addEventListener('input', updateMarginBadge);
    priceInp?.addEventListener('input', updateMarginBadge);

    document.querySelectorAll('#prodEditForm [data-markup]').forEach(btn => {
      btn.addEventListener('click', () => {
        const c = Number(costInp.value) || 0;
        const pct = Number(btn.dataset.markup) || 50;
        if (c > 0) {
          priceInp.value = Math.max(50, Math.round((c * (1 + pct / 100)) / 50) * 50);
          updateMarginBadge();
        }
      });
    });

    catSel?.addEventListener('change', () => {
      const isNew = catSel.value === '__NEW__';
      newCatInp.style.display = isNew ? 'block' : 'none';
      if (isNew) newCatInp.focus();
    });

    const checkSkuAndLookup = async (code) => {
      const clean = String(code || '').trim();
      if (!clean) return;
      const existing = skuIndex.get(clean.toLowerCase());
      if (existing && (!prod || existing.id !== prod.id)) {
        skuHint.innerHTML = `<span style="color:var(--accent-danger);font-weight:700;">⚠ Este código ya pertenece a "${escapeHtml(existing.name)}"</span>`;
        return;
      }
      const info = Scanner ? Scanner.analyzeBarcode(clean) : {};
      skuHint.textContent = info.origin ? `Detectado: ${info.formatHint} · ${info.origin}` : `Código ${clean} listo para guardar`;
      if (Scanner && !nameInput.value.trim() && /^\d{8,14}$/.test(clean)) {
        skuHint.textContent = '🔎 Buscando nombre del producto por código de barras...';
        const online = await Scanner.lookupOnlineProduct(clean, state.categories);
        if (online && !nameInput.value.trim()) {
          nameInput.value = online.name;
          if (online.suggestedCategory && catSel) catSel.value = online.suggestedCategory;
          skuHint.innerHTML = `<span style="color:var(--accent-emerald);font-weight:700;">✨ Identificado automáticamente (${escapeHtml(online.source)}) — revisá costo y precio</span>`;
        } else {
          skuHint.textContent = info.origin ? `Detectado: ${info.formatHint} · ${info.origin}` : `Código ${clean} listo para guardar`;
        }
      }
    };

    if (pre.sku && !prod) {
      checkSkuAndLookup(pre.sku);
      setTimeout(() => nameInput?.focus(), 60);
    }

    skuInput?.addEventListener('change', () => checkSkuAndLookup(skuInput.value));

    document.getElementById('pfGenEanBtn')?.addEventListener('click', () => {
      const ean = Scanner ? Scanner.generateValidEan13('290') : ('290' + Math.floor(1000000000 + Math.random() * 8999999999));
      skuInput.value = ean;
      skuHint.textContent = 'Código EAN-13 interno válido generado (podés imprimir su etiqueta en Stock)';
    });

    document.getElementById('pfScanSkuBtn')?.addEventListener('click', () => {
      Scanner?.unlockAudio();
      openBarcodeScanner({
        mode: 'pick',
        onPick: (scannedCode) => {
          skuInput.value = scannedCode;
          checkSkuAndLookup(scannedCode);
          toast(`Código ${scannedCode} cargado en el formulario`);
        }
      });
    });

    document.getElementById('prodEditForm')?.addEventListener('submit', (e) => {
      e.preventDefault();
      const fd = new FormData(e.target);
      let category = fd.get('category');
      if (category === '__NEW__') {
        const customCat = (newCatInp.value || '').trim();
        category = customCat || state.categories[0] || 'General';
      }
      const altSkus = String(fd.get('altSkus') || '')
        .split(/[,;\s]+/)
        .map(s => s.trim())
        .filter(Boolean);
      const data = {
        name: fd.get('name').trim(),
        sku: fd.get('sku').trim(),
        altSkus,
        category,
        cost: Number(fd.get('cost')) || 0,
        price: Number(fd.get('price')) || 0,
        stock: Number(fd.get('stock')) || 0,
        minStock: Number(fd.get('minStock')) || 5,
        supplier: fd.get('supplier').trim(),
        expiry: fd.get('expiry') || null,
        byWeight: fd.get('byWeight') === 'on'
      };
      let savedProd = prod;
      if (prod) {
        Object.assign(prod, data);
      } else {
        savedProd = { id: 'p-' + Date.now(), dailyAvg: 1.5, lastSoldDaysAgo: 0, paused: false, ...data };
        state.products.unshift(savedProd);
      }
      saveState();
      closeModal('formModal');
      if (!prod && fd.get('addToCartAfter') === 'on' && savedProd) {
        if (ui.activeTab !== 'pos') switchTab('pos');
        addToCart(savedProd.id, savedProd.byWeight ? 0.5 : 1);
      }
      renderAll();
      toast(prod ? 'Producto actualizado' : 'Producto y código guardados en tu catálogo');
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

  /* ========================================================================
     MODULE 7: ESCÁNER DE CÁMARA REAL (COBRAR · IDENTIFICAR · STOCK / ALTA)
     ======================================================================== */
  function stopCameraScanner() {
    if (scannerSession) {
      scannerSession.stop();
      scannerSession = null;
    }
  }

  function updateScannerMuteBtn() {
    const btn = document.getElementById('scannerMuteBtn');
    if (!btn || !Scanner) return;
    const muted = Scanner.isMuted();
    btn.innerHTML = muted
      ? '<svg style="width:16px;height:16px;stroke:currentColor;stroke-width:1.9;fill:none;stroke-linecap:round;stroke-linejoin:round;" viewBox="0 0 24 24"><polygon points="11 5 6 9 2 9 2 15 6 15 11 19 11 5" fill="currentColor" fill-opacity="0.16"/><line x1="23" y1="9" x2="17" y2="15"/><line x1="17" y1="9" x2="23" y2="15"/></svg>'
      : '<svg style="width:16px;height:16px;stroke:currentColor;stroke-width:1.9;fill:none;stroke-linecap:round;stroke-linejoin:round;" viewBox="0 0 24 24"><polygon points="11 5 6 9 2 9 2 15 6 15 11 19 11 5" fill="currentColor" fill-opacity="0.18"/><path d="M15.54 8.46a5 5 0 0 1 0 7.07"/><path d="M19.07 4.93a10 10 0 0 1 0 14.14"/></svg>';
    btn.title = muted ? 'Sonido silenciado (tocá para activar)' : 'Sonido activo (tocá para silenciar)';
  }

  function updateScannerModeUI() {
    const mode = scannerState.mode;
    const isPick = mode === 'pick';
    const tabs = document.getElementById('scannerModeTabs');
    const badge = document.getElementById('scannerModeBadge');
    const title = document.getElementById('scannerModalTitle');
    const contWrap = document.getElementById('scannerContinuousWrap');
    const labels = {
      pos: { title: 'Escáner POS · Cobrar', badge: 'Cobrar', cls: 'tag tag-emerald' },
      lookup: { title: 'Identificar Producto', badge: 'Consulta', cls: 'tag tag-neutral' },
      stock: { title: 'Cargar Stock / Alta', badge: 'Stock', cls: 'tag tag-promo' },
      pick: { title: 'Leer Código de Barras', badge: 'Capturar SKU', cls: 'tag tag-amber' }
    };
    const meta = labels[mode] || labels.pos;
    if (title) title.textContent = meta.title;
    if (badge) {
      badge.textContent = meta.badge;
      badge.className = meta.cls;
    }
    if (tabs) tabs.style.display = isPick ? 'none' : 'grid';
    if (contWrap) contWrap.style.display = isPick ? 'none' : 'inline-flex';

    document.querySelectorAll('#scannerModeTabs [data-scan-mode]').forEach(btn => {
      btn.classList.toggle('active', btn.dataset.scanMode === mode);
    });
    updateScannerTicketBar();
    renderScannerRecent();
  }

  function updateScannerTicketBar(evalResOpt) {
    const bar = document.getElementById('scannerTicketBar');
    if (!bar) return;
    const show = scannerState.mode === 'pos' && ui.cart.length > 0;
    bar.style.display = show ? 'flex' : 'none';
    if (!show) return;

    const evalRes = evalResOpt || PromoEngine.evaluateCart(ui.cart, state.products, state.promos, {
      paymentMethod: ui.paymentMethod,
      couponCode: ui.couponCode
    });
    const units = ui.cart.reduce((s, c) => s + (c.byWeight ? 1 : c.qty), 0);
    const countEl = document.getElementById('scannerTicketCount');
    const totalEl = document.getElementById('scannerTicketTotal');
    if (countEl) countEl.textContent = `${units} ítem(s) en ticket${evalRes.totalDiscount > 0 ? ` · Ahorro ${fmt(evalRes.totalDiscount)}` : ''}`;
    if (totalEl) totalEl.textContent = fmt(evalRes.finalTotal);
  }

  function renderScannerRecent() {
    const wrap = document.getElementById('scannerRecentWrap');
    const listEl = document.getElementById('scannerRecentList');
    if (!wrap || !listEl) return;
    if (scannerState.mode === 'pick' || !ui.recentScans.length) {
      wrap.style.display = 'none';
      return;
    }
    wrap.style.display = 'block';
    listEl.innerHTML = ui.recentScans.slice(0, 5).map(item => `
      <button type="button" class="scanner-recent-chip" data-recent-sku="${escapeHtml(item.sku)}">
        <span>${escapeHtml(item.name)}</span>
        <strong class="mono">${fmt(item.price)}</strong>
      </button>
    `).join('');
    listEl.querySelectorAll('[data-recent-sku]').forEach(btn => {
      btn.addEventListener('click', () => handleScannedBarcode(btn.dataset.recentSku, 'RECENT'));
    });
  }

  function flashScannerViewport(kind) {
    const vp = document.getElementById('scannerViewport');
    if (!vp) return;
    vp.classList.remove('flash-ok', 'flash-new');
    void vp.offsetWidth;
    vp.classList.add(kind === 'new' ? 'flash-new' : 'flash-ok');
    setTimeout(() => vp.classList.remove('flash-ok', 'flash-new'), 520);
  }

  function bindScannerModalEvents() {
    document.getElementById('closeScannerModalBtn')?.addEventListener('click', () => closeModal('scannerModal'));

    document.getElementById('scannerMuteBtn')?.addEventListener('click', () => {
      if (!Scanner) return;
      Scanner.setMuted(!Scanner.isMuted());
      updateScannerMuteBtn();
      if (!Scanner.isMuted()) Scanner.playBeep('ok');
    });

    document.querySelectorAll('#scannerModeTabs [data-scan-mode]').forEach(btn => {
      btn.addEventListener('click', () => {
        scannerState.mode = btn.dataset.scanMode;
        scannerState.onPick = null;
        document.getElementById('scannerResultPanel').innerHTML = '';
        scannerSession?.resume();
        updateScannerModeUI();
      });
    });

    document.getElementById('scannerTorchBtn')?.addEventListener('click', async () => {
      await scannerSession?.toggleTorch();
    });

    document.getElementById('scannerSwitchCamBtn')?.addEventListener('click', async () => {
      const statusEl = document.getElementById('scannerStatusText');
      if (statusEl) statusEl.textContent = 'Cambiando cámara...';
      await scannerSession?.switchCamera();
    });

    document.getElementById('scannerPhotoInput')?.addEventListener('change', async (e) => {
      const file = e.target.files?.[0];
      e.target.value = '';
      if (!file || !Scanner) return;
      const statusEl = document.getElementById('scannerStatusText');
      if (statusEl) statusEl.textContent = 'Analizando foto en busca de código de barras...';
      try {
        const hit = await Scanner.decodeImageFile(file);
        if (hit && hit.rawValue) {
          if (statusEl) statusEl.textContent = `Código leído desde foto: ${hit.rawValue}`;
          handleScannedBarcode(hit.rawValue, hit.format || 'PHOTO');
        } else {
          Scanner.playBeep('error');
          if (statusEl) statusEl.textContent = 'No se detectó un código nítido en la foto. Acercá un poco más o ingresalo manual.';
          toast('No se detectó código de barras en la foto');
        }
      } catch (err) {
        if (statusEl) statusEl.textContent = err.message || 'Error al analizar la foto';
      }
    });

    document.getElementById('scannerManualForm')?.addEventListener('submit', (e) => {
      e.preventDefault();
      const inp = document.getElementById('scannerManualInput');
      const code = (inp?.value || '').trim();
      if (!code) return;
      inp.value = '';
      Scanner?.unlockAudio();
      handleScannedBarcode(code, 'MANUAL');
    });

    document.getElementById('scannerGoCheckoutBtn')?.addEventListener('click', () => {
      closeModal('scannerModal');
      if (ui.activeTab !== 'pos') switchTab('pos');
      openCheckoutModal();
    });

    document.getElementById('scannerRetryCamBtn')?.addEventListener('click', async () => {
      const fb = document.getElementById('scannerCamFallback');
      const statusEl = document.getElementById('scannerStatusText');
      if (fb) fb.style.display = 'none';
      if (statusEl) statusEl.textContent = 'Activando cámara trasera...';
      if (scannerSession) {
        const played = await scannerSession.ensurePlaying?.();
        if (played && document.getElementById('scannerVideo')?.videoWidth > 0) {
          if (statusEl) statusEl.textContent = 'Cámara activa · apuntá al código de barras';
          return;
        }
        await scannerSession.start();
      } else {
        await openBarcodeScanner({ mode: scannerState.mode, onPick: scannerState.onPick });
      }
    });

    document.getElementById('scannerFallbackPhotoBtn')?.addEventListener('click', () => {
      document.getElementById('scannerPhotoInput')?.click();
    });

    document.getElementById('scannerVideo')?.addEventListener('click', async () => {
      if (scannerSession?.ensurePlaying) {
        const ok = await scannerSession.ensurePlaying();
        if (ok) {
          const fb = document.getElementById('scannerCamFallback');
          if (fb) fb.style.display = 'none';
        }
      }
    });
  }

  async function openBarcodeScanner(opts) {
    const cfg = opts || {};
    scannerState.mode = cfg.mode || 'pos';
    scannerState.onPick = typeof cfg.onPick === 'function' ? cfg.onPick : null;
    scannerState.activeCode = null;

    const resultPanel = document.getElementById('scannerResultPanel');
    const statusEl = document.getElementById('scannerStatusText');
    const torchBtn = document.getElementById('scannerTorchBtn');
    const switchBtn = document.getElementById('scannerSwitchCamBtn');
    const fallbackEl = document.getElementById('scannerCamFallback');
    const videoEl = document.getElementById('scannerVideo');

    if (resultPanel) resultPanel.innerHTML = '';
    if (statusEl) statusEl.textContent = 'Solicitando permiso de cámara trasera...';
    if (torchBtn) torchBtn.style.display = 'none';
    if (switchBtn) switchBtn.style.display = 'none';
    if (fallbackEl) fallbackEl.style.display = 'none';

    updateScannerMuteBtn();
    updateScannerModeUI();
    openModal('scannerModal');

    if (!Scanner || !videoEl) {
      if (statusEl) statusEl.textContent = 'Módulo escáner no disponible. Usá el ingreso manual.';
      return;
    }

    stopCameraScanner();
    scannerSession = Scanner.createCameraSession(videoEl, {
      onStatus: (msg) => {
        if (statusEl) statusEl.textContent = msg;
        if (fallbackEl && /Cámara activa/i.test(msg)) fallbackEl.style.display = 'none';
      },
      onError: (msg) => {
        if (statusEl) statusEl.textContent = msg;
        if (fallbackEl) fallbackEl.style.display = 'flex';
      },
      onPlaybackBlocked: () => {
        if (statusEl) statusEl.textContent = 'Tocá "Activar / Reintentar cámara" para ver la imagen en vivo.';
        if (fallbackEl) fallbackEl.style.display = 'flex';
      },
      onTorchChange: (isOn, supported) => {
        if (!torchBtn) return;
        torchBtn.style.display = supported ? 'inline-flex' : 'none';
        torchBtn.classList.toggle('active', isOn);
      },
      onDevicesChange: (devices) => {
        if (!switchBtn) return;
        switchBtn.style.display = devices && devices.length > 1 ? 'inline-flex' : 'none';
      },
      onDetect: (code, format) => {
        handleScannedBarcode(code, format);
      }
    });

    await scannerSession.start();
  }

  function handleScannedBarcode(rawCode, format) {
    const code = String(rawCode || '').trim();
    if (!code) return;
    scannerState.activeCode = code;

    // Single-pick mode (e.g. scanning SKU directly into New/Edit Product modal)
    if (scannerState.mode === 'pick') {
      Scanner?.playBeep('ok');
      Scanner?.vibrate(55);
      flashScannerViewport('ok');
      const cb = scannerState.onPick;
      closeModal('scannerModal');
      if (cb) cb(code, format);
      return;
    }

    const { product, weightKg, info } = findProductByBarcode(code);
    const continuous = Boolean(document.getElementById('scannerContinuousChk')?.checked);

    if (product) {
      Scanner?.playBeep('ok');
      Scanner?.vibrate(55);
      flashScannerViewport('ok');

      // Record in recent session scans
      ui.recentScans = [
        { id: product.id, sku: product.sku, name: product.name, price: product.price },
        ...ui.recentScans.filter(x => x.id !== product.id)
      ].slice(0, 6);
      renderScannerRecent();

      if (scannerState.mode === 'pos') {
        if (product.paused) {
          toast(`${product.name} está pausado`);
          renderScannerFoundProduct(product, { mode: 'pos', statusMsg: 'Producto pausado en caja', isWarning: true });
          return;
        }
        if (product.stock <= 0 && !product.isService) {
          toast(`Sin stock de ${product.name}`);
          renderScannerFoundProduct(product, { mode: 'pos', statusMsg: 'Sin stock disponible', isWarning: true });
          return;
        }

        if (weightKg) {
          addToCart(product.id, weightKg);
          renderScannerFoundProduct(product, { mode: 'pos', statusMsg: `✓ Balanza: +${weightKg.toFixed(3)} kg sumado al ticket` });
          if (!continuous) scannerSession?.pause();
        } else if (product.byWeight || (Array.isArray(product.variants) && product.variants.length > 0)) {
          scannerSession?.pause();
          renderScannerFoundProduct(product, { mode: 'pos', askOption: true, statusMsg: 'Elegí peso / variante para sumar al ticket' });
        } else {
          addToCart(product.id, 1);
          renderScannerFoundProduct(product, { mode: 'pos', statusMsg: '✓ Identificado y sumado (+1) al ticket' });
          if (!continuous) scannerSession?.pause();
        }
      } else if (scannerState.mode === 'lookup') {
        if (!continuous) scannerSession?.pause();
        renderScannerFoundProduct(product, { mode: 'lookup', statusMsg: 'Producto identificado en tu catálogo' });
      } else if (scannerState.mode === 'stock') {
        scannerSession?.pause();
        renderScannerFoundProduct(product, { mode: 'stock', statusMsg: 'Producto encontrado — actualizá stock o precio' });
      }
      return;
    }

    // UNKNOWN BARCODE -> Pause camera & let merchant register Código + Producto in seconds!
    Scanner?.playBeep('new');
    Scanner?.vibrate([45, 45, 65]);
    flashScannerViewport('new');
    scannerSession?.pause();
    renderScannerUnknownCode(code, info);
  }

  function renderScannerFoundProduct(prod, opts) {
    const panel = document.getElementById('scannerResultPanel');
    if (!panel) return;
    const mode = opts.mode || scannerState.mode;
    const promoTag = getPromoTagForProduct(prod);
    const marginPct = prod.price > 0 ? ((prod.price - prod.cost) / prod.price) * 100 : 0;

    let extraBody = '';
    if (opts.askOption && prod.byWeight) {
      extraBody = `
        <div style="margin-top:10px;">
          <div style="font-size:0.78rem;font-weight:700;color:var(--text-secondary);margin-bottom:6px;">Seleccioná peso (${fmt(prod.price)}/kg):</div>
          <div style="display:flex;gap:6px;flex-wrap:wrap;margin-bottom:8px;">
            ${[0.25, 0.35, 0.5, 0.75, 1].map(kg => `<button type="button" class="btn btn-secondary btn-sm" data-scan-kg="${kg}">${kg >= 1 ? '1 kg' : `${kg * 1000} g`}</button>`).join('')}
          </div>
          <div style="display:flex;gap:6px;">
            <input id="scanCustomKg" type="number" step="0.05" min="0.05" value="0.400" class="input mono" placeholder="Kg exactos" />
            <button type="button" id="scanConfirmKgBtn" class="btn btn-primary btn-sm">Agregar</button>
          </div>
        </div>
      `;
    } else if (opts.askOption && Array.isArray(prod.variants) && prod.variants.length) {
      extraBody = `
        <div style="margin-top:10px;">
          <div style="font-size:0.78rem;font-weight:700;color:var(--text-secondary);margin-bottom:6px;">Elegí talle / variante:</div>
          <div style="display:flex;gap:6px;flex-wrap:wrap;">
            ${prod.variants.map(v => `<button type="button" class="btn btn-secondary btn-sm" data-scan-var="${escapeHtml(v)}">${escapeHtml(v)}</button>`).join('')}
          </div>
        </div>
      `;
    } else if (mode === 'stock') {
      extraBody = `
        <form id="scannerRestockForm" class="scanner-quick-form" style="margin-top:10px;">
          <div class="form-grid">
            <div class="form-field">
              <label>Sumar stock (+)</label>
              <input name="addStock" type="number" step="0.01" value="10" class="input mono" required />
            </div>
            <div class="form-field">
              <label>Nuevo costo ($)</label>
              <input name="cost" type="number" min="0" value="${prod.cost}" class="input mono" required />
            </div>
            <div class="form-field">
              <label>Precio venta ($)</label>
              <input name="price" type="number" min="0" value="${prod.price}" class="input mono" required />
            </div>
            <div class="form-field" style="justify-content:flex-end;">
              <button type="submit" class="btn btn-primary btn-sm" style="height:40px;">✓ Actualizar y seguir</button>
            </div>
          </div>
        </form>
      `;
    }

    const cartItem = ui.cart.find(c => c.productId === prod.id);
    const inCartQty = cartItem ? cartItem.qty : 0;

    const actionsHtml = mode === 'stock'
      ? `
        <button type="button" id="scanResLabelBtn" class="btn btn-secondary btn-sm">🏷️ Etiqueta</button>
        <button type="button" id="scanResEditBtn" class="btn btn-ghost btn-sm">Editar ficha</button>
        <button type="button" id="scanResResumeBtn" class="btn btn-ghost btn-sm">Siguiente 📷</button>
      `
      : `
        <button type="button" id="scanResAddMoreBtn" class="btn btn-primary btn-sm">+1 al ticket${inCartQty > 0 ? ` (${prod.byWeight ? inCartQty.toFixed(2) : inCartQty})` : ''}</button>
        ${inCartQty > 0 ? `<button type="button" id="scanResRemoveOneBtn" class="btn btn-secondary btn-sm" title="Restar 1 del ticket">−1</button>` : ''}
        <button type="button" id="scanResEditBtn" class="btn btn-secondary btn-sm">✏️ Editar</button>
        <button type="button" id="scanResLabelBtn" class="btn btn-secondary btn-sm">🏷️ Etiqueta</button>
        ${mode === 'lookup' ? `<button type="button" id="scanResPlus5Btn" class="btn btn-ghost btn-sm">+5 Stock</button>` : ''}
        <button type="button" id="scanResResumeBtn" class="btn btn-ghost btn-sm">Seguir 📷</button>
      `;

    panel.innerHTML = `
      <div class="scanner-result-card ${opts.isWarning ? 'warn' : 'found'}">
        <div class="scanner-result-head">
          <span class="tag ${opts.isWarning ? 'tag-danger' : 'tag-emerald'}">${escapeHtml(opts.statusMsg || 'Identificado')}</span>
          <span class="mono" style="font-size:0.75rem;color:var(--text-muted);">${escapeHtml(prod.sku)}</span>
        </div>
        <div class="scanner-result-main">
          <div>
            <div class="scanner-prod-title">${escapeHtml(prod.name)}</div>
            <div style="font-size:0.78rem;color:var(--text-secondary);margin-top:2px;">
              ${escapeHtml(prod.category)} · Stock: <strong class="mono">${fmtQty(prod.stock, prod.byWeight)}</strong>
              ${mode === 'lookup' ? ` · Costo: <span class="mono">${fmt(prod.cost)}</span> · Margen: <strong>${marginPct.toFixed(0)}%</strong>` : ''}
              ${promoTag ? ` · <span class="tag tag-promo">${escapeHtml(promoTag)}</span>` : ''}
            </div>
          </div>
          <div class="scanner-prod-price mono">${fmt(prod.price)}${prod.byWeight ? '<small>/kg</small>' : ''}</div>
        </div>
        ${extraBody}
        <div class="scanner-result-actions">${actionsHtml}</div>
      </div>
    `;

    panel.querySelectorAll('[data-scan-kg]').forEach(b => {
      b.addEventListener('click', () => {
        const kg = Number(b.dataset.scanKg);
        addToCart(prod.id, kg);
        toast(`Agregado ${prod.name} (${kg} kg)`);
        scannerSession?.resume();
        renderScannerFoundProduct(prod, { mode: 'pos', statusMsg: `✓ Sumado ${kg} kg al ticket` });
      });
    });
    document.getElementById('scanConfirmKgBtn')?.addEventListener('click', () => {
      const kg = Number(document.getElementById('scanCustomKg')?.value);
      if (kg > 0) {
        addToCart(prod.id, kg);
        toast(`Agregado ${prod.name} (${kg} kg)`);
        scannerSession?.resume();
        renderScannerFoundProduct(prod, { mode: 'pos', statusMsg: `✓ Sumado ${kg} kg al ticket` });
      }
    });
    panel.querySelectorAll('[data-scan-var]').forEach(b => {
      b.addEventListener('click', () => {
        addToCart(prod.id, 1, b.dataset.scanVar);
        toast(`Agregado ${prod.name} (${b.dataset.scanVar})`);
        scannerSession?.resume();
        renderScannerFoundProduct(prod, { mode: 'pos', statusMsg: `✓ Sumado (${b.dataset.scanVar}) al ticket` });
      });
    });

    document.getElementById('scannerRestockForm')?.addEventListener('submit', (e) => {
      e.preventDefault();
      const fd = new FormData(e.target);
      const addQty = Number(fd.get('addStock')) || 0;
      prod.stock = Math.max(0, Number((prod.stock + addQty).toFixed(3)));
      prod.cost = Number(fd.get('cost')) || prod.cost;
      prod.price = Number(fd.get('price')) || prod.price;
      saveState();
      renderAll();
      Scanner?.playBeep('ok');
      toast(`Stock actualizado: ${prod.name} ahora tiene ${fmtQty(prod.stock, prod.byWeight)}`);
      panel.innerHTML = `<div class="scanner-result-card found"><div style="font-size:0.84rem;font-weight:700;color:var(--accent-emerald-ink);">✓ Guardado: ${escapeHtml(prod.name)} → Stock ${fmtQty(prod.stock, prod.byWeight)} (${fmt(prod.price)}). Apuntá al siguiente producto.</div></div>`;
      scannerSession?.resume();
    });

    document.getElementById('scanResAddMoreBtn')?.addEventListener('click', () => {
      Scanner?.playBeep('ok');
      addToCart(prod.id, prod.byWeight ? 0.5 : 1);
      toast(`+1 ${prod.name} agregado al ticket`);
      renderScannerFoundProduct(prod, { mode, statusMsg: '✓ Sumado al ticket' });
    });
    document.getElementById('scanResRemoveOneBtn')?.addEventListener('click', () => {
      const idx = ui.cart.findIndex(c => c.productId === prod.id);
      if (idx !== -1) {
        const step = ui.cart[idx].byWeight ? 0.25 : 1;
        ui.cart[idx].qty = Number((ui.cart[idx].qty - step).toFixed(3));
        if (ui.cart[idx].qty <= 0) ui.cart.splice(idx, 1);
        renderPosCart();
        toast(`Quitado de ${prod.name} del ticket`);
        renderScannerFoundProduct(prod, { mode, statusMsg: 'Cantidad actualizada en ticket' });
      }
    });
    document.getElementById('scanResPlus5Btn')?.addEventListener('click', () => {
      prod.stock = Number((prod.stock + 5).toFixed(3));
      saveState();
      renderAll();
      toast(`+5 unidades sumadas a ${prod.name}`);
      renderScannerFoundProduct(prod, { mode, statusMsg: '✓ +5 stock guardado' });
    });
    document.getElementById('scanResEditBtn')?.addEventListener('click', () => {
      closeModal('scannerModal');
      openProductFormModal(prod.id);
    });
    document.getElementById('scanResLabelBtn')?.addEventListener('click', () => {
      closeModal('scannerModal');
      openBarcodeLabelModal(prod.id);
    });
    document.getElementById('scanResResumeBtn')?.addEventListener('click', () => {
      panel.innerHTML = '';
      scannerSession?.resume();
    });
  }

  function renderScannerUnknownCode(code, info) {
    const panel = document.getElementById('scannerResultPanel');
    if (!panel) return;
    const isPos = scannerState.mode === 'pos';

    panel.innerHTML = `
      <div class="scanner-result-card unknown">
        <div class="scanner-result-head">
          <span class="tag tag-promo">🆕 Código nuevo — Guardar producto</span>
          <span class="mono" style="font-size:0.78rem;font-weight:700;">${escapeHtml(code)}</span>
        </div>
        <div id="scanLookupStatus" style="font-size:0.77rem;color:var(--text-secondary);margin:4px 0 10px;">
          ${info?.origin ? `${escapeHtml(info.formatHint)} · ${escapeHtml(info.origin)} · ` : ''}Completá los datos para guardarlo en tu catálogo y escanearlo siempre.
        </div>

        <form id="scannerQuickAddForm" class="form-grid">
          <div class="form-field full">
            <label>Nombre del producto *</label>
            <input id="sqName" name="name" class="input" required placeholder="Ej. Galletitas Chocolinas 170 g" />
          </div>
          <div class="form-field">
            <label>Categoría</label>
            <select id="sqCategory" name="category" class="select">
              ${state.categories.map(c => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join('')}
              <option value="__NEW__">+ Nueva categoría...</option>
            </select>
            <input id="sqNewCat" type="text" class="input" placeholder="Nombre categoría" style="display:none;margin-top:5px;" />
          </div>
          <div class="form-field">
            <label>Stock inicial</label>
            <input name="stock" type="number" step="0.01" value="10" class="input mono" required />
          </div>
          <div class="form-field">
            <label>Costo ($ ARS)</label>
            <input id="sqCost" name="cost" type="number" min="0" value="1500" class="input mono" required />
          </div>
          <div class="form-field">
            <label>Precio venta ($) <span id="sqMargin" class="tag tag-emerald">35%</span></label>
            <input id="sqPrice" name="price" type="number" min="0" value="2300" class="input mono" required />
            <div class="markup-chips">
              <button type="button" class="markup-chip" data-sq-markup="35">+35%</button>
              <button type="button" class="markup-chip" data-sq-markup="50">+50%</button>
              <button type="button" class="markup-chip" data-sq-markup="70">+70%</button>
            </div>
          </div>
          <div class="form-field full" style="gap:6px;">
            <label style="display:flex;align-items:center;gap:8px;cursor:pointer;font-size:0.8rem;">
              <input name="byWeight" type="checkbox" ${info?.isScaleLabel ? 'checked' : ''} />
              Se vende por peso / balanza (kg)
            </label>
            <label style="display:flex;align-items:center;gap:8px;cursor:pointer;font-size:0.82rem;color:var(--accent-emerald-ink);font-weight:700;">
              <input name="addToCart" type="checkbox" ${isPos ? 'checked' : ''} />
              Sumar al ticket actual al guardar (listo para cobrar)
            </label>
          </div>
          <div class="form-field full" style="display:grid;grid-template-columns:1fr auto;gap:8px;">
            <button type="submit" class="btn btn-primary">💾 Guardar código y producto</button>
            <button type="button" id="sqCancelBtn" class="btn btn-ghost btn-sm">Cancelar</button>
          </div>
        </form>
      </div>
    `;

    const nameEl = document.getElementById('sqName');
    const catEl = document.getElementById('sqCategory');
    const newCatEl = document.getElementById('sqNewCat');
    const costEl = document.getElementById('sqCost');
    const priceEl = document.getElementById('sqPrice');
    const marginEl = document.getElementById('sqMargin');
    const lookupEl = document.getElementById('scanLookupStatus');

    const syncSqMargin = () => {
      const c = Number(costEl.value) || 0;
      const p = Number(priceEl.value) || 0;
      const pct = p > 0 ? ((p - c) / p) * 100 : 0;
      marginEl.textContent = `${pct.toFixed(0)}%`;
      marginEl.className = `tag ${pct < 20 ? 'tag-danger' : pct < 30 ? 'tag-amber' : 'tag-emerald'}`;
    };
    syncSqMargin();
    costEl?.addEventListener('input', syncSqMargin);
    priceEl?.addEventListener('input', syncSqMargin);

    panel.querySelectorAll('[data-sq-markup]').forEach(btn => {
      btn.addEventListener('click', () => {
        const c = Number(costEl.value) || 0;
        const pct = Number(btn.dataset.sqMarkup) || 50;
        if (c > 0) {
          priceEl.value = Math.max(50, Math.round((c * (1 + pct / 100)) / 50) * 50);
          syncSqMargin();
        }
      });
    });

    catEl?.addEventListener('change', () => {
      const isNew = catEl.value === '__NEW__';
      newCatEl.style.display = isNew ? 'block' : 'none';
      if (isNew) newCatEl.focus();
    });

    // Background online auto-identification (never blocks offline usage!)
    if (Scanner && /^\d{8,14}$/.test(code) && navigator.onLine) {
      if (lookupEl) lookupEl.textContent = '🔎 Buscando nombre del producto automáticamente por código de barras...';
      Scanner.lookupOnlineProduct(code, state.categories).then(res => {
        if (scannerState.activeCode !== code) return;
        if (res && nameEl && !nameEl.value.trim()) {
          nameEl.value = res.name;
          if (res.suggestedCategory && catEl) catEl.value = res.suggestedCategory;
          if (lookupEl) lookupEl.innerHTML = `<span style="color:var(--accent-emerald);font-weight:700;">✨ ¡Autocompletado desde ${escapeHtml(res.source)}! Revisá tu costo y precio de venta.</span>`;
        } else if (lookupEl) {
          lookupEl.textContent = `${info?.origin ? `${info.formatHint} · ${info.origin} · ` : ''}Completá nombre y precio una sola vez: quedará guardado para siempre.`;
        }
      }).catch(() => {});
    }

    document.getElementById('sqCancelBtn')?.addEventListener('click', () => {
      panel.innerHTML = '';
      scannerSession?.resume();
    });

    document.getElementById('scannerQuickAddForm')?.addEventListener('submit', (e) => {
      e.preventDefault();
      const fd = new FormData(e.target);
      let category = fd.get('category');
      if (category === '__NEW__') {
        category = (newCatEl.value || '').trim() || state.categories[0] || 'General';
      }
      const newProd = {
        id: 'p-' + Date.now(),
        sku: code,
        altSkus: [],
        name: String(fd.get('name') || '').trim(),
        category,
        cost: Number(fd.get('cost')) || 0,
        price: Number(fd.get('price')) || 0,
        stock: Number(fd.get('stock')) || 10,
        minStock: 5,
        dailyAvg: 1.5,
        lastSoldDaysAgo: 0,
        byWeight: fd.get('byWeight') === 'on',
        expiry: null,
        supplier: state.suppliers?.[0]?.name || '',
        paused: false
      };

      state.products.unshift(newProd);
      saveState();

      const shouldAdd = fd.get('addToCart') === 'on';
      if (shouldAdd) {
        addToCart(newProd.id, newProd.byWeight ? (info?.scaleWeightKg || 0.5) : 1);
      }

      ui.recentScans = [
        { id: newProd.id, sku: newProd.sku, name: newProd.name, price: newProd.price },
        ...ui.recentScans.filter(x => x.id !== newProd.id)
      ].slice(0, 6);

      renderAll();
      renderScannerRecent();
      updateScannerTicketBar();
      Scanner?.playBeep('ok');
      toast(`¡${newProd.name} guardado${shouldAdd ? ' y sumado al ticket' : ''}!`);

      renderScannerFoundProduct(newProd, {
        mode: scannerState.mode,
        statusMsg: shouldAdd ? '✓ Guardado en catálogo y sumado al ticket' : '✓ Guardado en tu catálogo'
      });
      if (document.getElementById('scannerContinuousChk')?.checked) {
        scannerSession?.resume();
      }
    });
  }

  /* ========================================================================
     MODULE 8: ETIQUETAS DE CÓDIGO DE BARRAS IMPRIMIBLES (80MM / A4 / PNG)
     ======================================================================== */
  function openBarcodeLabelModal(prodId) {
    const prod = state.products.find(p => p.id === prodId);
    if (!prod || !Scanner) return;

    const body = document.getElementById('barcodeLabelBody');
    document.getElementById('barcodeLabelTitle').textContent = `Etiqueta · ${prod.name}`;

    const renderPreview = (showPrice) => {
      const svg = Scanner.generateBarcodeSvg(prod.sku, { height: 56, scale: 2 });
      const box = document.getElementById('labelPreviewBox');
      if (!box) return;
      box.innerHTML = `
        <div class="barcode-label-card">
          <div class="bl-store">${escapeHtml(state.storeName)}</div>
          <div class="bl-name">${escapeHtml(prod.name)}</div>
          ${showPrice ? `<div class="bl-price mono">${fmt(prod.price)}${prod.byWeight ? ' /kg' : ''}</div>` : ''}
          <div class="bl-svg">${svg}</div>
        </div>
      `;
    };

    body.innerHTML = `
      <div id="labelPreviewBox" style="margin-bottom:14px;"></div>
      <div class="form-grid" style="margin-bottom:14px;">
        <div class="form-field">
          <label for="labelCopiesSelect">Cantidad de etiquetas a imprimir</label>
          <select id="labelCopiesSelect" class="select">
            <option value="1">1 etiqueta (impresora térmica 80mm / individual)</option>
            <option value="4">4 etiquetas (hoja A4)</option>
            <option value="8" selected>8 etiquetas (hoja A4)</option>
            <option value="12">12 etiquetas (hoja A4)</option>
          </select>
        </div>
        <div class="form-field" style="justify-content:flex-end;">
          <label style="display:flex;align-items:center;gap:8px;cursor:pointer;height:40px;">
            <input id="labelShowPriceChk" type="checkbox" checked />
            Mostrar precio grande
          </label>
        </div>
      </div>
      <div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;">
        <button type="button" id="printBarcodeLabelBtn" class="btn btn-primary">🖨️ Imprimir etiqueta(s)</button>
        <button type="button" id="downloadBarcodeLabelBtn" class="btn btn-secondary">⬇️ Descargar PNG</button>
      </div>
    `;

    renderPreview(true);
    openModal('barcodeLabelModal');

    const priceChk = document.getElementById('labelShowPriceChk');
    priceChk?.addEventListener('change', () => renderPreview(priceChk.checked));

    document.getElementById('printBarcodeLabelBtn')?.addEventListener('click', () => {
      const copies = Number(document.getElementById('labelCopiesSelect')?.value) || 1;
      const showPrice = Boolean(priceChk?.checked);
      const svg = Scanner.generateBarcodeSvg(prod.sku, { height: 48, scale: 2 });
      const area = document.getElementById('printTicketArea');
      area.classList.toggle('print-a4', copies > 1);
      const oneLabel = `
        <div style="border:1px dashed #444;padding:6px;text-align:center;background:#fff;break-inside:avoid;">
          <div style="font-size:9px;text-transform:uppercase;letter-spacing:0.06em;">${escapeHtml(state.storeName)}</div>
          <div style="font-weight:700;font-size:11px;margin:2px 0;">${escapeHtml(prod.name)}</div>
          ${showPrice ? `<div style="font-weight:800;font-size:16px;margin:2px 0 4px;">${fmt(prod.price)}${prod.byWeight ? '/kg' : ''}</div>` : ''}
          <div>${svg}</div>
        </div>
      `;
      area.innerHTML = copies === 1
        ? oneLabel
        : `<div style="display:grid;grid-template-columns:1fr 1fr;gap:6px;width:190mm;">${Array.from({ length: copies }).map(() => oneLabel).join('')}</div>`;
      window.print();
    });

    document.getElementById('downloadBarcodeLabelBtn')?.addEventListener('click', () => {
      const showPrice = Boolean(priceChk?.checked);
      const svgStr = Scanner.generateBarcodeSvg(prod.sku, { height: 64, scale: 2 });
      const svgBlob = new Blob([svgStr], { type: 'image/svg+xml;charset=utf-8' });
      const url = URL.createObjectURL(svgBlob);
      const img = new Image();
      img.onload = () => {
        const canvas = document.createElement('canvas');
        canvas.width = 560;
        canvas.height = showPrice ? 300 : 250;
        const ctx = canvas.getContext('2d');
        ctx.fillStyle = '#FFFFFF';
        ctx.fillRect(0, 0, canvas.width, canvas.height);
        ctx.strokeStyle = '#CBD5E1';
        ctx.lineWidth = 2;
        ctx.strokeRect(8, 8, canvas.width - 16, canvas.height - 16);

        ctx.fillStyle = '#475569';
        ctx.font = '700 15px sans-serif';
        ctx.textAlign = 'center';
        ctx.fillText(state.storeName.toUpperCase(), canvas.width / 2, 38);

        ctx.fillStyle = '#0F172A';
        ctx.font = '800 22px sans-serif';
        ctx.fillText(prod.name.slice(0, 34), canvas.width / 2, 70);

        let yBar = 92;
        if (showPrice) {
          ctx.fillStyle = '#0E7C5B';
          ctx.font = '800 34px monospace';
          ctx.fillText(`${fmt(prod.price)}${prod.byWeight ? ' /kg' : ''}`, canvas.width / 2, 114);
          yBar = 132;
        }
        const bw = Math.min(460, img.width * 1.45);
        const bh = Math.min(130, (img.height / Math.max(1, img.width)) * bw);
        ctx.drawImage(img, (canvas.width - bw) / 2, yBar, bw, bh);
        URL.revokeObjectURL(url);

        const a = document.createElement('a');
        a.download = `etiqueta-${prod.sku}.png`;
        a.href = canvas.toDataURL('image/png');
        a.click();
        toast('Etiqueta PNG lista para imprimir o compartir');
      };
      img.src = url;
    });
  }

  window.ComercioApp = {
    openBarcodeScanner
  };

  document.addEventListener('DOMContentLoaded', init);
})();
