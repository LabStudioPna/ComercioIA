/* ==========================================================================
   LABStudio FiscoIA-Style Mobile & Scroll-Tabs Enhancer (ComercioIA)
   ========================================================================== */
(function () {
  'use strict';

  function initScrollTabs() {
    const nav = document.querySelector('.app-nav');
    if (!nav || nav.dataset.labScrollInit) return;
    nav.dataset.labScrollInit = '1';

    const outer = document.createElement('div');
    outer.className = 'lab-nav-wrap';
    const shell = document.createElement('div');
    shell.className = 'lab-tabs-shell';

    nav.parentNode.insertBefore(outer, nav);
    outer.appendChild(shell);
    shell.appendChild(nav);

    const prev = document.createElement('button');
    prev.type = 'button';
    prev.className = 'lab-tab-arrow lab-tab-prev';
    prev.setAttribute('aria-label', 'Desplazar menú hacia la izquierda');
    prev.innerHTML = '&#8249;';

    const next = document.createElement('button');
    next.type = 'button';
    next.className = 'lab-tab-arrow lab-tab-next';
    next.setAttribute('aria-label', 'Desplazar menú hacia la derecha');
    next.innerHTML = '&#8250;';

    shell.insertBefore(prev, nav);
    shell.appendChild(next);

    function updateArrows() {
      const maxScroll = nav.scrollWidth - nav.clientWidth;
      shell.classList.toggle('can-left', nav.scrollLeft > 4);
      shell.classList.toggle('can-right', maxScroll > 4 && nav.scrollLeft < maxScroll - 4);
    }

    prev.addEventListener('click', () => nav.scrollBy({ left: -200, behavior: 'smooth' }));
    next.addEventListener('click', () => nav.scrollBy({ left: 200, behavior: 'smooth' }));
    nav.addEventListener('scroll', updateArrows, { passive: true });
    window.addEventListener('resize', updateArrows);
    if (typeof ResizeObserver !== 'undefined') new ResizeObserver(updateArrows).observe(nav);

    nav.addEventListener('click', (e) => {
      const btn = e.target.closest('button');
      if (btn && nav.contains(btn)) {
        setTimeout(() => {
          btn.scrollIntoView({ behavior: 'smooth', inline: 'center', block: 'nearest' });
          setTimeout(updateArrows, 280);
          syncPosJump();
        }, 25);
      }
    });

    updateArrows();
    setTimeout(updateArrows, 350);
  }

  function initMobileHeaderDrawer() {
    const right = document.querySelector('.topbar-right');
    if (!right || document.getElementById('labMenuToggle')) return;

    const toggle = document.createElement('button');
    toggle.type = 'button';
    toggle.id = 'labMenuToggle';
    toggle.className = 'lab-menu-toggle';
    toggle.setAttribute('aria-label', 'Más opciones');
    toggle.setAttribute('aria-expanded', 'false');
    toggle.textContent = '☰';

    const drawer = document.createElement('div');
    drawer.id = 'labMobileDrawer';
    drawer.className = 'lab-mobile-drawer';
    drawer.innerHTML = '<div class="drawer-title">Opciones del comercio</div>';
    document.body.appendChild(drawer);

    const children = Array.from(right.children);
    right.appendChild(toggle);

    function syncPlacement() {
      const isMobile = window.innerWidth <= 768;
      children.forEach((el) => {
        if (isMobile) {
          if (el.parentNode !== drawer) drawer.appendChild(el);
        } else {
          if (el.parentNode !== right) right.insertBefore(el, toggle);
        }
      });
      if (!isMobile) {
        drawer.classList.remove('open');
        toggle.setAttribute('aria-expanded', 'false');
        toggle.textContent = '☰';
      }
    }

    toggle.addEventListener('click', (e) => {
      e.stopPropagation();
      const open = drawer.classList.toggle('open');
      toggle.setAttribute('aria-expanded', String(open));
      toggle.textContent = open ? '✕' : '☰';
    });

    document.addEventListener('click', (e) => {
      if (drawer.classList.contains('open') && !drawer.contains(e.target) && e.target !== toggle) {
        drawer.classList.remove('open');
        toggle.setAttribute('aria-expanded', 'false');
        toggle.textContent = '☰';
      }
    });

    window.addEventListener('resize', syncPlacement);
    syncPlacement();
  }

  let jumpBar = null;
  let jumpBtn = null;
  function syncPosJump() {
    if (!jumpBar || !jumpBtn) return;
    const posActive = document.getElementById('tabBtnPos')?.classList.contains('active');
    const isMobile = window.innerWidth <= 768;
    jumpBar.classList.toggle('show', Boolean(posActive && isMobile));
    const totalEl = document.getElementById('sumTotal') || document.getElementById('ticketTotal') || document.querySelector('.sum-total strong, .ticket-total strong, #cartTotal');
    const totalTxt = totalEl ? totalEl.textContent.trim() : '';
    const leftSpan = jumpBtn.querySelector('.j-left');
    const RECEIPT_SVG = '<svg style="width:15px;height:15px;stroke:currentColor;stroke-width:1.9;fill:none;stroke-linecap:round;stroke-linejoin:round;flex-shrink:0;" viewBox="0 0 24 24"><path d="M5 3h14v18l-2.5-1.6L14 21l-2-1.6L10 21l-2.5-1.6L5 21V3z" fill="currentColor" fill-opacity="0.18"/><path d="M9 8h6M9 12h6M9 16h3"/></svg>';
    if (leftSpan) leftSpan.innerHTML = totalTxt && totalTxt !== '$0' ? `${RECEIPT_SVG}<span>Ticket · ${totalTxt}</span>` : `${RECEIPT_SVG}<span>Ticket / Cobrar</span>`;
  }

  function initPosJumpBar() {
    const ticket = document.querySelector('.pos-ticket');
    if (!ticket || document.getElementById('labPosJumpWrap')) return;

    jumpBar = document.createElement('div');
    jumpBar.id = 'labPosJumpWrap';
    jumpBar.className = 'lab-pos-jump-wrap';

    const scanQuick = document.createElement('button');
    scanQuick.type = 'button';
    scanQuick.id = 'labMobileScanBtn';
    scanQuick.className = 'lab-pos-scan-fab';
    scanQuick.setAttribute('aria-label', 'Abrir cámara escáner de códigos');
    scanQuick.innerHTML = '<svg style="width:16px;height:16px;stroke:currentColor;stroke-width:1.9;fill:none;stroke-linecap:round;stroke-linejoin:round;flex-shrink:0;" viewBox="0 0 24 24"><path d="M4 7h3l2-3h6l2 3h3a2 2 0 0 1 2 2v9a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V9a2 2 0 0 1 2-2z" fill="currentColor" fill-opacity="0.18"/><circle cx="12" cy="13" r="3.5"/></svg><span>Escanear</span>';
    scanQuick.addEventListener('click', () => {
      if (window.ComercioApp?.openBarcodeScanner) {
        window.ComercioApp.openBarcodeScanner({ mode: 'pos' });
      } else {
        document.getElementById('scanCameraBtn')?.click();
      }
    });

    jumpBtn = document.createElement('button');
    jumpBtn.type = 'button';
    jumpBtn.id = 'labPosJump';
    jumpBtn.className = 'lab-pos-jump';
    jumpBtn.innerHTML = '<span class="j-left" style="display:inline-flex;align-items:center;gap:6px;"><svg style="width:15px;height:15px;stroke:currentColor;stroke-width:1.9;fill:none;stroke-linecap:round;stroke-linejoin:round;flex-shrink:0;" viewBox="0 0 24 24"><path d="M5 3h14v18l-2.5-1.6L14 21l-2-1.6L10 21l-2.5-1.6L5 21V3z" fill="currentColor" fill-opacity="0.18"/><path d="M9 8h6M9 12h6M9 16h3"/></svg><span>Ticket / Cobrar</span></span><span class="j-right">Ir ↓</span>';

    jumpBar.appendChild(scanQuick);
    jumpBar.appendChild(jumpBtn);
    document.body.appendChild(jumpBar);

    let atTicket = false;
    jumpBtn.addEventListener('click', () => {
      if (!atTicket) {
        ticket.scrollIntoView({ behavior: 'smooth', block: 'start' });
        atTicket = true;
        jumpBtn.querySelector('.j-right').textContent = '↑ Prod.';
      } else {
        window.scrollTo({ top: 0, behavior: 'smooth' });
        atTicket = false;
        jumpBtn.querySelector('.j-right').textContent = 'Ir ↓';
      }
    });

    // Observe ticket total changes cleanly
    const obsTarget = ticket;
    if (typeof MutationObserver !== 'undefined') {
      new MutationObserver(() => syncPosJump()).observe(obsTarget, { childList: true, subtree: true, characterData: true });
    }
    window.addEventListener('resize', syncPosJump);
    syncPosJump();
  }

  function wrapWideTables() {
    document.querySelectorAll('table').forEach((t) => {
      if (t.parentElement && !t.parentElement.classList.contains('lab-table-scroll') && !t.parentElement.classList.contains('table-wrap')) {
        const wrap = document.createElement('div');
        wrap.className = 'lab-table-scroll';
        t.parentNode.insertBefore(wrap, t);
        wrap.appendChild(t);
      }
    });
  }

  function boot() {
    initScrollTabs();
    initMobileHeaderDrawer();
    initPosJumpBar();
    wrapWideTables();
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', boot);
  else boot();
})();
