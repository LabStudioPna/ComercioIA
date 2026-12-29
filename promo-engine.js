/* ==========================================================================
   ComercioIA — Intelligent Promotions Engine, Margin Guardian & Flyer Studio
   Supports: 2x1 / 3x2 (NxM), 2nd Unit %, Combos/Packs, Volume Tiers,
   Category %, Payment Method %, Happy Hour/Days, Coupons + Live Upsell Hints
   ========================================================================== */

(function (global) {
  'use strict';

  const PAYMENT_FEES = {
    efectivo: 0.0,
    transferencia: 0.0,
    qr_mp: 0.008,      // 0.8% QR transferencia/débito promedio
    tarjeta: 0.048,    // 4.8% crédito/débito promedio
    fiado: 0.0
  };

  function isPromoActiveNow(promo, nowDate) {
    if (!promo || !promo.active) return false;
    const now = nowDate || new Date();
    const day = now.getDay();
    const hour = now.getHours();
    if (Array.isArray(promo.days) && promo.days.length && !promo.days.includes(day)) {
      return false;
    }
    const startH = typeof promo.startHour === 'number' ? promo.startHour : 0;
    const endH = typeof promo.endHour === 'number' ? promo.endHour : 24;
    if (hour < startH || hour >= endH) return false;
    return true;
  }

  function itemMatchesPromo(item, product, promo) {
    if (Array.isArray(promo.productIds) && promo.productIds.length > 0) {
      return promo.productIds.includes(item.productId);
    }
    if (promo.category && promo.category !== 'ALL') {
      return product && product.category === promo.category;
    }
    return true;
  }

  /**
   * Evaluate all active promotions against a cart and return:
   * - subtotal, totalDiscount, finalTotal, costTotal, netProfit, netMarginPct
   * - appliedPromos: [{ id, name, amount, badge }]
   * - upsellHints: [{ promoId, message, productId, addQty, potentialSaving }]
   */
  function evaluateCart(cart, products, promos, options) {
    const opts = options || {};
    const paymentMethod = opts.paymentMethod || 'efectivo';
    const couponCode = (opts.couponCode || '').trim().toUpperCase();
    const productMap = new Map(products.map(p => [p.id, p]));

    let subtotal = 0;
    let costTotal = 0;
    const lines = cart.map(item => {
      const prod = productMap.get(item.productId);
      const unitPrice = prod ? prod.price : item.price;
      const unitCost = prod ? prod.cost : (item.cost || 0);
      const lineTotal = unitPrice * item.qty;
      subtotal += lineTotal;
      costTotal += unitCost * item.qty;
      return {
        ...item,
        product: prod,
        unitPrice,
        unitCost,
        lineTotal,
        remainingQty: item.qty
      };
    });

    const activePromos = (promos || [])
      .filter(p => isPromoActiveNow(p))
      .slice()
      .sort((a, b) => (b.priority || 0) - (a.priority || 0));

    const appliedPromos = [];
    const upsellHints = [];
    let totalDiscount = 0;
    let nonStackableApplied = false;

    for (const promo of activePromos) {
      if (nonStackableApplied && !promo.stackable && promo.type !== 'payment_pct') {
        continue;
      }

      // 1. COMBO / PACK
      if (promo.type === 'combo' && Array.isArray(promo.productIds) && promo.productIds.length >= 2) {
        const lineById = new Map(lines.map(l => [l.productId, l]));
        const present = promo.productIds.filter(pid => (lineById.get(pid)?.remainingQty || 0) >= 1);
        const missing = promo.productIds.filter(pid => (lineById.get(pid)?.remainingQty || 0) < 1);

        if (missing.length === 0) {
          const bundleCount = Math.floor(Math.min(...promo.productIds.map(pid => lineById.get(pid).remainingQty)));
          const regularSum = promo.productIds.reduce((acc, pid) => acc + (productMap.get(pid)?.price || 0), 0);
          const savingPerBundle = Math.max(0, regularSum - (promo.comboPrice || regularSum));
          if (bundleCount > 0 && savingPerBundle > 0) {
            const disc = savingPerBundle * bundleCount;
            totalDiscount += disc;
            appliedPromos.push({ id: promo.id, name: promo.name, amount: disc, badge: `COMBO x${bundleCount}` });
            promo.productIds.forEach(pid => { lineById.get(pid).remainingQty -= bundleCount; });
            if (!promo.stackable) nonStackableApplied = true;
          }
        } else if (present.length >= 1 && missing.length === 1) {
          const missingProd = productMap.get(missing[0]);
          const regularSum = promo.productIds.reduce((acc, pid) => acc + (productMap.get(pid)?.price || 0), 0);
          const potentialSaving = Math.max(0, regularSum - (promo.comboPrice || regularSum));
          if (missingProd && !missingProd.paused && missingProd.stock > 0 && potentialSaving > 0) {
            upsellHints.push({
              promoId: promo.id,
              productId: missingProd.id,
              addQty: 1,
              potentialSaving,
              message: `Sumá 1 ${missingProd.name} para activar "${promo.name}" y ahorrar ${global.ComercioPresets.formatARS(potentialSaving)}`
            });
          }
        }
      }

      // 2. NxM (2x1, 3x2)
      else if (promo.type === 'nxm') {
        const buyQty = Math.max(2, Number(promo.buyQty) || 3);
        const payQty = Math.max(1, Math.min(buyQty - 1, Number(promo.payQty) || 2));
        const freePerGroup = buyQty - payQty;

        for (const line of lines) {
          if (!itemMatchesPromo(line, line.product, promo) || line.product?.byWeight) continue;
          const whole = Math.floor(line.remainingQty);
          const groups = Math.floor(whole / buyQty);
          if (groups > 0) {
            const disc = groups * freePerGroup * line.unitPrice;
            totalDiscount += disc;
            appliedPromos.push({ id: promo.id, name: promo.name, amount: disc, badge: `${buyQty}x${payQty}` });
            line.remainingQty -= groups * buyQty;
            if (!promo.stackable) nonStackableApplied = true;
          }
          const remainder = whole % buyQty;
          if (remainder === buyQty - 1 && line.product && line.product.stock > line.qty) {
            const potentialSaving = freePerGroup * line.unitPrice;
            upsellHints.push({
              promoId: promo.id,
              productId: line.productId,
              addQty: 1,
              potentialSaving,
              message: `Falta 1 u. de ${line.product.name} para activar ${buyQty}x${payQty} (ahorra ${global.ComercioPresets.formatARS(potentialSaving)})`
            });
          }
        }
      }

      // 3. SECOND UNIT % OFF (2da al 50% / 70%)
      else if (promo.type === 'second_pct') {
        const pct = Math.min(100, Math.max(1, Number(promo.percent) || 50));
        const matchingUnits = [];
        for (const line of lines) {
          if (!itemMatchesPromo(line, line.product, promo) || line.product?.byWeight) continue;
          const count = Math.floor(line.remainingQty);
          for (let i = 0; i < count; i++) {
            matchingUnits.push({ line, unitPrice: line.unitPrice });
          }
        }
        matchingUnits.sort((a, b) => a.unitPrice - b.unitPrice);
        const pairs = Math.floor(matchingUnits.length / 2);
        if (pairs > 0) {
          let disc = 0;
          for (let i = 0; i < pairs; i++) {
            disc += matchingUnits[i].unitPrice * (pct / 100);
          }
          totalDiscount += disc;
          appliedPromos.push({ id: promo.id, name: promo.name, amount: disc, badge: `2DA -${pct}%` });
          if (!promo.stackable) nonStackableApplied = true;
        } else if (matchingUnits.length === 1) {
          const singleLine = matchingUnits[0].line;
          if (singleLine.product && singleLine.product.stock > singleLine.qty) {
            const potentialSaving = singleLine.unitPrice * (pct / 100);
            upsellHints.push({
              promoId: promo.id,
              productId: singleLine.productId,
              addQty: 1,
              potentialSaving,
              message: `Llevando otra unidad de ${singleLine.product.name} tiene ${pct}% OFF (ahorra ${global.ComercioPresets.formatARS(potentialSaving)})`
            });
          }
        }
      }

      // 4. VOLUME TIER (% OFF carrying >= minQty)
      else if (promo.type === 'volume_pct') {
        const minQty = Number(promo.minQty) || 3;
        const pct = Number(promo.percent) || 10;
        let matchingQty = 0;
        let matchingAmount = 0;
        let firstLine = null;
        for (const line of lines) {
          if (!itemMatchesPromo(line, line.product, promo)) continue;
          matchingQty += line.remainingQty;
          matchingAmount += line.remainingQty * line.unitPrice;
          if (!firstLine) firstLine = line;
        }
        if (matchingQty >= minQty && matchingAmount > 0) {
          const disc = matchingAmount * (pct / 100);
          totalDiscount += disc;
          appliedPromos.push({ id: promo.id, name: promo.name, amount: disc, badge: `VOL -${pct}%` });
          if (!promo.stackable) nonStackableApplied = true;
        } else if (matchingQty > 0 && firstLine && !firstLine.product?.byWeight && (minQty - matchingQty) === 1) {
          const potentialSaving = (matchingAmount + firstLine.unitPrice) * (pct / 100);
          upsellHints.push({
            promoId: promo.id,
            productId: firstLine.productId,
            addQty: 1,
            potentialSaving,
            message: `Sumá 1 más de ${firstLine.product.name} para activar -${pct}% por volumen`
          });
        }
      }

      // 5. CATEGORY / PRODUCT FLAT % OFF (incl. Happy Hour)
      else if (promo.type === 'category_pct') {
        const pct = Number(promo.percent) || 10;
        let eligible = 0;
        for (const line of lines) {
          if (!itemMatchesPromo(line, line.product, promo)) continue;
          eligible += line.remainingQty * line.unitPrice;
        }
        if (eligible > 0) {
          const disc = eligible * (pct / 100);
          totalDiscount += disc;
          appliedPromos.push({ id: promo.id, name: promo.name, amount: disc, badge: `-${pct}%` });
          if (!promo.stackable) nonStackableApplied = true;
        }
      }

      // 6. COUPON CODE
      else if (promo.type === 'coupon') {
        if (couponCode && promo.code && couponCode === promo.code.toUpperCase()) {
          const minAmt = Number(promo.minAmount) || 0;
          let eligible = 0;
          for (const line of lines) {
            if (!itemMatchesPromo(line, line.product, promo)) continue;
            eligible += line.lineTotal;
          }
          if (eligible >= minAmt && eligible > 0) {
            const pct = Number(promo.percent) || 10;
            const disc = eligible * (pct / 100);
            totalDiscount += disc;
            appliedPromos.push({ id: promo.id, name: promo.name, amount: disc, badge: `CUPÓN ${promo.code}` });
            if (!promo.stackable) nonStackableApplied = true;
          }
        }
      }

      // 7. PAYMENT METHOD DISCOUNT
      else if (promo.type === 'payment_pct') {
        const minAmt = Number(promo.minAmount) || 0;
        const baseAfterItemPromos = Math.max(0, subtotal - totalDiscount);
        if (promo.paymentMethod === paymentMethod && baseAfterItemPromos >= minAmt && baseAfterItemPromos > 0) {
          const pct = Number(promo.percent) || 10;
          const disc = baseAfterItemPromos * (pct / 100);
          totalDiscount += disc;
          appliedPromos.push({ id: promo.id, name: promo.name, amount: disc, badge: `PAGO -${pct}%` });
        }
      }
    }

    totalDiscount = Math.min(subtotal, Math.round(totalDiscount));
    const finalTotal = Math.max(0, Math.round(subtotal - totalDiscount));
    const feeRate = PAYMENT_FEES[paymentMethod] || 0;
    const paymentFee = Math.round(finalTotal * feeRate);
    const netRevenue = finalTotal - paymentFee;
    const netProfit = Math.round(netRevenue - costTotal);
    const netMarginPct = finalTotal > 0 ? ((netProfit / finalTotal) * 100) : 0;

    return {
      subtotal: Math.round(subtotal),
      totalDiscount,
      finalTotal,
      costTotal: Math.round(costTotal),
      paymentFee,
      netProfit,
      netMarginPct: Number(netMarginPct.toFixed(1)),
      appliedPromos,
      upsellHints: upsellHints.slice(0, 2)
    };
  }

  /**
   * Margin Guardian: validates whether a planned promo leaves healthy net margin
   * considering replacement cost and payment commission.
   */
  function evaluatePromoMargin(params) {
    const cost = Number(params.cost) || 0;
    const price = Number(params.price) || 0;
    const effectiveDiscountPct = Number(params.discountPct) || 0;
    const feePct = Number(params.feePct) ?? 2.5; // blended card/QR/cash commission

    if (price <= 0 || cost <= 0) {
      return { status: 'neutral', netMarginPct: 0, netProfit: 0, promoPrice: 0, safeMaxDiscountPct: 0, message: 'Ingresá costo y precio para auditar el margen.' };
    }

    const promoPrice = price * (1 - effectiveDiscountPct / 100);
    const fee = promoPrice * (feePct / 100);
    const netProfit = promoPrice - fee - cost;
    const netMarginPct = promoPrice > 0 ? (netProfit / promoPrice) * 100 : -100;

    // Max discount to keep at least 12% net margin
    const minPriceFor12Pct = cost / (1 - (feePct / 100) - 0.12);
    const safeMaxDiscountPct = Math.max(0, Math.floor((1 - minPriceFor12Pct / price) * 100));

    let status = 'safe';
    let message = `Margen neto saludable (${netMarginPct.toFixed(1)}%). Ganás ${global.ComercioPresets.formatARS(netProfit)} por unidad/combo.`;
    if (netMarginPct < 0) {
      status = 'loss';
      message = `¡ALERTA DE PÉRDIDA! Perdés ${global.ComercioPresets.formatARS(Math.abs(netProfit))} en cada venta. Descuento máximo seguro: ${safeMaxDiscountPct}%.`;
    } else if (netMarginPct < 12) {
      status = 'caution';
      message = `Margen ajustado (${netMarginPct.toFixed(1)}%). Útil solo para liquidar vencimientos o atraer tráfico. Máximo recomendado para rentabilidad normal: ${safeMaxDiscountPct}%.`;
    }

    return {
      status,
      promoPrice: Math.round(promoPrice),
      netProfit: Math.round(netProfit),
      netMarginPct: Number(netMarginPct.toFixed(1)),
      safeMaxDiscountPct,
      message
    };
  }

  /**
   * AI Promo Radar: inspects live inventory & sales to propose ready-to-launch promos
   * 1. Anti-Vencimiento (expiring <= 15 days)
   * 2. Anti-Clavo (no sales in >= 30 days & high tied-up capital)
   * 3. Market Basket Combo (high-margin complementary items)
   */
  function generateAIPromoSuggestions(products, promos, sales) {
    const suggestions = [];
    const today = new Date();
    const existingNames = new Set((promos || []).map(p => p.name.toLowerCase()));

    // 1. Anti-Vencimiento
    const expiring = products
      .filter(p => p.expiry && !p.paused && p.stock > 0)
      .map(p => {
        const diffDays = Math.ceil((new Date(p.expiry) - today) / (1000 * 60 * 60 * 24));
        return { product: p, diffDays };
      })
      .filter(x => x.diffDays <= 15 && x.diffDays >= 0)
      .sort((a, b) => a.diffDays - b.diffDays);

    if (expiring.length > 0) {
      const top = expiring[0];
      const p = top.product;
      const capital = Math.round(p.stock * p.cost);
      const safeDisc = evaluatePromoMargin({ cost: p.cost, price: p.price, discountPct: 25, feePct: 1.5 });
      const suggestedPct = safeDisc.status === 'loss' ? Math.max(10, safeDisc.safeMaxDiscountPct + 5) : 25;
      const name = `Liquidación Fresca: ${p.name} (-${suggestedPct}%)`;
      if (!existingNames.has(name.toLowerCase())) {
        suggestions.push({
          id: 'ai-exp-' + p.id,
          tag: 'Anti-Vencimiento',
          tone: 'promo',
          title: `Vence en ${top.diffDays} días: ${p.name}`,
          reason: `Tenés ${p.stock} u. (${global.ComercioPresets.formatARS(capital)} de costo en riesgo). Un -${suggestedPct}% liquida el lote antes del vencimiento recuperando caja.`,
          impact: `Recupera hasta ${global.ComercioPresets.formatARS(p.stock * p.price * (1 - suggestedPct / 100))}`,
          promoDraft: {
            id: 'pr-ai-' + Date.now() + '1',
            name,
            type: 'category_pct',
            active: true,
            productIds: [p.id],
            percent: suggestedPct,
            stackable: false,
            priority: 9,
            days: [0, 1, 2, 3, 4, 5, 6],
            startHour: 0,
            endHour: 24,
            redemptions: 0
          }
        });
      }
    }

    // 2. Anti-Clavo
    const slowMovers = products
      .filter(p => !p.paused && p.stock >= 5 && (p.lastSoldDaysAgo || 0) >= 30)
      .sort((a, b) => (b.stock * b.cost) - (a.stock * a.cost));

    if (slowMovers.length > 0) {
      const p = slowMovers[0];
      const tiedUp = Math.round(p.stock * p.cost);
      const audit = evaluatePromoMargin({ cost: p.cost, price: p.price, discountPct: 25, feePct: 2 });
      const name = `Anti-Clavo: 2da al 50% en ${p.name}`;
      if (!existingNames.has(name.toLowerCase())) {
        suggestions.push({
          id: 'ai-slow-' + p.id,
          tag: 'Anti-Clavo IA',
          tone: 'amber',
          title: `Capital parado (${p.lastSoldDaysAgo} días sin venta): ${p.name}`,
          reason: `${p.stock} u. inmovilizadas (${global.ComercioPresets.formatARS(tiedUp)} de costo). Activar 2da unidad al 50% equivale a -25% promedio y mantiene margen neto de ${audit.netMarginPct}%.`,
          impact: `Libera ${global.ComercioPresets.formatARS(tiedUp)} de capital`,
          promoDraft: {
            id: 'pr-ai-' + Date.now() + '2',
            name,
            type: 'second_pct',
            active: true,
            productIds: [p.id],
            percent: 50,
            stackable: false,
            priority: 8,
            days: [0, 1, 2, 3, 4, 5, 6],
            startHour: 0,
            endHour: 24,
            redemptions: 0
          }
        });
      }
    }

    // 3. Market Basket Combo (pair top seller with high-margin complement)
    const activeNonWeight = products.filter(p => !p.paused && !p.byWeight && p.stock > 3);
    if (activeNonWeight.length >= 2) {
      // Find fideos+salsa or highest dailyAvg pair not already in a combo
      const pairA = activeNonWeight.find(p => /fideo|pasta|jean|granola|látex/i.test(p.name)) || activeNonWeight[0];
      const pairB = activeNonWeight.find(p => p.id !== pairA.id && /salsa|tomate|remera|leche|rodillo|agua/i.test(p.name)) || activeNonWeight[1];
      if (pairA && pairB) {
        const regular = pairA.price + pairB.price;
        const comboPrice = Math.round((regular * 0.90) / 50) * 50;
        const costSum = pairA.cost + pairB.cost;
        const marginPct = ((comboPrice - costSum) / comboPrice * 100).toFixed(1);
        const name = `Combo Inteligente: ${pairA.name.split(' ').slice(0, 2).join(' ')} + ${pairB.name.split(' ').slice(0, 2).join(' ')}`;
        if (!existingNames.has(name.toLowerCase())) {
          suggestions.push({
            id: 'ai-combo-' + pairA.id + pairB.id,
            tag: 'Combo Rentable',
            tone: 'emerald',
            title: `Subí el ticket promedio con pack cruzado`,
            reason: `Combinando ${pairA.name} + ${pairB.name} a ${global.ComercioPresets.formatARS(comboPrice)} (antes ${global.ComercioPresets.formatARS(regular)}), conservás ${marginPct}% de margen bruto y acelerás la rotación.`,
            impact: `+18% ticket promedio estimado`,
            promoDraft: {
              id: 'pr-ai-' + Date.now() + '3',
              name,
              type: 'combo',
              active: true,
              productIds: [pairA.id, pairB.id],
              comboPrice,
              stackable: false,
              priority: 9,
              days: [0, 1, 2, 3, 4, 5, 6],
              startHour: 0,
              endHour: 24,
              redemptions: 0
            }
          });
        }
      }
    }

    return suggestions;
  }

  /**
   * Generate WhatsApp / Instagram copy for a promotion
   */
  function buildPromoCopy(promo, storeName, products) {
    const productMap = new Map(products.map(p => [p.id, p]));
    let detail = '';
    if (promo.type === 'combo' && promo.productIds) {
      const names = promo.productIds.map(id => productMap.get(id)?.name).filter(Boolean).join(' + ');
      const regular = promo.productIds.reduce((s, id) => s + (productMap.get(id)?.price || 0), 0);
      detail = `🔥 *${promo.name}*\nIncluye: ${names}\nAntes: ~${global.ComercioPresets.formatARS(regular)}~ → *HOY ${global.ComercioPresets.formatARS(promo.comboPrice)}*`;
    } else if (promo.type === 'nxm') {
      detail = `🔥 *${promo.name}*\nLlevás ${promo.buyQty} y pagás solo ${promo.payQty}. ¡Automático en caja!`;
    } else if (promo.type === 'second_pct') {
      detail = `⚡ *${promo.name}*\nLlevando 2 unidades, la segunda tiene *${promo.percent}% OFF*.`;
    } else if (promo.type === 'coupon') {
      detail = `🎟️ *${promo.name}*\nMostrá el código *${promo.code}* en mostrador o por WhatsApp y obtené *${promo.percent}% OFF*.`;
    } else if (promo.type === 'payment_pct') {
      detail = `💵 *${promo.name}*\nPagando con ${promo.paymentMethod} tenés *${promo.percent}% OFF* en el acto.`;
    } else {
      detail = `🏷️ *${promo.name}*\n*${promo.percent}% OFF* por tiempo limitado.`;
    }

    return `¡Hola! Pasamos a avisarte la promo activa en *${storeName}* 👇\n\n${detail}\n\n📍 Te esperamos hoy o pedilo directo por acá y te lo separamos.`;
  }

  /**
   * Render a crisp downloadable 1080x1350 retail promo poster on HTML5 Canvas
   */
  function renderPromoFlyerCanvas(canvas, promo, store) {
    const ctx = canvas.getContext('2d');
    const W = 1080;
    const H = 1350;
    canvas.width = W;
    canvas.height = H;

    // Background ivory
    ctx.fillStyle = '#F6F4EF';
    ctx.fillRect(0, 0, W, H);

    // Top dark forest editorial header
    ctx.fillStyle = '#111D18';
    ctx.fillRect(0, 0, W, 380);

    // Subtle decorative terracotta band
    ctx.fillStyle = '#D95D39';
    ctx.fillRect(72, 344, 180, 12);

    // Store Name
    ctx.fillStyle = '#A9BBB2';
    ctx.font = '600 32px "Plus Jakarta Sans", sans-serif';
    ctx.fillText((store.storeName || 'MI COMERCIO').toUpperCase(), 72, 118);

    // Promo Tag
    ctx.fillStyle = '#FFFFFF';
    ctx.font = '800 72px "Plus Jakarta Sans", sans-serif';
    const headline = promo.type === 'nxm'
      ? `OFERTA ${promo.buyQty}x${promo.payQty}`
      : promo.type === 'combo'
      ? 'COMBO DEL DÍA'
      : promo.type === 'coupon'
      ? `CUPÓN ${promo.code}`
      : `PROMO ${promo.percent || 20}% OFF`;
    ctx.fillText(headline, 72, 232);

    ctx.fillStyle = '#7AE5C2';
    ctx.font = '600 30px "Plus Jakarta Sans", sans-serif';
    ctx.fillText('APLICACIÓN AUTOMÁTICA EN MOSTRADOR · STOCK LIMITADO', 72, 298);

    // Central white card
    ctx.fillStyle = '#FFFFFF';
    roundRect(ctx, 72, 440, W - 144, 620, 32);
    ctx.fill();
    ctx.strokeStyle = 'rgba(17,29,24,0.12)';
    ctx.lineWidth = 3;
    ctx.stroke();

    // Promo title wrapped
    ctx.fillStyle = '#111D18';
    ctx.font = '800 56px "Plus Jakarta Sans", sans-serif';
    wrapText(ctx, promo.name, 128, 540, W - 256, 68);

    // Price / highlight
    ctx.fillStyle = '#0E7C5B';
    ctx.font = '800 112px "JetBrains Mono", monospace';
    let bigMetric = '';
    if (promo.type === 'combo') {
      bigMetric = global.ComercioPresets.formatARS(promo.comboPrice);
    } else if (promo.type === 'nxm') {
      bigMetric = `${promo.buyQty} x ${promo.payQty}`;
    } else if (promo.type === 'second_pct') {
      bigMetric = `2da -${promo.percent}%`;
    } else {
      bigMetric = `-${promo.percent || 15}% OFF`;
    }
    ctx.fillText(bigMetric, 128, 845);

    // Subtext inside card
    ctx.fillStyle = '#4B5B53';
    ctx.font = '500 32px "Plus Jakarta Sans", sans-serif';
    const sub = promo.type === 'payment_pct'
      ? `Válido abonando en ${promo.paymentMethod} · Mínimo ${global.ComercioPresets.formatARS(promo.minAmount || 0)}`
      : promo.type === 'coupon'
      ? `Mencioná el código ${promo.code} al pasar por caja`
      : 'Válido en local y pedidos por WhatsApp hasta agotar stock';
    wrapText(ctx, sub, 128, 930, W - 256, 44);

    // Bottom footer strip
    ctx.fillStyle = '#111D18';
    roundRect(ctx, 72, 1110, W - 144, 165, 24);
    ctx.fill();

    ctx.fillStyle = '#F6F4EF';
    ctx.font = '700 34px "Plus Jakarta Sans", sans-serif';
    ctx.fillText(store.storeName || 'ComercioIA', 124, 1180);

    ctx.fillStyle = '#A9BBB2';
    ctx.font = '500 28px "Plus Jakarta Sans", sans-serif';
    ctx.fillText(`${store.city || 'Argentina'} · Pedidos por WhatsApp`, 124, 1230);

    // Brand badge right
    ctx.fillStyle = '#0E7C5B';
    roundRect(ctx, W - 360, 1152, 240, 82, 16);
    ctx.fill();
    ctx.fillStyle = '#FFFFFF';
    ctx.font = '700 28px "Plus Jakarta Sans", sans-serif';
    ctx.fillText('¡APROVECHÁ!', W - 332, 1204);
  }

  function roundRect(ctx, x, y, w, h, r) {
    ctx.beginPath();
    ctx.moveTo(x + r, y);
    ctx.arcTo(x + w, y, x + w, y + h, r);
    ctx.arcTo(x + w, y + h, x, y + h, r);
    ctx.arcTo(x, y + h, x, y, r);
    ctx.arcTo(x, y, x + w, y, r);
    ctx.closePath();
  }

  function wrapText(ctx, text, x, y, maxWidth, lineHeight) {
    const words = String(text).split(' ');
    let line = '';
    let cy = y;
    for (let n = 0; n < words.length; n++) {
      const testLine = line + words[n] + ' ';
      const metrics = ctx.measureText(testLine);
      if (metrics.width > maxWidth && n > 0) {
        ctx.fillText(line.trim(), x, cy);
        line = words[n] + ' ';
        cy += lineHeight;
      } else {
        line = testLine;
      }
    }
    ctx.fillText(line.trim(), x, cy);
  }

  global.ComercioPromoEngine = {
    PAYMENT_FEES,
    isPromoActiveNow,
    evaluateCart,
    evaluatePromoMargin,
    generateAIPromoSuggestions,
    buildPromoCopy,
    renderPromoFlyerCanvas
  };
})(window);
