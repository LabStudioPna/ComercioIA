/* ==========================================================================
   ComercioIA — Real Camera Barcode Scanner, Smart Lookup & Barcode Labels
   Dual Engine: Native BarcodeDetector (Offline) + ZXing Fallback (iOS/FF)
   Includes: POS Beep, Torch/Camera Switch, Photo Decode, Open Food Facts
   Auto-Identification, Scale EAN-13 (20-29) Parser & Pure-JS EAN-13/Code128 SVG
   ========================================================================== */

(function (global) {
  'use strict';

  const MUTE_KEY = 'comercioia_scanner_mute_v1';
  const ZXING_CDNS = [
    'https://cdn.jsdelivr.net/npm/@zxing/library@0.21.3/umd/index.min.js',
    'https://unpkg.com/@zxing/library@0.21.3/umd/index.min.js'
  ];

  const WANTED_FORMATS = [
    'ean_13', 'ean_8', 'upc_a', 'upc_e',
    'code_128', 'code_39', 'code_93', 'itf', 'codabar', 'qr_code'
  ];

  let audioCtx = null;
  let zxingLoadPromise = null;
  let zxingReader = null;
  let nativeDetector = null;
  const lookupCache = new Map();

  /* -------------------- Audio & Haptic Feedback -------------------- */
  function isMuted() {
    try { return localStorage.getItem(MUTE_KEY) === '1'; } catch (e) { return false; }
  }

  function setMuted(muted) {
    try { localStorage.setItem(MUTE_KEY, muted ? '1' : '0'); } catch (e) { /* ignore */ }
  }

  function unlockAudio() {
    try {
      const AC = global.AudioContext || global.webkitAudioContext;
      if (!AC) return;
      if (!audioCtx) audioCtx = new AC();
      if (audioCtx.state === 'suspended') audioCtx.resume().catch(() => {});
    } catch (e) { /* ignore */ }
  }

  function playBeep(kind) {
    if (isMuted()) return;
    try {
      unlockAudio();
      if (!audioCtx) return;
      const now = audioCtx.currentTime;

      const tone = (freq, startOffset, duration, gainVal, type) => {
        const osc = audioCtx.createOscillator();
        const gain = audioCtx.createGain();
        osc.type = type || 'sine';
        osc.frequency.setValueAtTime(freq, now + startOffset);
        gain.gain.setValueAtTime(0.0001, now + startOffset);
        gain.gain.exponentialRampToValueAtTime(gainVal, now + startOffset + 0.01);
        gain.gain.exponentialRampToValueAtTime(0.0001, now + startOffset + duration);
        osc.connect(gain);
        gain.connect(audioCtx.destination);
        osc.start(now + startOffset);
        osc.stop(now + startOffset + duration + 0.02);
      };

      if (kind === 'new') {
        // Soft rising double chirp: new barcode ready to register
        tone(740, 0, 0.09, 0.14, 'triangle');
        tone(988, 0.11, 0.13, 0.16, 'triangle');
      } else if (kind === 'error') {
        // Low buzz
        tone(280, 0, 0.14, 0.16, 'sawtooth');
      } else {
        // Crisp supermarket POS beep
        tone(1760, 0, 0.095, 0.18, 'sine');
      }
    } catch (e) { /* ignore */ }
  }

  function vibrate(pattern) {
    try {
      if (navigator.vibrate) navigator.vibrate(pattern || 55);
    } catch (e) { /* ignore */ }
  }

  /* -------------------- Barcode Analysis & Scale (Balanza) -------------------- */
  function computeEan13CheckDigit(digits12) {
    const clean = String(digits12).replace(/\D/g, '').slice(0, 12);
    if (clean.length !== 12) return null;
    let sum = 0;
    for (let i = 0; i < 12; i++) {
      const n = Number(clean[i]);
      sum += i % 2 === 0 ? n : n * 3;
    }
    return String((10 - (sum % 10)) % 10);
  }

  function generateValidEan13(prefix) {
    const basePrefix = String(prefix || '290').replace(/\D/g, '').slice(0, 6);
    let body = basePrefix;
    while (body.length < 12) {
      body += String(Math.floor(Math.random() * 10));
    }
    return body + computeEan13CheckDigit(body);
  }

  function analyzeBarcode(rawCode) {
    const code = String(rawCode || '').trim();
    const digits = code.replace(/\D/g, '');
    const info = {
      code,
      isNumeric: /^\d+$/.test(code),
      formatHint: 'SKU',
      origin: '',
      isScaleLabel: false,
      scalePlu: null,
      scaleWeightKg: null
    };

    if (digits.length === 13 && info.isNumeric) {
      info.formatHint = 'EAN-13';
      const p2 = Number(digits.slice(0, 2));
      const p3 = digits.slice(0, 3);
      if (p3 === '779') info.origin = 'Argentina (GS1 779)';
      else if (p3 === '789' || p3 === '790') info.origin = 'Brasil';
      else if (p3 === '773') info.origin = 'Uruguay';
      else if (p3 === '780') info.origin = 'Chile';
      else if (p3 === '784') info.origin = 'Paraguay';
      else if (p3 === '770' || p3 === '771') info.origin = 'Colombia';
      else if (p3 === '750') info.origin = 'México';
      else if (p2 >= 84 && p2 <= 84) info.origin = 'España';
      else if (p2 >= 20 && p2 <= 29) {
        info.origin = 'Etiqueta interna / Balanza';
        info.isScaleLabel = true;
        // Standard AR/Mercosur scale format: 20 PPPPP WWWWW C (grams in digits 7..12)
        const plu = digits.slice(2, 7);
        const rawWeight = Number(digits.slice(7, 12));
        if (rawWeight > 0 && rawWeight < 50000) {
          info.scalePlu = plu;
          info.scaleWeightKg = Number((rawWeight / 1000).toFixed(3));
        }
      }
    } else if (digits.length === 8 && info.isNumeric) {
      info.formatHint = 'EAN-8';
    } else if (digits.length === 12 && info.isNumeric) {
      info.formatHint = 'UPC-A';
    } else if (code.length > 0) {
      info.formatHint = 'CODE-128';
    }
    return info;
  }

  /* -------------------- Online Smart Product Auto-Identification -------------------- */
  function inferCategoryFromTags(tags, availableCategories) {
    const cats = Array.isArray(availableCategories) ? availableCategories : [];
    if (!cats.length || !Array.isArray(tags) || !tags.length) return null;
    const joined = tags.join(' ').toLowerCase();
    const rules = [
      { match: /beverages|sodas|waters|juices|beers|wines|alcohol|drinks|gaseosa|bebida|agua|cerveza|vino/, kw: ['bebida', 'trago', 'licor'] },
      { match: /dairies|milks|yogurts|cheeses|butters|lacteo|leche|yogur|queso/, kw: ['lácteo', 'lacteo', 'fiambrer', 'queso'] },
      { match: /snacks|chips|crisps|biscuits|cookies|chocolates|candies|alfajor|golosina|galletita/, kw: ['snack', 'kiosco', 'golosina', 'dulce', 'almac'] },
      { match: /cleaning|detergents|soaps|hygiene|shampoo|limpieza|higiene|perfumer/, kw: ['limpieza', 'higiene', 'perfum'] },
      { match: /meats|hams|sausages|cold-cuts|fiambre|jamon|salame/, kw: ['fiambrer', 'carnic'] },
      { match: /cereals|pastas|oils|sauces|flours|rice|yerba|mate|coffee|tea|tea-bags|fideos|aceite|arroz|cafe/, kw: ['almac', 'despensa', 'dietét', 'dietet', 'secos'] },
      { match: /nuts|seeds|dried-fruits|legumes|organic|gluten-free|frutos|semillas/, kw: ['dietét', 'dietet', 'fruto', 'semilla', 'natural'] }
    ];
    for (const r of rules) {
      if (r.match.test(joined)) {
        const found = cats.find(c => r.kw.some(k => c.toLowerCase().includes(k)));
        if (found) return found;
      }
    }
    return null;
  }

  async function lookupOnlineProduct(code, availableCategories) {
    const clean = String(code || '').trim();
    if (!/^\d{8,14}$/.test(clean) || !navigator.onLine) return null;
    if (lookupCache.has(clean)) return lookupCache.get(clean);

    const ctrl = typeof AbortController !== 'undefined' ? new AbortController() : null;
    const timer = ctrl ? setTimeout(() => ctrl.abort(), 3200) : null;

    try {
      const url = `https://world.openfoodfacts.org/api/v2/product/${encodeURIComponent(clean)}.json?fields=product_name,product_name_es,brands,quantity,categories_tags`;
      const res = await fetch(url, { signal: ctrl?.signal });
      if (!res.ok) return null;
      const data = await res.json();
      if (data && data.status === 1 && data.product) {
        const p = data.product;
        const baseName = (p.product_name_es || p.product_name || '').trim();
        const brand = (p.brands || '').split(',')[0].trim();
        const qty = (p.quantity || '').trim();
        let fullName = baseName;
        if (brand && fullName && !fullName.toLowerCase().includes(brand.toLowerCase())) {
          fullName = `${fullName} ${brand}`;
        } else if (!fullName && brand) {
          fullName = brand;
        }
        if (qty && fullName && !fullName.toLowerCase().includes(qty.toLowerCase())) {
          fullName = `${fullName} ${qty}`;
        }
        if (!fullName) return null;
        const result = {
          name: fullName.slice(0, 90),
          brand,
          quantity: qty,
          suggestedCategory: inferCategoryFromTags(p.categories_tags, availableCategories),
          source: 'Open Food Facts'
        };
        lookupCache.set(clean, result);
        return result;
      }
    } catch (e) {
      // Offline or timeout — fail silently, never block POS
    } finally {
      if (timer) clearTimeout(timer);
    }
    return null;
  }

  /* -------------------- Decoder Engines (Native + ZXing Fallback) -------------------- */
  async function getNativeDetector() {
    if (nativeDetector !== null) return nativeDetector || null;
    if (!('BarcodeDetector' in global)) {
      nativeDetector = false;
      return null;
    }
    try {
      const supported = typeof global.BarcodeDetector.getSupportedFormats === 'function'
        ? await global.BarcodeDetector.getSupportedFormats()
        : WANTED_FORMATS;
      const usable = WANTED_FORMATS.filter(f => supported.includes(f));
      if (!usable.length) {
        nativeDetector = false;
        return null;
      }
      nativeDetector = new global.BarcodeDetector({ formats: usable });
      return nativeDetector;
    } catch (e) {
      nativeDetector = false;
      return null;
    }
  }

  function loadZxingLibrary() {
    if (global.ZXing && global.ZXing.MultiFormatReader) return Promise.resolve(global.ZXing);
    if (zxingLoadPromise) return zxingLoadPromise;

    zxingLoadPromise = new Promise((resolve, reject) => {
      let idx = 0;
      function tryNext() {
        if (idx >= ZXING_CDNS.length) {
          zxingLoadPromise = null;
          reject(new Error('No se pudo cargar el lector alternativo (sin conexión)'));
          return;
        }
        const script = document.createElement('script');
        script.src = ZXING_CDNS[idx++];
        script.async = true;
        script.onload = () => {
          if (global.ZXing && global.ZXing.MultiFormatReader) resolve(global.ZXing);
          else tryNext();
        };
        script.onerror = () => tryNext();
        document.head.appendChild(script);
      }
      tryNext();
    });
    return zxingLoadPromise;
  }

  async function getZxingReader() {
    if (zxingReader) return zxingReader;
    const ZXing = await loadZxingLibrary();
    const hints = new Map();
    const formats = [
      ZXing.BarcodeFormat.EAN_13,
      ZXing.BarcodeFormat.EAN_8,
      ZXing.BarcodeFormat.UPC_A,
      ZXing.BarcodeFormat.UPC_E,
      ZXing.BarcodeFormat.CODE_128,
      ZXing.BarcodeFormat.CODE_39,
      ZXing.BarcodeFormat.CODE_93,
      ZXing.BarcodeFormat.ITF,
      ZXing.BarcodeFormat.CODABAR,
      ZXing.BarcodeFormat.QR_CODE
    ].filter(Boolean);
    hints.set(ZXing.DecodeHintType.POSSIBLE_FORMATS, formats);
    hints.set(ZXing.DecodeHintType.TRY_HARDER, true);
    const reader = new ZXing.MultiFormatReader();
    reader.setHints(hints);
    zxingReader = { ZXing, reader };
    return zxingReader;
  }

  function decodeCanvasWithZxing(canvas, zx) {
    try {
      const source = new zx.ZXing.HTMLCanvasElementLuminanceSource(canvas);
      const bitmap = new zx.ZXing.BinaryBitmap(new zx.ZXing.HybridBinarizer(source));
      const res = zx.reader.decode(bitmap);
      if (res && res.getText) {
        return { rawValue: res.getText(), format: String(res.getBarcodeFormat?.() || 'BARCODE') };
      }
    } catch (e) {
      // NotFoundException on normal frames
    }
    return null;
  }

  async function decodeImageFile(file) {
    if (!file) throw new Error('Archivo no válido');
    const imgUrl = URL.createObjectURL(file);
    try {
      const img = await new Promise((resolve, reject) => {
        const el = new Image();
        el.onload = () => resolve(el);
        el.onerror = () => reject(new Error('No se pudo leer la imagen'));
        el.src = imgUrl;
      });

      const maxDim = 1400;
      const scale = Math.min(1, maxDim / Math.max(img.naturalWidth || 1, img.naturalHeight || 1));
      const w = Math.max(1, Math.round((img.naturalWidth || 640) * scale));
      const h = Math.max(1, Math.round((img.naturalHeight || 480) * scale));
      const canvas = document.createElement('canvas');
      canvas.width = w;
      canvas.height = h;
      const ctx = canvas.getContext('2d', { willReadFrequently: true });
      ctx.drawImage(img, 0, 0, w, h);

      // 1. Try native BarcodeDetector
      const det = await getNativeDetector();
      if (det) {
        try {
          const hits = await det.detect(canvas);
          if (hits && hits.length && hits[0].rawValue) {
            return { rawValue: hits[0].rawValue.trim(), format: hits[0].format || 'barcode' };
          }
        } catch (e) { /* continue to ZXing */ }
      }

      // 2. Try ZXing (full frame, then center band, then 90° rotated)
      const zx = await getZxingReader();
      let hit = decodeCanvasWithZxing(canvas, zx);
      if (hit) return hit;

      // Center horizontal crop (great for 1D EAN barcodes)
      const band = document.createElement('canvas');
      band.width = w;
      band.height = Math.max(1, Math.round(h * 0.45));
      band.getContext('2d', { willReadFrequently: true })
        .drawImage(canvas, 0, Math.round(h * 0.275), w, band.height, 0, 0, w, band.height);
      hit = decodeCanvasWithZxing(band, zx);
      if (hit) return hit;

      // 90 deg rotation (vertical barcode)
      const rot = document.createElement('canvas');
      rot.width = h;
      rot.height = w;
      const rctx = rot.getContext('2d', { willReadFrequently: true });
      rctx.translate(h / 2, w / 2);
      rctx.rotate(Math.PI / 2);
      rctx.drawImage(canvas, -w / 2, -h / 2);
      hit = decodeCanvasWithZxing(rot, zx);
      if (hit) return hit;

      return null;
    } finally {
      URL.revokeObjectURL(imgUrl);
    }
  }

  /* -------------------- Live Camera Controller -------------------- */
  function createCameraSession(videoEl, callbacks) {
    let stream = null;
    let track = null;
    let running = false;
    let paused = false;
    let rafId = null;
    let lastTick = 0;
    let engineLabel = '';
    let devices = [];
    let currentDeviceIndex = -1;
    let torchOn = false;
    let torchSupported = false;
    let lastCode = '';
    let lastCodeAt = 0;
    let workCanvas = document.createElement('canvas');
    let workCtx = workCanvas.getContext('2d', { willReadFrequently: true });

    async function refreshDevices() {
      if (!navigator.mediaDevices?.enumerateDevices) return [];
      try {
        const all = await navigator.mediaDevices.enumerateDevices();
        devices = all.filter(d => d.kind === 'videoinput');
        // Prefer rear/back/environment cameras ordered cleanly
        const currentId = track?.getSettings?.().deviceId;
        if (currentId) {
          currentDeviceIndex = devices.findIndex(d => d.deviceId === currentId);
        }
        callbacks.onDevicesChange?.(devices, currentDeviceIndex);
      } catch (e) { /* ignore */ }
      return devices;
    }

    function stopTracks() {
      if (rafId) { cancelAnimationFrame(rafId); rafId = null; }
      torchOn = false;
      torchSupported = false;
      if (stream) {
        stream.getTracks().forEach(t => { try { t.stop(); } catch (e) {} });
        stream = null;
        track = null;
      }
      if (videoEl) {
        try { videoEl.pause(); videoEl.srcObject = null; } catch (e) {}
      }
    }

    async function waitForVideoReady(el, timeoutMs) {
      if (el.readyState >= 2 && el.videoWidth > 0) return true;
      return new Promise((resolve) => {
        let done = false;
        const finish = (ok) => {
          if (done) return;
          done = true;
          clearTimeout(timer);
          el.removeEventListener('loadedmetadata', onReady);
          el.removeEventListener('loadeddata', onReady);
          el.removeEventListener('canplay', onReady);
          resolve(ok);
        };
        const onReady = () => {
          if (el.videoWidth > 0 || el.readyState >= 2) finish(true);
        };
        el.addEventListener('loadedmetadata', onReady);
        el.addEventListener('loadeddata', onReady);
        el.addEventListener('canplay', onReady);
        const timer = setTimeout(() => finish(el.readyState >= 2 || el.videoWidth > 0), timeoutMs || 3500);
      });
    }

    async function ensurePlaying() {
      if (!videoEl || !stream) return false;
      videoEl.muted = true;
      videoEl.defaultMuted = true;
      videoEl.playsInline = true;
      videoEl.setAttribute('playsinline', '');
      videoEl.setAttribute('webkit-playsinline', '');
      videoEl.setAttribute('muted', '');
      videoEl.setAttribute('autoplay', '');
      try {
        await videoEl.play();
        return !videoEl.paused;
      } catch (e) {
        return false;
      }
    }

    async function start(deviceId) {
      stopTracks();
      running = true;
      paused = false;

      if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
        running = false;
        callbacks.onError?.('Tu navegador no permite acceso directo a la cámara (verificá usar HTTPS). Podés usar "Sacar foto al código" o escribirlo manual.');
        return false;
      }

      // 3-tier constraint cascade: avoids Samsung A-series Camera2 OverconstrainedError & front-cam fallback
      const candidates = deviceId
        ? [
            { deviceId: { exact: deviceId }, width: { ideal: 1280 }, height: { ideal: 720 } },
            { deviceId: { exact: deviceId } }
          ]
        : [
            { facingMode: { ideal: 'environment' }, width: { ideal: 1280 }, height: { ideal: 720 } },
            { facingMode: 'environment' },
            true
          ];

      let lastErr = null;
      for (const vc of candidates) {
        try {
          stream = await navigator.mediaDevices.getUserMedia({ video: vc, audio: false });
          if (stream && stream.getVideoTracks().length > 0) break;
        } catch (err) {
          lastErr = err;
          // If permission was explicitly denied, don't re-prompt endlessly
          if (err && (err.name === 'NotAllowedError' || err.name === 'PermissionDeniedError')) break;
        }
      }

      if (!running) {
        // User closed modal while permission dialog was open
        stopTracks();
        return false;
      }

      if (!stream || !stream.getVideoTracks().length) {
        running = false;
        const name = lastErr?.name || '';
        const msg = (name === 'NotAllowedError' || name === 'PermissionDeniedError')
          ? 'Permiso de cámara denegado. Habilitalo en el candado de la barra de Chrome o usá "Sacar foto al código".'
          : name === 'NotFoundError' || name === 'DevicesNotFoundError'
          ? 'No se detectó cámara disponible. Podés usar lector USB, foto o ingreso manual.'
          : name === 'NotReadableError' || name === 'TrackStartError'
          ? 'La cámara está ocupada por otra app. Cerrá otras apps que usen la cámara y tocá "Reintentar cámara".'
          : `No se pudo abrir la cámara (${name || 'sin respuesta'}). Tocá "Reintentar" o usá "Sacar foto al código".`;
        callbacks.onError?.(msg, { recoverable: true, code: name });
        return false;
      }

      // Attach stream cleanly & wait for metadata BEFORE playback (crucial on Android Chrome / Samsung)
      videoEl.muted = true;
      videoEl.defaultMuted = true;
      videoEl.playsInline = true;
      videoEl.setAttribute('playsinline', '');
      videoEl.setAttribute('webkit-playsinline', '');
      videoEl.setAttribute('muted', '');
      videoEl.setAttribute('autoplay', '');
      videoEl.srcObject = stream;

      await waitForVideoReady(videoEl, 3500);
      let playing = await ensurePlaying();
      if (!playing) {
        // Retry once after short frame settle (post-permission dialog gesture race on Android)
        await new Promise(r => setTimeout(r, 180));
        playing = await ensurePlaying();
      }
      if (!playing) {
        callbacks.onPlaybackBlocked?.();
      }

      track = stream.getVideoTracks()[0] || null;
      if (track) {
        track.addEventListener('ended', () => {
          if (running) {
            callbacks.onError?.('La cámara se detuvo. Tocá "Reintentar cámara" para volver a activarla.', { recoverable: true });
          }
        });
        try {
          const caps = track.getCapabilities ? track.getCapabilities() : {};
          torchSupported = Boolean(caps && caps.torch);
        } catch (e) { torchSupported = false; }
      }
      callbacks.onTorchChange?.(torchOn, torchSupported);
      await refreshDevices();

      // Prepare detection engine (native first, automatic ZXing fallback if unsupported or throws)
      let detector = await getNativeDetector();
      let zx = null;
      let nativeErrors = 0;
      if (detector) {
        engineLabel = 'Motor nativo (rápido · offline)';
      } else {
        callbacks.onStatus?.('Cargando motor lector compatible...');
        try {
          zx = await getZxingReader();
          engineLabel = 'Motor ZXing multi-formato';
        } catch (e) {
          callbacks.onError?.('Cámara abierta, pero sin conexión para cargar el lector ZXing. Usá "Sacar foto" o ingreso manual.', { recoverable: true });
          return false;
        }
      }
      callbacks.onStatus?.(playing ? `Cámara activa · ${engineLabel}` : 'Tocá la pantalla de la cámara para activar el video');

      // Apply continuous autofocus only AFTER video is confirmed playing (avoids Samsung Camera2 stall)
      if (playing && track) {
        setTimeout(() => {
          try {
            if (!running || !track) return;
            const caps = track.getCapabilities ? track.getCapabilities() : {};
            if (caps && Array.isArray(caps.focusMode) && caps.focusMode.includes('continuous')) {
              track.applyConstraints({ advanced: [{ focusMode: 'continuous' }] }).catch(() => {});
            }
          } catch (_) {}
        }, 600);
      }

      let busy = false;
      const scanLoop = async (ts) => {
        if (!running) return;
        rafId = requestAnimationFrame(scanLoop);
        if (paused || busy || !videoEl || videoEl.readyState < 2 || videoEl.videoWidth === 0) return;
        if (ts - lastTick < 110) return; // ~9 FPS keeps phones cool and snappy
        lastTick = ts;
        busy = true;
        try {
          let hit = null;
          if (detector) {
            try {
              const found = await detector.detect(videoEl);
              nativeErrors = 0;
              if (found && found.length && found[0].rawValue) {
                hit = { rawValue: found[0].rawValue.trim(), format: found[0].format || 'barcode' };
              }
            } catch (detErr) {
              nativeErrors++;
              // Some Android builds expose BarcodeDetector API without ML Kit backend -> hot-swap to ZXing
              if (nativeErrors >= 3) {
                detector = null;
                nativeDetector = false;
                callbacks.onStatus?.('Activando motor lector ZXing...');
                try {
                  zx = await getZxingReader();
                  engineLabel = 'Motor ZXing multi-formato';
                  callbacks.onStatus?.(`Cámara activa · ${engineLabel}`);
                } catch (_) {}
              }
            }
          } else if (zx) {
            const vw = videoEl.videoWidth || 640;
            const vh = videoEl.videoHeight || 480;
            const cw = Math.min(720, Math.round(vw * 0.88));
            const ch = Math.min(420, Math.round(vh * 0.56));
            const sx = Math.round((vw - vw * 0.88) / 2);
            const sy = Math.round((vh - vh * 0.56) / 2);
            if (workCanvas.width !== cw || workCanvas.height !== ch) {
              workCanvas.width = cw;
              workCanvas.height = ch;
            }
            workCtx.drawImage(videoEl, sx, sy, Math.round(vw * 0.88), Math.round(vh * 0.56), 0, 0, cw, ch);
            hit = decodeCanvasWithZxing(workCanvas, zx);
          }

          if (hit && hit.rawValue) {
            const now = Date.now();
            if (hit.rawValue !== lastCode || now - lastCodeAt > 1600) {
              lastCode = hit.rawValue;
              lastCodeAt = now;
              callbacks.onDetect?.(hit.rawValue, hit.format);
            }
          }
        } catch (e) {
          // Ignore transient frame decode errors
        } finally {
          busy = false;
        }
      };
      rafId = requestAnimationFrame(scanLoop);
      return true;
    }

    async function toggleTorch() {
      if (!track || !torchSupported) return false;
      try {
        torchOn = !torchOn;
        await track.applyConstraints({ advanced: [{ torch: torchOn }] });
        callbacks.onTorchChange?.(torchOn, torchSupported);
        return torchOn;
      } catch (e) {
        torchOn = false;
        callbacks.onTorchChange?.(false, false);
        return false;
      }
    }

    async function switchCamera() {
      if (devices.length < 2) await refreshDevices();
      if (devices.length < 2) return false;
      currentDeviceIndex = (currentDeviceIndex + 1) % devices.length;
      const next = devices[currentDeviceIndex];
      return start(next.deviceId);
    }

    function pause() { paused = true; }
    function resume() {
      paused = false;
      lastCodeAt = 0;
    }
    function stop() {
      running = false;
      paused = false;
      stopTracks();
    }

    return { start, stop, pause, resume, ensurePlaying, toggleTorch, switchCamera, isRunning: () => running };
  }

  /* -------------------- Pure-JS Offline Barcode SVG Generator -------------------- */
  // Spec-compliant EAN-13 (L/G/R parity) + Code 128B fallback for alphanumeric SKUs
  const EAN_L = ['0001101', '0011001', '0010011', '0111101', '0100011', '0110001', '0101111', '0111011', '0110111', '0001011'];
  const EAN_G = ['0100111', '0110011', '0011011', '0100001', '0011101', '0111001', '0000101', '0010001', '0001001', '0010111'];
  const EAN_R = ['1110010', '1100110', '1101100', '1000010', '1011100', '1001110', '1010000', '1000100', '1001000', '1110100'];
  const EAN_PARITY = ['LLLLLL', 'LLGLGG', 'LLGGLG', 'LLGGGL', 'LGLLGG', 'LGGLLG', 'LGGGLL', 'LGLGLG', 'LGLGGL', 'LGGLGL'];

  const CODE128_PATTERNS = [
    '212222','222122','222221','121223','121322','131222','122213','122312','132212','221213',
    '221312','231212','112232','122132','122231','113222','123122','123221','223211','221132',
    '221231','213212','223112','312131','311222','321122','321221','312212','322112','322211',
    '212123','212321','232121','111323','131123','131321','112313','132113','132311','211313',
    '231113','231311','112133','112331','132131','113123','113321','133121','313121','211331',
    '231131','213113','213311','213131','311123','311321','331121','312113','312311','332111',
    '314111','221411','431111','111224','111422','121124','121421','141122','141221','112214',
    '112412','122114','122411','142112','142211','241211','221114','413111','241112','134111',
    '111242','121142','121241','114212','124112','124211','411212','421112','421211','212141',
    '214121','412121','111143','111341','131141','114113','114311','411113','411311','113141',
    '114131','311141','411131','211412','211214','211232','2331112'
  ];

  function encodeEan13Bits(code13) {
    const first = Number(code13[0]);
    const parity = EAN_PARITY[first];
    let bits = '101'; // Left guard
    for (let i = 1; i <= 6; i++) {
      const d = Number(code13[i]);
      bits += parity[i - 1] === 'L' ? EAN_L[d] : EAN_G[d];
    }
    bits += '01010'; // Center guard
    for (let i = 7; i <= 12; i++) {
      bits += EAN_R[Number(code13[i])];
    }
    bits += '101'; // Right guard
    return bits;
  }

  function encodeCode128Bits(text) {
    const safe = String(text || '').replace(/[^\x20-\x7E]/g, '').slice(0, 32) || '000000';
    const codes = [104]; // Start Code B
    let checksum = 104;
    for (let i = 0; i < safe.length; i++) {
      const v = safe.charCodeAt(i) - 32;
      codes.push(v);
      checksum += v * (i + 1);
    }
    codes.push(checksum % 103);
    codes.push(106); // Stop
    let bits = '';
    codes.forEach(c => {
      const pat = CODE128_PATTERNS[c];
      for (let i = 0; i < pat.length; i++) {
        const w = Number(pat[i]);
        bits += (i % 2 === 0 ? '1' : '0').repeat(w);
      }
    });
    return bits;
  }

  function generateBarcodeSvg(rawCode, options) {
    const opts = options || {};
    const barHeight = opts.height || 54;
    const scale = opts.scale || 2;
    const code = String(rawCode || '').trim();
    const is13 = /^\d{13}$/.test(code);
    const is12 = /^\d{12}$/.test(code);
    const eanCode = is13 ? code : is12 ? (code + computeEan13CheckDigit(code)) : null;
    const useEan = Boolean(eanCode && computeEan13CheckDigit(eanCode.slice(0, 12)) === eanCode[12]);

    const bits = useEan ? encodeEan13Bits(eanCode) : encodeCode128Bits(code);
    const quiet = 10;
    const totalW = (bits.length + quiet * 2) * scale;
    const totalH = barHeight + 22;

    let rects = '';
    let x = quiet;
    let i = 0;
    while (i < bits.length) {
      if (bits[i] === '1') {
        let run = 1;
        while (bits[i + run] === '1') run++;
        const isGuard = useEan && (i < 3 || (i >= 45 && i < 50) || i >= 92);
        const h = isGuard ? barHeight + 6 : barHeight;
        rects += `<rect x="${x * scale}" y="4" width="${run * scale}" height="${h}" fill="#111111"/>`;
        x += run;
        i += run;
      } else {
        x++;
        i++;
      }
    }

    const labelText = (useEan ? eanCode : code).replace(/&/g, '&amp;').replace(/</g, '&lt;');
    return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${totalW} ${totalH}" width="100%" height="${totalH}" role="img" aria-label="Código de barras ${labelText}" style="background:#ffffff;display:block;max-width:${totalW}px;margin:0 auto;">
      <rect width="${totalW}" height="${totalH}" fill="#ffffff"/>
      ${rects}
      <text x="${totalW / 2}" y="${totalH - 4}" text-anchor="middle" font-family="'JetBrains Mono', monospace" font-size="12" font-weight="700" fill="#111111" letter-spacing="1.5">${labelText}</text>
    </svg>`;
  }

  /* -------------------- Global USB / Bluetooth Barcode Gun Listener -------------------- */
  function attachHardwareGunListener(onScan) {
    let buffer = '';
    let lastTime = 0;
    let clearTimer = null;

    document.addEventListener('keydown', (e) => {
      // Do not hijack typing inside inputs/textareas/selects (posSearch already handles Enter!)
      const tag = (e.target && e.target.tagName) ? e.target.tagName.toUpperCase() : '';
      if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT' || e.target?.isContentEditable) {
        return;
      }
      if (e.ctrlKey || e.altKey || e.metaKey) return;

      const now = Date.now();
      if (e.key === 'Enter') {
        if (buffer.length >= 5 && (now - lastTime) < 120) {
          e.preventDefault();
          const scanned = buffer.trim();
          buffer = '';
          onScan?.(scanned);
        } else {
          buffer = '';
        }
        return;
      }

      if (e.key.length === 1) {
        if (now - lastTime > 80) buffer = '';
        buffer += e.key;
        lastTime = now;
        clearTimeout(clearTimer);
        clearTimer = setTimeout(() => { buffer = ''; }, 200);
      }
    });
  }

  global.ComercioScanner = {
    createCameraSession,
    decodeImageFile,
    analyzeBarcode,
    lookupOnlineProduct,
    generateBarcodeSvg,
    generateValidEan13,
    computeEan13CheckDigit,
    attachHardwareGunListener,
    playBeep,
    vibrate,
    unlockAudio,
    isMuted,
    setMuted
  };
})(window);
