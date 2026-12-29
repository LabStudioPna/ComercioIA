/* ==========================================================================
   ComercioIA — High-Capacity Excel (.xlsx/.xls/.csv) Engine + IndexedDB Store
   Handles 10,000+ SKUs offline smoothly with Argentine format auto-detection
   ========================================================================== */

(function (global) {
  'use strict';

  /* -------------------- IndexedDB Persistence (100MB+ Offline) -------------------- */
  const DB_NAME = 'ComercioIA_DB';
  const DB_VERSION = 1;
  const STORE_NAME = 'kv';
  const STATE_KEY = 'store_state_v1';
  const LEGACY_LS_KEY = 'comercioia_state_v1';

  function openDB() {
    return new Promise((resolve, reject) => {
      if (!('indexedDB' in global)) {
        reject(new Error('IndexedDB not supported'));
        return;
      }
      const req = indexedDB.open(DB_NAME, DB_VERSION);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains(STORE_NAME)) {
          db.createObjectStore(STORE_NAME);
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }

  async function dbLoadState() {
    try {
      const db = await openDB();
      const val = await new Promise((resolve, reject) => {
        const tx = db.transaction(STORE_NAME, 'readonly');
        const req = tx.objectStore(STORE_NAME).get(STATE_KEY);
        req.onsuccess = () => resolve(req.result);
        req.onerror = () => reject(req.error);
      });
      if (val && Array.isArray(val.products)) return val;
    } catch (e) {
      // Fallback below
    }
    try {
      const raw = localStorage.getItem(LEGACY_LS_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && Array.isArray(parsed.products)) return parsed;
      }
    } catch (e) { /* ignore */ }
    return null;
  }

  async function dbSaveState(state) {
    try {
      const db = await openDB();
      await new Promise((resolve, reject) => {
        const tx = db.transaction(STORE_NAME, 'readwrite');
        tx.objectStore(STORE_NAME).put(state, STATE_KEY);
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error);
      });
      // Keep small catalogs mirrored in localStorage; clear mirror if large
      try {
        if ((state.products?.length || 0) <= 300) {
          localStorage.setItem(LEGACY_LS_KEY, JSON.stringify(state));
        } else {
          localStorage.removeItem(LEGACY_LS_KEY);
        }
      } catch (e) { /* ignore quota */ }
    } catch (e) {
      try {
        localStorage.setItem(LEGACY_LS_KEY, JSON.stringify(state));
      } catch (err) { /* ignore */ }
    }
  }

  /* -------------------- Argentine Number & Field Parsing -------------------- */
  function parseNumberAR(val) {
    if (typeof val === 'number' && !isNaN(val)) return val;
    let s = String(val ?? '').trim();
    if (!s) return NaN;
    // Remove currency symbols and spaces
    s = s.replace(/[ARS$€\s]/gi, '');
    // Argentine format: 12.500,50 -> 12500.50
    if (/^\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)) {
      s = s.replace(/\./g, '').replace(',', '.');
    } else if (/^\d+,\d+$/.test(s)) {
      s = s.replace(',', '.');
    } else if (/^\d{1,3}(,\d{3})+(\.\d+)?$/.test(s)) {
      s = s.replace(/,/g, '');
    }
    const n = Number(s);
    return isNaN(n) ? NaN : n;
  }

  function parseBoolAR(val) {
    const s = String(val ?? '').trim().toLowerCase();
    return ['si', 'sí', 's', 'true', '1', 'kg', 'peso', 'x', 'yes'].includes(s);
  }

  function normalizeHeader(h) {
    return String(h ?? '')
      .trim()
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/[^a-z0-9]+/g, '_')
      .replace(/^_|_$/g, '');
  }

  const HEADER_SYNONYMS = {
    sku: ['sku', 'codigo', 'cod', 'codigo_barras', 'codigo_de_barras', 'ean', 'ean13', 'barcode', 'id', 'plu'],
    name: ['nombre', 'producto', 'articulo', 'descripcion', 'detalle', 'item', 'title', 'name'],
    category: ['categoria', 'rubro', 'familia', 'seccion', 'departamento', 'linea', 'category', 'grupo'],
    cost: ['costo', 'precio_costo', 'p_costo', 'cost', 'compra', 'costo_unitario', 'neto'],
    price: ['precio', 'precio_venta', 'p_venta', 'venta', 'pvp', 'price', 'lista', 'precio_publico', 'precio_final'],
    stock: ['stock', 'cantidad', 'existencia', 'cant', 'disponible', 'unidades', 'qty', 'inventario'],
    minStock: ['stock_minimo', 'minimo', 'stock_min', 'min', 'alerta', 'punto_pedido'],
    supplier: ['proveedor', 'distribuidor', 'marca', 'supplier', 'mayorista'],
    byWeight: ['por_peso', 'peso', 'balanza', 'kg', 'fraccionado', 'pesable'],
    expiry: ['vencimiento', 'vence', 'fecha_vencimiento', 'lote_vto', 'expiry', 'caducidad'],
    variants: ['variantes', 'talles', 'talle', 'color', 'colores', 'variants']
  };

  function autoDetectMapping(headers) {
    const normHeaders = headers.map(h => ({ raw: h, norm: normalizeHeader(h) }));
    const mapping = {};
    for (const [field, syns] of Object.entries(HEADER_SYNONYMS)) {
      let match = normHeaders.find(h => syns.includes(h.norm));
      if (!match) {
        match = normHeaders.find(h => syns.some(s => h.norm.includes(s)));
      }
      mapping[field] = match ? match.raw : '';
    }
    return mapping;
  }

  /* -------------------- Native CSV / TSV Parser (Offline-Safe) -------------------- */
  function parseCSVText(text) {
    const clean = text.replace(/^\uFEFF/, '').trim();
    if (!clean) return { headers: [], rows: [] };
    const firstLine = clean.split(/\r?\n/)[0] || '';
    const semiCount = (firstLine.match(/;/g) || []).length;
    const commaCount = (firstLine.match(/,/g) || []).length;
    const tabCount = (firstLine.match(/\t/g) || []).length;
    const sep = tabCount > semiCount && tabCount > commaCount ? '\t' : semiCount >= commaCount ? ';' : ',';

    const lines = [];
    let row = [];
    let cur = '';
    let inQuotes = false;

    for (let i = 0; i < clean.length; i++) {
      const ch = clean[i];
      const next = clean[i + 1];
      if (inQuotes) {
        if (ch === '"' && next === '"') {
          cur += '"';
          i++;
        } else if (ch === '"') {
          inQuotes = false;
        } else {
          cur += ch;
        }
      } else {
        if (ch === '"') {
          inQuotes = true;
        } else if (ch === sep) {
          row.push(cur.trim());
          cur = '';
        } else if (ch === '\r' && next === '\n') {
          row.push(cur.trim());
          lines.push(row);
          row = [];
          cur = '';
          i++;
        } else if (ch === '\n' || ch === '\r') {
          row.push(cur.trim());
          lines.push(row);
          row = [];
          cur = '';
        } else {
          cur += ch;
        }
      }
    }
    if (cur.length > 0 || row.length > 0) {
      row.push(cur.trim());
      lines.push(row);
    }

    const nonEmpty = lines.filter(r => r.some(c => c !== ''));
    if (!nonEmpty.length) return { headers: [], rows: [] };
    const headers = nonEmpty[0].map((h, i) => h || `Columna_${i + 1}`);
    const rows = nonEmpty.slice(1).map(vals => {
      const obj = {};
      headers.forEach((h, i) => { obj[h] = vals[i] ?? ''; });
      return obj;
    });
    return { headers, rows };
  }

  /* -------------------- Read Uploaded .xlsx / .xls / .csv File -------------------- */
  async function parseSpreadsheetFile(file) {
    const name = (file.name || '').toLowerCase();
    const isCSV = name.endsWith('.csv') || name.endsWith('.tsv') || name.endsWith('.txt');

    if (isCSV || typeof global.XLSX === 'undefined') {
      if (!isCSV && typeof global.XLSX === 'undefined') {
        throw new Error('Para leer archivos .xlsx necesitás conexión la primera vez (o guardalo desde Excel como .CSV y subilo offline).');
      }
      const text = await file.text();
      const parsed = parseCSVText(text);
      return {
        fileName: file.name,
        headers: parsed.headers,
        rows: parsed.rows,
        mapping: autoDetectMapping(parsed.headers)
      };
    }

    // Native Excel (.xlsx / .xls / .ods) via SheetJS
    const buf = await file.arrayBuffer();
    const wb = global.XLSX.read(buf, { type: 'array' });
    const firstSheet = wb.SheetNames[0];
    const sheet = wb.Sheets[firstSheet];
    const aoa = global.XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
    const nonEmpty = aoa.filter(r => Array.isArray(r) && r.some(c => String(c).trim() !== ''));
    if (!nonEmpty.length) return { fileName: file.name, headers: [], rows: [], mapping: {} };

    const headers = nonEmpty[0].map((h, i) => String(h).trim() || `Columna_${i + 1}`);
    const rows = nonEmpty.slice(1).map(vals => {
      const obj = {};
      headers.forEach((h, i) => { obj[h] = vals[i] ?? ''; });
      return obj;
    });

    return {
      fileName: file.name,
      headers,
      rows,
      mapping: autoDetectMapping(headers)
    };
  }

  /* -------------------- Convert Mapped Rows into ComercioIA Products -------------------- */
  function buildProductsFromRows(rows, mapping, options) {
    const opts = options || {};
    const defaultMarginPct = Math.max(5, Math.min(300, Number(opts.defaultMarginPct) || 45));
    const defaultCategory = opts.defaultCategory || 'General';
    const baseTs = Date.now();

    const products = [];
    let skipped = 0;

    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      const name = String(mapping.name ? r[mapping.name] : '').trim();
      if (!name) { skipped++; continue; }

      const rawSku = String(mapping.sku ? r[mapping.sku] : '').trim();
      const sku = rawSku || `779${String(1000000000 + i).slice(-10)}`;

      const category = String(mapping.category ? r[mapping.category] : '').trim() || defaultCategory;
      let cost = parseNumberAR(mapping.cost ? r[mapping.cost] : '');
      let price = parseNumberAR(mapping.price ? r[mapping.price] : '');

      if (isNaN(price) && !isNaN(cost) && cost > 0) {
        price = Math.round((cost * (1 + defaultMarginPct / 100)) / 50) * 50;
      } else if (isNaN(cost) && !isNaN(price) && price > 0) {
        cost = Math.round(price / (1 + defaultMarginPct / 100));
      } else if (isNaN(cost) && isNaN(price)) {
        cost = 1000;
        price = 1500;
      }

      const rawStock = parseNumberAR(mapping.stock ? r[mapping.stock] : '');
      const stock = isNaN(rawStock) ? 10 : Math.max(0, rawStock);

      const rawMin = parseNumberAR(mapping.minStock ? r[mapping.minStock] : '');
      const minStock = isNaN(rawMin) ? 5 : Math.max(0, rawMin);

      const supplier = String(mapping.supplier ? r[mapping.supplier] : '').trim() || 'Proveedor General';
      const byWeight = mapping.byWeight ? parseBoolAR(r[mapping.byWeight]) : false;

      let expiry = null;
      if (mapping.expiry && r[mapping.expiry]) {
        const expRaw = String(r[mapping.expiry]).trim();
        if (/^\d{4}-\d{2}-\d{2}$/.test(expRaw)) expiry = expRaw;
      }

      let variants = null;
      if (mapping.variants && r[mapping.variants]) {
        const vList = String(r[mapping.variants]).split(/[,|/]/).map(x => x.trim()).filter(Boolean);
        if (vList.length) variants = vList;
      }

      const prod = {
        id: `xl-${baseTs}-${i}`,
        sku,
        name,
        category,
        cost: Math.round(cost),
        price: Math.round(price),
        stock: byWeight ? Number(stock.toFixed(3)) : Math.round(stock),
        minStock: Math.round(minStock),
        dailyAvg: Number((0.4 + ((i * 7) % 45) / 10).toFixed(1)),
        lastSoldDaysAgo: (i % 19 === 0) ? 36 : (i % 5),
        byWeight,
        expiry,
        supplier,
        paused: false
      };
      if (variants) prod.variants = variants;
      products.push(prod);
    }

    return { products, skipped };
  }

  /* -------------------- Download Template & Export Inventory (.xlsx / .csv) -------------------- */
  const TEMPLATE_ROWS = [
    ['SKU', 'Nombre', 'Categoria', 'Costo', 'Precio', 'Stock', 'StockMinimo', 'Proveedor', 'PorPeso', 'Vencimiento', 'Variantes'],
    ['7790895000997', 'Gaseosa Cola 2,25 L', 'Bebidas', 2650, 4200, 48, 12, 'Distribuidora Litoral', 'NO', '2027-06-15', ''],
    ['7790387014521', 'Yerba Mate Suave 1 kg', 'Almacén', 4300, 6600, 30, 10, 'Distribuidora Litoral', 'NO', '2027-09-20', ''],
    ['2000010000001', 'Queso Cremoso (por kg)', 'Fiambrería', 8800, 13900, 12.5, 4, 'Lácteos del Valle', 'SI', '2027-01-20', ''],
    ['8001001', 'Remera Oversize Algodón', 'Indumentaria', 11500, 24900, 25, 6, 'Textil Avellaneda', 'NO', '', 'S|M|L|XL'],
    ['7790070412018', 'Aceite Girasol 1,5 L', 'Almacén', 4950, '', 20, 8, 'Mayorista Centro', 'NO', '2027-08-10', '']
  ];

  function downloadTemplate() {
    if (typeof global.XLSX !== 'undefined') {
      const ws = global.XLSX.utils.aoa_to_sheet(TEMPLATE_ROWS);
      ws['!cols'] = [
        { wch: 16 }, { wch: 30 }, { wch: 15 }, { wch: 10 }, { wch: 10 },
        { wch: 10 }, { wch: 12 }, { wch: 22 }, { wch: 9 }, { wch: 13 }, { wch: 16 }
      ];
      const wb = global.XLSX.utils.book_new();
      global.XLSX.utils.book_append_sheet(wb, ws, 'Productos');
      global.XLSX.writeFile(wb, 'ComercioIA-Plantilla-Productos.xlsx');
      return 'xlsx';
    }
    const csv = '\uFEFF' + TEMPLATE_ROWS.map(r => r.join(';')).join('\n');
    const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = 'ComercioIA-Plantilla-Productos.csv';
    a.click();
    return 'csv';
  }

  function exportInventoryExcel(products, storeName) {
    const header = ['SKU', 'Nombre', 'Categoria', 'Costo', 'Precio', 'Margen%', 'Stock', 'StockMinimo', 'Proveedor', 'PorPeso', 'Vencimiento', 'Estado'];
    const data = products.map(p => [
      p.sku,
      p.name,
      p.category,
      p.cost,
      p.price,
      p.price > 0 ? Number((((p.price - p.cost) / p.price) * 100).toFixed(1)) : 0,
      p.stock,
      p.minStock,
      p.supplier || '',
      p.byWeight ? 'SI' : 'NO',
      p.expiry || '',
      p.paused ? 'Pausado' : 'Activo'
    ]);
    const slug = (storeName || 'comercio').toLowerCase().replace(/[^a-z0-9]+/g, '-');
    const dateStr = new Date().toISOString().slice(0, 10);

    if (typeof global.XLSX !== 'undefined') {
      const ws = global.XLSX.utils.aoa_to_sheet([header, ...data]);
      const wb = global.XLSX.utils.book_new();
      global.XLSX.utils.book_append_sheet(wb, ws, 'Inventario');
      global.XLSX.writeFile(wb, `Inventario-${slug}-${dateStr}.xlsx`);
      return 'xlsx';
    }
    const csv = '\uFEFF' + [header, ...data].map(r => r.map(v => `"${String(v).replace(/"/g, '""')}"`).join(';')).join('\n');
    const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = `Inventario-${slug}-${dateStr}.csv`;
    a.click();
    return 'csv';
  }

  /* -------------------- 1,500-SKU Realistic Stress-Test Generator -------------------- */
  function generateLargeCatalog(count) {
    const total = Math.max(100, Math.min(10000, Number(count) || 1500));
    const templates = [
      { cat: 'Bebidas', items: ['Gaseosa Cola', 'Gaseosa Lima Limón', 'Agua Mineral', 'Agua Saborizada', 'Cerveza Rubia Lata', 'Cerveza IPA', 'Vino Malbec', 'Jugo Naranja', 'Energizante', 'Soda Sifón'], sizes: ['500 ml', '1 L', '1,5 L', '2,25 L', 'Pack x6'], brands: ['Sur', 'Andina', 'Litoral', 'Clásica', 'Premium'], costRange: [750, 8500], sup: 'Distribuidora Litoral' },
      { cat: 'Almacén', items: ['Yerba Mate', 'Arroz Largo Fino', 'Fideos Tallarines', 'Fideos Tirabuzón', 'Aceite Girasol', 'Aceite Oliva', 'Harina 0000', 'Azúcar Común', 'Café Molido', 'Puré de Tomate', 'Atún en Aceite', 'Galletitas Dulces'], sizes: ['250 g', '500 g', '1 kg', '1,5 L', '350 g'], brands: ['El Campo', 'Don Pedro', 'Selección', 'Tradición', 'Molino'], costRange: [650, 7200], sup: 'Mayorista Centro' },
      { cat: 'Lácteos', items: ['Leche Entera', 'Leche Descremada', 'Yogur Bebible', 'Yogur Firme', 'Manteca', 'Crema de Leche', 'Dulce de Leche', 'Queso Untable'], sizes: ['200 g', '400 g', '500 ml', '1 L'], brands: ['Valle', 'Serena', 'Tambo Sur', 'Alba'], costRange: [950, 4200], sup: 'Lácteos del Valle' },
      { cat: 'Fiambrería', items: ['Queso Cremoso', 'Queso Tybo', 'Queso Sardo', 'Jamón Cocido', 'Salame Picado Fino', 'Bondiola', 'Paleta Cocida', 'Mortadela'], sizes: ['(por kg)', 'Feteado 200 g'], brands: ['Estancia', 'Serrano', 'Campo Real'], costRange: [3200, 14500], sup: 'Frigorífico Sur' },
      { cat: 'Snacks', items: ['Papas Fritas Clásicas', 'Papas Corte Americano', 'Palitos Salados', 'Maní Tostado', 'Nachos Queso', 'Alfajor Triple', 'Chocolate con Leche', 'Caramelos Surtidos'], sizes: ['85 g', '150 g', '250 g', '500 g'], brands: ['Crunch', 'Sol', 'Pampa', 'Delicia'], costRange: [700, 3800], sup: 'Mayorista Centro' },
      { cat: 'Limpieza', items: ['Lavandina Concentrada', 'Detergente Limón', 'Jabón Líquido Ropa', 'Suavizante Floral', 'Limpiador Pisos', 'Rollo Cocina x3', 'Papel Higiénico x4', 'Esponja Doble Uso'], sizes: ['500 ml', '1 L', '1,5 L', '3 L', 'Pack'], brands: ['Brillo', 'Hogar Plus', 'Fresco', 'LimpiaMax'], costRange: [850, 6900], sup: 'Química Hogar' },
      { cat: 'Perfumería', items: ['Shampoo Neutro', 'Acondicionador', 'Desodorante Aerosol', 'Jabón Tocador x3', 'Crema Dental', 'Cepillo Dental', 'Alcohol en Gel'], sizes: ['90 g', '150 ml', '250 ml', '400 ml'], brands: ['Natura', 'Care', 'Pure', 'Essential'], costRange: [1100, 5800], sup: 'Droguería Litoral' },
      { cat: 'Congelados', items: ['Hamburguesas x4', 'Milanesas Soja x4', 'Papas Bastón', 'Empanadas Copetín', 'Helado Pote', 'Hielo en Rolitos'], sizes: ['320 g', '500 g', '1 kg', '4 kg'], brands: ['FríoSur', 'Patagonia', 'Express'], costRange: [1200, 7400], sup: 'Frío Paraná' },
      { cat: 'Mascotas', items: ['Alimento Perro Adulto', 'Alimento Gato Pescado', 'Piedras Sanitarias', 'Snack Dental Perro'], sizes: ['1 kg', '3 kg', '8 kg', '15 kg'], brands: ['CanPro', 'MiauPlus', 'Amigo'], costRange: [1900, 18500], sup: 'Pet Mayorista' },
      { cat: 'Bazar & Varios', items: ['Pilas AA x4', 'Lámpara LED 12W', 'Encendedor Recargable', 'Bolsa Consorcio x10', 'Fósforos x222', 'Cinta Adhesiva'], sizes: ['Unidad', 'Pack x2', 'Pack x4'], brands: ['Max', 'Eco', 'Pro'], costRange: [600, 4500], sup: 'Bazar Centro' }
    ];

    const list = [];
    const baseTs = Date.now();
    for (let i = 0; i < total; i++) {
      const tpl = templates[i % templates.length];
      const item = tpl.items[Math.floor(i / templates.length) % tpl.items.length];
      const brand = tpl.brands[Math.floor(i / (templates.length * 3)) % tpl.brands.length];
      const size = tpl.sizes[Math.floor(i / (templates.length * 7)) % tpl.sizes.length];
      const variantNum = Math.floor(i / (templates.length * tpl.items.length)) + 1;
      const suffix = variantNum > 1 ? ` #${variantNum}` : '';
      const name = `${item} ${brand} ${size}${suffix}`;

      const [minC, maxC] = tpl.costRange;
      const cost = Math.round((minC + ((i * 397) % (maxC - minC))) / 50) * 50;
      const marginFactor = 1.32 + ((i * 13) % 28) / 100; // 32% - 60% markup
      const price = Math.round((cost * marginFactor) / 50) * 50;
      const byWeight = size.includes('(por kg)');
      const stock = byWeight ? Number((2 + (i % 14) + 0.5).toFixed(1)) : (3 + ((i * 17) % 65));

      list.push({
        id: `bulk-${baseTs}-${i}`,
        sku: `779${String(1000000000 + i * 13 + 7).slice(-10)}`,
        name,
        category: tpl.cat,
        cost,
        price,
        stock,
        minStock: byWeight ? 3 : 8,
        dailyAvg: Number((0.3 + ((i * 11) % 50) / 10).toFixed(1)),
        lastSoldDaysAgo: (i % 41 === 0) ? 38 : (i % 6),
        byWeight,
        expiry: tpl.cat === 'Lácteos' && i < 25 ? global.ComercioPresets.daysFromNow(6 + (i % 5)) : null,
        supplier: tpl.sup,
        paused: false
      });
    }

    return list;
  }

  global.ComercioExcel = {
    dbLoadState,
    dbSaveState,
    parseSpreadsheetFile,
    buildProductsFromRows,
    downloadTemplate,
    exportInventoryExcel,
    generateLargeCatalog,
    autoDetectMapping
  };
})(window);
