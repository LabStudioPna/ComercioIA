/* ==========================================================================
   ComercioIA — Multi-Rubro Argentine Retail Presets & Data Helpers
   ========================================================================== */

(function (global) {
  'use strict';

  function daysFromNow(days) {
    const d = new Date();
    d.setDate(d.getDate() + days);
    return d.toISOString().slice(0, 10);
  }

  function hoursAgo(h) {
    const d = new Date();
    d.setHours(d.getHours() - h);
    return d.toISOString();
  }

  const ARS_FORMATTER = new Intl.NumberFormat('es-AR', {
    style: 'currency',
    currency: 'ARS',
    maximumFractionDigits: 0
  });

  function formatARS(value) {
    const n = Number(value) || 0;
    return ARS_FORMATTER.format(Math.round(n));
  }

  function formatQty(qty, byWeight) {
    if (byWeight) return `${Number(qty).toFixed(3).replace('.', ',')} kg`;
    return `${qty} u.`;
  }

  const PRESETS = {
    almacen: {
      id: 'almacen',
      label: 'Almacén & Kiosco',
      storeName: 'Almacén La Esquina',
      city: 'Paraná, Entre Ríos',
      phone: '5493435112233',
      cuit: '20-34891204-7',
      ticketFooter: '¡Gracias por comprar en el barrio! Cambios dentro de 48hs.',
      categories: ['Bebidas', 'Almacén', 'Lácteos', 'Fiambrería', 'Snacks', 'Limpieza'],
      products: [
        { id: 'p1', sku: '7790895000997', name: 'Gaseosa Cola 2,25 L', category: 'Bebidas', cost: 2650, price: 4200, stock: 38, minStock: 12, dailyAvg: 8.5, lastSoldDaysAgo: 0, byWeight: false, expiry: daysFromNow(140), supplier: 'Distribuidora Litoral', paused: false },
        { id: 'p2', sku: '7790387014521', name: 'Yerba Mate Suave 1 kg', category: 'Almacén', cost: 4300, price: 6600, stock: 9, minStock: 10, dailyAvg: 3.4, lastSoldDaysAgo: 0, byWeight: false, expiry: daysFromNow(220), supplier: 'Distribuidora Litoral', paused: false },
        { id: 'p3', sku: '7790070412018', name: 'Aceite Girasol 1,5 L', category: 'Almacén', cost: 4950, price: 7400, stock: 16, minStock: 8, dailyAvg: 2.2, lastSoldDaysAgo: 0, byWeight: false, expiry: daysFromNow(180), supplier: 'Mayorista Centro', paused: false },
        { id: 'p4', sku: '7790742110205', name: 'Leche Entera Larga Vida 1 L', category: 'Lácteos', cost: 1180, price: 1850, stock: 26, minStock: 15, dailyAvg: 9.0, lastSoldDaysAgo: 0, byWeight: false, expiry: daysFromNow(7), supplier: 'Lácteos del Valle', paused: false },
        { id: 'p5', sku: '7790742991041', name: 'Yogur Bebible Frutilla 1 L', category: 'Lácteos', cost: 1750, price: 2900, stock: 14, minStock: 8, dailyAvg: 2.1, lastSoldDaysAgo: 1, byWeight: false, expiry: daysFromNow(5), supplier: 'Lácteos del Valle', paused: false },
        { id: 'p6', sku: '7790290001122', name: 'Fernet Clásico 750 ml', category: 'Bebidas', cost: 8900, price: 13500, stock: 18, minStock: 6, dailyAvg: 2.5, lastSoldDaysAgo: 0, byWeight: false, expiry: null, supplier: 'Distribuidora Litoral', paused: false },
        { id: 'p7', sku: '7791293022109', name: 'Papas Fritas Clásicas 150 g', category: 'Snacks', cost: 1650, price: 2800, stock: 24, minStock: 10, dailyAvg: 4.0, lastSoldDaysAgo: 0, byWeight: false, expiry: daysFromNow(90), supplier: 'Mayorista Centro', paused: false },
        { id: 'p8', sku: '2000010000001', name: 'Queso Cremoso (por kg)', category: 'Fiambrería', cost: 8800, price: 13900, stock: 11.4, minStock: 4, dailyAvg: 2.8, lastSoldDaysAgo: 0, byWeight: true, expiry: daysFromNow(18), supplier: 'Lácteos del Valle', paused: false },
        { id: 'p9', sku: '2000020000002', name: 'Jamón Cocido Natural (por kg)', category: 'Fiambrería', cost: 11500, price: 18200, stock: 6.2, minStock: 3, dailyAvg: 1.5, lastSoldDaysAgo: 0, byWeight: true, expiry: daysFromNow(14), supplier: 'Frigorífico Sur', paused: false },
        { id: 'p10', sku: '7790040128812', name: 'Galletitas Dulces Surtidas 400 g', category: 'Almacén', cost: 1420, price: 2350, stock: 31, minStock: 10, dailyAvg: 3.1, lastSoldDaysAgo: 0, byWeight: false, expiry: daysFromNow(110), supplier: 'Mayorista Centro', paused: false },
        { id: 'p11', sku: '7790580441102', name: 'Fideos Tallarines 500 g', category: 'Almacén', cost: 980, price: 1650, stock: 42, minStock: 15, dailyAvg: 4.2, lastSoldDaysAgo: 0, byWeight: false, expiry: daysFromNow(280), supplier: 'Mayorista Centro', paused: false },
        { id: 'p12', sku: '7790150552019', name: 'Salsa de Tomate Puré 520 g', category: 'Almacén', cost: 720, price: 1290, stock: 36, minStock: 12, dailyAvg: 3.9, lastSoldDaysAgo: 0, byWeight: false, expiry: daysFromNow(240), supplier: 'Mayorista Centro', paused: false },
        { id: 'p13', sku: '7791293884410', name: 'Suavizante Ropa Premium 3 L', category: 'Limpieza', cost: 4800, price: 7900, stock: 19, minStock: 4, dailyAvg: 0.1, lastSoldDaysAgo: 38, byWeight: false, expiry: null, supplier: 'Química Hogar', paused: false },
        { id: 'p14', sku: '7798140021908', name: 'Café Molido Gourmet 500 g', category: 'Almacén', cost: 7900, price: 12400, stock: 14, minStock: 4, dailyAvg: 0.15, lastSoldDaysAgo: 44, byWeight: false, expiry: daysFromNow(75), supplier: 'Distribuidora Litoral', paused: false },
        { id: 'p15', sku: '7790895003110', name: 'Agua Mineral sin Gas 2 L', category: 'Bebidas', cost: 890, price: 1550, stock: 54, minStock: 20, dailyAvg: 11.2, lastSoldDaysAgo: 0, byWeight: false, expiry: daysFromNow(200), supplier: 'Distribuidora Litoral', paused: false },
        { id: 'p16', sku: '7790310984402', name: 'Hielo en Rolitos 4 kg', category: 'Bebidas', cost: 1100, price: 2400, stock: 22, minStock: 8, dailyAvg: 4.5, lastSoldDaysAgo: 0, byWeight: false, expiry: null, supplier: 'Hielos Paraná', paused: false }
      ],
      promos: [
        {
          id: 'pr1',
          name: 'Combo Previa: Fernet + Coca + Hielo',
          type: 'combo',
          active: true,
          productIds: ['p6', 'p1', 'p16'],
          comboPrice: 17900,
          stackable: false,
          priority: 10,
          days: [0, 1, 2, 3, 4, 5, 6],
          startHour: 0,
          endHour: 24,
          redemptions: 19
        },
        {
          id: 'pr2',
          name: '3x2 en Gaseosas Cola 2,25 L',
          type: 'nxm',
          active: true,
          productIds: ['p1'],
          buyQty: 3,
          payQty: 2,
          stackable: false,
          priority: 8,
          days: [0, 1, 2, 3, 4, 5, 6],
          startHour: 0,
          endHour: 24,
          redemptions: 14
        },
        {
          id: 'pr3',
          name: '2da unidad al 50% en Snacks',
          type: 'second_pct',
          active: true,
          category: 'Snacks',
          percent: 50,
          stackable: true,
          priority: 6,
          days: [0, 1, 2, 3, 4, 5, 6],
          startHour: 0,
          endHour: 24,
          redemptions: 27
        },
        {
          id: 'pr4',
          name: '10% OFF pagando en Efectivo',
          type: 'payment_pct',
          active: true,
          paymentMethod: 'efectivo',
          percent: 10,
          minAmount: 10000,
          stackable: true,
          priority: 2,
          days: [0, 1, 2, 3, 4, 5, 6],
          startHour: 0,
          endHour: 24,
          redemptions: 41
        },
        {
          id: 'pr5',
          name: 'Cupón VECINO15 (15% en Almacén)',
          type: 'coupon',
          active: true,
          code: 'VECINO15',
          category: 'Almacén',
          percent: 15,
          minAmount: 5000,
          stackable: false,
          priority: 7,
          days: [0, 1, 2, 3, 4, 5, 6],
          startHour: 0,
          endHour: 24,
          redemptions: 9
        }
      ],
      customers: [
        { id: 'c1', name: 'Carlos Gómez', dni: '31450221', phone: '5493434123456', creditLimit: 60000, balance: 28400, points: 340, lastPurchaseDaysAgo: 1, tier: 'Frecuente', movements: [
          { date: hoursAgo(28), desc: 'Compra almacén + fiambre', amount: 18900, type: 'charge' },
          { date: hoursAgo(96), desc: 'Compra bebidas finde', amount: 19500, type: 'charge' },
          { date: hoursAgo(72), desc: 'Entrega efectivo', amount: -10000, type: 'payment' }
        ]},
        { id: 'c2', name: 'Mariana López', dni: '35882109', phone: '5493434998877', creditLimit: 45000, balance: 14200, points: 520, lastPurchaseDaysAgo: 0, tier: 'VIP', movements: [
          { date: hoursAgo(12), desc: 'Lácteos y fideos', amount: 14200, type: 'charge' }
        ]},
        { id: 'c3', name: 'Roberto Díaz', dni: '26991044', phone: '5493435334411', creditLimit: 50000, balance: 44800, points: 190, lastPurchaseDaysAgo: 18, tier: 'A revisar', movements: [
          { date: hoursAgo(432), desc: 'Compra grande mes', amount: 44800, type: 'charge' }
        ]},
        { id: 'c4', name: 'Lucía Fernández', dni: '38112055', phone: '5493435776622', creditLimit: 30000, balance: 0, points: 410, lastPurchaseDaysAgo: 35, tier: 'Inactivo', movements: [] }
      ],
      suppliers: [
        { id: 's1', name: 'Distribuidora Litoral', phone: '5493434001122', category: 'Bebidas y Almacén', leadDays: 2 },
        { id: 's2', name: 'Lácteos del Valle', phone: '5493434556677', category: 'Lácteos y Fiambrería', leadDays: 1 },
        { id: 's3', name: 'Mayorista Centro', phone: '5493434889900', category: 'Almacén y Snacks', leadDays: 3 }
      ],
      sales: [
        { id: 'V-1041', timestamp: hoursAgo(5), items: [{ productId: 'p6', name: 'Fernet Clásico 750 ml', qty: 1, price: 13500, cost: 8900 }, { productId: 'p1', name: 'Gaseosa Cola 2,25 L', qty: 1, price: 4200, cost: 2650 }, { productId: 'p16', name: 'Hielo en Rolitos 4 kg', qty: 1, price: 2400, cost: 1100 }], subtotal: 20100, discount: 2200, total: 17900, costTotal: 12650, paymentMethod: 'qr_mp', promosApplied: ['Combo Previa: Fernet + Coca + Hielo'], customerId: 'c2' },
        { id: 'V-1042', timestamp: hoursAgo(4), items: [{ productId: 'p11', name: 'Fideos Tallarines 500 g', qty: 2, price: 1650, cost: 980 }, { productId: 'p12', name: 'Salsa de Tomate Puré 520 g', qty: 2, price: 1290, cost: 720 }, { productId: 'p8', name: 'Queso Cremoso (por kg)', qty: 0.45, price: 13900, cost: 8800 }], subtotal: 12135, discount: 1214, total: 10921, costTotal: 7360, paymentMethod: 'efectivo', promosApplied: ['10% OFF pagando en Efectivo'], customerId: null },
        { id: 'V-1043', timestamp: hoursAgo(3), items: [{ productId: 'p1', name: 'Gaseosa Cola 2,25 L', qty: 3, price: 4200, cost: 2650 }, { productId: 'p7', name: 'Papas Fritas Clásicas 150 g', qty: 2, price: 2800, cost: 1650 }], subtotal: 18200, discount: 5600, total: 12600, costTotal: 11250, paymentMethod: 'transferencia', promosApplied: ['3x2 en Gaseosas Cola 2,25 L', '2da unidad al 50% en Snacks'], customerId: null },
        { id: 'V-1044', timestamp: hoursAgo(2), items: [{ productId: 'p2', name: 'Yerba Mate Suave 1 kg', qty: 2, price: 6600, cost: 4300 }, { productId: 'p4', name: 'Leche Entera Larga Vida 1 L', qty: 4, price: 1850, cost: 1180 }], subtotal: 20600, discount: 2060, total: 18540, costTotal: 13320, paymentMethod: 'efectivo', promosApplied: ['10% OFF pagando en Efectivo'], customerId: 'c1' },
        { id: 'V-1045', timestamp: hoursAgo(1), items: [{ productId: 'p3', name: 'Aceite Girasol 1,5 L', qty: 1, price: 7400, cost: 4950 }, { productId: 'p9', name: 'Jamón Cocido Natural (por kg)', qty: 0.35, price: 18200, cost: 11500 }, { productId: 'p10', name: 'Galletitas Dulces Surtidas 400 g', qty: 2, price: 2350, cost: 1420 }], subtotal: 18470, discount: 0, total: 18470, costTotal: 11815, paymentMethod: 'tarjeta', promosApplied: [], customerId: null }
      ],
      expenses: [
        { id: 'e1', timestamp: hoursAgo(6), concept: 'Bolsas camiseta x500', amount: 6500, category: 'Insumos' },
        { id: 'e2', timestamp: hoursAgo(3), concept: 'Flete hielo semanal', amount: 4200, category: 'Logística' }
      ],
      cashOpening: 45000
    },

    indumentaria: {
      id: 'indumentaria',
      label: 'Indumentaria & Calzado',
      storeName: 'Norte Urbano Showroom',
      city: 'Paraná, Entre Ríos',
      phone: '5493435223344',
      cuit: '27-36112890-3',
      ticketFooter: 'Cambios dentro de 15 días con etiqueta puesta. ¡Gracias por elegirnos!',
      categories: ['Remeras', 'Jeans', 'Buzos', 'Calzado', 'Accesorios'],
      products: [
        { id: 'i1', sku: '8001001', name: 'Remera Oversize Algodón Peinado', category: 'Remeras', cost: 11500, price: 24900, stock: 28, minStock: 8, dailyAvg: 2.8, lastSoldDaysAgo: 0, byWeight: false, variants: ['S · Negro', 'M · Negro', 'L · Crudo', 'XL · Verde'], expiry: null, supplier: 'Textil Avellaneda', paused: false },
        { id: 'i2', sku: '8001002', name: 'Jean Mom Fit Azul Gastado', category: 'Jeans', cost: 24500, price: 52000, stock: 14, minStock: 6, dailyAvg: 1.6, lastSoldDaysAgo: 0, byWeight: false, variants: ['38', '40', '42', '44'], expiry: null, supplier: 'Denim Sur', paused: false },
        { id: 'i3', sku: '8001003', name: 'Buzo Hoodie Frisa Pesada', category: 'Buzos', cost: 22000, price: 48500, stock: 16, minStock: 5, dailyAvg: 0.2, lastSoldDaysAgo: 42, byWeight: false, variants: ['M · Arena', 'L · Negro', 'XL · Musgo'], expiry: null, supplier: 'Textil Avellaneda', paused: false },
        { id: 'i4', sku: '8001004', name: 'Zapatilla Urbana Cuero Eco', category: 'Calzado', cost: 34000, price: 74900, stock: 9, minStock: 5, dailyAvg: 1.3, lastSoldDaysAgo: 0, byWeight: false, variants: ['39', '40', '41', '42', '43'], expiry: null, supplier: 'Calzados Oeste', paused: false },
        { id: 'i5', sku: '8001005', name: 'Gorra Gabardina Vintage', category: 'Accesorios', cost: 5800, price: 14500, stock: 22, minStock: 6, dailyAvg: 1.9, lastSoldDaysAgo: 1, byWeight: false, variants: ['Único · Negro', 'Único · Arena'], expiry: null, supplier: 'Accesorios Río', paused: false },
        { id: 'i6', sku: '8001006', name: 'Campera Rompeviento Impermeable', category: 'Buzos', cost: 29000, price: 62000, stock: 11, minStock: 4, dailyAvg: 0.1, lastSoldDaysAgo: 49, byWeight: false, variants: ['M', 'L', 'XL'], expiry: null, supplier: 'Textil Avellaneda', paused: false },
        { id: 'i7', sku: '8001007', name: 'Pack x3 Medias Deportivas', category: 'Accesorios', cost: 3400, price: 8500, stock: 40, minStock: 12, dailyAvg: 3.5, lastSoldDaysAgo: 0, byWeight: false, variants: ['Blanco', 'Negro'], expiry: null, supplier: 'Accesorios Río', paused: false },
        { id: 'i8', sku: '8001008', name: 'Bermuda Cargo Gabardina', category: 'Jeans', cost: 17500, price: 38900, stock: 5, minStock: 6, dailyAvg: 2.1, lastSoldDaysAgo: 0, byWeight: false, variants: ['40', '42', '44'], expiry: null, supplier: 'Denim Sur', paused: false }
      ],
      promos: [
        { id: 'ipr1', name: '2da Remera al 50% OFF', type: 'second_pct', active: true, category: 'Remeras', percent: 50, stackable: false, priority: 9, days: [0,1,2,3,4,5,6], startHour: 0, endHour: 24, redemptions: 22 },
        { id: 'ipr2', name: 'Look Completo: Jean + Remera', type: 'combo', active: true, productIds: ['i2', 'i1'], comboPrice: 66900, stackable: false, priority: 10, days: [0,1,2,3,4,5,6], startHour: 0, endHour: 24, redemptions: 11 },
        { id: 'ipr3', name: '15% OFF Transferencia / Efectivo', type: 'payment_pct', active: true, paymentMethod: 'efectivo', percent: 15, minAmount: 20000, stackable: true, priority: 3, days: [0,1,2,3,4,5,6], startHour: 0, endHour: 24, redemptions: 35 }
      ],
      customers: [
        { id: 'ic1', name: 'Sofía Martínez', dni: '39221400', phone: '5493435112200', creditLimit: 120000, balance: 35000, points: 780, lastPurchaseDaysAgo: 2, tier: 'VIP', movements: [{ date: hoursAgo(48), desc: 'Seña look urbano', amount: 35000, type: 'charge' }] },
        { id: 'ic2', name: 'Mateo Ruiz', dni: '40118923', phone: '5493435887766', creditLimit: 80000, balance: 0, points: 240, lastPurchaseDaysAgo: 38, tier: 'Inactivo', movements: [] }
      ],
      suppliers: [
        { id: 'is1', name: 'Textil Avellaneda', phone: '5491155443322', category: 'Remeras y Buzos', leadDays: 4 },
        { id: 'is2', name: 'Denim Sur', phone: '5491166778899', category: 'Jeans y Bermudas', leadDays: 5 }
      ],
      sales: [
        { id: 'V-2011', timestamp: hoursAgo(4), items: [{ productId: 'i2', name: 'Jean Mom Fit Azul Gastado', qty: 1, price: 52000, cost: 24500 }, { productId: 'i1', name: 'Remera Oversize Algodón Peinado', qty: 1, price: 24900, cost: 11500 }], subtotal: 76900, discount: 10000, total: 66900, costTotal: 36000, paymentMethod: 'qr_mp', promosApplied: ['Look Completo: Jean + Remera'], customerId: 'ic1' },
        { id: 'V-2012', timestamp: hoursAgo(2), items: [{ productId: 'i4', name: 'Zapatilla Urbana Cuero Eco', qty: 1, price: 74900, cost: 34000 }, { productId: 'i7', name: 'Pack x3 Medias Deportivas', qty: 2, price: 8500, cost: 3400 }], subtotal: 91900, discount: 13785, total: 78115, costTotal: 40800, paymentMethod: 'efectivo', promosApplied: ['15% OFF Transferencia / Efectivo'], customerId: null }
      ],
      expenses: [{ id: 'ie1', timestamp: hoursAgo(5), concept: 'Bolsas kraft impresas x200', amount: 18500, category: 'Packaging' }],
      cashOpening: 60000
    },

    dietetica: {
      id: 'dietetica',
      label: 'Dietética & Fiambrería',
      storeName: 'Origen Natural',
      city: 'Paraná, Entre Ríos',
      phone: '5493435445566',
      cuit: '20-32998412-5',
      ticketFooter: 'Productos frescos seleccionados. Pedidos por WhatsApp en el día.',
      categories: ['Frutos Secos', 'Sin TACC', 'Cereales', 'Suplementos', 'Bebidas Veg'],
      products: [
        { id: 'd1', sku: '2000100000001', name: 'Almendras Non Pareil (por kg)', category: 'Frutos Secos', cost: 17500, price: 27900, stock: 7.5, minStock: 3, dailyAvg: 1.4, lastSoldDaysAgo: 0, byWeight: true, expiry: daysFromNow(120), supplier: 'Frutos del Sol', paused: false },
        { id: 'd2', sku: '2000110000002', name: 'Mix Energético Premium (por kg)', category: 'Frutos Secos', cost: 11200, price: 18500, stock: 12.2, minStock: 4, dailyAvg: 2.2, lastSoldDaysAgo: 0, byWeight: true, expiry: daysFromNow(95), supplier: 'Frutos del Sol', paused: false },
        { id: 'd3', sku: '7798012334411', name: 'Leche de Almendras Barista 1 L', category: 'Bebidas Veg', cost: 2400, price: 3950, stock: 18, minStock: 10, dailyAvg: 3.1, lastSoldDaysAgo: 0, byWeight: false, expiry: daysFromNow(9), supplier: 'BioDistribuidora', paused: false },
        { id: 'd4', sku: '7798012334428', name: 'Granola Artesanal sin Azúcar 500 g', category: 'Cereales', cost: 2650, price: 4600, stock: 20, minStock: 8, dailyAvg: 2.5, lastSoldDaysAgo: 0, byWeight: false, expiry: daysFromNow(11), supplier: 'BioDistribuidora', paused: false },
        { id: 'd5', sku: '7798012334435', name: 'Pasta de Maní Natural 450 g', category: 'Sin TACC', cost: 2800, price: 4900, stock: 6, minStock: 8, dailyAvg: 2.9, lastSoldDaysAgo: 0, byWeight: false, expiry: daysFromNow(160), supplier: 'Frutos del Sol', paused: false },
        { id: 'd6', sku: '7798012334442', name: 'Proteína Vegetal Vainilla 1 kg', category: 'Suplementos', cost: 19500, price: 32500, stock: 10, minStock: 3, dailyAvg: 0.1, lastSoldDaysAgo: 41, byWeight: false, expiry: daysFromNow(65), supplier: 'NutriPro', paused: false }
      ],
      promos: [
        { id: 'dpr1', name: 'Desayuno Saludable: Granola + Leche Almendras', type: 'combo', active: true, productIds: ['d4', 'd3'], comboPrice: 7600, stackable: false, priority: 10, days: [0,1,2,3,4,5,6], startHour: 0, endHour: 24, redemptions: 16 },
        { id: 'dpr2', name: '10% OFF llevando +1 kg en Frutos Secos', type: 'volume_pct', active: true, category: 'Frutos Secos', minQty: 1, percent: 10, stackable: true, priority: 7, days: [0,1,2,3,4,5,6], startHour: 0, endHour: 24, redemptions: 21 }
      ],
      customers: [
        { id: 'dc1', name: 'Valentina Sosa', dni: '37445112', phone: '5493435661122', creditLimit: 40000, balance: 9800, points: 460, lastPurchaseDaysAgo: 1, tier: 'VIP', movements: [{ date: hoursAgo(24), desc: 'Frutos secos y pasta maní', amount: 9800, type: 'charge' }] }
      ],
      suppliers: [
        { id: 'ds1', name: 'Frutos del Sol', phone: '5493434223311', category: 'Frutos Secos y Semillas', leadDays: 2 },
        { id: 'ds2', name: 'BioDistribuidora', phone: '5493434778811', category: 'Sin TACC y Bebidas Veg', leadDays: 2 }
      ],
      sales: [
        { id: 'V-3008', timestamp: hoursAgo(3), items: [{ productId: 'd1', name: 'Almendras Non Pareil (por kg)', qty: 0.5, price: 27900, cost: 17500 }, { productId: 'd3', name: 'Leche de Almendras Barista 1 L', qty: 1, price: 3950, cost: 2400 }, { productId: 'd4', name: 'Granola Artesanal sin Azúcar 500 g', qty: 1, price: 4600, cost: 2650 }], subtotal: 22500, discount: 950, total: 21550, costTotal: 13800, paymentMethod: 'qr_mp', promosApplied: ['Desayuno Saludable: Granola + Leche Almendras'], customerId: 'dc1' }
      ],
      expenses: [],
      cashOpening: 30000
    },

    ferreteria: {
      id: 'ferreteria',
      label: 'Ferretería & Bazar',
      storeName: 'Ferretería Industrial Sur',
      city: 'Paraná, Entre Ríos',
      phone: '5493435991100',
      cuit: '20-29445011-9',
      ticketFooter: 'Presupuestos válidos por 48hs. Envíos a obra en el día.',
      categories: ['Herramientas', 'Pinturería', 'Electricidad', 'Plomería', 'Fijaciones'],
      products: [
        { id: 'f1', sku: '900101', name: 'Látex Interior Lavable 20 L', category: 'Pinturería', cost: 48000, price: 76500, stock: 12, minStock: 4, dailyAvg: 1.5, lastSoldDaysAgo: 0, byWeight: false, expiry: null, supplier: 'Pinturas Litoral', paused: false },
        { id: 'f2', sku: '900102', name: 'Rodillo Lana Natural 22 cm', category: 'Pinturería', cost: 4900, price: 8900, stock: 24, minStock: 8, dailyAvg: 2.3, lastSoldDaysAgo: 0, byWeight: false, expiry: null, supplier: 'Pinturas Litoral', paused: false },
        { id: 'f3', sku: '900103', name: 'Cinta Papel Enmascarar 24 mm', category: 'Pinturería', cost: 1250, price: 2400, stock: 55, minStock: 15, dailyAvg: 6.0, lastSoldDaysAgo: 0, byWeight: false, expiry: null, supplier: 'Pinturas Litoral', paused: false },
        { id: 'f4', sku: '900104', name: 'Taladro Percutor 750W', category: 'Herramientas', cost: 59000, price: 96000, stock: 7, minStock: 2, dailyAvg: 0.15, lastSoldDaysAgo: 39, byWeight: false, expiry: null, supplier: 'FerreMayor', paused: false },
        { id: 'f5', sku: '900105', name: 'Rollo Cable Unipolar 2,5 mm x100 m', category: 'Electricidad', cost: 38500, price: 61000, stock: 4, minStock: 5, dailyAvg: 1.8, lastSoldDaysAgo: 0, byWeight: false, expiry: null, supplier: 'ElectroDist', paused: false },
        { id: 'f6', sku: '900106', name: 'Lámpara LED 12W Luz Fría', category: 'Electricidad', cost: 1100, price: 2150, stock: 85, minStock: 25, dailyAvg: 9.5, lastSoldDaysAgo: 0, byWeight: false, expiry: null, supplier: 'ElectroDist', paused: false }
      ],
      promos: [
        { id: 'fpr1', name: 'Kit Pintor: Látex 20L + Rodillo + Cinta', type: 'combo', active: true, productIds: ['f1', 'f2', 'f3'], comboPrice: 82500, stackable: false, priority: 10, days: [0,1,2,3,4,5,6], startHour: 0, endHour: 24, redemptions: 8 },
        { id: 'fpr2', name: 'Pack x6 Lámparas LED (-15%)', type: 'volume_pct', active: true, productIds: ['f6'], minQty: 6, percent: 15, stackable: true, priority: 7, days: [0,1,2,3,4,5,6], startHour: 0, endHour: 24, redemptions: 17 }
      ],
      customers: [
        { id: 'fc1', name: 'Esteban Pereyra (Contratista)', dni: '28445900', phone: '5493434770011', creditLimit: 250000, balance: 118500, points: 920, lastPurchaseDaysAgo: 1, tier: 'VIP', movements: [{ date: hoursAgo(20), desc: 'Cables y lámparas obra', amount: 118500, type: 'charge' }] }
      ],
      suppliers: [
        { id: 'fs1', name: 'Pinturas Litoral', phone: '5493434119988', category: 'Pinturería', leadDays: 2 },
        { id: 'fs2', name: 'ElectroDist', phone: '5493434665544', category: 'Electricidad', leadDays: 2 }
      ],
      sales: [
        { id: 'V-4004', timestamp: hoursAgo(2), items: [{ productId: 'f1', name: 'Látex Interior Lavable 20 L', qty: 1, price: 76500, cost: 48000 }, { productId: 'f2', name: 'Rodillo Lana Natural 22 cm', qty: 1, price: 8900, cost: 4900 }, { productId: 'f3', name: 'Cinta Papel Enmascarar 24 mm', qty: 1, price: 2400, cost: 1250 }], subtotal: 87800, discount: 5300, total: 82500, costTotal: 54150, paymentMethod: 'transferencia', promosApplied: ['Kit Pintor: Látex 20L + Rodillo + Cinta'], customerId: 'fc1' }
      ],
      expenses: [],
      cashOpening: 80000
    },

    barberia: {
      id: 'barberia',
      label: 'Barbería & Peluquería',
      storeName: 'Barba & Navaja Studio',
      city: 'Paraná, Entre Ríos',
      phone: '5493435778899',
      cuit: '20-37441820-6',
      ticketFooter: '¡Gracias por pasar! Acumulá puntos con tu DNI y reservá tu próximo turno por WhatsApp.',
      categories: ['Cortes', 'Barba & Ritual', 'Color & Estética', 'Ceras & Pomadas', 'Cuidado Barba', 'Bebidas Barra'],
      products: [
        { id: 'b1', sku: 'SRV-001', name: 'Corte Clásico / Fade', category: 'Cortes', cost: 2200, price: 12000, stock: 999, minStock: 10, dailyAvg: 11.0, lastSoldDaysAgo: 0, byWeight: false, isService: true, variants: ['Barbero: Lucas', 'Barbero: Mati', 'Barbero: Santi'], expiry: null, supplier: 'Servicio Salón', paused: false },
        { id: 'b2', sku: 'SRV-002', name: 'Corte + Barba + Perfilado', category: 'Cortes', cost: 3400, price: 17500, stock: 999, minStock: 10, dailyAvg: 8.5, lastSoldDaysAgo: 0, byWeight: false, isService: true, variants: ['Barbero: Lucas', 'Barbero: Mati', 'Barbero: Santi'], expiry: null, supplier: 'Servicio Salón', paused: false },
        { id: 'b3', sku: 'SRV-003', name: 'Barba Completa + Toalla Caliente', category: 'Barba & Ritual', cost: 1600, price: 8500, stock: 999, minStock: 10, dailyAvg: 4.5, lastSoldDaysAgo: 0, byWeight: false, isService: true, variants: ['Barbero: Lucas', 'Barbero: Mati'], expiry: null, supplier: 'Servicio Salón', paused: false },
        { id: 'b4', sku: 'SRV-004', name: 'Corte Niño (hasta 12 años)', category: 'Cortes', cost: 1500, price: 9500, stock: 999, minStock: 10, dailyAvg: 3.0, lastSoldDaysAgo: 0, byWeight: false, isService: true, variants: ['Barbero: Lucas', 'Barbero: Santi'], expiry: null, supplier: 'Servicio Salón', paused: false },
        { id: 'b5', sku: 'SRV-005', name: 'Claritos / Platinado + Nutrición', category: 'Color & Estética', cost: 9500, price: 32000, stock: 999, minStock: 10, dailyAvg: 1.2, lastSoldDaysAgo: 1, byWeight: false, isService: true, variants: ['Barbero: Lucas', 'Barbero: Mati'], expiry: null, supplier: 'Servicio Salón', paused: false },
        { id: 'b6', sku: 'SRV-006', name: 'Perfilado de Cejas + Mascarilla Negra', category: 'Color & Estética', cost: 1200, price: 6500, stock: 999, minStock: 10, dailyAvg: 2.8, lastSoldDaysAgo: 0, byWeight: false, isService: true, variants: ['Barbero: Mati', 'Barbero: Santi'], expiry: null, supplier: 'Servicio Salón', paused: false },
        { id: 'b7', sku: '7798311001012', name: 'Cera Mate Fijación Fuerte 100 g', category: 'Ceras & Pomadas', cost: 4800, price: 9800, stock: 16, minStock: 6, dailyAvg: 2.4, lastSoldDaysAgo: 0, byWeight: false, expiry: daysFromNow(240), supplier: 'Distribuidora Barber Pro', paused: false },
        { id: 'b8', sku: '7798311001029', name: 'Pomada Base Agua Brillo Medio 100 g', category: 'Ceras & Pomadas', cost: 4500, price: 9200, stock: 14, minStock: 6, dailyAvg: 1.8, lastSoldDaysAgo: 0, byWeight: false, expiry: daysFromNow(210), supplier: 'Distribuidora Barber Pro', paused: false },
        { id: 'b9', sku: '7798311001036', name: 'Aceite para Barba Cedro & Bergamota 30 ml', category: 'Cuidado Barba', cost: 5600, price: 11500, stock: 5, minStock: 6, dailyAvg: 1.5, lastSoldDaysAgo: 0, byWeight: false, expiry: daysFromNow(180), supplier: 'Cosmética Masculina Sur', paused: false },
        { id: 'b10', sku: '7798311001043', name: 'Bálsamo Post-Afeitado Calmante 150 ml', category: 'Cuidado Barba', cost: 5200, price: 10800, stock: 12, minStock: 4, dailyAvg: 0.15, lastSoldDaysAgo: 37, byWeight: false, expiry: daysFromNow(95), supplier: 'Cosmética Masculina Sur', paused: false },
        { id: 'b11', sku: '7798311001050', name: 'Shampoo Anticaída & Barba 250 ml', category: 'Cuidado Barba', cost: 6100, price: 12900, stock: 11, minStock: 5, dailyAvg: 0.9, lastSoldDaysAgo: 2, byWeight: false, expiry: daysFromNow(12), supplier: 'Cosmética Masculina Sur', paused: false },
        { id: 'b12', sku: '7798311001067', name: 'Cerveza Artesanal Lata / Café Espresso', category: 'Bebidas Barra', cost: 1350, price: 3200, stock: 30, minStock: 10, dailyAvg: 5.5, lastSoldDaysAgo: 0, byWeight: false, expiry: daysFromNow(85), supplier: 'Distribuidora Litoral', paused: false }
      ],
      promos: [
        { id: 'bpr1', name: 'Pack Look Completo: Corte + Barba + Cera Mate', type: 'combo', active: true, productIds: ['b2', 'b7'], comboPrice: 24500, stackable: false, priority: 10, days: [0,1,2,3,4,5,6], startHour: 0, endHour: 24, redemptions: 23 },
        { id: 'bpr2', name: '2da Pomada / Cera al 50% OFF', type: 'second_pct', active: true, category: 'Ceras & Pomadas', percent: 50, stackable: false, priority: 8, days: [0,1,2,3,4,5,6], startHour: 0, endHour: 24, redemptions: 12 },
        { id: 'bpr3', name: '10% OFF abonando en Efectivo', type: 'payment_pct', active: true, paymentMethod: 'efectivo', percent: 10, minAmount: 8000, stackable: true, priority: 3, days: [0,1,2,3,4,5,6], startHour: 0, endHour: 24, redemptions: 38 },
        { id: 'bpr4', name: 'Cupón BARBER15 (15% en Productos)', type: 'coupon', active: true, code: 'BARBER15', category: 'Cuidado Barba', percent: 15, minAmount: 5000, stackable: false, priority: 7, days: [0,1,2,3,4,5,6], startHour: 0, endHour: 24, redemptions: 7 }
      ],
      customers: [
        { id: 'bc1', name: 'Tomás Quiroga', dni: '38450112', phone: '5493434112299', creditLimit: 40000, balance: 0, points: 620, lastPurchaseDaysAgo: 3, tier: 'VIP', movements: [] },
        { id: 'bc2', name: 'Federico Álvarez', dni: '34998210', phone: '5493434887711', creditLimit: 35000, balance: 12000, points: 310, lastPurchaseDaysAgo: 10, tier: 'Frecuente', movements: [{ date: hoursAgo(240), desc: 'Corte Fade (saldo pendiente)', amount: 12000, type: 'charge' }] },
        { id: 'bc3', name: 'Nicolás Herrera', dni: '36771004', phone: '5493435339988', creditLimit: 30000, balance: 0, points: 480, lastPurchaseDaysAgo: 34, tier: 'Inactivo', movements: [] }
      ],
      suppliers: [
        { id: 'bs1', name: 'Distribuidora Barber Pro', phone: '5493434229900', category: 'Ceras, Pomadas y Filos', leadDays: 2 },
        { id: 'bs2', name: 'Cosmética Masculina Sur', phone: '5493434661188', category: 'Aceites, Shampoos y Bálsamos', leadDays: 3 }
      ],
      sales: [
        { id: 'V-5011', timestamp: hoursAgo(4), items: [{ productId: 'b2', name: 'Corte + Barba + Perfilado', qty: 1, price: 17500, cost: 3400 }, { productId: 'b7', name: 'Cera Mate Fijación Fuerte 100 g', qty: 1, price: 9800, cost: 4800 }], subtotal: 27300, discount: 2800, total: 24500, costTotal: 8200, paymentMethod: 'qr_mp', promosApplied: ['Pack Look Completo: Corte + Barba + Cera Mate'], customerId: 'bc1' },
        { id: 'V-5012', timestamp: hoursAgo(2), items: [{ productId: 'b1', name: 'Corte Clásico / Fade', qty: 1, price: 12000, cost: 2200 }, { productId: 'b12', name: 'Cerveza Artesanal Lata / Café Espresso', qty: 1, price: 3200, cost: 1350 }], subtotal: 15200, discount: 1520, total: 13680, costTotal: 3550, paymentMethod: 'efectivo', promosApplied: ['10% OFF abonando en Efectivo'], customerId: null },
        { id: 'V-5013', timestamp: hoursAgo(1), items: [{ productId: 'b5', name: 'Claritos / Platinado + Nutrición', qty: 1, price: 32000, cost: 9500 }, { productId: 'b9', name: 'Aceite para Barba Cedro & Bergamota 30 ml', qty: 1, price: 11500, cost: 5600 }], subtotal: 43500, discount: 0, total: 43500, costTotal: 15100, paymentMethod: 'transferencia', promosApplied: [], customerId: null }
      ],
      expenses: [
        { id: 'be1', timestamp: hoursAgo(5), concept: 'Caja de filos descartables + cuellos papel', amount: 11200, category: 'Insumos' }
      ],
      cashOpening: 35000
    }
  };

  global.ComercioPresets = {
    PRESETS,
    formatARS,
    formatQty,
    daysFromNow,
    clonePreset: function (key) {
      return JSON.parse(JSON.stringify(PRESETS[key] || PRESETS.almacen));
    }
  };
})(window);
