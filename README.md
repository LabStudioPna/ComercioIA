# ComercioIA — Punto de Venta, Stock y Promociones con IA

Plataforma SaaS **PWA offline-first** diseñada para comercios minoristas y servicios de Argentina (almacenes, kioscos, indumentaria, dietéticas, fiambrerías, ferreterías, bazares y **barberías/peluquerías**).

Incluye **Guía Completa interactiva** (`guia-completa.html`) con buscador en vivo, tutorial paso a paso para carga de productos por Excel/CSV, checklist de puesta en marcha en 5 días y consultas copiables para el Copiloto IA.

## Módulos incluidos (`app.html`)
1. **Mostrador (POS Rápido):** búsqueda instantánea, soporte lector USB y cámara, códigos por peso (balanza), variantes por talle/color, billetes argentinos para vuelto, QR Mercado Pago, ticket térmico 80mm, comprobante WhatsApp y **Modo Mostrador** de alto contraste.
2. **Stock, Excel Masivo & OCR IA:** importación y exportación masiva desde Excel (`.xlsx`, `.xls`, `.csv`) con auto-detección de columnas, plantilla descargable y almacenamiento **IndexedDB** para miles de productos sin perder fluidez + carga de facturas de proveedores por foto/PDF con detección automática de aumentos de costo y pedido de reposición por WhatsApp.
3. **Motor de Promociones IA:** reglas combinables (`2x1`, `3x2`, `2da al X%`, combos, volumen, horario, medio de pago, cupones) + **Guardián de Margen** + **Radar Anti-Clavo / Anti-Vencimiento** + **Estudio de Flyers PNG 1080×1350**.
4. **Caja & Fiados:** arqueo ciego de caja, egresos, historial de tickets, exportación CSV/IVA y cuentas corrientes con recordatorios por WhatsApp.
5. **Copiloto IA:** chat sobre rentabilidad real, mix de pagos, top productos y alertas operativas.
6. **Catálogo Express & Club:** micro-tienda sincronizada al stock sin comisiones + club de puntos por DNI y reactivación de clientes inactivos.

## Planes
- **Plan Mensual:** USD 20 / mes (todo incluido, 5 días gratis sin tarjeta).
- **Pack Trimestral:** USD 50 / 3 meses (USD 16,67/mes).
- **Plan Multi-Sucursal:** USD 39 / mes (hasta 3 locales).

## Conexión opcional a proxy IA en n8n
El motor funciona 100% local/offline sin configuración. Para conectar tu webhook propio de n8n + Claude Haiku (cero logs), definí antes de cargar `ai-engine.js`:
```html
<script>window.COMERCIOIA_AI_ENDPOINT = 'https://tu-servidor-n8n/webhook/comercioia-ai';</script>
```
Endpoints esperados:
- `POST /invoice-ocr` (FormData `file` + `catalog`)
- `POST /copilot` (JSON `{ question, metrics, storeName }`)
