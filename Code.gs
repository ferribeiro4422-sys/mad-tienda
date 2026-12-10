/**
 * MAD · Menos Averigua Dios — backend de la tienda en Google Sheets
 *
 * Pasos (una sola vez):
 *  1. Creá una planilla nueva en Google Drive (por ejemplo "panel tienda MAD").
 *  2. Extensiones → Apps Script. Borrá lo que haya y pegá todo este archivo.
 *  3. Elegí la función "setup" arriba y tocá Ejecutar. Aceptá los permisos.
 *     Se crean las pestañas Productos, Pedidos y Configuración con ejemplos.
 *  4. Implementar → Nueva implementación → Tipo: Aplicación web.
 *     Ejecutar como: Yo · Quién tiene acceso: Cualquier usuario. Implementar.
 *  5. Copiá la URL que termina en /exec y pegala en index.html, en la línea  const API = '';
 *  6. (Opcional, Mercado Pago) Configuración del proyecto (engranaje) → Propiedades del script →
 *     agregá MP_ACCESS_TOKEN con tu Access Token de producción de Mercado Pago.
 *
 * Cada vez que cambies este código: Implementar → Gestionar implementaciones → editar (lápiz) →
 * Versión: Nueva versión → Implementar. La URL sigue siendo la misma.
 */

const HOJA_PRODUCTOS = 'Productos';
const HOJA_PEDIDOS = 'Pedidos';
const HOJA_CONFIG = 'Configuración';

const COLS_PRODUCTOS = ['id', 'nombre', 'categoria', 'descripcion', 'precio', 'precio_anterior', 'talles', 'forma', 'color', 'patron', 'imagen', 'destacado', 'activo'];
const COLS_PEDIDOS = ['fecha', 'pedido', 'estado', 'nombre', 'email', 'whatsapp', 'dni_cuit', 'direccion', 'localidad', 'provincia', 'codigo_postal', 'pago', 'productos', 'subtotal', 'descuento', 'envio', 'total', 'cupon', 'notas', 'mp_estado', 'stock_devuelto', 'items_json'];
const ESTADOS = ['Nuevo', 'Pagado', 'Preparando', 'Enviado', 'Entregado', 'Cancelado'];

/* ======================= SETUP ======================= */

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const prod = hoja_(ss, HOJA_PRODUCTOS, COLS_PRODUCTOS);
  if (prod.getLastRow() < 2) {
    const ej = [["campera-old-bridge", "Campera Old Bridge con capucha", "Camperas", "Campera tipo buzo con cierre metálico, capucha y bolsillos. Combina frisa negra con paneles acanalados azul noche.", 12000, "", "M:1", "campera", "#1c2333", "", "fotos/campera-old-bridge-1.jpg", "", "SI"], ["camisa-escocesa-adidas", "Camisa escocesa adidas con forro", "Camisas", "Camisaco de franela escocesa en verde agua y azul, con forro acolchado azul, broches metálicos y bolsillos con tapa. Abriga en serio.", 60000, "", "Consultar:1", "camisa", "#1f4e79", "", "fotos/camisaco-adidas-1.jpg, fotos/camisaco-adidas-2.jpg, fotos/camisaco-adidas-3.jpg", "SI", "SI"], ["buzo-adidas-blanco", "Buzo canguro adidas Originals blanco", "Buzos", "Buzo con capucha y bolsillo canguro, logo trébol grande al frente.", 12000, "", "Consultar:1", "buzo", "#f2f2ef", "", "fotos/buzo-adidas-blanco-1.jpg", "", "SI"], ["buzo-downtown-hideout", "Buzo canguro Downtown Hideout", "Buzos", "Azul jaspeado con estampa blanca al frente. Detalle: un pequeño descosido en la costura del bolsillo (ver segunda foto).", 12000, "", "Consultar:1", "buzo", "#2a3a6e", "", "fotos/buzo-downtown-1.jpg, fotos/buzo-downtown-2.jpg", "", "SI"], ["remera-levis-ringer", "Remera Levi's ringer", "Remeras", "Blanca con cuello y puños rojos y franja con logo al pecho.", 7000, "", "M:1", "remera", "#f4f4f2", "", "fotos/remera-levis-1.jpg", "SI", "SI"], ["remera-nike-palmeras", "Remera Nike palmeras", "Remeras", "Blanca con estampa grande de palmeras y cielo en colores vivos.", 7000, "", "Consultar:1", "remera", "#f4f4f2", "", "fotos/remera-nike-1.jpg", "SI", "SI"], ["remera-old-bridge-bordo", "Remera Old Bridge bordó", "Remeras", "Bordó con estampa \"Old Bridge London\" efecto gastado.", 7000, "", "L:1", "remera", "#9a2a40", "", "fotos/remera-old-bridge-1.jpg", "", "SI"], ["remera-adidas-roja", "Remera adidas roja", "Remeras", "Roja con logo grande blanco al frente.", 7000, "", "Consultar:1", "remera", "#c0283a", "", "fotos/remera-adidas-roja-1.jpg", "", "SI"], ["remera-jordan-flight", "Remera Jordan Flight gris", "Remeras", "Gris melange con Jumpman y \"Flight\" en rojo, estampa efecto gastado.", 7000, "", "Consultar:1", "remera", "#8a8f98", "", "fotos/remera-jordan-1.jpg, fotos/remera-jordan-2.jpg", "", "SI"], ["remera-champion-celeste", "Remera Champion celeste", "Remeras", "Celeste con logo Champion al pecho.", 7000, "", "Consultar:1", "remera", "#7fb6e8", "", "fotos/remera-champion-1.jpg", "", "SI"], ["chomba-tommy-blanca", "Chomba Tommy Hilfiger blanca", "Chombas", "Piqué blanco con vivos azul, blanco y rojo en cuello y mangas. Regular fit. Detalle: una manchita chica en una manga (ver segunda foto).", 5000, "", "M:1", "polo", "#f2f2ef", "", "fotos/polo-tommy-1.jpg, fotos/polo-tommy-2.jpg", "SI", "SI"], ["chomba-calvin-klein", "Chomba Calvin Klein azul", "Chombas", "Liquid Cotton azul, suave y liviana, con logo en el frente.", 5000, "", "S:1", "polo", "#2f6aa3", "", "fotos/polo-ck-1.jpg", "", "SI"], ["chomba-daniel-hechter", "Chomba Daniel Hechter rayada", "Chombas", "Rayas azul francia y negro, cuello negro.", 5000, "", "Consultar:1", "polo", "#1a7fd1", "", "fotos/polo-hechter-1.jpg", "", "SI"], ["chomba-old-bridge-gris", "Chomba Old Bridge gris", "Chombas", "Gris grafito jaspeado, un clásico para todos los días.", 5000, "", "M:1", "polo", "#5a6070", "", "fotos/polo-old-bridge-1.jpg", "", "SI"], ["chomba-hm-azul", "Chomba H&M azul", "Chombas", "Azul marino, algodón con elastano.", 5000, "", "Consultar:1", "polo", "#27365a", "", "fotos/polo-hm-1.jpg", "", "SI"], ["chomba-uniqlo-blanca", "Chomba Uniqlo blanca", "Chombas", "Piqué blanco liso.", 5000, "", "Consultar:1", "polo", "#f2f2ef", "", "fotos/polo-uniqlo-1.jpg", "", "SI"], ["chomba-penguin-celeste", "Chomba Original Penguin celeste", "Chombas", "Celeste con bolsillo y pingüino bordado, cuello con vivo blanco. Heritage slim fit.", 7000, "", "M:1", "polo", "#9db8de", "", "fotos/polo-penguin-celeste-1.jpg", "", "SI"], ["chomba-penguin-rayada", "Chomba Original Penguin rayada", "Chombas", "Rayas anchas en azul, rosa y violeta, cuello azul y pingüino bordado en el bolsillo. Heritage slim fit.", 7000, "", "XL:1", "polo", "#3d5a80", "", "fotos/polo-penguin-rayado-1.jpg, fotos/polo-penguin-rayado-2.jpg", "", "SI"], ["chino-old-bridge-camel", "Pantalón chino Old Bridge camel", "Pantalones", "Gabardina color camel, corte recto, costuras al tono.", 7000, "", "32:1", "pantalon", "#a86a32", "", "fotos/chino-old-bridge-1.jpg", "", "SI"], ["pajaro", "Pájaro", "Rarezas", "Ejemplar natural. Único en su especie (en esta tienda). No preguntes.", "", "", "Único:1", "remera", "#5a4a30", "", "fotos/pajaro-1.jpg", "", "SI"]];
    prod.getRange(2, 1, ej.length, ej[0].length).setValues(ej);
  }
  prod.getRange('E:F').setNumberFormat('$ #,##0');
  nota_(prod, 'G1', 'Talle:stock separados por coma. Ej: S:2, M:3, L:0. Para talle único: Único:5');
  nota_(prod, 'H1', 'Dibujo si no hay foto: remera, polo, camisa, campera, buzo o pantalon');
  nota_(prod, 'I1', 'Color de la prenda dibujada, en formato #RRGGBB');
  nota_(prod, 'J1', 'Opcional. rayas:#c1,#c2,#c3 · escoces:#c1,#c2,#c3 · franja:#c1');
  nota_(prod, 'K1', 'Fotos separadas por coma: fotos/archivo.jpg (subidas junto a la web) o links https. Sirve un link de Google Drive compartido como "cualquiera con el enlace"');
  nota_(prod, 'E1', 'Vacío = la web muestra "Consultar precio" y no deja comprarlo');
  nota_(prod, 'L1', 'SI = aparece primero');
  nota_(prod, 'M1', 'NO = no se muestra en la web');

  const ped = hoja_(ss, HOJA_PEDIDOS, COLS_PEDIDOS);
  ped.getRange('C2:C').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(ESTADOS, true).build());
  ped.getRange('N2:Q').setNumberFormat('$ #,##0');
  ped.hideColumns(COLS_PEDIDOS.indexOf('items_json') + 1);
  nota_(ped, 'C1', 'Si pasás un pedido a Cancelado, el stock vuelve solo a Productos.');

  const cfg = hoja_(ss, HOJA_CONFIG, ['clave', 'valor', 'para qué sirve']);
  if (cfg.getLastRow() < 2) {
    const email = Session.getEffectiveUser().getEmail();
    const filas = [
      ['email_aviso', email, 'Mail donde te llega el aviso de cada pedido'],
      ['whatsapp', '5491130352013', 'Tu WhatsApp con código de país, sin espacios. Ej: 5491112345678'],
      ['envio_gratis_desde', 0, 'Monto desde el que el envío es gratis (0 = nunca)'],
      ['costo_envio', 0, 'Costo de envío fijo (0 = se coordina por WhatsApp)'],
      ['promo_cantidad', 3, 'Promo: cuántas prendas (0 = sin promo)'],
      ['promo_precio', 20000, 'Promo: precio por ese grupo de prendas'],
      ['promo_categorias', 'Remeras, Chombas', 'Promo: categorías que entran, separadas por coma'],
      ['descuento_transferencia', 0, 'Descuento por transferencia (0.10 = 10%, 0 = sin descuento)'],
      ['datos_transferencia', 'Alias: TU.ALIAS.MP · Titular: Tu Nombre · CUIT: 00-00000000-0', 'Lo que ve el cliente cuando elige transferencia'],
      ['cupon_codigo', '', 'Código de descuento (vacío = desactivado). No se muestra en la web'],
      ['cupon_descuento', 0.1, 'Descuento del cupón (0.10 = 10%)'],
      ['tienda_abierta', 'SI', 'NO = pausa los pedidos (el catálogo se sigue viendo)'],
      ['url_tienda', '', 'Dirección de tu web. Mercado Pago vuelve ahí después de pagar']
    ];
    cfg.getRange(2, 1, filas.length, 3).setValues(filas);
  }
  cfg.autoResizeColumns(1, 3);

  const h1 = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1');
  if (h1 && h1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(h1);
  SpreadsheetApp.flush();
}

function hoja_(ss, nombre, cols) {
  let sh = ss.getSheetByName(nombre);
  if (!sh) sh = ss.insertSheet(nombre);
  if (sh.getLastRow() === 0) sh.getRange(1, 1, 1, cols.length).setValues([cols]);
  sh.getRange(1, 1, 1, cols.length).setFontWeight('bold').setBackground('#141c2e').setFontColor('#efe6d4');
  sh.setFrozenRows(1);
  return sh;
}
function nota_(sh, a1, txt) { sh.getRange(a1).setNote(txt); }

/* ======================= API ======================= */

function doGet(e) {
  try {
    return json_({ ok: true, productos: leerProductos_(true), config: configPublica_() });
  } catch (err) {
    return json_({ ok: false, error: 'No se pudo leer el catálogo.' });
  }
}

function doPost(e) {
  let body = {};
  try { body = JSON.parse((e.postData && e.postData.contents) || '{}'); } catch (x) {}
  const p = (e && e.parameter) || {};

  // Aviso de Mercado Pago (webhook)
  const tipo = body.type || body.topic || p.type || p.topic;
  if (tipo === 'payment') {
    const id = (body.data && body.data.id) || p['data.id'] || p.id;
    if (id) procesarPagoMP_(String(id));
    return json_({ ok: true });
  }

  if (body.action === 'pedido') {
    try { return json_(crearPedido_(body)); }
    catch (err) { return json_({ ok: false, error: 'No pudimos registrar el pedido. Probá de nuevo o escribinos.' }); }
  }
  return json_({ ok: false, error: 'Acción desconocida.' });
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ======================= DATOS ======================= */

function config_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HOJA_CONFIG);
  const out = {};
  sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 2).getValues().forEach(r => { if (r[0]) out[String(r[0]).trim()] = r[1]; });
  return out;
}
function configPublica_() {
  const c = config_();
  return {
    envio_gratis_desde: num_(c.envio_gratis_desde),
    costo_envio: num_(c.costo_envio),
    descuento_transferencia: num_(c.descuento_transferencia),
    tienda_abierta: String(c.tienda_abierta || 'SI').toUpperCase(),
    whatsapp: String(c.whatsapp || ''),
    promo_cantidad: num_(c.promo_cantidad),
    promo_precio: num_(c.promo_precio),
    promo_categorias: String(c.promo_categorias || '')
  };
}

function leerProductos_(soloActivos) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HOJA_PRODUCTOS);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(h => String(h).trim());
  return sh.getRange(2, 1, n, head.length).getValues().map((r, i) => {
    const o = {}; head.forEach((h, j) => o[h] = r[j]);
    o._fila = i + 2;
    return o;
  }).filter(o => o.id && (!soloActivos || String(o.activo).toUpperCase() !== 'NO')).map(o => ({
    id: String(o.id).trim(),
    nombre: String(o.nombre || ''),
    categoria: String(o.categoria || ''),
    descripcion: String(o.descripcion || ''),
    precio: num_(o.precio),
    precio_anterior: num_(o.precio_anterior),
    talles: parseTalles_(o.talles),
    forma: String(o.forma || 'remera').toLowerCase().trim(),
    color: String(o.color || ''),
    patron: String(o.patron || ''),
    fotos: String(o.imagen || '').split(',').map(fotoUrl_).filter(String),
    destacado: String(o.destacado).toUpperCase() === 'SI' ? 1 : 0,
    _fila: o._fila
  }));
}

function parseTalles_(txt) {
  const out = {};
  String(txt || '').split(',').forEach(par => {
    const m = par.split(':');
    if (m.length >= 2 && m[0].trim()) out[m[0].trim()] = Math.max(0, parseInt(m[1], 10) || 0);
  });
  return out;
}
function tallesTxt_(obj) { return Object.keys(obj).map(k => k + ':' + obj[k]).join(', '); }

function fotoUrl_(u) {
  u = String(u || '').trim();
  if (/^[\w-]+\/[\w.\/-]+$/.test(u)) return u; // archivo subido junto a la web, ej: fotos/remera.jpg
  if (!/^https:\/\//.test(u)) return '';
  const m = u.match(/drive\.google\.com\/(?:file\/d\/|open\?id=|uc\?(?:export=\w+&)?id=)([\w-]+)/);
  return m ? 'https://lh3.googleusercontent.com/d/' + m[1] : u;
}
function num_(v) { const n = Number(String(v).replace(/[^\d.,-]/g, '').replace(/\.(?=\d{3}(\D|$))/g, '').replace(',', '.')); return isFinite(n) ? n : 0; }
function limpio_(v, max) { return String(v == null ? '' : v).replace(/^[=+\-@]/, "'$&").slice(0, max || 200).trim(); }

/* ======================= PEDIDOS ======================= */

function crearPedido_(body) {
  const cfg = config_();
  if (String(cfg.tienda_abierta || 'SI').toUpperCase() === 'NO') return { ok: false, error: 'La tienda está en pausa por ahora. Volvé en un ratito.' };

  const c = body.cliente || {};
  const req = ['nombre', 'email', 'whatsapp', 'direccion', 'localidad', 'codigo_postal', 'provincia'];
  if (req.some(k => !String(c[k] || '').trim())) return { ok: false, error: 'Faltan datos del envío.' };
  const items = (body.items || []).filter(it => it && it.id && (parseInt(it.cant, 10) || 0) > 0);
  if (!items.length) return { ok: false, error: 'El carrito está vacío.' };

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const shP = ss.getSheetByName(HOJA_PRODUCTOS);
    const prods = leerProductos_(true);
    const colTalles = COLS_PRODUCTOS.indexOf('talles') + 1;

    // Verificar stock y calcular precios con los datos de la planilla (no con los del navegador)
    let subtotal = 0; const lineas = []; const cambios = {};
    for (const it of items) {
      const p = prods.find(x => x.id === String(it.id));
      if (!p) return { ok: false, error: 'Un producto del carrito ya no está disponible.', refrescar: true };
      if (!p.precio) return { ok: false, error: p.nombre + ' todavía no tiene precio. Sacalo del carrito y consultanos.', refrescar: true };
      const cant = Math.min(parseInt(it.cant, 10), 20);
      const tiene = Object.keys(p.talles).length > 0;
      const t = String(it.talle || '');
      if (tiene) {
        const st = cambios[p.id] || Object.assign({}, p.talles);
        if (!(t in st) || st[t] < cant) return { ok: false, error: 'No queda stock suficiente de ' + p.nombre + (t ? ' talle ' + t : '') + '.', refrescar: true };
        st[t] -= cant; cambios[p.id] = st;
      }
      subtotal += p.precio * cant;
      lineas.push({ id: p.id, talle: t, cant: cant, nombre: p.nombre, precio: p.precio, fila: p._fila, categoria: p.categoria });
    }

    const pago = body.pago === 'Transferencia' ? 'Transferencia' : 'Mercado Pago';
    const cuponOk = cfg.cupon_codigo && String(body.cupon || '').trim().toUpperCase() === String(cfg.cupon_codigo).trim().toUpperCase();
    // Promo: N prendas de las categorías elegidas por un precio fijo (se arman los grupos con las más caras)
    let promo = 0;
    const pn = num_(cfg.promo_cantidad), pp = num_(cfg.promo_precio);
    if (pn && pp) {
      const cats = String(cfg.promo_categorias || '').split(',').map(x => x.trim().toLowerCase()).filter(String);
      const u = [];
      lineas.forEach(l => { if (!cats.length || cats.indexOf(String(l.categoria).toLowerCase()) >= 0) for (let i = 0; i < l.cant; i++) u.push(l.precio); });
      u.sort((a, b) => b - a);
      for (let k = 0; k + pn <= u.length; k += pn) { const t = u.slice(k, k + pn).reduce((a, b) => a + b, 0); if (t > pp) promo += t - pp; }
    }
    let descuento = promo + (cuponOk ? (subtotal - promo) * num_(cfg.cupon_descuento) : 0);
    if (pago === 'Transferencia') descuento += (subtotal - descuento) * num_(cfg.descuento_transferencia);
    // descuento incluye la promo
    descuento = Math.round(descuento);
    const gratis = num_(cfg.envio_gratis_desde);
    const envio = gratis && subtotal >= gratis ? 0 : num_(cfg.costo_envio);
    const total = subtotal - descuento + envio;

    // Descontar stock
    Object.keys(cambios).forEach(id => {
      const fila = lineas.find(l => l.id === id).fila;
      shP.getRange(fila, colTalles).setValue(tallesTxt_(cambios[id]));
    });

    // Número de pedido
    const shO = ss.getSheetByName(HOJA_PEDIDOS);
    const prev = shO.getLastRow() > 1 ? String(shO.getRange(shO.getLastRow(), 2).getValue()) : '';
    const n = (parseInt(prev.replace(/\D/g, ''), 10) || 0) + 1;
    const pedido = 'M-' + ('000' + n).slice(-4);

    const detalle = lineas.map(l => l.cant + ' x ' + l.nombre + (l.talle ? ' (' + l.talle + ')' : '') + ' · ' + pesos_(l.precio * l.cant)).join('\n');
    const fila = {
      fecha: new Date(), pedido: pedido, estado: 'Nuevo',
      nombre: limpio_(c.nombre, 120), email: limpio_(c.email, 120), whatsapp: limpio_(c.whatsapp, 40), dni_cuit: limpio_(c.dni_cuit, 20),
      direccion: limpio_(c.direccion, 200), localidad: limpio_(c.localidad, 80), provincia: limpio_(c.provincia, 60), codigo_postal: limpio_(c.codigo_postal, 12),
      pago: pago, productos: detalle, subtotal: subtotal, descuento: descuento, envio: envio, total: total,
      cupon: cuponOk ? String(cfg.cupon_codigo) : '', notas: limpio_(body.notas, 500), mp_estado: '', stock_devuelto: '',
      items_json: JSON.stringify(lineas.map(l => ({ id: l.id, talle: l.talle, cant: l.cant })))
    };
    shO.appendRow(COLS_PEDIDOS.map(k => fila[k]));
    SpreadsheetApp.flush();

    const res = { ok: true, pedido: pedido, subtotal: subtotal, descuento: descuento, envio: envio, total: total, pago: pago };
    if (pago === 'Transferencia') res.transferencia = String(cfg.datos_transferencia || '');
    if (pago === 'Mercado Pago') {
      const link = crearLinkMP_(pedido, total, fila, cfg);
      if (link) res.mp_url = link;
    }
    avisar_(fila, cfg);
    return res;
  } finally {
    lock.releaseLock();
  }
}

function pesos_(n) { return '$ ' + Math.round(n).toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }

function avisar_(f, cfg) {
  const cuerpo = '<p><b>Pedido ' + f.pedido + '</b> · ' + f.pago + '</p><pre style="font-family:inherit">' + esc_(f.productos) + '</pre>' +
    '<p>Subtotal: ' + pesos_(f.subtotal) + '<br>Descuento: ' + pesos_(f.descuento) + '<br>Envío: ' + (f.envio ? pesos_(f.envio) : 'Gratis') + '<br><b>Total: ' + pesos_(f.total) + '</b></p>';
  try {
    if (cfg.email_aviso) MailApp.sendEmail({
      to: String(cfg.email_aviso), subject: 'Nuevo pedido ' + f.pedido + ' · ' + pesos_(f.total),
      htmlBody: cuerpo + '<p>' + esc_(f.nombre) + '<br>' + esc_(f.email) + ' · ' + esc_(f.whatsapp) + '<br>' + esc_(f.direccion) + ', ' + esc_(f.localidad) + ', ' + esc_(f.provincia) + ' (' + esc_(f.codigo_postal) + ')</p>' + (f.notas ? '<p>Notas: ' + esc_(f.notas) + '</p>' : '')
    });
  } catch (x) {}
  try {
    if (/^\S+@\S+\.\S+$/.test(f.email)) MailApp.sendEmail({
      to: f.email, name: 'MAD · Menos Averigua Dios', subject: 'Gracias por tu compra · MAD',
      htmlBody: '<div style="font-family:Arial,sans-serif;text-align:center">' +
        '<p style="font-size:22px;font-weight:bold;margin:16px 0">Gracias por tu compra.</p>' +
        '<img src="' + IMG_GRACIAS + '" alt="Gracias por tu compra" width="560" style="max-width:100%;height:auto;border-radius:12px">' +
        '</div>'
    });
  } catch (x) {}
}
const IMG_GRACIAS = 'https://ferribeiro4422-sys.github.io/mad-tienda/fotos/gracias.jpg';
function esc_(s) { return String(s || '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])); }

/* ======================= MERCADO PAGO ======================= */

function crearLinkMP_(pedido, total, f, cfg) {
  const token = PropertiesService.getScriptProperties().getProperty('MP_ACCESS_TOKEN');
  if (!token) return '';
  const vuelta = String(cfg.url_tienda || '').trim();
  const pref = {
    items: [{ title: 'Pedido ' + pedido + ' · MAD', quantity: 1, unit_price: Number(total), currency_id: 'ARS' }],
    payer: { name: f.nombre, email: f.email },
    external_reference: pedido,
    notification_url: ScriptApp.getService().getUrl()
  };
  if (/^https:\/\//.test(vuelta)) {
    pref.back_urls = { success: vuelta, pending: vuelta, failure: vuelta };
    pref.auto_return = 'approved';
  }
  try {
    const r = UrlFetchApp.fetch('https://api.mercadopago.com/checkout/preferences', {
      method: 'post', contentType: 'application/json', headers: { Authorization: 'Bearer ' + token },
      payload: JSON.stringify(pref), muteHttpExceptions: true
    });
    const j = JSON.parse(r.getContentText());
    return j.init_point || '';
  } catch (x) { return ''; }
}

function procesarPagoMP_(id) {
  const token = PropertiesService.getScriptProperties().getProperty('MP_ACCESS_TOKEN');
  if (!token) return;
  const r = UrlFetchApp.fetch('https://api.mercadopago.com/v1/payments/' + encodeURIComponent(id), {
    headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true
  });
  if (r.getResponseCode() !== 200) return;
  const pago = JSON.parse(r.getContentText());
  const ref = String(pago.external_reference || '');
  if (!ref) return;
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HOJA_PEDIDOS);
  const ids = sh.getRange(2, 2, Math.max(sh.getLastRow() - 1, 1), 1).getValues();
  const i = ids.findIndex(r => String(r[0]) === ref);
  if (i < 0) return;
  const fila = i + 2;
  sh.getRange(fila, COLS_PEDIDOS.indexOf('mp_estado') + 1).setValue(pago.status + ' · ' + id);
  const est = sh.getRange(fila, 3);
  if (pago.status === 'approved' && est.getValue() === 'Nuevo') est.setValue('Pagado');
}

/* ======================= CANCELACIONES ======================= */

// Al pasar un pedido a "Cancelado", el stock vuelve a la pestaña Productos (una sola vez).
function onEdit(e) {
  const sh = e.range.getSheet();
  if (sh.getName() !== HOJA_PEDIDOS || e.range.getColumn() !== 3 || e.range.getRow() < 2) return;
  if (String(e.value) !== 'Cancelado') return;
  const fila = e.range.getRow();
  const cDev = COLS_PEDIDOS.indexOf('stock_devuelto') + 1;
  if (sh.getRange(fila, cDev).getValue()) return;
  let items = [];
  try { items = JSON.parse(sh.getRange(fila, COLS_PEDIDOS.indexOf('items_json') + 1).getValue() || '[]'); } catch (x) { return; }
  const shP = e.source.getSheetByName(HOJA_PRODUCTOS);
  const prods = leerProductos_(false);
  const colT = COLS_PRODUCTOS.indexOf('talles') + 1;
  items.forEach(it => {
    const p = prods.find(x => x.id === it.id);
    if (!p || !it.talle) return;
    const t = p.talles; t[it.talle] = (t[it.talle] || 0) + Number(it.cant || 0);
    shP.getRange(p._fila, colT).setValue(tallesTxt_(t));
  });
  sh.getRange(fila, cDev).setValue('Sí ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM HH:mm'));
}
